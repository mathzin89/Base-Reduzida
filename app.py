from flask import Flask, request, jsonify, render_template, send_file
import pandas as pd
import pyreadstat
import tempfile, os, io, threading
from openpyxl import Workbook
from openpyxl.styles import Border, Side

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 200 * 1024 * 1024  # 200 MB

_state = {"df": None, "labels": {}, "var_labels": {}}
_lock = threading.Lock()


def _extract_value_labels(metadata):
    """Extrai dicionários de value labels do SPSS preservando a ordem."""
    mapping = {}
    try:
        if metadata and metadata.variable_value_labels:
            for col, valmap in metadata.variable_value_labels.items():
                cleaned = {}
                for k, v in valmap.items():
                    if isinstance(k, float) and float(k).is_integer():
                        cleaned[int(k)] = v
                    else:
                        cleaned[k] = v
                mapping[col] = cleaned
    except Exception:
        pass
    return mapping


@app.route("/")
def index():
    return render_template("index.html")


@app.post("/upload")
def upload():
    if "file" not in request.files:
        return jsonify({"error": "Nenhum arquivo enviado."}), 400
    f = request.files["file"]
    if not f.filename.lower().endswith(".sav"):
        return jsonify({"error": "Envie um arquivo .sav"}), 400

    tmp_fd, tmp_path = tempfile.mkstemp(suffix=".sav")
    os.close(tmp_fd)
    try:
        f.save(tmp_path)
        df, meta = pyreadstat.read_sav(tmp_path, apply_value_formats=False, formats_as_category=False)
    except Exception as ex:
        return jsonify({"error": f"Falha ao ler arquivo .sav: {ex}"}), 400
    finally:
        try:
            os.remove(tmp_path)
        except:
            pass

    with _lock:
        _state["df"] = df
        _state["labels"] = _extract_value_labels(meta)
        _state["var_labels"] = meta.column_names_to_labels or {}

    cols = list(df.columns)
    return jsonify({
        "columns": cols,
        "weight_options": [c for c in cols if c.lower() == "peso"],  # só mostra peso real
        "var_labels": _state["var_labels"]
    })


def compute_frequency(df, target, weight, include_missing):
    labels = _state["labels"]
    var_labels = _state["var_labels"]

    work_cols = [target] + ([weight] if weight else [])
    work = df[work_cols].copy()

    if not include_missing:
        work = work[work[target].notna()]
        if weight:
            work = work[work[weight].notna()]

    if weight:
        work[weight] = pd.to_numeric(work[weight], errors="coerce")
        work = work[work[weight].notna() & (work[weight] >= 0)]
        grouped = work.groupby(target, dropna=include_missing, observed=True)[weight].sum()
        count_col = "weighted_n"
    else:
        grouped = work.groupby(target, dropna=include_missing, observed=True)[target].size()
        count_col = "n"

    freq = grouped.reset_index()
    freq.columns = [target, count_col]

    total = int(freq[count_col].sum()) if len(freq) else 0
    freq["percent"] = (freq[count_col] / total * 100.0).round(2) if total > 0 else 0.0

    # aplicar labels e ORDEM dos labels do SPSS
    valmap = labels.get(target, {})
    if valmap:
        order = list(valmap.keys())
        def normalize(v):
            if isinstance(v, float) and v.is_integer():
                return int(v)
            return v
        freq[target] = freq[target].map(normalize)
        freq["label"] = freq[target].map(lambda v: valmap.get(v, str(v)))
        freq["__order__"] = freq[target].map(lambda v: order.index(v) if v in order else len(order))
        freq = freq.sort_values("__order__").drop(columns="__order__")
    else:
        freq["label"] = freq[target].astype(str)
        freq = freq.sort_values(by=count_col, ascending=False)

    target_label = var_labels.get(target, target)
    weight_label = var_labels.get(weight, weight) if weight else "Sem peso"

    freq[count_col] = freq[count_col].astype(int)

    # adicionar total
    total_row = {target: "TOTAL", "label": "TOTAL", count_col: total, "percent": 100.0}
    freq = pd.concat([freq, pd.DataFrame([total_row])], ignore_index=True)

    return {
        "target": target,
        "target_label": target_label,
        "weight": weight,
        "weight_label": weight_label,
        "rows": [
            {"value": None if pd.isna(row[target]) else str(row[target]),
             "label": row["label"],
             "count": int(row[count_col]),
             "percent": float(row["percent"])}
            for _, row in freq.iterrows()
        ]
    }


@app.post("/frequency")
def frequency():
    data = request.get_json(silent=True) or {}
    targets = data.get("targets")
    weight = data.get("weight") or None
    include_missing = bool(data.get("include_missing", False))

    with _lock:
        df = _state.get("df")
    if df is None:
        return jsonify({"error": "Nenhum arquivo carregado"}), 400
    if not targets:
        return jsonify({"error": "Nenhuma variável selecionada"}), 400

    result = [compute_frequency(df, t, weight, include_missing) for t in targets]
    return jsonify(result)


@app.get("/clear")
def clear():
    with _lock:
        _state["df"] = None
        _state["labels"] = {}
        _state["var_labels"] = {}
    return jsonify({"ok": True})


@app.get("/export_excel")
def export_excel():
    with _lock:
        df = _state.get("df")
    if df is None:
        return jsonify({"error": "Nenhum arquivo carregado"}), 400

    targets = request.args.getlist("targets")
    weight = request.args.get("weight") or None
    include_missing = request.args.get("include_missing", "false") == "true"

    wb = Workbook()
    ws = wb.active
    ws.title = "Frequencias"

    thin = Side(border_style="thin", color="000000")
    border = Border(top=thin, left=thin, right=thin, bottom=thin)

    row_cursor = 1
    for t in targets:
        result = compute_frequency(df, t, weight, include_missing)
        ws.cell(row=row_cursor, column=1, value=f"Variável: {result['target_label']}  Peso: {result['weight_label']}")
        row_cursor += 1
        ws.append(["Valor", "Rótulo", "Frequência", "%"])
        for c in range(1, 5):
            ws.cell(row=row_cursor, column=c).border = border
        for r in result["rows"]:
            row_cursor += 1
            ws.cell(row=row_cursor, column=1, value=r["value"])
            ws.cell(row=row_cursor, column=2, value=r["label"])
            ws.cell(row=row_cursor, column=3, value=r["count"])
            ws.cell(row=row_cursor, column=4, value=r["percent"])
            for c in range(1, 5):
                ws.cell(row=row_cursor, column=c).border = border
        row_cursor += 2

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return send_file(bio,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True,
                     download_name="frequencias.xlsx")


if __name__ == "__main__":
    app.run(debug=True)
