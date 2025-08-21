let currentTargets=[];
let currentWeight="sem peso";
let includeMissing=false;

async function uploadSav(e){
  e.preventDefault();
  const file=document.getElementById('file').files[0];
  if(!file) return;
  const formData=new FormData();
  formData.append('file',file);
  const info=document.getElementById('upload-info');
  info.textContent="Enviando...";
  const r=await fetch('/upload',{method:'POST',body:formData});
  const data=await r.json();
  if(!r.ok){ info.textContent="Erro: "+data.error; return; }
  fillSelects(data);
  info.textContent="Arquivo carregado.";
}
function fillSelects(meta){
  const selTarget=document.getElementById('target');
  const selWeight=document.getElementById('weight');
  selTarget.innerHTML='';
  selWeight.innerHTML='';
  meta.columns.forEach(c=>{
    const opt=document.createElement('option');
    opt.value=c; opt.textContent=meta.var_labels[c]||c;
    selTarget.appendChild(opt);
  });
  meta.weight_options.forEach(w=>{
    const opt=document.createElement('option');
    opt.value=w; opt.textContent=w;
    selWeight.appendChild(opt);
  });
  selTarget.disabled=false; selWeight.disabled=false;
  document.getElementById('run').disabled=false;
  document.getElementById('export').disabled=false;
  document.getElementById('clear').disabled=false;
}
async function runFrequency(){
  const targets=[...document.getElementById('target').selectedOptions].map(o=>o.value);
  currentTargets=targets;
  currentWeight=document.getElementById('weight').value;
  includeMissing=document.getElementById('include-missing').checked;
  const r=await fetch('/frequency',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({targets,weight:currentWeight,include_missing:includeMissing})});
  const data=await r.json();
  if(!r.ok){ document.getElementById('result').innerHTML='<div class="error">'+data.error+'</div>'; return; }
  renderTables(data);
}
function renderTables(list){
  const container=document.getElementById('result');
  container.innerHTML='';
  list.forEach(result=>{
    const heading=document.createElement('div');
    heading.className='muted';
    heading.innerHTML=`Variável: <strong>${result.target_label}</strong> · Peso: <strong>${result.weight_label}</strong>`;
    container.appendChild(heading);
    const table=document.createElement('table');
    table.innerHTML='<thead><tr><th>Valor</th><th>Rótulo</th><th>Frequência</th><th>%</th></tr></thead>';
    const tbody=document.createElement('tbody');
    result.rows.forEach(r=>{
      const tr=document.createElement('tr');
      tr.innerHTML=`<td>${r.value||''}</td><td>${r.label}</td><td>${r.count.toLocaleString('pt-BR')}</td><td>${r.percent.toFixed(2)}</td>`;
      tbody.appendChild(tr);
    });
    table.appendChild(tbody);
    container.appendChild(table);
  });
}
async function exportExcel(){
  const params=new URLSearchParams();
  currentTargets.forEach(t=>params.append('targets',t));
  params.append('weight',currentWeight);
  params.append('include_missing',includeMissing);
  window.location='/export_excel?'+params.toString();
}
async function clearBank(){
  await fetch('/clear');
  document.getElementById('result').innerHTML='';
  document.getElementById('target').disabled=true;
  document.getElementById('weight').disabled=true;
  document.getElementById('run').disabled=true;
  document.getElementById('export').disabled=true;
  document.getElementById('clear').disabled=true;
  document.getElementById('upload-info').textContent='Banco removido.';
}
function toggleTheme(){
  const body=document.body;
  if(body.classList.contains('light')){ body.classList.remove('light'); localStorage.setItem('theme','dark'); }
  else{ body.classList.add('light'); localStorage.setItem('theme','light'); }
}
document.getElementById('upload-form').addEventListener('submit',uploadSav);
document.getElementById('run').addEventListener('click',runFrequency);
document.getElementById('export').addEventListener('click',exportExcel);
document.getElementById('clear').addEventListener('click',clearBank);
document.getElementById('theme-toggle').addEventListener('click',toggleTheme);
if(localStorage.getItem('theme')==='light'){ document.body.classList.add('light'); }
