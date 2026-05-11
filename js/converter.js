function getDefaultSystemPrompt() {
  return 'You are a utility rate modeling expert. Extract all rate components from the tariff PDF text and return ONLY a raw JSON object (no markdown, no code fences, no explanation) with this exact schema:\n\n'
    + '{"scheduleTitle":"string","scheduleNumber":"string","effectiveDate":"YYYY-MM-DD","plans":['
    + '{"planNumber":1,"planName":"string","colorFamily":"green","components":['
    + '{"rateBandId":1,"columnLabel":"string","subGroupLabel":"string",'
    + '"chargeType":"MONTHLY_FIXED|CONSUMPTION_BASED|DEMAND_BASED",'
    + '"monthLow":1,"monthHigh":12,"weekLow":1,"weekHigh":7,'
    + '"timeOfDayLow":0,"timeOfDayHigh":23,"consumptionLow":0,"consumptionHigh":999999999,'
    + '"isHoliday":false,"rate":0.00,"touName":"","tierName":"","groupName":""}]}]}\n\n'
    + 'Rules: validLow=effectiveDate validHigh=2099-12-31 | consumptionLow/High in Wh (kWh x 1000) | '
    + 'separate plan per rate plan (standard/low-use/minimum bill) | '
    + 'colorFamily: green=plan1 blue=plan2 orange=plan3 | RETURN ONLY RAW JSON.';
}

function loadExcelJS(callback) {
  if (window.ExcelJS) { callback(); return; }
  var s = document.createElement('script');
  s.src = 'https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js';
  s.onload  = callback;
  s.onerror = function() { alert('Failed to load ExcelJS. Check your internet connection.'); };
  document.head.appendChild(s);
}

function initConverter() {
  var zone        = document.getElementById('uploadZone');
  var fileInput   = document.getElementById('fileInput');
  var fileInfo    = document.getElementById('fileInfo');
  var fileNameEl  = document.getElementById('fileName');
  var removeBtn   = document.getElementById('removeFile');
  var convertBtn  = document.getElementById('convertBtn');
  var statusArea  = document.getElementById('statusArea');
  var statusText  = document.getElementById('statusText');
  var resultArea  = document.getElementById('resultArea');
  var downloadBtn = document.getElementById('downloadBtn');
  var currentFile = null, excelBlob = null;

  zone.addEventListener('click', function() { fileInput.click(); });
  zone.addEventListener('dragover', function(e) { e.preventDefault(); zone.classList.add('drag-over'); });
  zone.addEventListener('dragleave', function() { zone.classList.remove('drag-over'); });
  zone.addEventListener('drop', function(e) {
    e.preventDefault(); zone.classList.remove('drag-over');
    var f = e.dataTransfer.files[0];
    if (f && f.type === 'application/pdf') setFile(f);
  });
  fileInput.addEventListener('change', function() { if (fileInput.files[0]) setFile(fileInput.files[0]); });

  removeBtn.addEventListener('click', function() {
    currentFile = null; fileInput.value = '';
    fileInfo.classList.add('hidden'); zone.classList.remove('hidden');
    convertBtn.disabled = true; resultArea.classList.add('hidden'); statusArea.classList.add('hidden');
  });

  convertBtn.addEventListener('click', async function() {
    if (!currentFile) return;
    var apiKey = localStorage.getItem('rm_api_key');
    if (!apiKey) { alert('Please set your Anthropic API key in Admin Settings first.'); return; }
    convertBtn.disabled = true; resultArea.classList.add('hidden');
    statusArea.classList.remove('hidden'); statusText.textContent = 'Loading libraries...';
    loadExcelJS(async function() {
      try {
        statusText.textContent = 'Extracting text from PDF...';
        var pdfText = await extractPdfText(currentFile);
        statusText.textContent = 'Sending to Claude AI...';
        var model  = localStorage.getItem('rm_model')      || 'claude-sonnet-4-20250514';
        var maxTok = parseInt(localStorage.getItem('rm_max_tokens') || '4096');
        var sys    = localStorage.getItem('rm_system_prompt') || getDefaultSystemPrompt();
        var res = await fetch('https://api.anthropic.com/v1/messages', {
          method: 'POST',
          headers: { 'Content-Type':'application/json','x-api-key':apiKey,'anthropic-version':'2023-06-01','anthropic-dangerous-direct-browser-access':'true' },
          body: JSON.stringify({ model:model, max_tokens:maxTok, system:sys, messages:[{role:'user',content:'Extract rate model from this tariff PDF and return JSON only:\n\n'+pdfText}] })
        });
        if (!res.ok) { var e=await res.json(); throw new Error(e.error&&e.error.message?e.error.message:'API error '+res.status); }
        statusText.textContent = 'Building Excel file...';
        var data = await res.json();
        var raw  = ''; for (var i=0;i<data.content.length;i++){if(data.content[i].type==='text'){raw=data.content[i].text;break;}}
        var clean = raw.replace(/^[sS]*?({)/,'$1').replace(/}[^}]*$/,'}');
        var rateData = JSON.parse(clean);
        excelBlob = await buildExcel(rateData);
        statusText.textContent = 'Done!'; resultArea.classList.remove('hidden');
      } catch(err) {
        statusText.textContent = 'Error: ' + err.message; convertBtn.disabled = false;
      }
    });
  });

  downloadBtn.addEventListener('click', function() {
    if (!excelBlob) return;
    var url = URL.createObjectURL(excelBlob);
    var a   = document.createElement('a'); a.href=url;
    a.download = (currentFile?currentFile.name.replace('.pdf',''):'rate_model')+'_Rate_Model.xlsx';
    a.click(); URL.revokeObjectURL(url);
  });

  function setFile(f) {
    currentFile=f; fileNameEl.textContent=f.name;
    fileInfo.classList.remove('hidden'); zone.classList.add('hidden');
    convertBtn.disabled=false; resultArea.classList.add('hidden'); statusArea.classList.add('hidden');
  }

  async function extractPdfText(file) {
    return new Promise(function(resolve,reject) {
      var reader = new FileReader();
      reader.onload = async function(e) {
        try {
          var pdfjsLib = await import('https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.2.67/pdf.min.mjs');
          pdfjsLib.GlobalWorkerOptions.workerSrc='https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.2.67/pdf.worker.min.mjs';
          var pdf=await pdfjsLib.getDocument({data:e.target.result}).promise;
          var text='';
          for(var i=1;i<=pdf.numPages;i++){var pg=await pdf.getPage(i);var ct=await pg.getTextContent();text+=ct.items.map(function(it){return it.str;}).join(' ')+'\n';}
          resolve(text);
        } catch(err){reject(err);}
      };
      reader.onerror=reject; reader.readAsArrayBuffer(file);
    });
  }
}
document.addEventListener('DOMContentLoaded', initConverter);