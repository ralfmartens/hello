(() => {
  'use strict';
  const $ = id => document.getElementById(id);
  const state = { zip:null, fileName:'', sheets:[], activeSheet:null, questions:[], index:0, revealed:false, right:0, wrong:0, skipped:0, completed:new Set(), dirty:false, current:null, marked:new Set() };
  const ns = { main:'http://schemas.openxmlformats.org/spreadsheetml/2006/main', rel:'http://schemas.openxmlformats.org/officeDocument/2006/relationships', pkg:'http://schemas.openxmlformats.org/package/2006/relationships' };
  const xml = text => { const doc = new DOMParser().parseFromString(text,'application/xml'); if(doc.querySelector('parsererror')) throw new Error('Die Excel-Datei enthält fehlerhafte XML-Daten.'); return doc; };
  const textOf = node => node ? Array.from(node.getElementsByTagNameNS(ns.main,'t')).map(t=>t.textContent||'').join('') : '';
  const colNum = ref => { const m=String(ref).match(/^([A-Z]+)/); if(!m)return 0; return [...m[1]].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0); };
  const normalizeTarget = target => { let p=target.startsWith('/')?target.slice(1):'xl/'+target; const a=[]; for(const part of p.split('/')){if(part==='..')a.pop();else if(part!=='.'&&part)a.push(part);}return a.join('/'); };
  function cellValue(cell, shared){ if(!cell)return ''; const type=cell.getAttribute('t'); if(type==='inlineStr')return textOf(cell.getElementsByTagNameNS(ns.main,'is')[0]); const v=cell.getElementsByTagNameNS(ns.main,'v')[0]; if(!v)return ''; if(type==='s')return shared[Number(v.textContent)]??''; if(type==='b')return v.textContent==='1'; return v.textContent; }
  function getCell(row, col){ return Array.from(row.getElementsByTagNameNS(ns.main,'c')).find(c=>c.getAttribute('r')===col+row.getAttribute('r').replace(/\D/g,''))||null; }
  function parseDate(value){ if(value===''||value==null)return ''; const n=Number(value); if(Number.isFinite(n)&&n>0){const d=new Date(Date.UTC(1899,11,30)+n*86400000);return d.toLocaleDateString('de-DE',{day:'2-digit',month:'2-digit',year:'numeric'});} return String(value); }
  async function loadWorkbook(file){
    $('loadError').textContent='';
    if(!window.JSZip){throw new Error('Die ZIP-Bibliothek konnte nicht geladen werden. Bitte Internetverbindung prüfen und die Seite neu laden.');}
    const zip=await JSZip.loadAsync(file);
    const wbFile=zip.file('xl/workbook.xml'), relFile=zip.file('xl/_rels/workbook.xml.rels');
    if(!wbFile||!relFile)throw new Error('Die Datei sieht nicht wie eine unterstützte Excel-Arbeitsmappe aus.');
    const [wbText,relText]=await Promise.all([wbFile.async('string'),relFile.async('string')]);
    const wb=xml(wbText), rels=xml(relText);
    const relMap={}; Array.from(rels.getElementsByTagNameNS(ns.pkg,'Relationship')).forEach(r=>relMap[r.getAttribute('Id')]=normalizeTarget(r.getAttribute('Target')));
    const ssFile=zip.file('xl/sharedStrings.xml'); let shared=[];
    if(ssFile){const ss=xml(await ssFile.async('string')); shared=Array.from(ss.getElementsByTagNameNS(ns.main,'si')).map(textOf);}
    const sheets=Array.from(wb.getElementsByTagNameNS(ns.main,'sheet')).map(s=>({name:s.getAttribute('name'),path:relMap[s.getAttributeNS(ns.rel,'id')]})).filter(s=>s.path&&zip.file(s.path));
    if(!sheets.length)throw new Error('In der Arbeitsmappe wurden keine lesbaren Tabellenblätter gefunden.');
    state.zip=zip; state.fileName=file.name; state.shared=shared; state.sheets=sheets; state.dirty=false;
    $('sheetSelect').innerHTML=''; sheets.forEach(s=>{const o=document.createElement('option');o.value=s.name;o.textContent=s.name;$('sheetSelect').append(o);});
    $('fileStatus').textContent=file.name; $('loadPanel').hidden=true; $('practicePanel').hidden=false; $('saveButton').disabled=false;
    $('sheetSelect').value=sheets[0].name; await selectSheet(sheets[0].name);
  }
  async function selectSheet(name){
    if(state.activeSheet?.doc)state.zip.file(state.activeSheet.path,new XMLSerializer().serializeToString(state.activeSheet.doc));
    const sheet=state.sheets.find(s=>s.name===name); if(!sheet)return;
    const doc=xml(await state.zip.file(sheet.path).async('string'));
    const rows=Array.from(doc.getElementsByTagNameNS(ns.main,'row'));
    const questions=[];
    for(const row of rows){const rn=Number(row.getAttribute('r')); if(rn===1)continue;
      const cells=Array.from(row.getElementsByTagNameNS(ns.main,'c')); const map={}; cells.forEach(c=>{const ref=c.getAttribute('r');const col=(ref.match(/^[A-Z]+/)||[])[0];if(col)map[col]=c;});
      const de=String(cellValue(map.C,state.shared)||'').trim(), es=String(cellValue(map.D,state.shared)||'').trim(); if(!de||!es)continue;
      questions.push({row:rn,id:cellValue(map.B,state.shared),de,es,notes:cellValue(map.E,state.shared),topic:cellValue(map.F,state.shared),score:Number(cellValue(map.G,state.shared)||0),date:cellValue(map.H,state.shared),gCell:map.G,hCell:map.H});
    }
    state.activeSheet={...sheet,doc}; state.questions=questions; state.index=0; state.revealed=false; state.right=0;state.wrong=0;state.skipped=0;state.completed=new Set();state.marked=new Set();
    render();
  }
  function orderedQuestions(){const dir=$('sortSelect').value==='desc'?-1:1;return [...state.questions].sort((a,b)=>(a.score-b.score)*dir || a.row-b.row);}
  function current(){return orderedQuestions().find(q=>!state.completed.has(q.row))||null;}
  function render(){
    const q=current(); state.current=q; state.revealed=false;
    $('rightCount').textContent=state.right; $('wrongCount').textContent=state.wrong; $('skipCount').textContent=state.skipped;
    $('progressText').textContent=`${state.completed.size} / ${state.questions.length}`;
    $('progressBar').style.width=(state.questions.length?state.completed.size/state.questions.length*100:0)+'%';
    if(!q){$('germanText').textContent=state.questions.length?'Diese Lernrunde ist abgeschlossen. Wähle ein anderes Tabellenblatt oder lade die Arbeitsmappe erneut, um eine neue Runde zu beginnen.':'In diesem Tabellenblatt wurden keine vollständigen Frage-Antwort-Paare gefunden.';$('questionCounter').textContent=`${state.completed.size} / ${state.questions.length}`;$('answerArea').hidden=true;$('revealButton').disabled=true;$('rightButton').disabled=true;$('wrongButton').disabled=true;$('rememberButton').disabled=true;$('nextButton').disabled=true;$('topicTag').textContent='Lernrunde beendet';$('scoreValue').textContent='—';$('dateInfo').textContent='';$('idInfo').textContent='';return;}
    $('questionCounter').textContent=`${state.completed.size+1} / ${state.questions.length}`;
    $('topicTag').textContent=q.topic||'Ohne Thema'; $('scoreValue').textContent=Number.isFinite(q.score)?q.score:'0';
    $('germanText').textContent=q.de; $('spanishText').textContent=q.es; $('notesText').textContent=q.notes||'Keine zusätzlichen Informationen hinterlegt.';
    $('notesBlock').hidden=!q.notes; $('answerArea').hidden=true; $('markedNotice').hidden=!state.marked.has(q.row);
    $('revealButton').hidden=false; $('revealButton').disabled=false; $('rightButton').disabled=true; $('wrongButton').disabled=true; $('rememberButton').disabled=false; $('nextButton').disabled=false;
    $('dateInfo').textContent=q.date?`Zuletzt: ${parseDate(q.date)}`:''; $('idInfo').textContent=q.id!==''&&q.id!=null?`ID ${q.id}`:`Zeile ${q.row}`;
  }
  function reveal(){if(!state.current)return;state.revealed=true;$('answerArea').hidden=false;$('rightButton').disabled=false;$('wrongButton').disabled=false;$('revealButton').disabled=true;}
  function excelSerialToday(){const now=new Date();const utc=Date.UTC(now.getFullYear(),now.getMonth(),now.getDate());return String((utc-Date.UTC(1899,11,30))/86400000);}
  function setCellValue(row, col, value){
    const rowNode=Array.from(state.activeSheet.doc.getElementsByTagNameNS(ns.main,'row')).find(r=>Number(r.getAttribute('r'))===row); if(!rowNode)return;
    let cell=getCell(rowNode,col);
    if(!cell){cell=state.activeSheet.doc.createElementNS(ns.main,'c');cell.setAttribute('r',col+row);const before=Array.from(rowNode.getElementsByTagNameNS(ns.main,'c')).find(c=>colNum(c.getAttribute('r'))>colNum(col));if(before)rowNode.insertBefore(cell,before);else rowNode.appendChild(cell);}
    cell.removeAttribute('t'); let v=cell.getElementsByTagNameNS(ns.main,'v')[0]; if(!v){v=state.activeSheet.doc.createElementNS(ns.main,'v');cell.appendChild(v);} v.textContent=String(value);
  }
  function updateScore(delta, marked=false){const q=state.current;if(!q)return; q.score=marked?0:q.score+delta; q.date=excelSerialToday();setCellValue(q.row,'G',q.score);setCellValue(q.row,'H',q.date);state.dirty=true;state.completed.add(q.row);if(marked)state.marked.add(q.row);else if(delta>0)state.right++;else state.wrong++;advance();}
  function advance(){render();}
  function skip(){if(!state.current)return;state.skipped++;state.completed.add(state.current.row);advance();}
  async function saveWorkbook(){
    if(!state.zip||!state.activeSheet)return;
    try{
      const serializer=new XMLSerializer();state.zip.file(state.activeSheet.path,serializer.serializeToString(state.activeSheet.doc));
      const blob=await state.zip.generateAsync({type:'blob',compression:'DEFLATE',compressionOptions:{level:6}});
      const base=state.fileName.replace(/\.(xlsm|xlsx)$/i,'');const ext=/\.xlsm$/i.test(state.fileName)?'.xlsm':'.xlsx';const suggested=`${base}_Lernstand${ext}`;
      if(window.showSaveFilePicker){try{const handle=await window.showSaveFilePicker({suggestedName:suggested,types:[{description:ext==='.xlsm'?'Excel-Arbeitsmappe mit Makros':'Excel-Arbeitsmappe',accept:{'application/vnd.ms-excel.sheet.macroEnabled.12':[ '.xlsm'],'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet':['.xlsx']}}]});const writable=await handle.createWritable();await writable.write(blob);await writable.close();$('fileStatus').textContent='Gespeicherte Kopie';state.dirty=false;return;}catch(e){if(e.name==='AbortError')return;}}
      const url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download=suggested;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),2000);$('fileStatus').textContent='Download erstellt';state.dirty=false;
    }catch(e){alert('Speichern fehlgeschlagen: '+e.message);}
  }
  $('fileInput').addEventListener('change',async e=>{const file=e.target.files?.[0];if(!file)return;try{await loadWorkbook(file);}catch(err){$('loadError').textContent=err.message||'Die Datei konnte nicht geöffnet werden.';}e.target.value='';});
  $('sheetSelect').addEventListener('change',e=>selectSheet(e.target.value));
  $('sortSelect').addEventListener('change',()=>render());
  $('revealButton').addEventListener('click',reveal);
  $('rightButton').addEventListener('click',()=>updateScore(1));
  $('wrongButton').addEventListener('click',()=>updateScore(-1));
  $('rememberButton').addEventListener('click',()=>{if(!state.current)return;updateScore(0,true);});
  $('nextButton').addEventListener('click',skip);
  $('saveButton').addEventListener('click',saveWorkbook);
  $('changeFileButton').addEventListener('click',()=>{$('loadPanel').hidden=false;$('practicePanel').hidden=true;$('fileStatus').textContent='Keine Datei geladen';});
  if('serviceWorker' in navigator)window.addEventListener('load',()=>navigator.serviceWorker.register('./sw.js').catch(()=>{}));
})();
