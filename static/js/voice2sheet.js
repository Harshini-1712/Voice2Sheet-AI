/* Voice2Sheet extension. Existing accessibility.js remains untouched. */
(() => {
 const keys=['name','item','quantity','unit_price','date','identifier','notes'];
 const $=id=>document.getElementById(id);
 const status=message=>{ $('v2sStatus').textContent=message; };
 const say=message=>{status(message);if('speechSynthesis' in window){speechSynthesis.cancel();const u=new SpeechSynthesisUtterance(message);u.rate=0.95;speechSynthesis.speak(u);}};
 function fields(record={}) {
   const parent=$('v2sFields');parent.replaceChildren();
   keys.forEach(key=>{const wrap=document.createElement('div');const label=document.createElement('label');label.textContent=key.replaceAll('_',' ');label.htmlFor='v2s_'+key;
     const input=document.createElement('input');input.id='v2s_'+key;input.value=record[key]??'';input.type='text';input.style.cssText='display:block;width:100%;padding:8px';wrap.append(label,input);parent.append(wrap);});
 }
 function current(){return Object.fromEntries(keys.map(k=>[k,$('v2s_'+k).value.trim()||null]));}
 async function json(url,data){const response=await fetch(url,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(data)});const result=await response.json();if(!response.ok)throw new Error(result.message+(result.errors?' '+JSON.stringify(result.errors):''));return result;}
 async function extract(){try{const r=await json('/api/v2s/extract',{text:$('v2sText').value});fields(r.record);say('Fields extracted. Review and correct each field before saving.');}catch(e){say(e.message);}}
 $('v2sExtract').addEventListener('click',extract);
 $('v2sSave').addEventListener('click',async()=>{try{const r=await json('/api/v2s/save',{session_id:window.voiceExcelApp?.sessionId||'default',record:current()});say(r.message);window.voiceExcelApp?.updatePreview?.();}catch(e){say(e.message);}});
 $('v2sRead').addEventListener('click',()=>{const data=current();say(keys.map(k=>k.replaceAll('_',' ')+': '+(data[k]??'not set')).join('. '));});
 $('v2sSummary').addEventListener('click',async()=>{try{const r=await fetch('/api/v2s/summary?session_id='+encodeURIComponent(window.voiceExcelApp?.sessionId||'default'));say((await r.json()).message);}catch(e){say('Could not read summary.');}});
 $('v2sCsv').addEventListener('click',e=>{e.currentTarget.href='/api/v2s/export.csv?session_id='+encodeURIComponent(window.voiceExcelApp?.sessionId||'default');});
 let recorder=null,chunks=[],stream=null;
 $('v2sRecord').addEventListener('click',async()=>{try{
   if(!navigator.mediaDevices?.getUserMedia||!window.MediaRecorder)throw new Error('Microphone recording is unavailable. Use HTTPS or localhost, or type your data.');
   stream=await navigator.mediaDevices.getUserMedia({audio:true});recorder=new MediaRecorder(stream);chunks=[];
   recorder.ondataavailable=e=>{if(e.data.size)chunks.push(e.data);};
   recorder.onstop=async()=>{stream.getTracks().forEach(t=>t.stop());$('v2sRecord').disabled=false;$('v2sStop').disabled=true;status('Transcribing audio with Whisper...');
     const blob=new Blob(chunks,{type:recorder.mimeType});const fd=new FormData();fd.append('audio',blob,'recording.'+(recorder.mimeType.includes('mp4')?'mp4':'webm'));
     try{const resp=await fetch('/api/v2s/transcribe',{method:'POST',body:fd});const data=await resp.json();if(!resp.ok)throw new Error(data.message);$('v2sText').value=data.transcript;fields(data.record);say('Transcription ready. Review extracted fields before saving.');}catch(e){say('Transcription failed: '+e.message);}};
   recorder.start();$('v2sRecord').disabled=true;$('v2sStop').disabled=false;say('Recording. Press Stop and transcribe when finished.');
 }catch(e){say(e.message);}});
 $('v2sStop').addEventListener('click',()=>{if(recorder?.state==='recording')recorder.stop();});
 fields();
})();
