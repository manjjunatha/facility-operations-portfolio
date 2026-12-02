// Random 3-room, 3-hour sensor trace from the virtual rooms, 1 value per second.
const E=require('../software_sim/engine.js');
const r=E.rng(99), vr=E.ROOMS.map(s=>new E.VirtualRoom(s,r)), N=3*3600, lines=[];
for(let t=0;t<N;t++){
  vr.forEach((v,i)=>{ if(t%600===0){ v.people = r()<0.5? Math.floor(r()*5):0; v.lights=r()<0.6; v.ac=r()<0.5; } });
  lines.push(vr.map(v=>{const x=v.read(0.5,E.DEFAULTS,false); return `${x.pir?1:0} ${x.ldrMv} ${x.ctAmps.toFixed(3)}`;}).join(' '));
}
require('fs').writeFileSync('trace.txt', lines.join('\n')+'\n');
// JS run with the firmware's own timing: setup = 500 + 30000 ms, then loop every 1000 ms
const mon=new E.Monitor(E.ROOMS), out=[]; let ms=30500, lastSense=0, lastLog=30500;
const tr=lines.map(l=>l.split(' ').map(Number));
for(let k=0;k<N;k++){
  if(ms-lastSense>=1000){ lastSense=ms; for(let i=0;i<3;i++){ const [p,l,a]=tr[k].slice(i*3,i*3+3);
      mon.sense(i, ms/1000, {pir:!!p, ldrMv:l, ctAmps:a}).forEach(x=>out.push(`ALERT,${Math.floor(ms/1000)},${x.room},${x.msg}`)); } }
  if(ms-lastLog>=60000){ lastLog=ms; mon.logRows().forEach(row=>out.push(mon.serialLine(ms/1000,row))); }
  ms+=1000;
}
require('fs').writeFileSync('js_out.txt', out.join('\n')+'\n');
