const fs=require('fs'),p=require('path');
const html=fs.readFileSync(p.join(__dirname,'app.src.html'),'utf8').replace('/*ENGINE*/',()=>fs.readFileSync(p.join(__dirname,'engine.js'),'utf8'));
fs.writeFileSync(p.join(__dirname,'index.html'),html); console.log('index.html',html.length,'bytes');
