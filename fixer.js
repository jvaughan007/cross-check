/* Writes approved fixes into a copy of the original .xlsx or .xlsm. Only the cells being fixed are touched inside the file,
   so formatting, charts, comments and macros stay exactly as they were. Excel recalculates everything when it opens. */
(function(root,factory){if(typeof module==="object"&&module.exports)module.exports=factory;else root.CrossFix=factory(root.XLSX,root.CrossCheck)})(typeof self!=="undefined"?self:this,function(XLSX,CC){
"use strict";
var U=XLSX.utils,CFB=XLSX.CFB;
var dec=function(b){return new TextDecoder("utf-8").decode(b instanceof Uint8Array?b:new Uint8Array(b))},enc=function(s){return new TextEncoder().encode(s)};
var x=function(s){return String(s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;")},un=function(s){return s.replace(/&lt;/g,"<").replace(/&gt;/g,">").replace(/&quot;/g,'"').replace(/&apos;/g,"'").replace(/&#(\d+);/g,function(_,n){return String.fromCharCode(n)}).replace(/&amp;/g,"&")};
/* every cell a finding stands for, with the formula or value it should hold */
function edits(f){
  if(f.type==="text")return [{sheet:f.sheet,addr:f.addr,value:f.num}];
  if(!f.expected)return [];
  return [f.addr].concat(f.also||[]).map(function(a){var p=U.decode_cell(a);return {sheet:f.sheet,addr:a,formula:CC.shift(f.expected.replace(/^=/,""),p.r-f.r,p.c-f.c)}});
}
function canFix(name){return /\.xls[xm]$/i.test(name)}
function apply(bytes,findings,wb){
  var zip=CFB.read(bytes,{type:"array"}),at={};zip.FullPaths.forEach(function(p,i){at[p.replace(/^[^\/]*\//,"").toLowerCase()]=i});
  var get=function(p){var i=at[p.toLowerCase()];return i===undefined?null:dec(zip.FileIndex[i].content)},put=function(p,s){var e=zip.FileIndex[at[p.toLowerCase()]],b=enc(s);e.content=b;e.size=b.length};
  var wbx=get("xl/workbook.xml"),rel=get("xl/_rels/workbook.xml.rels");if(!wbx||!rel)throw new Error("This does not look like an .xlsx file.");
  var target={};(rel.match(/<Relationship\b[^>]*>/g)||[]).forEach(function(t){var id=/\bId="([^"]+)"/.exec(t),g=/\bTarget="([^"]+)"/.exec(t);if(id&&g)target[id[1]]=g[1][0]==="/"?g[1].slice(1):"xl/"+g[1]});
  var path={};(wbx.match(/<sheet\b[^>]*>/g)||[]).forEach(function(t){var n=/\bname="([^"]*)"/.exec(t),id=/\br:id="([^"]+)"/.exec(t);if(n&&id)path[un(n[1])]=target[id[1]]});
  var done=[],skipped=[],xml={};
  findings.forEach(function(f){edits(f).forEach(function(e){
    var p=path[e.sheet];if(!p){skipped.push(e);return}var s=xml[p]||get(p);if(!s){skipped.push(e);return}
    var re=new RegExp('<c\\b(?=[^>]*\\sr="'+e.addr+'")([^>]*?)(/>|>([\\s\\S]*?)</c>)'),m=re.exec(s);
    /* the first cell of a shared formula holds the text for the others, so changing it would change them too */
    if(!m||(m[3]&&/<f\b[^>]*\bref=/.test(m[3]))){skipped.push(e);return}
    var attrs=m[1].replace(/\st="[^"]*"/,""),body=e.formula!==undefined?"<f>"+x(e.formula)+"</f>":"<v>"+e.value+"</v>";
    xml[p]=s.slice(0,m.index)+"<c"+attrs+">"+body+"</c>"+s.slice(m.index+m[0].length);done.push(e);
  })});
  /* totals that depend on a fixed cell lose their saved value, so no program can show the old number before it recalculates */
  var stale={};if(wb&&done.length)CC.downstream(wb,done).forEach(function(e){var p=path[e.sheet];if(p&&(xml[p]||get(p)))(stale[p]=stale[p]||{})[e.addr]=1});
  Object.keys(stale).forEach(function(p){xml[p]=(xml[p]||get(p)).replace(/<c\b([^>]*?[^\/])>([\s\S]*?)<\/c>/g,function(all,at,body){if(/\/$/.test(at))return all;var r=/\sr="([A-Z]+\d+)"/.exec(at);return r&&stale[p][r[1]]&&/<f\b/.test(body)?"<c"+at.replace(/\st="[^"]*"/,"")+">"+body.replace(/<v>[\s\S]*?<\/v>/,"")+"</c>":all})});
  Object.keys(xml).forEach(function(p){put(p,xml[p])});
  if(/<calcPr\b/.test(wbx))wbx=wbx.replace(/<calcPr\b([^>]*?)(\/?)>/,function(_,a,e){return "<calcPr"+a.replace(/\sfullCalcOnLoad="[^"]*"/,"")+' fullCalcOnLoad="1"'+e+">"});
  else wbx=wbx.replace(/(<\/definedNames>|<definedNames\/>|<\/sheets>)(?![\s\S]*(<\/definedNames>|<definedNames\/>))/,'$1<calcPr fullCalcOnLoad="1"/>');
  put("xl/workbook.xml",wbx);
  var out=CFB.write(zip,{type:"array",fileType:"zip",compression:true});
  return {bytes:out instanceof Uint8Array?out:new Uint8Array(out),done:done,skipped:skipped};
}
return {apply:apply,edits:edits,canFix:canFix};
});
