/* Cross-Check engine. Reads a SheetJS workbook, returns suspicious cells, and works out what each fix does to the numbers downstream.
   Runs in the browser (window.CrossCheck) and in Node (module.exports) so the page and the accuracy test use the same code. */
(function(root,factory){if(typeof module==="object"&&module.exports)module.exports=factory;else root.CrossCheck=factory(root.XLSX)})(typeof self!=="undefined"?self:this,function(XLSX){
"use strict";
var U=XLSX.utils;
var A=function(r,c){return U.encode_cell({r:r,c:c})},COL=function(c){return U.encode_col(c)};
function disp(cell){if(!cell)return "";if(cell.t==="e")return cell.w||"#ERROR";try{return cell.w!=null?String(cell.w).trim():U.format_cell(cell)}catch(e){return String(cell.v)}}
function kind(cell){
  if(!cell||cell.v===undefined&&!cell.f)return "empty";
  if(cell.f)return "formula";
  if(cell.t==="e")return "err";
  if(cell.t==="n"||cell.t==="d")return "num";
  if(cell.t==="s"&&String(cell.v).trim()==="")return "empty";
  return "text";
}
function nfmt(x){return (Math.round(x*100)/100).toLocaleString("en-US",{maximumFractionDigits:2})}
function money(x){return (x<0?"-$":"$")+Math.abs(Math.round(x*100)/100).toLocaleString("en-US",{minimumFractionDigits:2,maximumFractionDigits:2})}
function isMoney(cell){return !!(cell&&typeof cell.v==="number"&&(/\$|£|€/.test(cell.z||"")||/^[\s(\-]*[$£€]/.test(cell.w||"")))}

/* ---------- formula reading ---------- */
var REF=/(\$?)([A-Z]{1,3})(\$?)(\d{1,7})/g;
function mapRefs(f,fn){
  return f.split(/("(?:[^"]|"")*"|'(?:[^']|'')*')/).map(function(seg,i){
    if(i%2)return seg;
    return seg.replace(REF,function(m,ca,col,ra,row,off,str){
      var p=str[off-1],n=str[off+m.length];
      if(p&&/[A-Za-z0-9_.]/.test(p))return m;
      if(n&&/[A-Za-z0-9_(!]/.test(n))return m;
      return fn(m,ca==="$",U.decode_col(col),ra==="$",+row-1);
    });
  }).join("");
}
function norm(f){return f.replace(/^\s*[+=]+/,"")}
/* the formula written relative to its own cell, so =B2*C2 in row 2 and =B3*C3 in row 3 read the same */
function shape(f,r,c){return mapRefs(norm(f),function(m,ca,col,ra,row){return "R"+(ra?row+1:"["+(row-r)+"]")+"C"+(ca?col+1:"["+(col-c)+"]")})}
function shift(f,dr,dc){return mapRefs(f,function(m,ca,col,ra,row){var nc=ca?col:col+dc,nr=ra?row:row+dr;if(nc<0||nr<0)return "#REF!";return (ca?"$":"")+COL(nc)+(ra?"$":"")+(nr+1)})}
/* two shapes, piece by piece: same outline, and how many references or constants differ */
var PIECE=/R(?:\[-?\d+\]|\d+)?C(?:\[-?\d+\]|\d+)?|\d+(?:\.\d+)?/g;
function differ(a,b){
  if(a.replace(PIECE,"#")!==b.replace(PIECE,"#"))return null;
  var x=a.match(PIECE)||[],y=b.match(PIECE)||[],d=[];
  x.forEach(function(p,i){if(p!==y[i])d.push([p,y[i]])});return d;
}
function plainSum(f){var m=norm(f).match(/^(SUM|AVERAGE)\(\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)\)$/i);
  return m?{fn:m[1].toUpperCase(),c1:U.decode_col(m[2].toUpperCase()),r1:+m[3]-1,c2:U.decode_col(m[4].toUpperCase()),r2:+m[5]-1}:null}
var AGG=/^[\s+=\-(]*(SUM|AVERAGE|SUBTOTAL|COUNT|COUNTA|COUNTIF|MAX|MIN|SUMPRODUCT|SUMIF|SUMIFS|STDEV)\s*\(/i;
var RNG=/(?:^|[^!A-Za-z0-9_.'$])\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)/g;
function ranges(f){var out=[],m,s=f.replace(/"(?:[^"]|"")*"/g,'""');RNG.lastIndex=0;while((m=RNG.exec(s)))out.push({c1:U.decode_col(m[1]),r1:+m[2]-1,c2:U.decode_col(m[3]),r2:+m[4]-1});return out}

/* ---------- the audit ---------- */
function audit(wb){
  var findings=[],stats={cells:0,formulas:0,sheets:wb.SheetNames.length,capped:false},views={};
  wb.SheetNames.forEach(function(name){
    var ws=wb.Sheets[name];if(!ws||!ws["!ref"])return;
    var rg=U.decode_range(ws["!ref"]);
    if(rg.e.r-rg.s.r>20000){rg.e.r=rg.s.r+20000;stats.capped=true}
    if(rg.e.c-rg.s.c>200){rg.e.c=rg.s.c+200;stats.capped=true}
    var G=function(r,c){return r<0||c<0?undefined:ws[A(r,c)]},seen={},r,c,k,i;
    var SH={},sh=function(r,c){var key=r+","+c;if(key in SH)return SH[key];var cl=G(r,c);return SH[key]=cl&&cl.f?shape(cl.f,r,c):null};
    var add=function(f){var key=f.r+","+f.c+(f.type==="magic"||f.type==="dup"?f.type:"");if(seen[key])return;seen[key]=1;f.sheet=name;f.addr=A(f.r,f.c);f.id=name+"!"+f.addr+":"+f.type;findings.push(f)};

    var hr=rg.s.r;
    for(r=rg.s.r;r<=Math.min(rg.e.r,rg.s.r+5);r++){var t=0,n=0;for(c=rg.s.c;c<=rg.e.c;c++){k=kind(G(r,c));if(k!=="empty"){n++;if(k==="text")t++}}if(n>=2&&t/n>=.6){hr=r;break}}
    views[name]={ws:ws,rg:rg,hr:hr};
    var head=function(c){var h=G(hr,c);return h&&kind(h)==="text"?String(h.v).trim():"column "+COL(c)};
    var isNum=function(cl){var k=kind(cl);return k==="num"||(k==="formula"&&typeof cl.v==="number"&&cl.t!=="e")};
    var isAgg=function(cl){return !!(cl&&cl.f&&AGG.test(cl.f))};

    var sums=[],cover=[],errs=[];
    for(r=rg.s.r;r<=rg.e.r;r++)for(c=rg.s.c;c<=rg.e.c;c++){
      var cell=G(r,c),kd=kind(cell);if(kd==="empty")continue;stats.cells++;
      if(cell.t==="e")errs.push({r:r,c:c,cell:cell});
      if(kd==="formula"){stats.formulas++;var ps=plainSum(cell.f);
        if(ps){ps.r=r;ps.c=c;sums.push(ps)}
        if(AGG.test(cell.f))ranges(cell.f).forEach(function(x){x.r=r;x.c=c;cover.push(x)})}
    }

    /* 1. totals that stop short. A total sits right after its own column or row. Subtotals in between are not missed rows. */
    sums.forEach(function(x){
      var vert=x.c1===x.c2&&x.c===x.c1&&x.r>x.r2&&x.r2>x.r1,horiz=x.r1===x.r2&&x.r===x.r1&&x.c>x.c2&&x.c2>x.c1;
      if(!vert&&!horiz)return;
      var missed=[],gap=vert?x.r-x.r2-1:x.c-x.c2-1,cl,j;
      for(j=1;j<=Math.min(gap,40);j++){cl=vert?G(x.r2+j,x.c):G(x.r,x.c2+j);if(isNum(cl)&&!isAgg(cl))missed.push({r:vert?x.r2+j:x.r,c:vert?x.c:x.c2+j,cell:cl});else if(kind(cl)!=="empty")return}
      /* neighbours doing the same job: the totals beside this one */
      var same=0,longer=0,both=null;
      for(var d=-6;d<=6;d++){if(!d)continue;var q=vert?plainSum((G(x.r,x.c+d)||{}).f||""):plainSum((G(x.r+d,x.c)||{}).f||"");if(!q)continue;
        if(vert&&(q.c1!==x.c+d||q.c2!==q.c1)||horiz&&(q.r1!==x.r+d||q.r2!==q.r1))continue;
        var a1=vert?q.r1:q.c1,a2=vert?q.r2:q.c2,b1=vert?x.r1:x.c1,b2=vert?x.r2:x.c2;
        if(a1===b1&&a2===b2)same++;else if(a1<=b1&&a2>=b2){longer++;if(!both||a2-a1<both[1]-both[0])both=[a1,a2]}}
      var r1=x.r1,r2=x.r2,c1=x.c1,c2=x.c2,sev;
      if(longer>=2&&!same){
        missed=[];for(j=both[0];j<=both[1];j++){if(j>=(vert?x.r1:x.c1)&&j<=(vert?x.r2:x.c2))continue;cl=vert?G(j,x.c):G(x.r,j);if(isNum(cl)&&!isAgg(cl))missed.push({r:vert?j:x.r,c:vert?x.c:j,cell:cl})}
        /* cells before the range only count if they run straight into it, otherwise they are headings such as days or years */
        var lead=missed.filter(function(m){return (vert?m.r:m.c)<(vert?x.r1:x.c1)}),edge=vert?x.r1:x.c1;if(lead.length&&(edge-(vert?lead[lead.length-1].r:lead[lead.length-1].c)!==1||kind(lead[lead.length-1].cell)!==kind(vert?G(x.r1,x.c):G(x.r,x.c1))))return;
        sev="wrong";if(vert){r1=both[0];r2=both[1]}else{c1=both[0];c2=both[1]}
      }else{
        if(!missed.length||missed[0][vert?"r":"c"]!==(vert?x.r2:x.c2)+1)return;
        /* every total here stops at the same place: could be on purpose, so ask instead of accuse */
        sev=same>=2?"check":"wrong";
        /* a last row built differently from the rows above it is usually a separate line, not a missed one */
        var ls=vert?sh(x.r2,x.c):sh(x.r,x.c2),ms=sh(missed[0].r,missed[0].c),lk=kind(vert?G(x.r2,x.c):G(x.r,x.c2)),mk=kind(missed[0].cell);
        if(lk!==mk||(ls&&ms&&ls!==ms)){if(sev==="check")return;sev="check"}
        if(missed.length>x.r2-x.r1+x.c2-x.c1+1)return;
        if(vert)r2=missed[missed.length-1].r;else c2=missed[missed.length-1].c;
      }
      var tot=missed.reduce(function(s,m){return s+(+m.cell.v||0)},0);if(!missed.length||!tot)return;
      if(sev==="check"&&same&&sums.some(function(y){return y!==x&&y.said&&(vert?y.r===x.r&&y.r2===x.r2:y.c===x.c&&y.c2===x.c2)}))return;x.said=1;
      var oldR=A(x.r1,x.c1)+":"+A(x.r2,x.c2),newR=A(r1,c1)+":"+A(r2,c2),list=missed.slice(0,8).map(function(m){return A(m.r,m.c)}).join(", ")+(missed.length>8?" and "+(missed.length-8)+" more":"");
      add({sev:sev,type:"short",r:x.r,c:x.c,title:"Total leaves out "+missed.length+(missed.length===1?" cell":" cells"),
        what:[A(x.r,x.c)+" adds up "+oldR+". "+list+(missed.length===1?" sits":" sit")+" right next to that range and "+(missed.length===1?"holds a number":"hold numbers")+", but "+(missed.length===1?"is":"are")+" not in the total.",
          longer>=2&&!same?"The totals beside it cover the longer range, so this one looks like it was left behind.":same>=2?"The totals beside it stop at the same place, so this may be on purpose. It is worth ten seconds to check.":"This usually happens when rows are added after the total was written."],
        actual:"="+norm(G(x.r,x.c).f),expected:"="+x.fn+"("+newR+")",
        impact:x.fn==="SUM"?"Left out of the total: "+nfmt(tot)+" ("+head(missed[0].c)+")":null,
        fix:"Extend the range to "+newR+".",related:missed.slice(0,30).map(function(m){return A(m.r,m.c)})});
    });

    /* 2. broken patterns, down each column and across each row */
    var line=function(cells,dir){
      var blocks=[],cur=[];
      cells.forEach(function(x){var k=kind(x.cell);if(k==="formula"||k==="num"){x.k=k;if(k==="formula")x.shape=sh(x.r,x.c);cur.push(x)}else{if(cur.length)blocks.push(cur);cur=[]}});
      if(cur.length)blocks.push(cur);
      blocks.forEach(function(b){
        if(b.length<4)return;
        var count={},nF=0,top=null;
        b.forEach(function(x){if(x.k==="formula"){nF++;count[x.shape]=(count[x.shape]||0)+1;if(!top||count[x.shape]>count[top])top=x.shape}});
        var N=count[top]||0;if(N<3)return;
        var maj=function(x){return !!x&&x.k==="formula"&&x.shape===top},word=dir==="v"?"column":"row";
        /* the cell agrees with its neighbours the other way: it belongs to a total row or a different block, so leave it alone */
        var other=function(x){var s=x.shape,dr=dir==="v"?0:1,dc=dir==="v"?1:0;if(!s)return false;for(var o=1;o<=4;o++)if(sh(x.r-dr*o,x.c-dc*o)===s||sh(x.r+dr*o,x.c+dc*o)===s)return true;return false};
        var otherNum=function(x){var dr=dir==="v"?0:1,dc=dir==="v"?1:0;return [G(x.r-dr,x.c-dc),G(x.r+dr,x.c+dc)].some(function(cl){return kind(cl)==="num"})&&!isIn(x)};
        /* a typed neighbour only matters if that neighbour also interrupts formulas */
        var isIn=function(x){var dr=dir==="v"?0:1,dc=dir==="v"?1:0,back=dir==="v"?[1,0]:[0,1];return ![[x.r-dr,x.c-dc],[x.r+dr,x.c+dc]].some(function(p){return kind(G(p[0],p[1]))==="num"&&kind(G(p[0]-back[0],p[1]-back[1]))==="formula"&&kind(G(p[0]+back[0],p[1]+back[1]))==="formula"})};
        b.forEach(function(x,i){
          if(maj(x))return;var p=b[i-1],n=b[i+1];if(!maj(p)||!maj(n))return;          /* first and last cells are often built differently */
          var near=0;for(var j=Math.max(0,i-3);j<=i+3&&j<b.length;j++)if(maj(b[j]))near++;
          if(near<3||N/b.length<.7)return;
          var exp="="+shift(norm(p.cell.f),x.r-p.r,x.c-p.c);if(/undefined!|#REF!/.test(exp+(x.cell.f||"")))return;
          if(x.k==="num"){
            var others=b.filter(function(y){return y.k==="num"}).length;
            var block=otherNum(x),sev=others<=2&&!block&&x.cell.v!==0?"wrong":"check";
            add({sev:sev,type:"typed",r:x.r,c:x.c,title:"Typed number where a formula belongs",
              what:[A(x.r,x.c)+" holds the typed number "+disp(x.cell)+". The cells on both sides of it in this "+word+" calculate their value with a formula.",
                sev==="wrong"?"Someone most likely typed over the formula. This cell will not update when its inputs change, and nothing on screen shows that.":"There "+(others>1||block?"are other typed values nearby":"is a zero here")+", so it may be a deliberate override. It still will not update when its inputs change."],
              actual:disp(x.cell)+"  (typed in)",expected:exp,fix:"If the override was not on purpose, put the formula back.",related:[A(p.r,p.c),A(n.r,n.c)]});
          }else{
            if(count[x.shape]>1||other(x)||isAgg(x.cell)&&!isAgg(p.cell))return;
            var plain=function(f){return norm(f).replace(/\$/g,"").replace(/\s+/g,"").toUpperCase()},mine=plain(x.cell.f),theirs=plain(exp);
            if(mine===theirs||mine.split(/([-+*\/(),])/).sort().join()===theirs.split(/([-+*\/(),])/).sort().join())return;
            var df=differ(x.shape,top);if(df&&!df.length)return;
            var slip=df&&(df.length===1||df.every(function(d){return /^R/.test(d[0])}));
            if(!slip&&N<8)return;
            var konst=df&&df.length===1&&!/^R/.test(df[0][0]);
            add({sev:slip?"wrong":"check",type:"odd",r:x.r,c:x.c,title:konst?"One formula uses "+df[0][0]+", the rest use "+df[0][1]:slip?"Formula breaks the pattern":"Formula unlike its neighbors",
              what:["The other "+N+" formulas in this "+word+" follow one pattern. "+A(x.r,x.c)+(konst?" is the same except for one number.":slip?" is the same formula but reads from a different cell than its neighbors do.":" is a different calculation."),
                slip?"The result can look perfectly reasonable, which is why this kind of error survives for months.":"That can be a deliberate exception. If it is, set it aside."],
              actual:"="+norm(x.cell.f),expected:exp,fix:"Compare the two. Unless this cell is meant to be special, replace it with the expected formula.",related:[A(p.r,p.c),A(n.r,n.c)]});
          }
        });
        if(dir==="v"&&N>=4){
          var lit=top.replace(/R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?/g,"").replace(/"[^"]*"/g,"").match(/(?:^|[^\d.])(\d*\.\d+)/);
          if(lit){var first=b.filter(maj)[0];
            add({sev:"tidy",type:"magic",r:first.r,c:first.c,title:lit[1]+" is typed into every formula in "+head(first.c),
              what:["The number "+lit[1]+" is written inside "+N+" formulas in column "+COL(first.c)+". Nobody looking at the sheet can see what rate is being used.","When the rate changes, every formula has to be edited, and it is easy to miss one."],
              actual:"="+norm(first.cell.f),fix:"Put "+lit[1]+" in one labeled cell and point the formulas at that cell.",related:b.filter(maj).slice(1,4).map(function(y){return A(y.r,y.c)})});}
        }
      });
    };
    for(c=rg.s.c;c<=rg.e.c;c++){var cc=[];for(r=hr+1;r<=rg.e.r;r++)cc.push({r:r,c:c,cell:G(r,c)});line(cc,"v")}
    for(r=hr+1;r<=rg.e.r;r++){var rc=[];for(c=rg.s.c;c<=rg.e.c;c++)rc.push({r:r,c:c,cell:G(r,c)});line(rc,"h")}

    /* 3. error cells: only where the error starts, once per kind and column */
    var errAt={};errs.forEach(function(e){errAt[e.r+","+e.c]=1});
    var roots={};errs.forEach(function(e){
      var code=e.cell.w||"#ERROR",from=false;
      if(/^\s*NA\(\)\s*$/i.test(norm(e.cell.f||"")))return;
      if(e.cell.f&&code!=="#REF!"){ranges(e.cell.f).forEach(function(x){if(from||(x.r2-x.r1+1)*(x.c2-x.c1+1)>4000)return;for(var a=x.r1;a<=x.r2&&!from;a++)for(var b=x.c1;b<=x.c2;b++)if(errAt[a+","+b]){from=true;break}});
        mapRefs(e.cell.f,function(m,ca,col,ra,row){if(errAt[row+","+col])from=true;return m})}
      if(!from){var key=code;(roots[key]=roots[key]||[]).push(e)}
    });
    Object.keys(roots).forEach(function(key){
      var L=roots[key],e=L[0],code=key,cl=e.cell,nn=0,q;
      for(q=hr+1;q<=rg.e.r&&nn<400;q++)if(isNum(G(q,e.c)))nn++;
      /* a whole column of #DIV/0! or #N/A is usually a template waiting for data; one in a working column is a hole */
      var soft=code==="#DIV/0!"||code==="#N/A",sev=soft&&!(nn>=3&&L.length<=nn*.25)?"tidy":"wrong";
      var where=L.slice(0,6).map(function(x){return A(x.r,x.c)}).join(", ")+(L.length>6?" and "+(L.length-6)+" more":"");
      var fix=code==="#DIV/0!"?"The formula divides by a cell that is empty or zero. Decide what should show in that case, for example =IFERROR("+(cl.f?norm(cl.f):"...")+",\"\").":code==="#REF!"?"A cell this formula pointed at was deleted. Rebuild the reference by hand.":code==="#N/A"?"A lookup did not find its value. Check the lookup key for typos or stray spaces.":code==="#VALUE!"?"The formula is doing math on text. Look for a number stored as text in the cells it reads.":"Open the cell and trace which input is causing the error.";
      add({sev:sev,type:"err",r:e.r,c:e.c,title:code+" in "+head(e.c)+(L.length>1?" ("+L.length+" cells)":""),
        what:[where+(L.length>1?" show ":" shows ")+code+". Any total or chart that reads "+(L.length>1?"these cells":"this cell")+" breaks or silently skips "+(L.length>1?"them":"it")+"."],
        actual:cl.f?"="+norm(cl.f):null,fix:fix,related:L.slice(1,6).map(function(x){return A(x.r,x.c)})});
    });

    /* 4. numbers stored as text, 5. duplicate IDs */
    var IDH=/(^|[^a-z])(id|sku|code|no\.?|number|num|#|invoice|order|part|po|serial|ticket|job)([^a-z]|$)/i;
    var NUMTXT=/^\s*[$€£]?\s*-?\(?\d[\d,]*(\.\d+)?\)?\s*%?\s*$/;
    for(c=rg.s.c;c<=rg.e.c;c++){
      var nums=0,txt=[],vals={},nvals=0,isId=IDH.test(head(c));
      for(r=hr+1;r<=rg.e.r;r++){
        var cl=G(r,c),k2=kind(cl);if(k2==="empty"||cl.t==="e")continue;
        if(isNum(cl))nums++;else if(k2==="text"&&NUMTXT.test(cl.v))txt.push(r);
        if(k2!=="formula"){var key=String(cl.v).trim().toLowerCase();(vals[key]=vals[key]||[]).push(r);nvals++}
      }
      if(!isId&&txt.length&&txt.length<=6&&nums>=3&&txt.length/(nums+txt.length)<=.3)txt.forEach(function(r){
        var cl=G(r,c),val=parseFloat(String(cl.v).replace(/[^0-9.\-]/g,""))||0;
        var cov=cover.filter(function(x){return r>=x.r1&&r<=x.r2&&c>=x.c1&&c<=x.c2})[0];
        if(!cov&&!(isNum(G(r-1,c))&&isNum(G(r+1,c))))return;
        add({sev:cov?"wrong":"check",type:"text",r:r,c:c,title:"Number stored as text",num:val,
          what:[A(r,c)+" looks like the number "+String(cl.v).trim()+" but is stored as text. SUM and AVERAGE skip text without any warning."+(cov?" It sits inside the range that "+A(cov.r,cov.c)+" adds up.":""),"This is common after pasting from an email, a website or another system."],
          impact:cov?"Missing from the total in "+A(cov.r,cov.c)+": "+nfmt(val)+" ("+head(c)+")":null,
          fix:"Retype the value as a number. For a whole column, select it and use Data, Text to Columns, Finish.",related:cov?[A(cov.r,cov.c)]:[]});
      });
      if(isId&&nvals>=8){
        var dups=Object.keys(vals).filter(function(k){return vals[k].length>1});
        if(dups.length&&dups.length<=Math.max(1,Object.keys(vals).length*.05))dups.slice(0,5).forEach(function(k){
          var rows=vals[k],shown=String(G(rows[0],c).v).trim();if(rows.length>3)return;
          add({sev:"check",type:"dup",r:rows[1],c:c,title:shown+" appears "+rows.length+" times in "+head(c),
            what:["Almost every other value in "+head(c)+" appears once, so this looks like a column where each row should be unique. "+shown+" is on rows "+rows.map(function(r){return r+1}).join(" and ")+".","Duplicates get counted twice in totals, and lookups only ever find the first one."],
            fix:"Check whether these are the same record. Merge them or correct the one that was mistyped.",related:rows.filter(function(r){return r!==rows[1]}).map(function(r){return A(r,c)})});
        });
      }
    }
  });
  /* the same slip copied down or across is one finding, not forty */
  var by={},out=[];findings.forEach(function(f){
    if(f.type!=="typed"&&f.type!=="odd"&&f.type!=="short")return out.push(f);
    var ws=wb.Sheets[f.sheet],e=f.expected?shape(f.expected,f.r,f.c):"",a=ws[f.addr].f?shape(ws[f.addr].f,f.r,f.c):"n",key=[f.sheet,f.type,f.sev,e,a].join("|");
    var g=by[key];if(g&&(f.r===g.r||f.c===g.c)){g.also.push(f.addr);return}
    f.also=[];by[key]=f;out.push(f)});
  out.forEach(function(f){if(f.also&&f.also.length){f.title+=" ("+(f.also.length+1)+" cells)";f.what.push("The same thing happens in "+f.also.slice(0,8).join(", ")+(f.also.length>8?" and "+(f.also.length-8)+" more":"")+".")}});
  findings=out;
  var order={wrong:0,check:1,tidy:2};
  findings.sort(function(a,b){return order[a.sev]-order[b.sev]||wb.SheetNames.indexOf(a.sheet)-wb.SheetNames.indexOf(b.sheet)||a.r-b.r||a.c-b.c});
  return {findings:findings,stats:stats,views:views};
}

/* ---------- a small calculator, enough to see what a fix does downstream ---------- */
function Unsupported(m){this.message=m}
function parse(f){
  var s=norm(f),i=0,T=[],m;
  var re=/\s+|"(?:[^"]|"")*"|(?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?(?![\w(])|\d+\.?\d*(?:[eE][+\-]?\d+)?|\.\d+|[A-Za-z_][\w.]*\s*\(|TRUE|FALSE|<>|<=|>=|[-+*\/^&=<>%(),]/y;
  while(i<s.length){re.lastIndex=i;m=re.exec(s);if(!m)throw new Unsupported("token");i=re.lastIndex;if(m[0].trim())T.push(m[0])}
  var p=0,pk=function(){return T[p]},eat=function(x){if(T[p]!==x)throw new Unsupported("syntax");p++};
  var bin=function(ops,next){return function(){var l=next();while(ops.indexOf(pk())>=0){var o=T[p++];l={o:o,l:l,r:next()}}return l}};
  var prim=function(){var t=T[p++];if(t===undefined)throw new Unsupported("end");
    if(t==="(") {var e=cmp();eat(")");return e}
    if(t[0]==='"')return {v:t.slice(1,-1).replace(/""/g,'"')};
    if(t==="TRUE"||t==="FALSE")return {v:t==="TRUE"};
    if(/^[\d.]/.test(t))return {v:+t};
    if(/\($/.test(t)){var a=[];if(pk()===")"){p++;return {f:t.replace(/\s*\($/,"").toUpperCase(),a:a}}for(;;){if(pk()===","||pk()===")")a.push({v:null});else a.push(cmp());if(pk()===","){p++;continue}eat(")");break}return {f:t.replace(/\s*\($/,"").toUpperCase(),a:a}}
    var b=t.lastIndexOf("!"),sheet=b>=0?t.slice(0,b).replace(/^'|'$/g,"").replace(/''/g,"'"):null,q=t.slice(b+1).replace(/\$/g,"").split(":");
    if(!/^[A-Z]{1,3}\d+$/.test(q[0]))throw new Unsupported("name");
    var x=U.decode_cell(q[0]),y=q[1]?U.decode_cell(q[1]):x;return {s:sheet,r1:x.r,c1:x.c,r2:y.r,c2:y.c,rng:!!q[1]};
  };
  var post=function(){var e=prim();while(pk()==="%"){p++;e={o:"/",l:e,r:{v:100}}}return e};
  var un=function(){if(pk()==="-"){p++;return {o:"-",l:{v:0},r:un()}}if(pk()==="+"){p++;return un()}return post()};
  var pow=bin(["^"],un),mul=bin(["*","/"],pow),addE=bin(["+","-"],mul),cat=bin(["&"],addE),cmp=bin(["=","<>","<",">","<=",">="],cat);
  var e=cmp();if(p!==T.length)throw new Unsupported("tail");return e;
}
function num(v){if(v===null||v===undefined||v==="")return 0;if(typeof v==="number")return v;if(typeof v==="boolean")return +v;var n=Number(v);if(isNaN(n))throw new Unsupported("text math");return n}
function evaluate(n,sheet,get){
  var ev=function(n){return evaluate(n,sheet,get)};
  if("v" in n)return n.v;
  if(n.o){var l=ev(n.l),r=ev(n.r);switch(n.o){case "+":return num(l)+num(r);case "-":return num(l)-num(r);case "*":return num(l)*num(r);case "/":if(num(r)===0)throw new Unsupported("div0");return num(l)/num(r);case "^":return Math.pow(num(l),num(r));case "&":return String(l===null||l===undefined?"":l)+String(r===null||r===undefined?"":r)}
    if(l===null||l===undefined)l=typeof r==="string"?"":0;if(r===null||r===undefined)r=typeof l==="string"?"":0;if(typeof l==="string")l=l.toLowerCase();if(typeof r==="string")r=r.toLowerCase();
    switch(n.o){case "=":return l===r;case "<>":return l!==r;case "<":return l<r;case ">":return l>r;case "<=":return l<=r;case ">=":return l>=r}}
  if("r1" in n){if(n.rng)throw new Unsupported("range");return get(n.s||sheet,n.r1,n.c1)}
  var list=function(){var out=[];n.a.forEach(function(a){if("r1" in a){if((a.r2-a.r1+1)*(a.c2-a.c1+1)>20000)throw new Unsupported("big");for(var r=a.r1;r<=a.r2;r++)for(var c=a.c1;c<=a.c2;c++){var v=get(a.s||sheet,r,c);if(typeof v==="number")out.push(v)}}else out.push(num(ev(a)))});return out};
  var add=function(L){return L.reduce(function(s,x){return s+x},0)},L;
  switch(n.f){
    case "SUM":return add(list());
    case "AVERAGE":L=list();if(!L.length)throw new Unsupported("div0");return add(L)/L.length;
    case "MIN":L=list();return L.length?Math.min.apply(null,L):0;case "MAX":L=list();return L.length?Math.max.apply(null,L):0;case "COUNT":return list().length;
    case "SUBTOTAL":if(num(ev(n.a[0]))!==9)throw new Unsupported("subtotal");throw new Unsupported("subtotal");
    case "IF":return ev(n.a[0])?ev(n.a[1]):n.a[2]?ev(n.a[2]):false;
    case "IFERROR":try{return ev(n.a[0])}catch(e){if(e.message==="div0")return ev(n.a[1]);throw e}
    case "ABS":return Math.abs(num(ev(n.a[0])));case "INT":return Math.floor(num(ev(n.a[0])));case "SQRT":return Math.sqrt(num(ev(n.a[0])));
    case "ROUND":case "ROUNDUP":case "ROUNDDOWN":var v=num(ev(n.a[0])),k=Math.pow(10,n.a[1]?num(ev(n.a[1])):0),q=Math.abs(v)*k;q=n.f==="ROUND"?Math.floor(q+.5+1e-9):n.f==="ROUNDUP"?Math.ceil(q-1e-9):Math.floor(q+1e-9);return (v<0?-1:1)*q/k;
    case "AND":return n.a.every(function(a){return !!ev(a)});case "OR":return n.a.some(function(a){return !!ev(a)});case "NOT":return !ev(n.a[0]);
    case "MOD":var d=num(ev(n.a[1])),x=num(ev(n.a[0]));return x-d*Math.floor(x/d);
    case "SUMPRODUCT":if(!n.a.every(function(a){return "r1" in a}))throw new Unsupported("sp");var a0=n.a[0],s=0;for(var r=0;r<=a0.r2-a0.r1;r++)for(var c=0;c<=a0.c2-a0.c1;c++)s+=n.a.reduce(function(p,a){var v=get(a.s||sheet,a.r1+r,a.c1+c);return p*(typeof v==="number"?v:0)},1);return s;
  }
  throw new Unsupported(n.f||"node");
}
/* who reads whom, indexed by column so big sheets stay quick */
function graph(wb){
  var idx={},forms=[],n=0;
  wb.SheetNames.forEach(function(name){var ws=wb.Sheets[name];if(!ws)return;for(var a in ws){if(a[0]==="!")continue;var f=ws[a].f;if(!f)continue;if(++n>120000)return;var p=U.decode_cell(a),me={s:name,r:p.r,c:p.c,f:f};forms.push(me);
    var s=f.replace(/"(?:[^"]|"")*"/g,'""'),re=/(?:((?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)!))?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?(?![\w(!])/g,m;
    while((m=re.exec(s))){var pr=s[m.index-1];if(pr&&/[A-Za-z0-9_.]/.test(pr))continue;var sh=m[1]?m[1].slice(0,-1).replace(/^'|'$/g,"").replace(/''/g,"'"):name,c1=U.decode_col(m[2]),c2=m[4]?U.decode_col(m[4]):c1,r1=+m[3]-1,r2=m[5]?+m[5]-1:r1;
      for(var c=c1;c<=Math.min(c2,c1+400);c++){var k=sh+"|"+c;(idx[k]=idx[k]||[]).push([r1,r2,me])}}}});
  return {readers:function(s,r,c){return (idx[s+"|"+c]||[]).filter(function(x){return r>=x[0]&&r<=x[1]}).map(function(x){return x[2]})}};
}
/* A formula cell can be saved without its last value: our corrected copies are, until Excel opens them. Read with sheetStubs, then
   work the value out where the calculator can, and drop the cells that are only formatting. */
function settle(wb){
  var memo={},busy={},need=[];
  var get=function(s,r,c){
    var ws=wb.Sheets[s];if(!ws)throw new Unsupported("sheet");var cl=ws[A(r,c)];if(!cl)return null;if(cl.t==="e")throw new Unsupported("err");
    if(cl.v!==undefined)return cl.v;if(!cl.f)return null;var k=s+"|"+r+"|"+c;
    if(k in memo)return memo[k];if(busy[k])throw new Unsupported("loop");busy[k]=1;return memo[k]=evaluate(parse(cl.f),s,get)};
  wb.SheetNames.forEach(function(s){var ws=wb.Sheets[s];if(!ws)return;for(var a in ws){if(a[0]==="!"||ws[a].t!=="z")continue;if(ws[a].f){delete ws[a].v;need.push([s,a])}else delete ws[a]}});
  need.forEach(function(x){var cl=wb.Sheets[x[0]][x[1]],p=U.decode_cell(x[1]),v;
    try{v=get(x[0],p.r,p.c)}catch(e){if(!(e instanceof Unsupported)&&!(e instanceof RangeError))throw e;return}
    if(typeof v==="number"&&isFinite(v)){cl.t="n";cl.v=v}else if(typeof v==="string"){cl.t="s";cl.v=v}else if(typeof v==="boolean"){cl.t="b";cl.v=v}});
  return wb;
}
/* every formula cell that depends, directly or not, on the given cells */
function downstream(wb,cells){
  var g=graph(wb),hit={},q=cells.map(function(e){var p=U.decode_cell(e.addr);return {s:e.sheet,r:p.r,c:p.c}}),out=[];
  while(q.length){var x=q.pop();g.readers(x.s,x.r,x.c).forEach(function(y){var k=y.s+"!"+A(y.r,y.c);if(!hit[k]){hit[k]=1;out.push({sheet:y.s,addr:A(y.r,y.c)});q.push(y)}})}
  return out;
}
function label(res,s,r,c){
  var v=res.views[s];if(!v)return null;var ws=v.ws,row=null,col=null,k,cl;
  for(k=c-1;k>=v.rg.s.c;k--){cl=ws[A(r,k)];if(kind(cl)==="text"&&/[A-Za-z]/.test(cl.v)){row=String(cl.v).trim()}}
  for(k=r-1;k>=Math.max(v.rg.s.r,r-400);k--){cl=ws[A(k,c)];if(kind(cl)==="text"&&/[A-Za-z]/.test(cl.v)){col=String(cl.v).trim();break}}
  var t=[row,col].filter(function(x){return x&&x.length<40});return t.length?t.join(", "):null;
}
/* Fix each finding on paper and see which downstream number moves the most.
   The calculator first has to reproduce the numbers already in the file; where it cannot, it says nothing. */
function trace(wb,res,limit){
  var g=null,t0=Date.now();
  res.findings.forEach(function(f,i){
    f.effect=null;if(i>=(limit||150)||Date.now()-t0>4000)return;
    if(!(f.expected&&(f.type==="typed"||f.type==="odd"||f.type==="short"))&&f.type!=="text")return;
    g=g||graph(wb);
    try{
      var key=function(s,r,c){return s+"|"+r+"|"+c},hit={},order=[],q=[{s:f.sheet,r:f.r,c:f.c}];hit[key(f.sheet,f.r,f.c)]=1;
      while(q.length){var x=q.shift();order.push(x);if(order.length>3000)return;g.readers(x.s,x.r,x.c).forEach(function(y){var k=key(y.s,y.r,y.c);if(!hit[k]){hit[k]=1;q.push(y)}})}
      var run=function(fixed){var memo={},busy={};var get=function(s,r,c){
          var k=key(s,r,c),ws=wb.Sheets[s];if(!ws)throw new Unsupported("sheet");var cl=ws[A(r,c)];
          if(!hit[k]){if(cl&&cl.t==="e")throw new Unsupported("err");return cl?(cl.t==="s"||cl.t==="n"||cl.t==="b"?cl.v:cl.v===undefined?null:cl.v):null}
          if(k in memo)return memo[k];if(busy[k])throw new Unsupported("loop");busy[k]=1;var v;
          if(s===f.sheet&&r===f.r&&c===f.c){v=!fixed?(cl.f?evaluate(parse(cl.f),s,get):cl.v):f.type==="text"?f.num:evaluate(parse(f.expected),s,get)}
          else v=evaluate(parse(cl.f),s,get);
          return memo[k]=v};return get};
      var before=run(false),after=run(true),best=null;
      order.forEach(function(x){var cl=wb.Sheets[x.s][A(x.r,x.c)],b,a;try{b=before(x.s,x.r,x.c);a=after(x.s,x.r,x.c)}catch(e){return}
        if(x.r===f.r&&x.c===f.c&&x.s===f.sheet&&f.type==="text")return;
        if(typeof b!=="number"||typeof a!=="number"||typeof cl.v!=="number"||Math.abs(b-cl.v)>Math.max(.006,Math.abs(cl.v)*1e-6))return;
        var d=a-b;if(Math.abs(d)<.005)return;var end=!g.readers(x.s,x.r,x.c).length,m=isMoney(cl),score=[m?1:0,end?1:0,Math.abs(d)];
        if(!best||score[0]>best.score[0]||score[0]===best.score[0]&&(score[1]>best.score[1]||score[1]===best.score[1]&&score[2]>best.score[2]+.004))best={score:score,sheet:x.s,addr:A(x.r,x.c),from:b,to:a,delta:d,money:m,label:label(res,x.s,x.r,x.c)};
      });
      if(best){best.cells=order.length-1;f.effect=best}
    }catch(e){if(!(e instanceof Unsupported)&&!(e instanceof RangeError))throw e}
  });
  var order={wrong:0,check:1,tidy:2};
  res.findings.forEach(function(f,i){f.at=i});
  res.findings.sort(function(a,b){if(a.sev!==b.sev)return order[a.sev]-order[b.sev];var m=function(f){return f.effect?(f.effect.money?1e15:0)+Math.abs(f.effect.delta):-1};return m(b)-m(a)||a.at-b.at});
  return res;
}
return {audit:audit,settle:settle,trace:trace,downstream:downstream,kind:kind,disp:disp,shape:shape,shift:shift,AGG:AGG,nfmt:nfmt,money:money,parse:parse,evaluate:evaluate,A:A,COL:COL};
});
