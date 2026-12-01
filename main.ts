import fs from'node:fs';
let e=process.env,I=e.MAKEFUN_INPUT_DIR??'/input',O=e.MAKEFUN_OUTPUT_DIR??'/output';
let[V,D,R,A,U,N,C]=['#VALUE!','#DIV/0!','#REF!','#N/A','#NUM!','#NAME?','#CIRC!'].map(e=>({e}));
let m,q,dp,cyc;
let X=v=>v?.e;
let TH=e=>{throw e};
let H=x=>isFinite(x)?x:TH(U);
let DS=(y,mo,d)=>Date.UTC(y,mo-1,d)/864e5+25569;
let CD=s=>new Date((s-25569)*864e5).toISOString().slice(0,10).split('-');
let NT=/^([+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?)\s*(%?)$/;
let TN=v=>typeof v=='number'?v:v==null?0:X(v)?TH(v):typeof v=='boolean'?+v:(m=NT.exec(v.trim()))?+m[1]/(m[4]?100:1):TH(V);
let TT=v=>typeof v=='string'?v:v==null?'':X(v)?TH(v):typeof v=='boolean'?(v?'TRUE':'FALSE'):''+ +v.toPrecision(15);
let TB=v=>typeof v=='boolean'?v:X(v)?TH(v):v==null?!1:typeof v=='number'?v!=0:(q=v.toUpperCase())=='TRUE'?true:q=='FALSE'?false:TH(V);
let NL=(v,w)=>v==null?(typeof w=='number'?0:typeof w=='string'?'':!1):v;
let RK=v=>v===+v?0:typeof v=='string'?1:2;
let OD=(a,b)=>{a=NL(a,b);b=NL(b,a);let c=RK(a)-RK(b);if(c)return c;if(typeof a=='string')a=a.toLowerCase(),b=b.toLowerCase();return(a>b)-(a<b)};
let LK=(v,l,t)=>{let f=-1;for(let k in l){let x=l[k];if(x==null||x.e||typeof x!=typeof v)continue;let o=OD(x,v);if(!t){if(!o)return+k}else if(o*t<=0)f=+k;else break}return f};
let AR={IF:23,VLOOKUP:34,INDEX:23,MATCH:23,LEFT:12,RIGHT:12,LEN:11,DATE:33,YEAR:11,MONTH:11,DAY:11};
let TK=/\s*(?:(\d+\.?\d*)|("(?:[^"]|"")*")|(\$?[A-Z]\$?[1-9]\d{0,2}(?::\$?[A-Z]\$?[1-9]\d{0,2})?)(?![\w.(])|([A-Za-z_][\w.]*)|(<>|<=|>=|[-+*/^&=<>%(),]))/y;
let at=s=>[s.charCodeAt(0)-64,+s.slice(1)];
function parse(src){
let ts=[];let m,i=0;TK.lastIndex=0;dp=[];
while(TK.lastIndex<src.length&&(m=TK.exec(src)))ts.push(m);
let op=v=>ts[i]?.[5]==v;
let P=['^','*/','+-','&','=<> <= >='];
let lv=d=>{let a=d?lv(d-1):up();while(P[d].includes(ts[i]?.[5]))a=[6,ts[i++][5],a,d?lv(d-1):up()];return a};
let prim=()=>{
let t=ts[i++];
if(t[1]||t[2])return[0,t[1]?+t[1]:t[2].slice(1,-1).replaceAll('""','"')];
if(t[3]){let s=t[3].replaceAll('$','').split(':'),p=at(s[0]);if(s.length<2){dp.push(p[1]*32+p[0]);return[1,p[0],p[1],p[0],p[1]]}let w=at(s[1]),a=Math.min(p[0],w[0]),b=Math.min(p[1],w[1]),c=Math.max(p[0],w[0]),d=Math.max(p[1],w[1]);for(let r=b;r<=d;r++)for(let x=a;x<=c;x++)dp.push(r*32+x);return[2,a,b,c,d]}
if(t[4]){let w=t[4].toUpperCase(),a=[];if(!op('('))return[0,({TRUE:true,FALSE:false})[w]??N];for(i++;!op(')');op(',')&&i++)a.push(lv(4));i++;return[5,w,a]}
let e=lv(4);return i++,e};
let up=()=>{let a=op('-')||op('+')?(ts[i++][5]=='-'?[3,up()]:up()):prim();for(;op('%');i++)a=[4,a];return a};
return lv(4)}
for(let id of fs.readdirSync(I)){
let t=fs.readFileSync(I+'/'+id+'/workbook.txt','utf8');
let m=new Map();
for(let l of t.slice(0,-1).split('\n')){let[ref,s]=l.split('\t'),p=at(ref),k=p[1]*32+p[0],x={};if(s[0]=='='){x.a=parse(s.slice(1));x.d=dp;x.r=ref}else x.v=s[0]=="'"?s.slice(1):({TRUE:true,FALSE:false})[s]??(/^-?\d+(\.\d+)?$/.test(s)?+s:s);m.set(k,x)}
cyc=new Set();
for(let[k,x]of m){if(!x.a)continue;let s=new Set(),st=[k];while(st.length){let j=st.pop();if(s.has(j)){if(j==k)cyc.add(k);continue}s.add(j);for(let d of m.get(j).d)if(m.get(d)?.a)st.push(d)}}
let g=k=>{let x=m.get(k)||{v:null};if(!x.a)return x.v;if(cyc.has(k))return C;try{x.v??=W(x.a)??0}catch(e){x.v=e}return x.v};
let G=n=>n[0]==1||n[0]==2?n.slice(1):null;
let CL=q=>{let o=[];for(let r=q[1],c;r<=q[3];r++)for(c=q[0];c<=q[2];c++)o.push(g(r*32+c));return o};
let M=a=>{let o=[];for(let n of a){let q=G(n);if(q)for(let v of CL(q))v===+v?o.push(v):X(v)?TH(v):0;else o.push(TN(W(n)))}return o};
let J=a=>a.reduce((s,y)=>s+y,0);
let AG=(a,f)=>f(M(a));
let ZN=a=>Math.trunc(TN(W(a)));
let side=(a,l)=>{let t=TT(W(a[0]));let n=a[1]?ZN(a[1]):1;if(n<0)throw V;return l?t.slice(0,n):n==0?'':t.slice(-n)};
let part=(a,k)=>{let n=Math.floor(TN(W(a[0])));if(n<61||n>2958465)throw U;return+CD(n)[k]};
let VV=a=>{let v=W(a);return v==null?TH(A):X(v)?TH(v):v};
let F={
SUM:a=>AG(a,x=>H(J(x))),
AVERAGE:a=>AG(a,x=>x.length?H(J(x)/x.length):D),
MIN:a=>AG(a,x=>x.length?Math.min(...x):0),
MAX:a=>AG(a,x=>x.length?Math.max(...x):0),
COUNT:a=>{let n=0,v;for(let x of a){let q=G(x);if(q)for(let v of CL(q))n+=v===+v;else{try{n+=(v=W(x))===+v||typeof v=='boolean'||typeof v=='string'&&NT.test(v)}catch{}}}return n},
IF:a=>{let c=TB(W(a[0]));return c?W(a[1]):a[2]?W(a[2]):!1},
VLOOKUP:a=>{let v=VV(a[0]);let q=G(a[1]);if(!q)throw V;let c=ZN(a[2]);if(c<1)throw V;if(c>q[2]-q[0]+1)throw R;let k=LK(v,CL([q[0],q[1],q[0],q[3]]),a[3]?TB(W(a[3]))?1:0:1);if(k<0)throw A;return g((q[1]+k)*32+q[0]+c-1)},
INDEX:a=>{let q=G(a[0]);if(!q)throw V;let r=ZN(a[1]),c=a[2]?ZN(a[2]):1;if(!a[2]&&q[1]==q[3]&&q[2]>q[0]){c=r;r=1}if(r<1||c<1)throw V;if(r>q[3]-q[1]+1||c>q[2]-q[0]+1)throw R;return g((q[1]+r-1)*32+q[0]+c-1)},
MATCH:a=>{let v=VV(a[0]);let q=G(a[1]);if(!q)throw V;let t=a[2]?Math.sign(ZN(a[2])):1;if(q[3]-q[1]&&q[2]-q[0])throw A;let k=LK(v,CL(q),t);if(k<0)throw A;return k+1},
CONCAT:a=>{let s='';for(let x of a){let q=G(x);for(let v of q?CL(q):[W(x)])s+=TT(v)}return s},
LEFT:a=>side(a,1),
RIGHT:a=>side(a,0),
LEN:a=>TT(W(a[0])).length,
DATE:a=>{let p=a.map(ZN),s;if(p[0]<1900||p[0]>9999)throw U;return(s=DS(p[0],p[1],p[2]))<61||s>2958465?TH(U):s},
YEAR:a=>part(a,0),
MONTH:a=>part(a,1),
DAY:a=>part(a,2)};
let W=n=>{let k=n[0];if(!k)return n[1];if(k==1)return g(n[2]*32+n[1]);if(k==2)throw V;if(k==3)return-TN(W(n[1]));if(k==4)return TN(W(n[1]))/100;if(k==5){let f=F[n[1]],r=AR[n[1]];if(!f)throw N;if(r&&(n[2].length<(r/10|0)||n[2].length>r%10))throw V;return f(n[2])}let a=W(n[2]),b=W(n[3]),o=n[1];if(o=='&')return TT(a)+TT(b);if(o[0]>'/'&&o!='^'){if(X(a))throw a;if(X(b))throw b;let c=OD(a,b);return o=='='?c==0:o=='<>'?c!=0:(o[0]=='<'?c<0:c>0)||(o[1]=='='&&c==0)}let x=TN(a),y=TN(b);if(o<'/')return H(o=='+'?x+y:o=='-'?x-y:x*y);if(o=='/')return y==0?TH(D):H(x/y);if(!x)return y==0?TH(U):y<0?TH(D):0;let p=x**y;return H(p)};
let fmt=v=>X(v)?v.e:v===!0?'TRUE':v===!1?'FALSE':typeof v=='string'?JSON.stringify(v):''+(v||0);
let o=O+'/'+id;fs.mkdirSync(o,{recursive:true});
let s='';for(let[k,x]of m)if(x.a)s+=x.r+'\t'+fmt(g(k))+'\n';fs.writeFileSync(o+'/values.txt',s)}
