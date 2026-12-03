import{mkdirSync as A,readdirSync as B,readFileSync as C,writeFileSync as D}from'fs';
const I=process.env.MAKEFUN_INPUT_DIR??'/input',O=process.env.MAKEFUN_OUTPUT_DIR??'/output';
const F=v=>v&&v.e,Z=x=>x===0?0:x,f=Math.floor;
const VA={e:'#VALUE!'},NU={e:'#NUM!'},NA={e:'#N/A'},RF={e:'#REF!'},DV={e:'#DIV/0!'},NM={e:'#NAME?'},CI={e:'#CIRC!'};
const K=(c,r)=>String.fromCharCode(65+c)+r;
let DRY=0,REC=null;
const TN=v=>{if(F(v))return v;if(typeof v!='string')return v==null?0:+v;const t=v.trim();if(!/^[+-]?(\d*\.?\d+)([eE][+-]?\d+)?%?$/.test(t))return VA;return t.endsWith('%')?+t.slice(0,-1)/100:+t};
const TT=v=>{if(F(v))return v;if(typeof v!='string')return v==null?'':typeof v=='number'?''+(+v.toPrecision(15)):v?'TRUE':'FALSE';return v};
const TB=v=>{if(F(v))return v;if(typeof v!='string')return!!v;const l=v.toLowerCase();return l==='true'?true:l==='false'?false:VA};
const CS=(a,b)=>typeof a=='number'?a<b?-1:a>b?1:0:typeof a=='string'?(a=a.toLowerCase(),b=b.toLowerCase(),a<b?-1:a>b?1:0):a===b?0:a?1:-1;
function CM(a,b,op){const BL=(v,o)=>v===null?(typeof o=='number'?0:typeof o=='string'?'':false):v;a=BL(a,b);b=BL(b,a);const R=v=>typeof v=='number'?1:typeof v=='string'?2:3,c=R(a)-R(b)||CS(a,b);return op==='='?!c:op==='<>'?!!c:op==='<'?c<0:op==='>'?c>0:op==='<='?c<=0:c>=0}
function LK(v,cs,ty,st=1){let b=-1;for(let i=0;i<cs.length;i+=st){const c=cs[i],j=i/st;if(c==null||F(c)||typeof c!==typeof v)continue;const d=CS(c,v);if(!ty){if(!d)return j;continue}if((ty>0&&d>0)||(ty<0&&d<0))break;b=j}return b}
for(const id of B(I)){
const cells=new Map();
for(const line of C(I+'/'+id+'/workbook.txt','utf8').split('\n')){if(!line)continue;
const tb=line.indexOf('\t'),ref=line.slice(0,tb),ct=line.slice(tb+1);
cells.set(ref,ct[0]==='='?{f:ct.slice(1)}:{v:ct[0]==="'"?ct.slice(1):ct==='TRUE'?true:ct==='FALSE'?false:/^-?\d*[.]?\d+$/.test(ct)?+ct:ct})}
function getCell(k){if(DRY)return 0;if(circ.has(k))return CI;const c=cells.get(k);
if(!c||c.f===undefined)return c?c.v:null;if('r'in c)return c.r;
return c.r=ev(c.f)}
function uw(v){if(!v||typeof v!=='object'||F(v))return v;
if(!v.g)return getCell(K(v.c,v.w));return VA}
function ac(a){if(!a||typeof a!=='object'||F(a)||a.g==null)return null;
if(!a.g)return[getCell(K(a.c,a.w))];
const vs=[];for(let r=a.y0;r<=a.y1;r++)for(let c=a.x0;c<=a.x1;c++)vs.push(getCell(K(c,r)));return vs}
const GB=g=>g&&g.g!=null?[g.g?g.x0:g.c,g.g?g.y0:g.w,g.g?g.x1-g.x0+1:1,g.g?g.y1-g.y0+1:1]:0;
const PR={'=':0,'<>':0,'<':0,'>':0,'<=':0,'>=':0,'&':1,'+':2,'-':2,'*':3,'/':3,'^':4,'%':5};
function bn(op,a,b){if(op==='&'){const x=TT(a),y=TT(b);return F(x)?x:F(y)?y:x+y}
if(PR[op]===0)return CM(a,b,op);
const x=TN(a);if(F(x))return x;const y=TN(b);if(F(y))return y;
if(op==='^'){if(x===0&&y===0)return NU;if(x===0&&y<0)return DV;const s=Math.pow(x,y);return isNaN(s)||!isFinite(s)?NU:Z(s)}
if(op==='/'&&y===0)return DV;
const s=op==='/'?x/y:op==='+'?x+y:op==='-'?x-y:x*y;return isFinite(s)?Z(s):NU}
function TK(src){const T=[];for(const m of src.matchAll(/"((?:""|[^"])*)"|[0-9]*[.]?[0-9]+|[$]?[A-Za-z][$]?[0-9]+|[A-Za-z]+|<=|>=|<>|./g)){const t=m[0];if(t>' ')T.push(t)}return T}
const RC=t=>[t.charCodeAt(0)-65,+t.slice(1)];
function ev(src){const T=TK(src);const pk=()=>T[0],nx=()=>T.shift();
function pe(m){let l=pu();for(;;){const t=pk();if(!t)break;const q=PR[t];if(q===undefined||q<m)break;nx();if(t==='%'){const a=uw(l);if(F(a))return a;const n=TN(a);if(F(n))return n;l=Z(n/100);continue}const a=uw(l);if(F(a))return a;const r=pe(q+1),b=uw(r);if(F(b))return b;l=bn(t,a,b)}return l}
function pu(){const t=pk();if(t==='-'||t==='+'){const o=nx(),w=pu();if(o==='+')return w;const u=uw(w);if(F(u))return u;const n=TN(u);return F(n)?n:Z(-n)}return pr()}
function pr(){const t=nx();if(!t)return NM;if(t[0]==='"')return t.slice(1,-1).replace(/""/g,'"');if(t[0]>='0'&&t[0]<='9'||t[0]==='.')return+t;if(t==='('){const v=pe(0);if(pk()===')')nx();return v}const u=t.replaceAll('$','').toUpperCase();if(/[0-9]/.test(u)){const[c,w]=RC(u);if(pk()===':'){nx();const q=RC(nx().replaceAll('$','').toUpperCase()),x0=Math.min(c,q[0]),x1=Math.max(c,q[0]),y0=Math.min(w,q[1]),y1=Math.max(w,q[1]);if(DRY)for(let r=y0;r<=y1;r++)for(let cc=x0;cc<=x1;cc++)REC.add(K(cc,r));return{g:1,x0,y0,x1,y1}}if(DRY)REC.add(K(c,w));return{g:0,c,w}}if(u==='TRUE'||u==='FALSE')return u==='TRUE';if(pk()==='('){nx();const A=[];for(;pk()!==')';){A.push(pe(0));if(pk()!==',')break;nx()}if(pk()===')')nx();return cl(u,A)}return NM}
return uw(pe(0))}
function cl(n,a){const FN='SUM AVERAGE MIN MAX COUNT IF VLOOKUP INDEX MATCH CONCAT LEFT RIGHT LEN DATE YEAR MONTH DAY';
if(!FN.split(' ').includes(n))return NM;
if(!a.length)return VA;
if(n==='IF'){if(a.length<2||a.length>3)return VA;const c=uw(a[0]);if(F(c))return c;const b=TB(c);if(F(b))return b;return uw(b?a[1]:a[2]??false)}
if(n==='SUM'||n==='AVERAGE'||n==='MIN'||n==='MAX'){const ns=[];for(const x of a)for(const v of ac(x)||[TN(uw(x))]){if(F(v))return v;if(typeof v=='number')ns.push(v)}
if(n==='SUM'||n==='AVERAGE'){let s=ns.reduce((a,b)=>a+b,0);if(n==='AVERAGE'){if(!ns.length)return DV;s/=ns.length}return isFinite(s)?Z(s):NU}
return ns.length?(n==='MIN'?Math.min(...ns):Math.max(...ns)):0}
if(n==='COUNT'){let c=0;for(const x of a){const s=ac(x);for(const v of s||[uw(x)]){if(F(v))continue;if(typeof v=='number')c++;else if(!s&&(typeof v=='boolean'||typeof v=='string'&&!F(TN(v))))c++}}return c}
if(n==='CONCAT'){let o='';for(const x of a)for(const v of ac(x)||[uw(x)]){if(F(v))return v;o+=TT(v)}return o}
if(n==='LEFT'||n==='RIGHT'||n==='LEN'){if(a.length>(n==='LEN'?1:2))return VA;const v=uw(a[0]);if(F(v))return v;const s=TT(v);if(F(s))return s;if(n==='LEN')return s.length;let k=1;if(a.length===2){const x=TN(uw(a[1]));if(F(x))return x;k=f(x)}if(k<0)return VA;return n==='LEFT'?s.slice(0,k):k>=s.length?s:s.slice(s.length-k)}
if(n==='DATE'){if(a.length<3)return VA;const q=a.map(x=>TN(uw(x))),e=q.find(F);if(e)return e;const[y,m,d]=q.map(Math.trunc);if(y<1900||y>9999)return NU;const sr=Math.round((new Date(0).setUTCFullYear(y,m-1,d)+2209161600000)/864e5);return sr<61||sr>2958465?NU:sr}
if(n==='YEAR'||n==='MONTH'||n==='DAY'){if(a.length>1)return VA;const x=TN(uw(a[0]));if(F(x))return x;const s=f(x);if(s<61||s>2958465)return NU;const d=new Date(-2209161600000+s*864e5);return n==='YEAR'?d.getUTCFullYear():n[0]==='M'?d.getUTCMonth()+1:d.getUTCDate()}
if(n==='VLOOKUP'){if(a.length<3||a.length>4)return VA;const val=uw(a[0]);if(F(val))return val;if(val===null)return NA;const B=GB(a[1]);if(!B)return VA;let cn=TN(uw(a[2]));if(F(cn))return cn;cn=f(cn);let ap=a.length===4?TB(uw(a[3])):true;if(F(ap))return ap;if(cn<1)return VA;if(cn>B[2])return RF;const fi=LK(val,ac(a[1]),ap?1:0,B[2]);if(fi<0)return NA;return getCell(K(B[0]+cn-1,B[1]+fi))}
if(n==='INDEX'){if(a.length<2||a.length>3)return VA;const B=GB(a[0]);if(!B)return VA;let r,c;if(a.length<3){const k=TN(uw(a[1]));if(F(k))return k;const v=B[3]===1&&B[2]>1;r=v?1:k;c=v?k:1}else{r=TN(uw(a[1]));if(F(r))return r;c=TN(uw(a[2]));if(F(c))return c}r=f(r);c=f(c);if(r<1||c<1)return VA;if(r>B[3]||c>B[2])return RF;return getCell(K(B[0]+c-1,B[1]+r-1))}
if(a.length>3)return VA;const val=uw(a[0]);if(F(val))return val;if(val===null)return NA;const B=GB(a[1]);if(!B)return VA;let ty=1;if(a.length===3){const tn=TN(uw(a[2]));if(F(tn))return tn;ty=f(tn);ty=ty>0?1:ty<0?-1:0}if(B[3]>1&&B[2]>1)return NA;const fi=LK(val,ac(a[1]),ty);return fi<0?NA:fi+1}
const out=[];
const fset=new Set();for(const[k,c]of cells)if(c.f)fset.add(k);
const succ=new Map();
for(const k of fset){REC=new Set();DRY=1;ev(cells.get(k).f);DRY=0;succ.set(k,[...REC].filter(x=>fset.has(x)))}
const circ=new Set();
for(const k of fset){const seen=new Set([k]),st=[...succ.get(k)];let hit=false;
while(st.length){const x=st.pop();if(x===k){hit=true;break}if(seen.has(x))continue;seen.add(x);st.push(...succ.get(x))}
if(hit)circ.add(k)}
for(const[ref,c]of cells){if(!c.f)continue;const v=getCell(ref);
out.push(ref+'\t'+(v===null?'0':F(v)?v.e:typeof v=='string'?JSON.stringify(v):typeof v=='boolean'?(v?'TRUE':'FALSE'):''+v))}
A(O+'/'+id,{recursive:true});
D(O+'/'+id+'/values.txt',out.map(l=>l+'\n').join(''))}
