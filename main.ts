import{mkdirSync,readdirSync,readFileSync,writeFileSync}from'fs';
const I=process.env.MAKEFUN_INPUT_DIR??'/input',O=process.env.MAKEFUN_OUTPUT_DIR??'/output';
const F=v=>v&&typeof v=='object'&&'e'in v,Z=x=>x===0?0:x,f=Math.floor;
const VA={e:'#VALUE!'},NU={e:'#NUM!'},NA={e:'#N/A'},RF={e:'#REF!'},DV={e:'#DIV/0!'},NM={e:'#NAME?'},CI={e:'#CIRC!'};
const E0=Date.UTC(1899,11,30);
const K=(c,r)=>String.fromCharCode(65+c)+r;
const RP=s=>{s=s.replace(/\$/g,'').trim().toUpperCase();return[s.charCodeAt(0)-65,+s.slice(1)]};
const TN=v=>{if(F(v))return v;if(v===null)return 0;if(typeof v=='number')return v;if(typeof v=='boolean')return v?1:0;const t=v.trim();if(!/^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?%?$/.test(t))return VA;return t.endsWith('%')?+t.slice(0,-1)/100:+t};
const TT=v=>{if(F(v))return v;if(v===null)return'';if(typeof v=='string')return v;if(typeof v=='boolean')return v?'TRUE':'FALSE';return String(+v.toPrecision(15))};
const TB=v=>{if(F(v))return v;if(typeof v=='boolean')return v;if(v===null)return false;if(typeof v=='number')return v!==0;const l=v.toLowerCase();if(l==='true')return true;if(l==='false')return false;return VA};
const CS=(a,b)=>typeof a=='number'?a<b?-1:a>b?1:0:typeof a=='string'?(a=a.toLowerCase(),b=b.toLowerCase(),a<b?-1:a>b?1:0):a===b?0:a?1:-1;
function CM(a,b,op){if(a===null&&b===null)return op==='='||op==='<='||op==='>=';if(a===null)a=typeof b=='number'?0:typeof b=='string'?'':false;if(b===null)b=typeof a=='number'?0:typeof a=='string'?'':false;const x=typeof a=='number'?0:typeof a=='string'?1:2,y=typeof b=='number'?0:typeof b=='string'?1:2,c=x!==y?(x<y?-1:1):CS(a,b);return op==='='?c===0:op==='<>'?c!==0:op==='<'?c<0:op==='>'?c>0:op==='<='?c<=0:c>=0}
function LK(v,cs,ty,st=1){let b=-1;for(let i=0,j=0;i<cs.length;i+=st,j++){const c=cs[i];if(c===null||F(c)||typeof c!==typeof v)continue;const d=CS(c,v);if(!ty){if(!d)return j}else if(ty>0){if(d>0)break;b=j}else{if(d<0)break;b=j}}return b}
function refsOf(src){const R=new Set(),s=src.replace(/"((?:""|[^"])*)"/g,' ');
for(const m of s.matchAll(/\$?[A-Za-z]\$?\d+\s*:\s*\$?[A-Za-z]\$?\d+|\$?[A-Za-z]\$?\d+/g)){const p=m[0].split(':');
if(p.length===2){const a=RP(p[0]),b=RP(p[1]);
for(let r=Math.min(a[1],b[1]);r<=Math.max(a[1],b[1]);r++)
for(let c=Math.min(a[0],b[0]);c<=Math.max(a[0],b[0]);c++)R.add(K(c,r))}
else{const a=RP(p[0]);R.add(K(a[0],a[1]))}}return R}
for(const id of readdirSync(I).sort()){
const txt=readFileSync(I+'/'+id+'/workbook.txt','utf8');
const cells=new Map();
for(const line of txt.split('\n')){if(!line)continue;
const tb=line.indexOf('\t'),ref=line.slice(0,tb),ct=line.slice(tb+1);
cells.set(ref,ct[0]==='='?{f:ct.slice(1)}:{v:ct[0]==="'"?ct.slice(1):ct==='TRUE'?true:ct==='FALSE'?false:/^-?\d+(\.\d+)?$/.test(ct)?+ct:ct})}
const formulas=[...cells.entries()].filter(([,c])=>c.f!==undefined).map(([k])=>k);
const fset=new Set(formulas),succ=new Map();
for(const k of formulas)succ.set(k,[...refsOf(cells.get(k).f)].filter(x=>fset.has(x)));
const circ=new Set();
for(const k of formulas){const seen=new Set([k]),st=[...succ.get(k)];let hit=false;
while(st.length){const x=st.pop();if(x===k){hit=true;break}if(seen.has(x))continue;seen.add(x);st.push(...succ.get(x))}
if(hit)circ.add(k)}
function getCell(k){if(circ.has(k))return CI;const c=cells.get(k);
if(!c)return null;if(c.f===undefined)return c.v;if('r'in c)return c.r;
const v=ev(c.f);c.r=v;return v}
function uw(v){if(!v||typeof v!=='object'||F(v))return v;
if(v.g===0)return getCell(K(v.c,v.w));return VA}
function ac(a){if(!a||typeof a!=='object'||F(a)||!('g'in a))return null;
if(a.g===0)return[getCell(K(a.c,a.w))];
const vs=[];for(let r=a.y0;r<=a.y1;r++)for(let c=a.x0;c<=a.x1;c++)vs.push(getCell(K(c,r)));return vs}
const RG=a=>a&&typeof a=='object'&&'g'in a;
const U=x=>uw(x),NN=x=>{const v=U(x);return F(v)?v:TN(v)};
const PR={'=':0,'<>':0,'<':0,'>':0,'<=':0,'>=':0,'&':1,'+':2,'-':2,'*':3,'/':3,'^':4};
function bn(op,a,b){if(op==='&'){const x=TT(a),y=TT(b);return F(x)?x:F(y)?y:x+y}
if(PR[op]===0)return CM(a,b,op);
const x=TN(a);if(F(x))return x;const y=TN(b);if(F(y))return y;
if(op==='^'){if(x===0&&y===0)return NU;if(x===0&&y<0)return DV;const s=Math.pow(x,y);return isNaN(s)||!isFinite(s)?NU:Z(s)}
if(op==='/'){if(y===0)return DV;const s=x/y;return isFinite(s)?Z(s):NU}
const s=op==='+'?x+y:op==='-'?x-y:x*y;return isFinite(s)?Z(s):NU}
function ev(src){let S=src,P=0;
function sc(){while(S[P]===' '||S[P]==='\t')P++;if(P>=S.length)return 0;const z=S.slice(P);let m;
if(S[P]==='"'){let j=P+1,o='';while(j<S.length){if(S[j]==='"'){if(S[j+1]==='"'){o+='"';j+=2}else{j++;break}}else o+=S[j++]}P=j;return{s:1,v:o}}
m=/^(?:\d+(?:\.\d*)?|\.\d+)/.exec(z);if(m){P+=m[0].length;return{n:1,v:+m[0]}}
m=/^(?:\$?[A-Za-z]\$?\d+|[A-Za-z]+)/.exec(z);if(m){const r=m[0];P+=r.length;
if(/\d/.test(r)){const u=r.replace(/\$/g,'').toUpperCase();return{r:1,c:u.charCodeAt(0)-65,w:+u.slice(1)}}
return{w:1,v:r.toUpperCase()}}
const w=z.slice(0,2);if(w==='<='||w==='>='||w==='<>'){P+=2;return{o:1,v:w}}
return{o:1,v:S[P++]}}
let T1=sc(),T2=sc();
const pk=()=>T1,pk2=()=>T2,nx=()=>{const t=T1;T1=T2;T2=sc();return t};
function pe(m){let l=pu();for(;;){const t=pk();if(!t||!t.o)break;const q=PR[t.v];if(q===undefined||q<m)break;nx();const a=uw(l);if(F(a))return a;const r=pe(q+1),b=uw(r);if(F(b))return b;l=bn(t.v,a,b)}return l}
function pu(){let v;if(pk()?.o&&(pk().v==='-'||pk().v==='+')){const o=nx().v,w=pu();if(o==='+')return w;const u=uw(w);if(F(u))return u;const n=TN(u);return F(n)?n:Z(-n)}v=pr();while(pk()?.o&&pk().v==='%'){nx();const u=uw(v);if(F(u))return u;const n=TN(u);if(F(n))return n;v=Z(n/100)}return v}
function pr(){const t=nx();if(!t)return NM;if(t.n||t.s)return t.v;
if(t.o&&t.v==='('){const v=pe(0);if(pk()?.v===')')nx();return v}
if(t.r){if(pk()?.v===':'&&pk2()?.r){nx();const q=nx();return{g:1,x0:Math.min(t.c,q.c),y0:Math.min(t.w,q.w),x1:Math.max(t.c,q.c),y1:Math.max(t.w,q.w)}}return{g:0,c:t.c,w:t.w}}
if(t.w){if(t.v==='TRUE')return true;if(t.v==='FALSE')return false;if(pk()?.v==='('){nx();const A=[];if(pk()?.v!==')'){for(;;){A.push(pe(0));if(pk()?.v===','){nx();continue}break}}if(pk()?.v===')')nx();return cl(t.v,A)}return NM}
return NM}
const v=pe(0);return uw(v)}
function nums(A){const ns=[];for(const a of A)for(const v of ac(a)||[NN(a)]){if(F(v))return v;if(typeof v=='number')ns.push(v)}return ns}
function cl(n,a){const AR={SUM:[1],AVERAGE:[1],MIN:[1],MAX:[1],COUNT:[1],IF:[2,3],VLOOKUP:[3,4],INDEX:[2,3],MATCH:[2,3],CONCAT:[1],LEFT:[1,2],RIGHT:[1,2],LEN:[1],DATE:[3],YEAR:[1],MONTH:[1],DAY:[1]};
if(!(n in AR))return NM;const r=AR[n];if(a.length<r[0]||(r[1]&&a.length>r[1]))return VA;
if(n==='IF'){const c=U(a[0]);if(F(c))return c;const b=TB(c);if(F(b))return b;return uw(b?a[1]:a[2]!==undefined?a[2]:false)}
if(n==='SUM'||n==='AVERAGE'||n==='MIN'||n==='MAX'){const ns=nums(a);if(F(ns))return ns;
if(n==='SUM'){let s=0;for(const x of ns)s+=x;return isFinite(s)?Z(s):NU}
if(n==='AVERAGE'){if(!ns.length)return DV;let s=0;for(const x of ns)s+=x;const t=s/ns.length;return isFinite(t)?Z(t):NU}
return ns.length?(n==='MIN'?Math.min(...ns):Math.max(...ns)):0}
if(n==='COUNT'){let c=0;for(const x of a){const s=ac(x);for(const v of s||[U(x)]){if(F(v))continue;if(typeof v=='number')c++;else if(!s&&(typeof v=='boolean'||typeof v=='string'&&!F(TN(v))))c++}}return c}
if(n==='CONCAT'){let o='';for(const x of a)for(const v of ac(x)||[U(x)]){if(F(v))return v;const t=TT(v);if(F(t))return t;o+=t}return o}
if(n==='LEFT'||n==='RIGHT'||n==='LEN'){const v=U(a[0]);if(F(v))return v;const s=TT(v);if(F(s))return s;if(n==='LEN')return s.length;let k=1;if(a.length===2){const x=NN(a[1]);if(F(x))return x;k=Math.trunc(x)}if(k<0)return VA;return n==='LEFT'?s.slice(0,k):k>=s.length?s:s.slice(s.length-k)}
if(n==='DATE'){const q=a.map(NN),e=q.find(F);if(e)return e;const[y,m,d]=q.map(Math.trunc);if(y<1900||y>9999)return NU;const dt=new Date(0);dt.setUTCFullYear(y,m-1,d);const sr=Math.round((dt-E0)/864e5);return sr<61||sr>2958465?NU:sr}
if(n==='YEAR'||n==='MONTH'||n==='DAY'){const x=NN(a[0]);if(F(x))return x;const s=f(x);if(s<61||s>2958465)return NU;const dt=new Date(E0+s*864e5);return n==='YEAR'?dt.getUTCFullYear():n==='MONTH'?dt.getUTCMonth()+1:dt.getUTCDate()}
if(n==='VLOOKUP'){const val=U(a[0]);if(F(val))return val;if(val===null)return NA;const tb=a[1];if(!RG(tb))return VA;const cn=NN(a[2]);if(F(cn))return cn;const col=Math.trunc(cn);let ap=true;if(a.length===4){const av=U(a[3]);if(F(av))return av;const ab=TB(av);if(F(ab))return ab;ap=ab}const w=tb.g?tb.x1-tb.x0+1:1;if(col<1)return VA;if(col>w)return RF;const fi=LK(val,ac(tb),ap?1:0,w);if(fi<0)return NA;const cc=tb.g?tb.x0:tb.c,r0=tb.g?tb.y0:tb.w;return getCell(K(cc+col-1,r0+fi))}
if(n==='INDEX'){const g=a[0];if(!RG(g))return VA;const h=g.g?g.y1-g.y0+1:1,w=g.g?g.x1-g.x0+1:1;let r,c;if(a.length<3){const k=NN(a[1]);if(F(k))return k;r=h===1&&w>1?1:k;c=h===1&&w>1?k:1}else{r=NN(a[1]);if(F(r))return r;c=NN(a[2]);if(F(c))return c}if(r<1||c<1)return VA;if(r>h||c>w)return RF;return getCell(K((g.g?g.x0:g.c)+c-1,(g.g?g.y0:g.w)+r-1))}
const val=U(a[0]);if(F(val))return val;if(val===null)return NA;const g=a[1];if(!RG(g))return VA;let ty=1;if(a.length===3){const tn=NN(a[2]);if(F(tn))return tn;const k=Math.trunc(tn);ty=k>0?1:k<0?-1:0}const h=g.g?g.y1-g.y0+1:1,w=g.g?g.x1-g.x0+1:1;if(h>1&&w>1)return NA;const fi=LK(val,ac(g),ty);return fi<0?NA:fi+1}
const out=[];
for(const[ref,c]of cells){if(c.f===undefined)continue;const v=getCell(ref);
out.push(ref+'\t'+(v===null?'0':F(v)?v.e:typeof v=='string'?JSON.stringify(v):typeof v=='boolean'?(v?'TRUE':'FALSE'):v===0?'0':String(v)))}
mkdirSync(O+'/'+id,{recursive:true});
writeFileSync(O+'/'+id+'/values.txt',out.map(l=>l+'\n').join(''))}
