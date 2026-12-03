const f=require('node:fs'),p=require('node:path'),I=process.env.MAKEFUN_INPUT_DIR||'/input',O=process.env.MAKEFUN_OUTPUT_DIR||'/output',E=s=>({e:s}),is=x=>x&&x.e,un=x=>{if(is(x))throw x;if(x&&x.r)throw E('#VALUE!');return x&&x.q?x.v:x},typ=x=>x==null?0:typeof x==='number'?1:typeof x==='string'?2:typeof x==='boolean'?3:-1;
const num=x=>{x=un(x);if(x==null)return 0;if(typeof x==='number')return x;if(typeof x==='boolean')return +x;if(typeof x==='string'){let m=/^([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?)(%)?$/i.exec(x.trim());if(m)return +m[1]/(m[2]?100:1)}throw E('#VALUE!')},txt=x=>{x=un(x);return x==null?'':typeof x==='number'?String(+x.toPrecision(15)):typeof x==='boolean'?x?'TRUE':'FALSE':String(x)},bool=x=>{x=un(x);if(x==null)return false;if(typeof x==='boolean')return x;if(typeof x==='number')return !!x;if(/^true$/i.test(x))return true;if(/^false$/i.test(x))return false;throw E('#VALUE!')},integer=x=>Math.trunc(num(x));
const cmp=(a,b)=>{a=un(a);b=un(b);let x=typ(a),y=typ(b);if(x===0)a=[null,0,'',false][y],x=y;if(y===0)b=[null,0,'',false][x],y=x;if(x!==y)return x-y;if(x===2)a=a.toLowerCase(),b=b.toLowerCase();return a<b?-1:a>b?1:0};
const ar=(o,a,b)=>{a=num(a);b=num(b);let z=o==='+'?a+b:o==='-'?a-b:o==='*'?a*b:o==='/'?(b? a/b:(()=>{throw E('#DIV/0!')})()):Math.pow(a,b);if(o==='^'&&!a&&!b)throw E('#NUM!');if(o==='^'&&!a&&b<0)throw E('#DIV/0!');if(!Number.isFinite(z))throw E('#NUM!');return z||0};
const rr=/^\$?([A-Z])\$?(\d+)$/,col=s=>s.charCodeAt(0)-64,ref=s=>s.replace(/\$/g,''),range=(a,b)=>{a=ref(a);b=ref(b);let x=rr.exec(a),y=rr.exec(b),r=[],h=Math.abs(+x[2]-+y[2])+1,w=Math.abs(col(x[1])-col(y[1]))+1;for(let i=Math.min(+x[2],+y[2]);i<=Math.max(+x[2],+y[2]);i++)for(let j=Math.min(col(x[1]),col(y[1]));j<=Math.max(col(x[1]),col(y[1]));j++)r.push(String.fromCharCode(j+64)+i);return{r,h,w}};
const tok=s=>[...s.matchAll(/\s*("(?:[^"]|"")*"|\$?[A-Z]\$?\d+|\d+(?:\.\d*)?(?:[eE][+-]?\d+)?|[A-Za-z_]\w*|<=|>=|<>|.)/g)].map(x=>x[1]);
const prec={'=':1,'<>':1,'<':1,'>':1,'<=':1,'>=':1,'&':2,'+':3,'-':3,'*':4,'/':4,'^':5};
let C,G,R,F,A;
const parse=s=>{let a=tok(s),i=0,d=[],v=()=>a[i],take=()=>a[i++],has=x=>v()===x;
function atom(){let x=take(),z;if(x[0]==='"')z=JSON.stringify(x.slice(1,-1).replace(/""/g,'"'));else if(/^\d/.test(x))z=x;else if(x==='('){z=expr(0);take()}else if(rr.test(ref(x))){let q=ref(x);d.push(q);z='G("'+q+'")';if(has(':')){take();let b=ref(take());z='R("'+q+'","'+b+'")';let t=range(q,b);d.push(...t.r)}}else if(has('(')){take();let q=[];if(!has(')'))for(;;){q.push(expr(0));if(!has(','))break;take()}take();let n=x.toUpperCase();z=n==='IF'?'(B('+q[0]+')?'+(q[1]||'F("#VALUE!")')+':'+(q[2]||'false')+')':'F("'+n+'"'+(['SUM','AVERAGE','MIN','MAX','COUNT','CONCAT','LEN','LEFT','RIGHT','INDEX','VLOOKUP','MATCH','DATE','YEAR','MONTH','DAY'].includes(n)?(q.length?','+q.join(','):''):'')+')'}else z=x.toUpperCase()==='TRUE'?'true':x.toUpperCase()==='FALSE'?'false':'F("#NAME?")';while(has('%')){take();z='(N('+z+')/100)'}return z}
function unary(){if(has('-')){take();return'(-N('+unary()+'))'}if(has('+')){take();return'('+unary()+')'}return atom()}
function expr(m){let x=unary();while(prec[v()]>m){let o=take(),q=expr(prec[o]);x=o==='&'?'(T('+x+')+T('+q+'))':o==='='?'(C('+x+','+q+')===0)':o==='<>'?'(C('+x+','+q+')!==0)':o==='<'?'(C('+x+','+q+')<0)':o==='>'?'(C('+x+','+q+')>0)':o==='<='?'(C('+x+','+q+')<=0)':o==='>='?'(C('+x+','+q+')>=0)':'A("'+o+'",'+x+','+q+')'}return x}
let z=expr(0);return{z,d}};
const cells=x=>x&&x.r?x.r:x&&x.q?[x]:null;A=ar;C=cmp;R=(a,b)=>{let q=range(a,b);q.r=q.r.map(G);return q};
for(let id of f.readdirSync(I).sort()){
let v={},fs=[],memo={},deps={},st=[],state={},cy={};
for(let l of f.readFileSync(p.join(I,id,'workbook.txt'),'utf8').split('\n'))if(l){let j=l.indexOf('\t'),r=l.slice(0,j),s=l.slice(j+1);if(s[0]==='='){let q=parse(s.slice(1));v[r]={z:q.z};deps[r]=q.d;fs.push(r)}else v[r]=s[0]==="'"?s.slice(1):s==='TRUE'?true:s==='FALSE'?false:/^-?\d+(?:\.\d+)?$/.test(s)?+s:s}
function visit(x){if(state[x]===1){let i=st.indexOf(x);for(;i<st.length;i++)cy[st[i]]=1;return}if(state[x]===2)return;state[x]=1;st.push(x);for(let y of deps[x]||[])if(deps[y])visit(y);st.pop();state[x]=2}
for(let x of fs)visit(x);
function val(x){if(cy[x])return E('#CIRC!');if(Object.prototype.hasOwnProperty.call(memo,x))return memo[x];let q=v[x];if(!q)return null;if(!q.z)return q;if(state[x]===1)return E('#CIRC!');try{return memo[x]=eval(q.z)}catch(e){process.stderr.write(x+' '+q.z+' '+e+'\n');return memo[x]=is(e)?e:E('#VALUE!')}}
G=x=>({q:x,v:val(x)});
let fmt=x=>{if(is(x))return x.e;x=un(x);return x==null?'0':typeof x==='string'?JSON.stringify(x):typeof x==='boolean'?x?'TRUE':'FALSE':String(x||0)};
f.mkdirSync(p.join(O,id),{recursive:true});f.writeFileSync(p.join(O,id,'values.txt'),fs.map(x=>x+'\t'+fmt(val(x))+'\n').join(''))
}
const need=(a,n,m=n)=>{if(a.length<n||a.length>m)throw E('#VALUE!')};F=(n,...a)=>{
if(n[0]==='#')throw E(n);
if(['SUM','AVERAGE','MIN','MAX','COUNT','CONCAT'].includes(n)){
let k=['SUM','AVERAGE','MIN','MAX','COUNT','CONCAT'].indexOf(n),s=0,c=0,v=[],t='';
for(let x of a){let q=cells(x),xs=q||[x];for(let y of xs){if(k===4){try{y=un(y);if(q?typeof y==='number':typeof y==='number'||typeof y==='boolean'||typeof y==='string'&&Number.isFinite(num(y)))c++}catch{}continue}if(k===5){t+=txt(y);continue}if(q){y=un(y);if(typeof y==='number')v.push(y)}else v.push(num(y))}}
if(k===4)return c;if(k===5)return t;if(k<2){for(let x of v)s+=x;if(!Number.isFinite(s))throw E('#NUM!');if(k&& !v.length)throw E('#DIV/0!');return k?s/v.length:s}return v.length?(k===2?Math.min(...v):Math.max(...v)):0}
if(n==='LEN'||n==='LEFT'||n==='RIGHT'){need(a,n==='LEN'?1:1,n==='LEN'?1:2);let s=txt(a[0]),k=a.length>1?integer(a[1]):1;if(k<0)throw E('#VALUE!');return n==='LEN'?s.length:n==='LEFT'?s.slice(0,k):k?s.slice(-k):''}
if(n==='INDEX'){need(a,2,3);let q=a[0],cs=cells(q);if(!cs)throw E('#VALUE!');let h=q.r?q.h:1,w=q.r?q.w:1,row,col;if(a.length===2&&h===1&&w>1)row=1,col=integer(a[1]);else row=integer(a[1]),col=a.length===3?integer(a[2]):1;if(row<1||col<1)throw E('#VALUE!');if(row>h||col>w)throw E('#REF!');return un(cs[(row-1)*w+col-1])}
if(n==='VLOOKUP'||n==='MATCH'){need(a,n==='MATCH'?2:3,n==='MATCH'?3:4);let x=un(a[0]);if(x==null)throw E('#N/A');let q=a[n==='MATCH'?1:1],cs=cells(q);if(!cs)throw E('#VALUE!');let w=q.r?q.w:1,h=q.r?q.h:1,t=n==='MATCH'?a[2]===undefined?1:Math.sign(integer(a[2])):a[3]===undefined?true:bool(a[3]),col=n==='MATCH'?1:integer(a[2]);if(n==='MATCH'&&h>1&&w>1)throw E('#N/A');if(n==='VLOOKUP'&&col<1)throw E('#VALUE!');if(n==='VLOOKUP'&&col>w)throw E('#REF!');let j=-1,lim=n==='MATCH'?cs.length:h;
for(let i=0;i<lim;i++){let y=un(cs[i*w]);if(y==null||is(y)||typ(y)!==typ(x))continue;let d=cmp(x,y);if(!t&&!d){j=i;break}if(t&&(t>0?d<0:d>0))break;if(t)j=i}
if(j<0)throw E('#N/A');return n==='MATCH'?j+1:un(cs[j*w+col-1])}
if(n==='DATE'){need(a,3);let [y,m,d]=a.map(integer);if(y<1900||y>9999)throw E('#NUM!');let z=Date.UTC(y,m-1,d),s=(z-Date.UTC(1899,11,30))/864e5;if(s<61||s>2958465)throw E('#NUM!');return s}
if(['YEAR','MONTH','DAY'].includes(n)){need(a,1);let s=Math.floor(num(a[0]));if(s<61||s>2958465)throw E('#NUM!');let d=new Date(Date.UTC(1899,11,30)+s*864e5);return n==='YEAR'?d.getUTCFullYear():n==='MONTH'?d.getUTCMonth()+1:d.getUTCDate()}
throw E('#NAME?')};
