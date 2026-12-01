import{mkdirSync as Y,readdirSync as J,readFileSync as G,writeFileSync as W}from'node:fs';
const{MAKEFUN_INPUT_DIR:I='/input',MAKEFUN_OUTPUT_DIR:O='/output'}=process.env;
const A={e:'#NAME?'},B={e:'#VALUE!'},C={e:'#CIRC!'},D={e:'#DIV/0!'},R={e:'#REF!'},N={e:'#N/A'},U={e:'#NUM!'};
const isE=v=>v&&v.e,fl=Math.floor;
const EP=Date.UTC(1899,11,30);
const toN=v=>{
  if(typeof v!=='string')return typeof v==='number'?v:v===null?0:isE(v)?v:+v;
  const s=v.trim(),p=s.at(-1)==='%',n=+(p?s.slice(0,-1):s);
  return!s||isNaN(n)?B:p?n/100:n;
};
const toT=v=>typeof v==='string'?v:v===null?'':isE(v)?v:typeof v==='boolean'?v?'TRUE':'FALSE':`${+v.toPrecision(15)}`;
const toB=v=>typeof v==='boolean'?v:isE(v)?v:v===null?false:typeof v==='number'?v!==0:({TRUE:true,FALSE:false})[v.toUpperCase()]??B;
const nz=(v,o)=>v===null?({number:0,string:''}[typeof o]??false):v;
const ord=(a,b)=>{
  a=nz(a,b);b=nz(b,a);
  if(typeof a!==typeof b)return typeof a==='number'||typeof b==='boolean'?-1:1;
  if(typeof a==='string')a=a.toLowerCase(),b=b.toLowerCase();
  return a<b?-1:a>b?1:0;
};
const RX=/\s*(?:([\d.]+)|("[^"]*")|(\$?[A-Z]\$?[1-9]\d{0,2}(?::\$?[A-Z]\$?[1-9]\d{0,2})?)(?![A-Za-z0-9_.(])|([A-Za-z_][A-Za-z0-9_.]*)|(<>|<=|>=|[-+*/^&=<>%(),]))/g;
const rg=s=>{const[a,b]=s.replace(/\$/g,'').split(':').map(x=>[x.charCodeAt()-64,+x.slice(1)]);return b?['g',Math.min(a[0],b[0]),Math.min(a[1],b[1]),Math.max(a[0],b[0]),Math.max(a[1],b[1])]:['r',...a]};
const ps=s=>{
  const T=[],K=[];
  s.replace(RX,(m,a,b,c,d,e)=>T.push(a?['n',+a]:b?['s',b.slice(1,-1)]:c?rg(c):d?['w',d.toUpperCase()]:['o',e]));
  let p=0;
  const O=v=>T[p]&&T[p][0]==='o'&&T[p][1]===v;
  const P={'=':1,'<>':1,'<':1,'>':1,'<=':1,'>=':1,'&':2,'+':3,'-':3,'*':4,'/':4,'^':5};
  const ex=d=>{
    let a=un();
    while(p<T.length&&T[p][0]==='o'&&P[T[p][1]]>=d){a=['b',T[p][1],a,ex(P[T[p++][1]]+1)]}
    return a;
  };
  const pr=()=>{
    const t=T[p++];
    if('ns'.includes(t[0]))return['l',t[1]];
    if('rg'.includes(t[0])){K.push(t);return t}
    if(t[0]==='w'){
      if(O('(')){p++;const a=[];if(!O(')')){a.push(ex(1));while(O(','))p++,a.push(ex(1))}if(O(')'))p++;return['f',t[1],a]}
      if(t[1]==='TRUE'||t[1]==='FALSE')return['l',t[1]==='TRUE'];
      return['n',t[1]];
    }
    if(t[0]==='o'&&t[1]==='('){const v=ex(1);if(O(')'))p++;return v}
  };
  const un=()=>{
    if(O('-')||O('+'))return['u',T[p++][1],un()];
    let a=pr();
    while(O('%')){p++;a=['%',a]}
    return a;
  };
  return[ex(1),K];
};
for(const id of J(I)){
  Y(O+'/'+id,{recursive:true});
  const cells={},forms=[];
  for(const l of G(I+'/'+id+'/workbook.txt','utf8').split('\n').filter(l=>l)){
    const[a,s]=l.split('\t');
    const x={ref:a,c:a.charCodeAt()-64,r:+a.slice(1),f:s[0]==='='};
    if(x.f){[x.ast,x.keys]=ps(s.slice(1));forms.push(x)}
    else x.v=s[0]==="'"?s.slice(1):s==='TRUE'?true:s==='FALSE'?false:!isNaN(+s)&&s?+s:s;
    cells[x.r*32+x.c]=x;
  }
  const refs=k=>{
    const o=[];
    for(const n of k){
      if(n[0]==='r'){const g=cells[n[2]*32+n[1]];if(g&&g.f)o.push(g)}
      else for(const g of forms)if(g.c>=n[1]&&g.c<=n[3]&&g.r>=n[2]&&g.r<=n[4])o.push(g);
    }
    return o;
  };
  for(const x of forms){
    const sn=[x],st=refs(x.keys);
    while(st.length){
      const v=st.pop();
      if(v===x){x.circ=1;break}
      if(sn.includes(v))continue;
      sn.push(v);
      st.push(...refs(v.keys));
    }
  }
  const val=(c,r)=>{
    const x=cells[r*32+c];
    if(!x)return null;
    if(!x.f)return x.v;
    if(x.circ)return C;
    return x.v===undefined?x.v=ev(x.ast):x.v;
  };
  const rc=n=>n[0]==='g'?n:n[0]==='r'?['g',n[1],n[2],n[1],n[2]]:null;
  const cs=q=>{const o=[];for(let r=q[2];r<=q[4];r++)for(let c=q[1];c<=q[3];c++)o.push(val(c,r));return o};
  const wn=x=>{const v=toN(ev(x));return isE(v)?v:v|0},fi=x=>isFinite(x)?x:U;
  const lk=(v,l,t)=>{
    let f=-1;
    for(const[k,x]of l.entries()){
      if(x===null||isE(x)||typeof x!==typeof v)continue;
      const o=ord(x,v);
      if(!t){if(!o)return k}
      else if(t>0?o<=0:o>=0)f=k;
      else break;
    }
    return f;
  };
  const ag=(a,f,d)=>{
    const o=[];
    for(const x of a){const q=rc(x);for(const v of q?cs(q):[toN(ev(x))]){if(isE(v))return v;if(typeof v==='number')o.push(v)}}
    return o.length?f(o):d;
  };
  const F={
    SUM:a=>ag(a,x=>fi(x.reduce((s,v)=>s+v,0)),0),
    AVERAGE:a=>ag(a,x=>fi(x.reduce((s,v)=>s+v,0)/x.length),D),
    MIN:a=>ag(a,x=>x.reduce((m,v)=>v<m?v:m),0),
    MAX:a=>ag(a,x=>x.reduce((m,v)=>v>m?v:m),0),
    COUNT:a=>{let n=0;for(const x of a){const q=rc(x);for(const v of q?cs(q):[ev(x)])n+=typeof v==='number'||!q&&(typeof v==='boolean'||typeof v==='string'&&!isE(toN(v)))}return n},
    IF:a=>{const n=a.length;if(n-2>>>0>1)return B;const c=toB(ev(a[0]));if(isE(c))return c;return c?ev(a[1]):n===3?ev(a[2]):false},
    VLOOKUP:a=>{
      if(a.length-3>>>0>1)return B;
      const v=ev(a[0]);if(isE(v))return v;if(v===null)return N;
      const q=rc(a[1]);if(!q)return B;
      const c=wn(a[2]);if(isE(c))return c;
      const p=a.length===4?toB(ev(a[3])):true;if(isE(p))return p;
      if(c<1||c>q[3]-q[1]+1)return c<1?B:R;
      const k=lk(v,cs(['g',q[1],q[2],q[1],q[4]]),p?1:0);
      return k<0?N:val(q[1]+c-1,q[2]+k);
    },
    INDEX:a=>{
      if(a.length-2>>>0>1)return B;
      const q=rc(a[0]);if(!q)return B;
      let r=wn(a[1]),c=a.length===3?wn(a[2]):1;
      if(isE(r))return r;if(isE(c))return c;
      if(a.length!==3&&q[2]===q[4]){c=r;r=1}
      if(r<1||c<1)return B;
      if(r>q[4]-q[2]+1||c>q[3]-q[1]+1)return R;
      return val(q[1]+c-1,q[2]+r-1);
    },
    MATCH:a=>{
      if(a.length-2>>>0>1)return B;
      const v=ev(a[0]);if(isE(v))return v;if(v===null)return N;
      const q=rc(a[1]);if(!q)return B;
      let t=a.length===3?wn(a[2]):1;
      if(isE(t))return t;t=Math.sign(t);
      if(q[2]!==q[4]&&q[1]!==q[3])return N;
      const k=lk(v,cs(q),t);
      return k<0?N:k+1;
    },
    CONCAT:a=>{let s='',t;for(const x of a){const q=rc(x);for(const v of q?cs(q):[ev(x)])if(isE(t=toT(v)))return t;else s+=t}return s},
    LEFT:a=>sd(a,1),
    RIGHT:a=>sd(a,0),
    LEN:a=>a.length-1?B:(t=>isE(t)?t:t.length)(toT(ev(a[0]))),
    DATE:a=>{
      if(a.length-3)return B;
      const p=a.map(wn),e=p.find(isE);
      if(e)return e;
      if(p[0]-1900>>>0>8099)return U;
      const s=fl((Date.UTC(p[0],p[1]-1,p[2])-EP)/864e5);
      return s>=61&&s<=2958465?s:U;
    },
    YEAR:a=>pt(a,0),
    MONTH:a=>pt(a,1),
    DAY:a=>pt(a,2)
  };
  function sd(a,l){
    const L=a.length;
    if(L-1>>>0>1)return B;
    const t=toT(ev(a[0]));if(isE(t))return t;
    const n=L===2?wn(a[1]):1;if(isE(n))return n;
    if(n<0)return B;
    return l?t.slice(0,n):n===0?'':t.slice(-n);
  }
  function pt(a,k){
    if(a.length-1)return B;
    let n=toN(ev(a[0]));if(isE(n))return n;
    n=fl(n);
    if(n<61||n>2958465)return U;
    const d=new Date(EP+n*864e5);
    return[d.getUTCFullYear(),d.getUTCMonth()+1,d.getUTCDate()][k];
  }
  function bn(op,a,b){
    if(op==='&'){const s=toT(a),t=toT(b);return isE(s)?s:isE(t)?t:s+t}
    if('<=>'.includes(op[0])){
      if(isE(a))return a;
      if(isE(b))return b;
      const o=ord(a,b);
      return op==='='?o===0:op==='<>'?o!==0:op==='<'?o<0:op==='>'?o>0:op==='<='?o<=0:o>=0;
    }
    const x=toN(a);if(isE(x))return x;
    const y=toN(b);if(isE(y))return y;
    if(op==='^'){
      if(x===0)return y===0?U:y<0?D:0;
      const p=Math.pow(x,y);
      return isNaN(p)?U:fi(p);
    }
    if(op==='/')return y===0?D:fi(x/y);
    return fi(op==='+'?x+y:op==='-'?x-y:x*y);
  }
  function ev(n){
    switch(n[0]){
      case'l':return n[1];
      case'r':return val(n[1],n[2]);
      case'g':return B;
      case'n':return A;
      case'u':{const x=toN(ev(n[2]));return n[1]==='+'?ev(n[2]):isE(x)?x:x===0?0:-x}
      case'%':{const x=toN(ev(n[1]));return isE(x)?x:x/100}
      case'f':return F[n[1]]?F[n[1]](n[2]):A;
      case'b':return bn(n[1],ev(n[2]),ev(n[3]));
    }
  }
  const fm=v=>isE(v)?v.e:typeof v==='boolean'?v?'TRUE':'FALSE':typeof v==='string'?'"'+v+'"':''+v;
  W(O+'/'+id+'/values.txt',forms.map(x=>x.ref+'\t'+fm(val(x.c,x.r))+'\n').join(''));
}
