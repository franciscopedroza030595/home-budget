/***********************************************************************
 * HOME BUDGET — servidor de la Web App
 * La hoja calcula. Este archivo lee, escribe y corrige.
 ***********************************************************************/
/* ═════════════ quién puede usar la app ═════════════
   La barrera de verdad es el despliegue: "Ejecutar como: Usuario que accede a
   la aplicación web". Con esa opción el script corre con los permisos de quien
   abre el link, así que alguien sin acceso a la hoja no puede escribir aunque
   tenga la URL. La segunda barrera: solo entra quien sea dueño o EDITOR de la
   hoja. Para dar acceso a alguien, se le comparte la hoja como editor; para
   quitárselo, se le quita. No hay correos escritos en el código.
   EXTRA_OWNERS es opcional: correos que entran aunque no sean editores. */
const EXTRA_OWNERS = [];
let AUTH_ = null;
function guard_(){
  if(AUTH_) return AUTH_;
  let e='';
  try{ e=String(Session.getActiveUser().getEmail()||'').trim().toLowerCase(); }catch(err){ e=''; }
  if(!e) throw new Error(
    'No puedo identificar tu cuenta de Google, así que no dejo escribir nada. '+
    'En Apps Script entra a Implementar → Administrar implementaciones → ✏️ y cambia '+
    '"Ejecutar como" a "Usuario que accede a la aplicación web". Mientras esté en '+
    '"Yo", la app corre con la cuenta del dueño y cualquiera con el link puede escribir.');
  /* Revisar dueño y editores le pide la lista a Drive y cuesta ~1 s por llamada.
     Un acceso confirmado se recuerda 10 minutos; quitarle el acceso a alguien
     tarda como mucho eso en surtir efecto. Un rechazo nunca se recuerda. */
  const memo='acceso:'+e;
  try{ if(CacheService.getScriptCache().get(memo)){ AUTH_=e; return e; } }catch(err){}
  const ss=SpreadsheetApp.getActive();
  const ok=EXTRA_OWNERS.slice();
  try{ ok.push(ss.getOwner().getEmail()); }catch(err){}
  try{ ss.getEditors().forEach(function(u){ ok.push(u.getEmail()); }); }catch(err){}
  const lista=ok.map(function(x){ return String(x||'').trim().toLowerCase(); });
  if(lista.indexOf(e)<0)
    throw new Error('Esta app es privada. La cuenta '+e+' no tiene acceso. '+
      'Pídele al dueño de la hoja que te la comparta como editor.');
  AUTH_=e;
  try{ CacheService.getScriptCache().put(memo,'1',600); }catch(err){}
  return e;
}
/* Todo el código pasa por aquí para leer o escribir la hoja: es el único
   cuello de botella, así que basta con revisar el permiso en este punto. */
const SS = () => { guard_(); return MEMO_? memoSS_() : SpreadsheetApp.getActive(); };

/* ═════════════ lectura en bloque ═════════════
   Cada getRange().getValues() es un viaje al servicio de Sheets, y la hoja de
   movimientos trae ~2.400 filas con fórmulas: el tablero la leía 8 veces y
   hacía ~40 lecturas sueltas más (18-20 s). Mientras corre conMemo_(), cada
   hoja se lee UNA vez completa y las demás lecturas salen de esa copia.
   Cualquier escritura (set*, clear*, insert*…) pasa a la hoja real y borra la
   copia, para que nada lea un valor viejo. Lo que no sea una lectura simple
   se delega tal cual a la hoja real. */
let MEMO_=null;
function conMemo_(fn){
  if(MEMO_) return fn();
  MEMO_={ss:null, sh:{}, v:{}};
  try{ return fn(); } finally { MEMO_=null; }
}
function memoSS_(){
  const M=MEMO_; if(M.ss) return M.ss;
  const real=SpreadsheetApp.getActive();
  M.ss=new Proxy({},{get:function(_,k){
    if(k==='getSheetByName') return function(n){
      if(!(n in M.sh)){ const sh=real.getSheetByName(n); M.sh[n]=sh? memoSheet_(n,sh) : sh; }
      return M.sh[n];
    };
    return function(){ return real[k].apply(real,arguments); };
  }});
  return M.ss;
}
function escribe_(k){ return /^(set|clear|insert|delete|append|hide|show|sort|copy|move|merge|break|protect|auto|activate)/.test(String(k)); }
function memoSheet_(n,sh){
  const M=MEMO_;
  function datos(){
    if(!M.v[n]){
      const v=sh.getDataRange().getValues();
      /* hoja vacía: getDataRange devuelve A1 vacío */
      M.v[n]=(v.length===1 && v[0].every(function(x){return x==='';}))? [] : v;
    }
    return M.v[n];
  }
  function corte(r,c,nr,nc){
    const b=datos(), out=new Array(nr);
    for(let i=0;i<nr;i++){
      const fila=b[r-1+i], o=new Array(nc);
      for(let j=0;j<nc;j++){ const x=fila? fila[c-1+j] : undefined; o[j]=(x===undefined)? '' : x; }
      out[i]=o;
    }
    return out;
  }
  function rango(args){
    let r,c,nr=1,nc=1;
    if(args.length===1 && typeof args[0]==='string'){
      const m=args[0].match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/); if(!m) return null;
      const col=function(t){ let x=0; for(let i=0;i<t.length;i++) x=x*26+(t.charCodeAt(i)-64); return x; };
      r=Number(m[2]); c=col(m[1]);
      if(m[3]){ nr=Number(m[4])-r+1; nc=col(m[3])-c+1; }
    } else if(args.length>=2 && args.length<=4 && [].every.call(args,function(x){return typeof x==='number';})){
      r=args[0]; c=args[1]; nr=args.length>2? args[2] : 1; nc=args.length>3? args[3] : 1;
    } else return null;
    if(!(r>=1 && c>=1 && nr>=1 && nc>=1)) return null;
    return {r:r,c:c,nr:nr,nc:nc};
  }
  function delega(obj, k){
    return function(){
      const res=obj()[k].apply(obj(),arguments);
      if(escribe_(k)) M.v={};
      return res;
    };
  }
  return new Proxy({},{get:function(_,k){
    if(k==='getLastRow') return function(){ return datos().length; };
    if(k==='getName') return function(){ return n; };
    if(k==='getRange') return function(){
      const args=arguments, g=rango(args);
      let realR=null; const real=function(){ return realR||(realR=sh.getRange.apply(sh,args)); };
      if(!g) return real();
      return new Proxy({},{get:function(_,m){
        if(m==='getValues') return function(){ return corte(g.r,g.c,g.nr,g.nc); };
        if(m==='getValue')  return function(){ return corte(g.r,g.c,1,1)[0][0]; };
        return delega(real,m);
      }});
    };
    return delega(function(){ return sh; },k);
  }});
}
const S = { dash:'Dashboard', bud:'Budget', tx:'Transactions', set:'Settings',
            calc:'_calc', nw:'Net Worth', debt:'Debt', acc:'Accounts', goals:'Goals' };
const CAT0=23, CATN=70;
const ACC0=23, ACCN=46;
/* Cuentas 25 a 48: un segundo bloque al final de Settings, en las mismas columnas
   (I..T). Debajo del primero no hay espacio (siguen las tarjetas). Se crea solo
   cuando se llenan las primeras 24: ver ensureMasCuentas_. El índice i de una
   cuenta va de corrido: 0..23 en el primer bloque, 24..47 en el segundo. */
const ACCB=ACCN-ACC0+1, ACB0=221, ACBN=ACB0+ACCB-1, TITACB='Cuentas (continuación)';
const CRD0=53, CRDN=58;
const LN0=64,  LNN=71;
/* Inversiones: el bloque ya no vive pegado a la lista de periodos (ahí una fila
   insertada desalineaba todo). Vive solo, al final de Settings, con 25 cupos. */
const INVH=126, INV0=127, INVN=151;
/* Bienes: activos que NO son inversión (el carro). Viven al final de Settings,
   en columnas B..H, lejos de todo lo demás. Suman al patrimonio pero no al
   portafolio: una inversión es algo de lo que comprarías más; un carro no. */
const BIENH=158, BIEN0=159, BIENN=166;
const PPL0=79, PPLN=81;
const PER0=79, PERN=102;
const TX0=7;
// Transactions B..S = 2..19
const CC = { per:2, date:3, desc:4, cat:5, type:6, amt:7, cur:8, cop:9, acct:10, card:11,
             who:12, cuotas:13, rate:14, inst:15, out:16, notes:17, chk:18, flow:19,
             m0:20, m1:21, month:22 };
const TRF='↔ Transfer', PAY='💳 Card Payment';

/* Sello de versión: se muestra en la app para saber qué código está desplegado.
   Si la app no muestra este mismo texto, estás viendo una versión vieja. */
const BUILD='hb46 · aviso del mes anterior';

/* Sin addMetaTag. La excepción no la lanza la llamada sino el renderizado
   posterior, así que un try/catch no la puede atrapar: la única salida es
   no usar addMetaTag en absoluto. */
function doGet(){
  const t = HtmlService.createTemplateFromFile('Index');
  t.BUILD = BUILD;
  return t.evaluate()
    .setTitle('Home Budget')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function include(f){ return HtmlService.createHtmlOutputFile(f).getContent(); }
function col_(sh,a1){ return SS().getSheetByName(sh).getRange(a1).getValues().flat().filter(String); }
function num_(v){ return (typeof v==='number' && isFinite(v)) ? v : 0; }
/* Igual que num_ pero acepta también texto: "500000", "500.000", "$500,000". */
function nn_(v){
  if(typeof v==='number') return isFinite(v)?v:0;
  const s=String(v==null?'':v).replace(/[^0-9.,-]/g,'').replace(/\.(?=\d{3}\b)/g,'').replace(/,/g,'');
  const n=parseFloat(s);
  return isFinite(n)?n:0;
}
let TZ_=null;
function tz_(){ return TZ_||(TZ_=Session.getScriptTimeZone()); }
function fdate_(d){ return (d instanceof Date)? Utilities.formatDate(d,tz_(),'dd MMM') : ''; }
function iso_(d){ return (d instanceof Date)? Utilities.formatDate(d,tz_(),'yyyy-MM-dd') : ''; }
/* Un periodo SIEMPRE es texto 'YYYY-MM'.
   Google Sheets a veces convierte '2026-08' en una fecha al importar el archivo.
   per_() acepta las dos formas y devuelve siempre el texto. */
function per_(v){
  if (v instanceof Date && !isNaN(v.getTime())) return Utilities.formatDate(v,tz_(),'yyyy-MM');
  var s=String(v==null?'':v).trim();
  var m=s.match(/^(\d{4})[-\/](\d{1,2})/);
  if (m) return m[1]+'-'+('0'+m[2]).slice(-2);
  m=s.match(/^(\d{1,2})[-\/](\d{4})$/);
  if (m) return m[2]+'-'+('0'+m[1]).slice(-2);
  return s;
}
function pcol_(sh,a1){
  return SS().getSheetByName(sh).getRange(a1).getValues().flat()
    .map(per_).filter(function(x){ return /^\d{4}-\d{2}$/.test(x); });
}

/* ═════════════ listas ═════════════ */
function getBootstrap(){ return conMemo_(bootstrap_); }
/* Arranque de la app en UN solo viaje: configuración + tablero del mes activo. */
/* ── tabla de cuentas: siempre por estas funciones, porque puede tener dos bloques ── */
function accMas_(st){ return st.getLastRow()>=ACB0-2 && String(st.getRange(ACB0-2,9).getValue()).trim()===TITACB; }
function accTot_(st){ return accMas_(st)? 2*ACCB : ACCB; }
function accLee_(st,col,nc){
  const a=st.getRange(ACC0,col,ACCB,nc).getValues();
  return accMas_(st)? a.concat(st.getRange(ACB0,col,ACCB,nc).getValues()) : a;
}
function accPon_(st,col,v){
  st.getRange(ACC0,col,ACCB,v[0].length).setValues(v.slice(0,ACCB));
  if(v.length>ACCB) st.getRange(ACB0,col,v.length-ACCB,v[0].length).setValues(v.slice(ACCB));
}
function accFila_(st,i){
  const n=Number(i);
  if(!(n>=0 && n<accTot_(st) && n===Math.floor(n))) throw new Error('Fila de cuenta inválida.');
  return n<ACCB? ACC0+n : ACB0+n-ACCB;
}
function monedaCuenta_(st,name){
  const r=accLee_(st,9,2).filter(function(x){ return String(x[0]).trim()===String(name||'').trim() && x[0]; })[0];
  return r? (String(r[1]).trim()==='USD'?'USD':'COP') : '';
}
function getInicio(){
  return conMemo_(function(){ return {boot:bootstrap_(), dash:dashboard_(), build:BUILD}; });
}
function bootstrap_(){
  const ss=SS(), st=ss.getSheetByName(S.set);
  const cats=st.getRange(CAT0,2,CATN-CAT0+1,7).getValues().filter(r=>r[0])
    .map(r=>({name:r[0],type:r[1],group:String(r[5]||'').trim(),
              dia:(Number(r[6])>=1&&Number(r[6])<=31)?Math.round(Number(r[6])):null}));
  const shr=shareMap_(st);
  const accs=accLee_(st,9,11).filter(r=>r[0])   // I..S
    .map(r=>({name:r[0],cur:r[1]||'COP',savings:(String(r[3]).trim()==='Sí'),
              ajeno:(String(r[6]).trim()==='Sí'), arch:(String(r[7]).trim()==='Sí'),
              kind:(String(r[8]).trim()==='Bolsillo')?'Bolsillo':'Cuenta',
              parent:String(r[9]||'').trim(), line:String(r[10]||'').trim()}));
  /* Las cuentas que ya no se usan siguen disponibles (a veces hay que corregir
     un movimiento viejo), pero se van al final de la lista. */
  accs.sort((a,b)=>(a.arch?1:0)-(b.arch?1:0));
  return {
    periods:  pcol_(S.set,`D${PER0}:D${PERN}`),
    accounts: accs,
    cards:    col_(S.set,`I${CRD0}:I${CRDN}`),
    people:   col_(S.set,`B${PPL0}:B${PPLN}`),
    categories: cats,
    incomeCats: cats.filter(c=>c.type==='Income').map(c=>c.name),
    extraCats:  cats.filter(c=>c.type==='Extra').map(c=>c.name),
    /* Ahorrar es apartar plata líquida. Comprar una inversión es otra cosa y va
       por el formulario de gasto con su categoría de Inversión: la plata sale de
       la cuenta y pasa a valer por cantidad x precio en el bloque de inversiones. */
    saveCats:   cats.filter(c=>c.type==='Savings').map(c=>c.name),
    saveAccts:  accs.filter(a=>a.savings&&!a.arch&&!a.ajeno).map(a=>a.name),
    /* Ahorrar no es gastar: las líneas de ahorro solo se usan desde Ahorrar. */
    spendCats:  cats.filter(c=>c.type!=='Income'&&c.type!=='Transfer'&&c.type!=='Extra'&&c.type!=='Savings').map(c=>c.name),
    shares:   shr,
    active:   per_(ss.getSheetByName(S.dash).getRange('E8').getValue()),
    rate:     num_(st.getRange('C9').getValue()),
    loans:    getDebtConfig_().loans
  };
}

/* Reembolsos: filas de gasto con monto negativo. Alguien devolvió plata de un gasto
   que ya se registró completo. Netean contra su categoría, que es lo correcto, pero
   así quedan visibles en vez de desaparecer dentro del neto. */
function refunds_(p){
  const sh=SS().getSheetByName(S.tx), last=sh.getLastRow(), out={};
  if(last<TX0) return out;
  const v=sh.getRange(TX0,2,last-TX0+1,8).getValues();
  for(let i=0;i<v.length;i++){
    const r=v[i], cop=num_(r[7]), t=r[4];
    if(cop>=0) continue;
    if(per_(r[0])!==p) continue;
    if(t==='Income'||t==='Transfer'||!t) continue;
    const c=String(r[3]||''); if(!c) continue;
    out[c]=(out[c]||0)+cop;
  }
  return out;
}

/* Pesos por dólar de cada movimiento. v = filas de Transactions desde la columna B.
     · las dos patas en monedas distintas (dólares a pesos o al revés): la tasa real,
       pesos de una pata / dólares de la otra. Sale igual en las dos filas.
     · cualquier otra fila en dólares: la tasa con la que quedó guardada.
   Devuelve una función: índice de la fila -> tasa, o 0 si no hay dólares. */
function tasas_(v){
  const g={}, tk=function(r){ return (String(r[15]||'').match(/#TRF\d+/)||[])[0]; };
  v.forEach(function(r){ const t=tk(r); if(t) (g[t]=g[t]||[]).push(r); });
  return function(i){
    const r=v[i], par=g[tk(r)]||[];
    if(par.length===2){
      const us=par.filter(function(x){return x[6]==='USD';})[0], co=par.filter(function(x){return x[6]!=='USD';})[0];
      if(us && co && num_(us[5])) return Math.abs(num_(co[5])/num_(us[5]));
    }
    return (r[6]==='USD' && num_(r[5])) ? Math.abs(num_(r[7])/num_(r[5])) : 0;
  };
}
/* Un traslado mueve plata entre cuentas propias: siempre tiene DOS patas y la suma
   en pesos debe dar ~0. Si no da, o falta una pata o sobra una fila.
   No adivino cuál: emparejar por monto y fecha produce parejas falsas —
   justo el error que este chequeo existe para atrapar. Reporto el número y la lista. */
function transferCheck_(p){
  const sh=SS().getSheetByName(S.tx), last=sh.getLastRow();
  if(last<TX0) return {gap:0,rows:[]};
  const v=sh.getRange(TX0,2,last-TX0+1,18).getValues();
  /* Las dos patas de un movimiento de la app comparten un código #TRF en las
     notas. Una pareja completa no se revisa por suma cuando por diseño no
     tiene que dar cero:
       · pago de tarjeta: una pata es de la tarjeta
       · ahorro con presupuesto: una pata es de categoría Ahorro, no traslado
       · dólares a pesos: cada pata va a su tasa real; la diferencia es la tasa, no un faltante */
  const grupos={};
  for(let i=0;i<v.length;i++){
    const m=String(v[i][15]||'').match(/#TRF\d+/);
    if(m) (grupos[m[0]]=grupos[m[0]]||[]).push(v[i]);
  }
  function parejaValida(tok){
    const g=grupos[tok]; if(!g || g.length!==2) return false;
    if(g[0][9] || g[1][9]) return true;
    if(g[0][4]!=='Transfer' || g[1][4]!=='Transfer') return true;
    return String(g[0][6]||'COP')!==String(g[1][6]||'COP');
  }
  let gap=0; const rows=[], fx=tasas_(v);
  for(let i=0;i<v.length;i++){
    const r=v[i];
    if(r[4]!=='Transfer') continue;
    if(per_(r[0])!==p) continue;
    if(r[9]) continue;                                    // pata de la tarjeta
    if(String(r[15]||'').indexOf('Bolsillo virtual')>=0) continue;  // pata de entrada del ahorro
    const tok=(String(r[15]||'').match(/#TRF\d+/)||[])[0];
    if(tok && parejaValida(tok)) continue;
    const cop=num_(r[7]); gap+=cop;
    rows.push({row:TX0+i,date:fdate_(r[1]),desc:r[2],cop:cop,account:r[8],amount:num_(r[5]),cur:r[6],fx:fx(i)});
  }
  rows.sort(function(a,b){ return Math.abs(b.cop)-Math.abs(a.cop); });
  return {gap:gap, rows:rows};
}

/* Gastos deliberadamente FUERA del presupuesto: se pagaron con ahorro, no con
   el ingreso del mes. Se registran para la trazabilidad —la plata salió de una
   cuenta real y el patrimonio bajó— pero no compiten con ninguna categoría. */
function extras_(p){
  const sh=SS().getSheetByName(S.tx), last=sh.getLastRow();
  const out={items:[],total:0};
  if(last<TX0) return out;
  const v=sh.getRange(TX0,2,last-TX0+1,18).getValues(), fx=tasas_(v);
  for(let i=v.length-1;i>=0;i--){
    const r=v[i];
    if(r[4]!=='Extra') continue;
    if(per_(r[0])!==p) continue;
    out.items.push({row:TX0+i,date:fdate_(r[1]),desc:r[2],cat:r[3],
      cop:nn_(r[7]),account:r[8],card:r[9],who:r[10],amount:num_(r[5]),cur:r[6],fx:fx(i)});
    out.total+=nn_(r[7]);
  }
  return out;
}
/* Deja creada al menos una categoría de tipo Extra. */
function ensureExtra_(ss){
  ss=ss||SS();
  const st=ss.getSheetByName(S.set), N=CATN-CAT0+1;
  const v=st.getRange(CAT0,2,N,2).getValues();
  for(let i=0;i<N;i++) if(v[i][0]&&String(v[i][1]).trim()==='Extra') return [];
  for(let i=0;i<N;i++) if(!v[i][0]){
    st.getRange(CAT0+i,2).setValue('🏷 Gasto con ahorros');
    st.getRange(CAT0+i,3).setValue('Extra');
    st.getRange(CAT0+i,4).setValue(0);
    SpreadsheetApp.flush();
    return ['Categoría "🏷 Gasto con ahorros" creada (tipo Extra, fuera del presupuesto).'];
  }
  return ['No hay filas libres en Settings para crear la categoría de gastos con ahorros.'];
}
/** Gasto que NO toca el presupuesto: sale del ahorro y solo queda el rastro.
 *  Puede pagarse directo desde una cuenta o con tarjeta de crédito (para ganar
 *  puntos o seguros). Con tarjeta, la compra suma a la deuda de la tarjeta y
 *  después se paga con un Pago de tarjeta que sale de la cuenta de ahorro:
 *  ese pago es un traslado, así que tampoco toca el presupuesto. */
function addOutOfBudget(t){
  ensureExtra_();
  if(!t.category) throw new Error('Escoge una categoría de tipo Extra.');
  if(!t.account && !t.card) throw new Error('¿Con qué se pagó? Escoge una cuenta o una tarjeta.');
  const conTarjeta=!!t.card;
  return addTransaction(Object.assign({},t,{account:conTarjeta?'':t.account, card:conTarjeta?t.card:'',
    cuotas:1, rate:0,
    notes:((t.notes?t.notes+' · ':'')+(conTarjeta
      ? 'Fuera de presupuesto: con tarjeta, se paga con ahorros'
      : 'Fuera de presupuesto: pagado con ahorros'))}));
}

/* Deuda de tarjeta que ya está cubierta por el ahorro, por tarjeta.
   Un gasto con ahorros pagado con tarjeta suma a la deuda de la tarjeta, pero
   esa plata no sale de lo gastable: sale del ahorro cuando se paga la tarjeta
   desde una cuenta de ahorro. Sin esto, el Disponible real la restaba dos veces:
   una al apartar el ahorro y otra como deuda de tarjeta.
     cubierto = gastos con ahorros hechos con la tarjeta
              − pagos a esa tarjeta que salieron de una cuenta de ahorro
   Nunca negativo. El tope contra el saldo de la tarjeta lo aplica quien lo usa.
   Si la deuda de la tarjeta llega a cero (menos de $1.000), lo cubierto vuelve a
   cero: ya se pagó todo, también la parte del ahorro, venga de donde venga la
   plata. Y cuando el corte cerrado queda saldado (su RESERVAR en cero en la
   hoja Debt), los gastos con ahorros con fecha hasta ese corte también quedan
   pagados: solo siguen cubiertos los hechos después del corte. Sin esto, un sobrante quedaba guardado y se descontaba de compras
   nuevas, inflando el Disponible. El saldo se sigue igual que en la hoja Debt:
   saldo del extracto + movimientos con fecha posterior a la de ese extracto. */
/* sin = cuenta que se trata como si ya no fuera ahorro
   hasta = ver cómo estaba al cerrar ese periodo: un pago hecho después con el ahorro
   no puede volver peor un mes que ya cerró. */
function savingsCardCover_(sin,hasta){
  const ss=SS(), sh=ss.getSheetByName(S.tx), last=sh.getLastRow(), out={};
  if(last<TX0) return out;
  const st=ss.getSheetByName(S.set);
  const ahorro={};
  accLee_(st,9,8).forEach(function(r){
    if(r[0] && String(r[3]).trim()==='Sí' && String(r[6]).trim()!=='Sí' && String(r[0]).trim()!==sin) ahorro[String(r[0]).trim()]=1;
  });
  const DIA=86400000, VENTANA=7*DIA, CERO=1000;
  const ancla={};
  st.getRange(CRD0,9,CRDN-CRD0+1,4).getValues().forEach(function(r){   // I..L
    const n=String(r[0]).trim();
    if(n) ancla[n]={saldo:nn_(r[2]), t:(r[3] instanceof Date)? r[3].getTime() : null};
  });
  const v=sh.getRange(TX0,2,last-TX0+1,16).getValues()      // B..Q
    .filter(function(r){ return !hasta || per_(r[0])<=hasta; });
  /* De dónde salió la plata: la cuenta de la otra parte del movimiento (las dos
     comparten el código #TRF). La nota guarda el nombre que la cuenta tenía ese
     día, que deja de servir si se renombra: solo se usa si no hay pareja. */
  const pares={}, tk=function(r){ return (String(r[15]||'').match(/#TRF\d+/)||[])[0]; };
  v.forEach(function(r){ const t=tk(r); if(t) (pares[t]=pares[t]||[]).push(r); });
  const desde=function(r){
    const otra=(pares[tk(r)]||[]).filter(function(x){ return x!==r && String(x[8]||'').trim(); });
    if(otra.length===1) return String(otra[0][8]).trim();
    const m=String(r[15]||'').match(/desde (.+)$/); return m?m[1].trim():''; };
  /* Plata que llegó del ahorro a una cuenta normal (p. ej. dólares del ahorro
     cambiados a pesos para pagar la tarjeta). Queda disponible 7 días para
     reconocer un pago de tarjeta hecho desde esa cuenta como pagado con ahorro. */
  const bolsa={};
  const pagos=[];
  for(let i=0;i<v.length;i++){
    const r=v[i], cop=nn_(r[7]), card=String(r[9]||'').trim(), acc=String(r[8]||'').trim();
    const t=(r[1] instanceof Date)?r[1].getTime():0;
    if(card && r[4]==='Extra'){
      pagos.push({card:card, extra:cop, cop:cop, t:t, orden:0}); continue;
    }
    if(card && String(r[3]).trim()===PAY && cop<0){
      pagos.push({card:card, amt:-cop, cop:cop, from:desde(r), t:t, orden:1}); continue;
    }
    if(card){ pagos.push({card:card, cop:cop, t:t, orden:0}); continue; }   // compra normal: solo mueve el saldo
    if(!card && r[4]==='Transfer' && cop>0 && acc && !ahorro[acc] && ahorro[desde(r)]){
      (bolsa[acc]=bolsa[acc]||[]).push({t:(r[1] instanceof Date)?r[1].getTime():0, left:cop});
    }
  }
  /* En orden de fecha: un pago anterior a la compra no puede cubrirla.
     El mismo día, primero la compra y después el pago. */
  pagos.sort(function(a,b){ return (a.t-b.t)||(a.orden-b.orden); });
  const saldo={}, puesta={};
  function anclar(card){                              // arranca el saldo en el extracto
    const a=ancla[card]; puesta[card]=true;
    if(!a || a.t===null) return;
    saldo[card]=a.saldo;
    if(saldo[card]<=CERO) out[card]=0;
  }
  function mover(pg){                                 // saldo de la tarjeta como en Debt
    const a=ancla[pg.card];
    if(!a || a.t===null || pg.t<=a.t) return;
    if(!puesta[pg.card]) anclar(pg.card);
    saldo[pg.card]+=pg.cop;
  }
  pagos.forEach(function(pg){
    mover(pg);
    if(pg.extra!==undefined){ out[pg.card]=Math.max(0,(out[pg.card]||0)+pg.extra); }
    else if(pg.amt!==undefined && out[pg.card]>0) cubrir(pg);
    if(saldo[pg.card]!==undefined && saldo[pg.card]<=CERO) out[pg.card]=0;   // tarjeta saldada
  });
  Object.keys(ancla).forEach(function(c){ if(!puesta[c]) anclar(c); });  // extracto sin movimientos después
  /* Corte cerrado y saldado: lo facturado hasta esa fecha ya se pagó. */
  const hoy=new Date();
  if(!hasta) cortes_().forEach(function(c){
    const card=String(c.name).trim(), corte=c.cutD, reserva=c.reserve;
    if(!card || !(out[card]>0) || !(corte instanceof Date) || corte>hoy || reserva>CERO) return;
    const tc=corte.getTime();
    const despues=pagos.filter(function(pg){ return pg.card===card && pg.extra!==undefined && pg.t>tc; })
      .reduce(function(a,pg){ return a+pg.extra; },0);
    out[card]=Math.min(out[card], Math.max(0,despues));
  });
  function cubrir(pg){
    const falta=Math.min(pg.amt, out[pg.card]);       // lo que este pago puede cubrir
    let cubierto=0;
    if(ahorro[pg.from]) cubierto=falta;
    else (bolsa[pg.from]||[]).forEach(function(b){
      if(cubierto>=falta || b.left<=0) return;
      if(b.t>pg.t || pg.t-b.t>VENTANA) return;
      const usa=Math.min(b.left, falta-cubierto); b.left-=usa; cubierto+=usa;
    });
    out[pg.card]=Math.max(0,out[pg.card]-cubierto);
  }
  Object.keys(out).forEach(function(k){ out[k]=Math.max(0,out[k]); });
  return out;
}

/* Cortes de tarjeta (Debt B43:K48) con las cuotas en su sitio. La hoja estima el
   corte desde el saldo, y ese saldo trae completas las compras a cuotas registradas
   en la app: aquí se saca lo que cobran cortes posteriores. Si hay cifra del
   extracto para ese corte, manda el extracto.
     · reserve: lo que falta de este corte     · after: cuotas posteriores al próximo cobro */
function cortes_(){
  const ss=SS(), db=ss.getSheetByName(S.debt), st=ss.getSheetByName(S.set); if(!db) return [];
  const set={}, hoy=iso_(new Date());
  st.getRange(CRD0,9,CRDN-CRD0+1,9).getValues().forEach(function(r,i){   // I..Q
    const n=String(r[0]).trim(); if(n) set[n]={row:CRD0+i, stmt:num_(r[6]), stmtCut:iso_(r[8])};
  });
  const planes={}, sh=ss.getSheetByName(S.tx), last=sh.getLastRow();
  if(last>=TX0) sh.getRange(TX0,2,last-TX0+1,12).getValues().forEach(function(r){   // B..M
    const card=String(r[9]||'').trim(), n=Math.round(nn_(r[11])), cop=nn_(r[7]), f=iso_(r[1]);
    if(card && n>1 && cop>0 && f) (planes[card]=planes[card]||[]).push({f:f, n:n, cuota:cop/n});
  });
  const viejas={};
  st.getRange(108,2,12,11).getValues().forEach(function(r){              // compras heredadas
    const n=String(r[0]||'').trim(), cap=nn_(r[10]); if(n && cap>0) viejas[n]=(viejas[n]||0)+cap;
  });
  return db.getRange(43,2,CRDN-CRD0+1,10).getValues().filter(function(r){return r[0];}).map(function(r){
    const n=String(r[0]).trim(), k=set[n]||{row:0,stmt:0,stmtCut:''}, cut=iso_(r[1]);
    const paid=num_(r[8]), total=num_(r[4])+num_(r[6]), cerrado=!!cut && cut<=hoy;
    const real=k.stmt>0 && !!k.stmtCut && k.stmtCut>=cut;
    /* capital que falta cobrar después del corte que cae `mas` meses adelante */
    const resta=function(mas){
      if(!cut) return 0;
      const y=+cut.slice(0,4), m=+cut.slice(5,7), dia=+cut.slice(8,10), fin=dia===new Date(y,m,0).getDate();
      return (planes[n]||[]).reduce(function(a,q){
        const primero=(+q.f.slice(0,4))*12+(+q.f.slice(5,7))+((!fin && +q.f.slice(8,10)>dia)?1:0);
        return a+q.cuota*Math.max(0,Math.min(q.n, q.n-(y*12+m+mas-primero+1)));
      },0);
    };
    /* las compras hechas después del corte ya las descontó la hoja, completas */
    const nuevas=(planes[n]||[]).reduce(function(a,q){ return a+(q.f>cut? q.cuota*q.n : 0); },0);
    let reserve=num_(r[4]);
    if(cerrado && !real && reserve>0){
      reserve=Math.max(0, reserve-Math.max(0,resta(0)-nuevas));
      if(reserve<1) reserve=0;                                          // centavos de dividir en cuotas
    }
    return {name:r[0], cutD:r[1], dueD:r[2], days:num_(r[3]), reserve:reserve,
      source:real?'extracto':'estimado', current:Math.max(0,total-reserve), next:num_(r[7]),
      paid:paid, statement:reserve+paid, after:resta(cerrado?1:0)+(viejas[n]||0),
      cutIso:cut, dueIso:iso_(r[2]), row:k.row, stmt:k.stmt, stmtCut:k.stmtCut};
  });
}

/* Lo que se debe de cada tarjeta, partido por PERIODO y no por corte: una tarjeta que
   corta a mitad de mes junta en un solo corte gastos de dos meses, y para empezar el
   mes limpio hay que saber cuánto es de cada uno.
     · mes: el periodo en curso. En los últimos días del mes ya puede haber compras
       registradas con el periodo siguiente: desde la primera, ese es el mes en curso.
     · act: cargos de ese periodo (compras, cuota del mes, menos devoluciones)
     · later: cuotas de periodos posteriores */
function cardMonths_(){
  const ss=SS(), hoy=iso_(new Date()), sh=ss.getSheetByName(S.tx), last=sh.getLastRow();
  const ix=function(p){ return (+p.slice(0,4))*12+(+p.slice(5,7)); };
  const v=(last>=TX0)? sh.getRange(TX0,2,last-TX0+1,21).getValues() : [], cargos=[];
  let mes=ix(hoy);
  v.forEach(function(r){                                                  // B..V
    const card=String(r[9]||'').trim(), cop=nn_(r[7]), p=per_(r[0]);
    if(!card || !cop || r[4]==='Transfer' || !/^\d{4}-\d{2}$/.test(p)) return;
    const n=Math.round(nn_(r[11])), m0=nn_(r[18]), m1=nn_(r[19]), plazo=n>1 && cop>0 && m0 && m1;
    cargos.push({card:card, cop:cop, n:plazo?n:1, m0:plazo?m0:ix(p), m1:plazo?m1:ix(p)});
    if(+hoy.slice(8,10)>=20 && ix(p)===ix(hoy)+1) mes=ix(hoy)+1;
  });
  const out={mes:Math.floor((mes-1)/12)+'-'+('0'+((mes-1)%12+1)).slice(-2), cards:{}};
  const de=function(c){ return out.cards[c]=out.cards[c]||{act:0,later:0}; };
  cargos.forEach(function(c){
    const q=de(c.card), cuota=c.cop/c.n;
    if(c.n===1){ if(c.m0>=mes) q.act+=c.cop; return; }
    if(mes>=c.m0 && mes<=c.m1) q.act+=cuota;
    q.later+=cuota*(mes<c.m0? c.n : Math.max(0,Math.min(c.n,c.m1-mes)));
  });
  ss.getSheetByName(S.set).getRange(108,2,12,11).getValues().forEach(function(r){   // heredadas
    const n=String(r[0]||'').trim(), cap=nn_(r[10]); if(n && cap>0) de(n).later+=cap;
  });
  return out;
}

/* Capital de compras a cuotas que se cobra en MESES SIGUIENTES, por tarjeta.
   La deuda de la tarjeta incluye la compra completa desde el primer día, pero
   este mes el banco solo cobra la cuota. Las cuotas siguientes las paga el
   ingreso de esos meses (el presupuesto ya carga una cuota cada mes), así que
   el Disponible real de hoy no debe restarlas.
     · compras registradas en la app: valor / cuotas × cuotas que caen después de este mes
     · compras heredadas del extracto: su "Capital pendiente" (Settings L108:L119)
   Con periodo p se cuenta desde ESE mes y no desde hoy: así un mes cerrado no cambia
   cuando pasa el tiempo. Lo comprado en periodos posteriores ya lo saca laterPeriodAdj_. */
function futureInstByCard_(p){
  const ss=SS(), out={}, hoy=new Date();
  p=/^\d{4}-\d{2}$/.test(per_(p))? per_(p) : '';
  const idx=p? (+p.slice(0,4))*12+(+p.slice(5,7)) : hoy.getFullYear()*12+(hoy.getMonth()+1);   // mismo índice que Transactions T y U
  const sh=ss.getSheetByName(S.tx), last=sh.getLastRow();
  if(last>=TX0){
    const v=sh.getRange(TX0,2,last-TX0+1,21).getValues();     // B..V
    for(let i=0;i<v.length;i++){
      const r=v[i], card=String(r[9]||'').trim(), n=Math.round(nn_(r[11]));
      if(!card || n<=1 || (p && per_(r[0])>p)) continue;
      const cop=nn_(r[7]), m0=nn_(r[18]), m1=nn_(r[19]);
      if(cop<=0 || !m0 || !m1) continue;
      const despues=(idx<m0)? n : Math.max(0, Math.min(n, m1-idx));
      if(despues) out[card]=(out[card]||0)+cop/n*despues;
    }
  }
  ss.getSheetByName(S.set).getRange(108,2,12,11).getValues().forEach(function(r){   // B..L
    const card=String(r[0]||'').trim(), cap=nn_(r[10]);
    if(card && cap>0) out[card]=(out[card]||0)+cap;
  });
  return out;
}

/* Movimientos de PERIODOS POSTERIORES al que se está viendo.
   Un salario de noviembre que llega en octubre sube las cuentas desde ya, pero
   al revisar octubre el Disponible real debe verse como si no hubiera llegado:
   esa plata es del mes siguiente. Lo mismo para compras con tarjeta de un
   periodo posterior. Devuelve cuánto restar de lo gastable y de cada tarjeta.
     · cuentas: solo las que cuentan como gastables (ni ahorro ni dinero ajeno)
     · tarjetas: solo movimientos posteriores a la fecha del saldo del extracto,
       que son los únicos que ya están sumados en el saldo de la tarjeta */
function laterPeriodAdj_(p){
  const ss=SS(), st=ss.getSheetByName(S.set), out={gast:0, cards:{}, n:0, items:[]};
  p=per_(p); if(!/^\d{4}-\d{2}$/.test(p)) return out;
  const sh=ss.getSheetByName(S.tx), last=sh.getLastRow(); if(last<TX0) return out;
  const cuentas={};
  accLee_(st,9,8).forEach(function(r){
    const n=String(r[0]).trim(); if(!n) return;
    cuentas[n]={ahorro:String(r[3]).trim()==='Sí', ajeno:String(r[6]).trim()==='Sí'};
  });
  const ancla={};
  st.getRange(CRD0,9,CRDN-CRD0+1,4).getValues().forEach(function(r){
    const n=String(r[0]).trim(); if(n) ancla[n]=(r[3] instanceof Date)? r[3] : null;
  });
  const v=sh.getRange(TX0,2,last-TX0+1,10).getValues();       // B..K
  for(let i=0;i<v.length;i++){
    const r=v[i], per=per_(r[0]);
    if(!/^\d{4}-\d{2}$/.test(per) || per<=p) continue;
    const tipo=r[4], cop=nn_(r[7]); if(!cop) continue;
    const acc=String(r[8]||'').trim(), card=String(r[9]||'').trim();
    let toca=false;
    if(acc && cuentas[acc] && !cuentas[acc].ahorro && !cuentas[acc].ajeno){
      out.gast+=(tipo==='Income'||tipo==='Transfer')? cop : -cop; toca=true;
    }
    if(card && ancla[card] && (r[1] instanceof Date) && r[1]>ancla[card]){
      out.cards[card]=(out.cards[card]||0)+cop; toca=true;
    }
    if(toca){ out.n++; if(out.items.length<5) out.items.push({desc:String(r[2]||''), period:per, cop:cop}); }
  }
  return out;
}

function mesPrevio_(p){
  const m=String(per_(p)).match(/^(\d{4})-(\d{2})$/); if(!m) return '';
  const k=(+m[1])*12+(+m[2])-2; return Math.floor(k/12)+'-'+('0'+(k%12+1)).slice(-2);
}
/* Plata que en el periodo p salió del ahorro hacia una cuenta normal o a pagar una
   tarjeta. Es la que tapa el hueco que dejó el mes anterior. */
function ahorroTraido_(p){
  const ss=SS(), sh=ss.getSheetByName(S.tx), last=sh.getLastRow(); if(last<TX0) return 0;
  const aho={}, normal={};
  accLee_(ss.getSheetByName(S.set),9,8).forEach(function(r){
    const n=String(r[0]).trim(); if(!n || String(r[6]).trim()==='Sí') return;
    (String(r[3]).trim()==='Sí'? aho : normal)[n]=1;
  });
  const v=sh.getRange(TX0,2,last-TX0+1,16).getValues(), pares={};           // B..Q
  const tk=function(r){ return (String(r[15]||'').match(/#TRF\d+/)||[])[0]; };
  v.forEach(function(r){ const t=tk(r); if(t) (pares[t]=pares[t]||[]).push(r); });
  return v.reduce(function(a,r){
    if(per_(r[0])!==p || r[4]!=='Transfer') return a;
    const cop=nn_(r[7]), acc=String(r[8]||'').trim(), card=String(r[9]||'').trim();
    if(!((cop>0 && normal[acc]) || (cop<0 && card && String(r[3]).trim()===PAY))) return a;
    const de=(pares[tk(r)]||[]).some(function(x){ return x!==r && aho[String(x[8]||'').trim()]; });
    return de? a+Math.abs(cop) : a;
  },0);
}

/* Menú: desglose del Disponible real para revisar de dónde sale cada número. */
function revisarDisponible(){
  const d=getDashboard();
  const L=[], m=function(x){ return money_(x); };
  const adj=d.laterPeriods||{gast:0,cards:{},n:0};
  const gast=(d.cashAccounts||0)-(d.savingsAccounts||0);
  L.push('Periodo activo: '+d.period);
  L.push('Gastable hoy (cuentas − ahorro): '+m(gast));
  if(adj.n) L.push('  − movimientos de periodos posteriores: '+m(adj.gast)+' ('+adj.n+' movimiento'+(adj.n===1?'':'s')+')');
  L.push('');
  let tot=0;
  (d.cards||[]).forEach(function(c){
    const post=adj.cards[String(c.name).trim()]||0;
    const bal=c.balance-post, cub=Math.min(Math.max(0,bal),c.savMes||0), cuo=Math.min(Math.max(0,bal-cub),c.laterMes||0), queda=bal-cub-cuo;
    tot+=queda;
    L.push(c.name+': saldo '+m(c.balance)+
      (post?(' · periodos posteriores '+m(post)):'')+
      ' · cubre el ahorro '+m(cub)+
      ' · cuotas de meses siguientes '+m(cuo)+
      ' → cuenta '+m(queda));
  });
  L.push('');
  L.push('Disponible real: '+m(gast-adj.gast-tot));
  const fut=futureInstByCard_(d.period);
  L.push('');
  L.push('Cuotas futuras detectadas (antes del tope por saldo): '+
    (Object.keys(fut).length? Object.keys(fut).map(function(k){return k+' '+m(fut[k]);}).join(' · ') : 'ninguna'));
  const msg=L.join('\n');
  try{ SpreadsheetApp.getUi().alert('Disponible real · '+BUILD, msg, SpreadsheetApp.getUi().ButtonSet.OK); }catch(e){}
  Logger.log(msg);
  return msg;
}

/* Compras a cuotas registradas en el ledger que todavía están corriendo.
   La tabla de "heredadas" solo tiene las que vienen de extractos viejos; estas
   son las que se registraron como movimiento con su número de cuotas. */
function instLedger_(p){
  const sh=SS().getSheetByName(S.tx), last=sh.getLastRow(), out=[];
  if(last<TX0) return out;
  const idx=(function(){ const m=String(p).match(/^(\d{4})-(\d{2})$/);
    return m? Number(m[1])*12+Number(m[2]) : 0; })();
  const v=sh.getRange(TX0,2,last-TX0+1,21).getValues();
  for(let i=v.length-1;i>=0;i--){
    const r=v[i], n=nn_(r[11]);
    if(n<=1) continue;
    const m0=nn_(r[18]), m1=nn_(r[19]);
    if(!m0) continue;
    if(idx && (idx<m0 || idx>m1)) continue;      // no cobra este mes
    out.push({row:TX0+i, desc:r[2], cat:r[3], card:r[9], total:nn_(r[7]),
      cuotas:n, done:Math.max(0,idx-m0), left:Math.max(0,m1-idx+1),
      monthly:nn_(r[20]), rate:nn_(r[12])});
  }
  return out;
}

/* ═════════════ tablero ═════════════ */
function getDashboard(period){
  const ss=SS(), dash=ss.getSheetByName(S.dash);
  if (period && per_(period)!==per_(dash.getRange('E8').getValue())){
    dash.getRange('E8').setNumberFormat('@');
    dash.getRange('E8').setValue(per_(period)); SpreadsheetApp.flush();
  }
  return conMemo_(function(){ return dashboard_(); });
}
/* Un renglón por mes para "El año" en Inicio. Sale de las mismas filas de _calc
   que el resumen, así que los dos siempre coinciden. Los meses sin movimientos
   propios no van: pueden traer solo cuotas futuras de compras ya hechas. */
function anual_(rows){
  return rows.filter(function(r){ return r[0] && num_(r[12])>0 && (num_(r[1])||num_(r[8])); })
    .map(function(r){ return {p:per_(r[0]), inc:num_(r[1]), ess:num_(r[2]), vari:num_(r[3]), debt:num_(r[4]),
      sav:num_(r[5]), inv:num_(r[6]), unc:num_(r[7]), out:num_(r[8]), net:num_(r[9])}; });
}
function dashboard_(){
  const ss=SS(), dash=ss.getSheetByName(S.dash);
  try{ ensureCuotaPagada_(ss); }catch(e){}      // sin permiso de edición se sigue mostrando
  const p=per_(dash.getRange('E8').getValue());
  const calc=ss.getSheetByName(S.calc);
  const m=calc.getRange('C40:C76').getValues().flat();
  const pil=calc.getRange('E64:F69').getValues();
  const rows=calc.getRange('B7:S30').getValues();
  const cur=rows.find(r=>per_(r[0])===p)||[];
  const db=ss.getSheetByName(S.debt);
  const strat=String(ss.getSheetByName(S.set).getRange('C13').getValue()||'Avalanche');
  const ordn=ss.getSheetByName(S.set).getRange(LN0,21,LNN-LN0+1,2).getValues();  // U,V
  const loans=db.getRange('B15:L22').getValues().map(function(r,i){
    return r[0]? {
      name:r[0],balance:num_(r[1]),ratePeriod:num_(r[2]),freq:r[3],rateMonth:num_(r[4]),
      apr:num_(r[5]),payPeriod:num_(r[6]),payMonth:num_(r[7]),insurance:num_(r[8]),
      commitment:num_(r[9]),months:num_(r[10]),
      order:num_(strat==='Avalanche'? ordn[i][0] : ordn[i][1])} : null;
  }).filter(Boolean);
  const esteMes=iso_(new Date()).slice(0,7), cubreEn=function(q){ return savingsCardCover_('',q&&q<esteMes?q:''); };
  const prev=mesPrevio_(p), cubre=savingsCardCover_(), futuras=futureInstByCard_();      // hoy: pestaña Tarjetas
  const cubreP=(p<esteMes)? cubreEn(p) : cubre, futP=futureInstByCard_(p);                // al cierre del mes que se ve: Disponible real
  const cubrePrev=cubreEn(prev), futPrev=futureInstByCard_(prev);                         // al cierre del mes anterior: aviso en Presupuesto
  const cards=db.getRange('B30:H35').getValues().filter(r=>r[0]).map(r=>({
    name:r[0],limit:num_(r[1]),balance:num_(r[2]),available:num_(r[3]),
    use:num_(r[4]),purchases:num_(r[5]),outstanding:num_(r[6]),
    /* parte de la deuda que se paga con el ahorro, nunca más que el saldo */
    fromSavings:Math.min(Math.max(0,num_(r[2])),cubre[String(r[0]).trim()]||0),
    /* cuotas de meses siguientes, nunca más que lo que queda de deuda */
    laterInst:Math.max(0,Math.min(Math.max(0,num_(r[2]))-Math.min(Math.max(0,num_(r[2])),cubre[String(r[0]).trim()]||0),
                                  futuras[String(r[0]).trim()]||0)),
    savMes:cubreP[String(r[0]).trim()]||0, laterMes:futP[String(r[0]).trim()]||0,
    savPrev:cubrePrev[String(r[0]).trim()]||0, laterPrev:futPrev[String(r[0]).trim()]||0}));                          // lo mismo, visto desde el mes anterior
  const inst=db.getRange('B79:L90').getValues().filter(r=>r[0]).map(r=>({
    card:r[0],desc:r[1],total:num_(r[2]),cuotas:num_(r[3]),left:num_(r[4]),
    principal:num_(r[5]),rate:num_(r[6]),apr:num_(r[7]),
    pending:num_(r[8]),interest:num_(r[9]),monthly:num_(r[10])}));
  const instByCard=db.getRange('B96:I98').getValues().filter(r=>r[0]).map(r=>({
    card:r[0],plans:num_(r[1]),pending:num_(r[2]),interest:num_(r[3]),
    monthlyOld:num_(r[4]),months:num_(r[5]),monthlyNew:num_(r[6]),monthly:num_(r[7])}));
  const meses=cardMonths_(), deben={}; cards.forEach(function(k){ deben[String(k.name).trim()]=Math.max(0,k.balance); });
  const cycles=cortes_().map(function(c){
    /* Los pagos tapan primero lo más viejo: lo que no es del mes en curso ni de
       cuotas futuras es lo que falta de los meses anteriores. Si el extracto de un
       corte de un mes anterior pide más que eso, manda el extracto. */
    const q=meses.cards[String(c.name).trim()]||{act:0,later:0}, t=deben[String(c.name).trim()]||0;
    const x0=Math.min(t,q.later), a0=Math.min(t-x0,Math.max(0,q.act));
    let ant=t-x0-a0; if(ant<1) ant=0;
    if(c.source==='extracto' && c.cutIso && c.cutIso.slice(0,7)<meses.mes) ant=Math.min(t,Math.max(ant,c.reserve));
    c.mes=meses.mes; c.mesAnt=ant; c.mesAct=Math.min(t-ant,a0); if(c.mesAct<1) c.mesAct=0;
    c.cerrado=!!c.cutIso && c.cutIso<=iso_(new Date());
    c.cut=fdate_(c.cutD); c.due=fdate_(c.dueD); delete c.cutD; delete c.dueD; return c;   // las fechas no viajan a la app
  });
  const shmap=shareMap_(ss.getSheetByName(S.set));
  const bud=ss.getSheetByName(S.bud).getRange('B9:K56').getValues()
    .filter(r=>r[0]&&r[1]!=='Transfer'&&r[1]!=='Income'&&r[1]!=='Extra')
    .map(r=>({cat:r[0],type:r[1],budget:nn_(r[2]),actual:nn_(r[3]),
              diff:nn_(r[4]),pct:nn_(r[5]),p1:nn_(r[7]),p2:nn_(r[8]),status:r[9],
              share:shmap[String(r[0]).trim()]}))
    .filter(r=>r.budget>0||r.actual>0).sort((a,b)=>b.actual-a.actual);
  const rec=getRecent(p,0,10,'');
  return {
    period:p,
    income:num_(cur[1]),essential:num_(cur[2]),variable:num_(cur[3]),debt:num_(cur[4]),
    savings:num_(cur[5])+num_(cur[6]),uncat:num_(cur[7]),outflow:num_(cur[8]),
    cash:num_(cur[9]),rate:num_(cur[10]),
    score:num_(m[30]),label:m[31],weakest:m[32],
    /* Cada pilar viaja con el umbral que da puntaje completo y con el valor
       de hoy. Los umbrales viven junto a las fórmulas de _calc, no repartidos
       entre la hoja y la app: un número sin su regla no se puede interpretar. */
    pillars:(function(){
      const meta=num_(ss.getSheetByName(S.set).getRange('C10').getValue())||6;
      const f=function(x,d){ return (Math.round(x*Math.pow(10,d))/Math.pow(10,d))
        .toLocaleString('es-CO',{minimumFractionDigits:d,maximumFractionDigits:d}); };
      const p0=num_(pil[0][0]), p1=num_(pil[1][0]), p2=num_(pil[2][0]),
            p3=num_(pil[3][0]), p4=num_(pil[4][0]), p5=num_(pil[5][0]);
      return [
      {name:'Tasa de ahorro',pct:p0,max:25,
       meta:'puntaje completo ahorrando el 20% del ingreso',
       hoy:'hoy van '+f(p0*20,1)+'%'},
      {name:'Fondo de emergencia',pct:p1,max:20,
       meta:'puntaje completo con '+f(meta,0)+' meses de gastos guardados',
       hoy:'hoy hay '+f(p1*meta,1)+' meses'},
      {name:'Carga de deuda',pct:p2,max:20,
       meta:'completo si nada del ingreso se va en cuotas · cero al 36%',
       hoy:'hoy se van '+f((1-p2)*36,1)+'% del ingreso'},
      {name:'Disciplina',pct:p3,max:15,
       meta:'completo si ninguna categoría se pasa del presupuesto',
       hoy:'hoy se cumple el '+f(p3*100,0)+'%'},
      {name:'Reducción de deuda',pct:p4,max:10,
       meta:'completo al haber pagado el 10% de la deuda inicial',
       hoy:'hoy va '+f(p4*10,1)+'%'},
      {name:'Avance de metas',pct:p5,max:10,
       meta:'completo con las metas de ahorro al 100%',
       hoy:'hoy van '+f(p5*100,0)+'% en promedio'}];
    })(),
    action:{title:dash.getRange('B45').getValue(),body:dash.getRange('B46').getValue()},
    netWorth:num_(m[36]), cashAccounts:num_(m[33]), savingsAccounts:num_(m[34]),
    /* Se lee directo de Settings para no depender de la posición de una fila
       en _calc: agregar filas allá desalinearía todos los índices m[]. */
    assets:num_(ss.getSheetByName(S.set).getRange(BIENN+1,8).getValue()),
    investments:num_(m[35]),
    totalDebt:num_(m[11]),loanDebt:num_(m[10]),cardDebt:num_(m[9]),
    emergencyMonths:num_(m[8]),badRows:num_(m[20]),
    strategy:ss.getSheetByName(S.set).getRange('C13').getValue(),
    extra:num_(ss.getSheetByName(S.set).getRange('C12').getValue()),
    freeIn:num_(db.getRange('H8').getValue()),
    interestLeft:num_(db.getRange('K8').getValue()),
    commitment:num_(db.getRange('E8').getValue()),
    accounts:getAccounts(),
    loans:loans,cards:cards,cycles:cycles,budget:bud,
    instalments:inst, instByCard:instByCard,
    instVerdict:db.getRange('B101').getValue(),
    refunds:refunds_(p),
    extras:extras_(p),
    instLedger:instLedger_(p),
    transfers:transferCheck_(p),
    revisa:revisaCuentas_(),
    recent:rec.items,recentTotal:rec.total,recentMore:rec.more,
    laterPeriods:laterPeriodAdj_(p),
    prevClose:{period:prev, adj:laterPeriodAdj_(prev), cubierto:ahorroTraido_(p)},
    anual:anual_(rows)
  };
}

function getAccounts(){ return conMemo_(function(){ return getAccounts__(); }); }
function getAccounts__(){
  const ss=SS();
  ensureAjeno_(ss);
  const st=ss.getSheetByName(S.set), N=accTot_(st);
  const v=ss.getSheetByName(S.acc).getRange(12,2,N,12).getValues();
  /* La fila i de Accounts es la cuenta i de Settings (accFila_): ese índice es lo que
     la app manda de vuelta para editar o borrar sin buscar por nombre. */
  let fk=st.getRange(ACC0,11,ACCB,1).getFormulas();
  if(N>ACCB) fk=fk.concat(st.getRange(ACB0,11,ACCB,1).getFormulas());
  ensureBolsillos_(ss);
  const qs=accLee_(st,17,4);                 // Q tipo, R dentro de, S línea, T meta
  return v.map((r,i)=>({i:i,name:r[0],cur:r[1],opening:num_(r[2]),
    kind:(String(qs[i][0]).trim()==='Bolsillo')?'Bolsillo':'Cuenta',
    parent:String(qs[i][1]||'').trim(), line:String(qs[i][2]||'').trim(), goal:Number(qs[i][3])||0,
    moves:num_(r[3]),balance:num_(r[4]),cop:num_(r[5]),savings:(r[6]==='Sí'),
    ajeno:(String(r[10]).trim()==='Sí'),
    arch:(String(r[11]).trim()==='Sí'),
    autoOpen:!!(fk[i]&&fk[i][0]),
    real:(r[7]===''||r[7]===null)?null:num_(r[7]),
    diff:(r[8]===''||r[8]===null)?null:num_(r[8]),
    diffCop:(r[9]===''||r[9]===null)?null:num_(r[9])})).filter(r=>r.name);
}

/* ═════════════ cuentas: crear, editar, borrar ═════════════
   El dinero ajeno (plata de terceros que pasa por una cuenta propia) se marca
   con una bandera y deja de sumar al total del hogar y al ahorro. Sigue
   existiendo como cuenta: se le registran movimientos igual. */
function ensureAjeno_(ss){
  ss=ss||SS();
  const st=ss.getSheetByName(S.set), ah=ss.getSheetByName(S.acc), N=ACCN-ACC0+1;
  const hayAjeno=(String(st.getRange(ACC0-1,15).getValue()).trim()==='Dinero ajeno');
  const hayArch =(String(st.getRange(ACC0-1,16).getValue()).trim()==='Archivada');
  if(hayAjeno && hayArch) return [];
  const log=[];
  const dv=SpreadsheetApp.newDataValidation().requireValueInList(['Sí','No'],true)
    .setAllowInvalid(false).build();
  const nom=st.getRange(ACC0,9,N,1).getValues();
  function bandera(col,titulo,semilla){
    st.getRange(ACC0-1,col).setValue(titulo).setWrap(true);
    st.getRange(ACC0,col,N,1).setDataValidation(dv);
    const v=st.getRange(ACC0,col,N,1).getValues();
    for(let i=0;i<N;i++){
      if(!String(nom[i][0]).trim()){ v[i][0]=''; continue; }
      if(String(v[i][0]).trim()==='') v[i][0]=semilla[String(nom[i][0]).trim()]?'Sí':'No';
    }
    st.getRange(ACC0,col,N,1).setValues(v);
  }
  if(!hayAjeno) bandera(15,'Dinero ajeno',{});
  if(!hayArch)  bandera(16,'Archivada',{});

  if(ah){
    ah.getRange(11,12).setValue('Ajeno');
    ah.getRange(11,13).setValue('Archivada');
    const F=[], G=[];
    for(let i=0;i<24;i++){
      F.push(['=IF($B'+(12+i)+'="","",Settings!$O'+(ACC0+i)+')']);
      G.push(['=IF($B'+(12+i)+'="","",Settings!$P'+(ACC0+i)+')']);
    }
    ah.getRange(12,12,24,1).setFormulas(F);
    ah.getRange(12,13,24,1).setFormulas(G);
    /* El TOTAL deja de ser "todo lo que hay" y pasa a ser "lo que es del hogar". */
    ah.getRange(36,7).setFormula('=SUMIFS($G$12:$G$35,$L$12:$L$35,"No")');
    ah.getRange(37,2).setValue('Dinero ajeno (no suma)');
    ah.getRange(37,7).setFormula('=SUMIFS($G$12:$G$35,$L$12:$L$35,"Sí")');
  }
  const cal=ss.getSheetByName(S.calc);
  if(cal){
    const b=cal.getRange(1,2,cal.getLastRow(),1).getValues();
    for(let i=0;i<b.length;i++){
      if(String(b[i][0]).trim()==='Savings accounts (COP)'){
        cal.getRange(i+1,3).setFormula(
          '=SUMIFS(Accounts!$G$12:$G$35,Accounts!$H$12:$H$35,"Sí",Accounts!$L$12:$L$35,"No")');
        break;
      }
    }
  }
  log.push('Cuentas: "Dinero ajeno" en Settings O (no suma al hogar) y "Archivada" en P '+
           '(se esconde de la app pero sigue sumando y conserva su historial).');
  return log;
}
/* Bolsillos (hb21). Un bolsillo es una cuenta más en el registro, con dos datos
   extra en Settings: Q = Tipo (Cuenta o Bolsillo), R = en qué cuenta vive.
   S = la línea de ahorro del presupuesto ligada (solo si es ahorro): al ahorrar
   en esa línea la app propone esta cuenta o bolsillo como destino.
   Las cuentas que ya existían quedan como "Cuenta": no cambia ningún saldo. */
function ensureBolsillos_(ss){
  ss=ss||SS();
  const st=ss.getSheetByName(S.set), N=ACCN-ACC0+1;
  if(String(st.getRange(ACC0-1,17).getValue()).trim()==='Tipo') return [];
  st.getRange(ACC0-1,17,1,3).setValues([['Tipo','Bolsillo dentro de','Línea de ahorro']]).setWrap(true);
  st.getRange(ACC0,17,N,1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['Cuenta','Bolsillo'],true).setAllowInvalid(false).build());
  const nom=st.getRange(ACC0,9,N,1).getValues(), q=st.getRange(ACC0,17,N,1).getValues();
  for(let i=0;i<N;i++) q[i][0]=String(nom[i][0]).trim()?(String(q[i][0]).trim()||'Cuenta'):'';
  st.getRange(ACC0,17,N,1).setValues(q);
  return ['Cuentas: columnas Q (Cuenta o Bolsillo), R (en qué cuenta vive el bolsillo) y S (línea de ahorro ligada).'];
}
/* Valida tipo, cuenta madre y línea antes de escribir. Devuelve un aviso o ''. */
function validaBolsillo_(st,idx,v,name){
  const t=accLee_(st,9,11), N=t.length;
  const kind=(v.kind==='Bolsillo')?'Bolsillo':'Cuenta';
  let aviso='';
  if(kind==='Bolsillo'){
    const p=String(v.parent||'').trim();
    if(!p) throw new Error('Escoge en qué cuenta vive el bolsillo.');
    if(p===name) throw new Error('Un bolsillo no puede vivir dentro de sí mismo.');
    const j=t.findIndex(r=>String(r[0]).trim()===p);
    if(j<0) throw new Error('No encuentro la cuenta "'+p+'".');
    if(String(t[j][8]).trim()==='Bolsillo') throw new Error('"'+p+'" es un bolsillo. Un bolsillo vive dentro de una cuenta, no de otro bolsillo.');
    const viejo=(idx>=0)?String(t[idx][0]).trim():'';
    if(viejo){
      const hijos=t.filter((r,k)=>k!==idx&&String(r[8]).trim()==='Bolsillo'&&String(r[9]).trim()===viejo).length;
      if(hijos) throw new Error('"'+viejo+'" tiene '+hijos+' bolsillo'+(hijos===1?'':'s')+' adentro: no puede volverse bolsillo. Mueve esos bolsillos a otra cuenta primero.');
    }
  }
  const line=v.savings? String(v.line||'').trim() : '';
  if(line){
    const cats=st.getRange(CAT0,2,CATN-CAT0+1,2).getValues();
    if(!cats.some(c=>String(c[0]).trim()===line&&c[1]==='Savings'))
      throw new Error('"'+line+'" no es una línea de ahorro del presupuesto.');
    /* Una línea va a un solo destino: si ya estaba ligada a otra, se mueve. */
    for(let k=0;k<N;k++){
      if(k===idx||!String(t[k][0]).trim()) continue;
      if(String(t[k][10]).trim()===line){
        st.getRange(accFila_(st,k),19).clearContent();
        aviso='La línea '+line+' estaba ligada a '+String(t[k][0]).trim()+'; ahora va a '+name+'. ';
      }
    }
  }
  return aviso;
}
/* Más cuentas (hb41): pasa de 24 a 48 cupos sin mover nada de Settings.
     Settings  un segundo bloque I221:T244, con el mismo formato y listas del primero
     Accounts  24 filas nuevas antes del TOTAL: los totales y las fórmulas de otras
               hojas que miran esa tabla se estiran solos
     Goals y Transactions  se reescriben las fórmulas que miraban solo el primer bloque
   No cambia ningún saldo. Si se corta a la mitad, volver a correrla la termina: la
   marca (título en I219) se escribe de última. */
function ensureMasCuentas_(ss){
  ss=ss||SS();
  const st=ss.getSheetByName(S.set), ah=ss.getSheetByName(S.acc), tx=ss.getSheetByName(S.tx);
  if(accMas_(st)) return [];
  ensureAjeno_(ss); ensureBolsillos_(ss); ensureGoals_(ss);
  if(st.getMaxRows()<ACBN+2) st.insertRowsAfter(st.getMaxRows(), ACBN+2-st.getMaxRows());
  if(st.getRange(ACB0,9,ACCB,12).getValues().some(function(r){ return r.some(function(x){ return x!==''; }); }))
    throw new Error('Settings I'+ACB0+':T'+ACBN+' tiene datos y ahí van las cuentas nuevas. Mueve esos datos y vuelve a intentar.');
  const esTotal=function(r){ return String(ah.getRange(r,2).getValue()).trim()==='TOTAL'; };
  const T0=12+ACCB, n=2*ACCB, z=11+n, T=12+n;
  if(esTotal(T0)) ah.insertRowsAfter(T0-2,ACCB);               // dentro de la tabla: así se estiran los rangos
  else if(!esTotal(T)) throw new Error('No encuentro el TOTAL de la hoja Accounts en la fila '+T0+'. No amplío para no dañar los saldos.');
  const F=[], M=[];
  for(let i=0;i<n;i++){
    const r=12+i, s=i<ACCB? ACC0+i : ACB0+i-ACCB, si='=IF($B'+r+'="","",';
    F.push(['=IF(Settings!$I'+s+'="","",Settings!$I'+s+')', si+'Settings!$J'+s+')', si+'N(Settings!$K'+s+'))',
      si+'SUMIFS(TX_FLOW,TX_ACCOUNT,$B'+r+',TX_CUR,$C'+r+'))', si+'$D'+r+'+$E'+r+')',
      si+'$F'+r+'*IF($C'+r+'="USD",Settings!$C$9,1))', si+'Settings!$L'+s+')',
      si+'IF(Settings!$M'+s+'="","",Settings!$M'+s+'))', '=IF(OR($B'+r+'="",$I'+r+'=""),"",$F'+r+'-$I'+r+')',
      '=IF($J'+r+'="","",$J'+r+'*IF($C'+r+'="USD",Settings!$C$9,1))', si+'Settings!$O'+s+')', si+'Settings!$P'+s+')']);
    M.push([si+'Settings!$T'+s+')']);
  }
  ah.getRange(12,2,n,12).setFormulas(F);
  ah.getRange(11,14).setValue('Meta');
  ah.getRange(12,14,n,1).setFormulas(M);
  ah.getRange(T,7).setFormula('=SUMIFS($G$12:$G$'+z+',$L$12:$L$'+z+',"No")');
  ah.getRange(T,11).setFormula('=SUM(K12:K'+z+')');
  ah.getRange(T+1,7).setFormula('=SUMIFS($G$12:$G$'+z+',$L$12:$L$'+z+',"Sí")');
  const gf=metaF_(true); ss.getSheetByName(S.goals).getRange(GOAL0,4,gf.length,1).setFormulas(gf);
  const W=[], fin=Math.min(2406,tx.getMaxRows());
  for(let r=TX0;r<=fin;r++) W.push([fueraF_(r,true)]);
  tx.getRange(TX0,23,W.length,1).setFormulas(W);
  tx.getRange(TX0,CC.acct,tx.getMaxRows()-TX0+1,1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInRange(ah.getRange(12,2,n,1),true).setAllowInvalid(true).build());
  const b1=st.getRange(ACC0,9,ACCB,12), b2=st.getRange(ACB0,9,ACCB,12);
  b1.copyTo(b2,SpreadsheetApp.CopyPasteType.PASTE_FORMAT,false);
  b1.copyTo(b2,SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION,false);
  st.getRange(ACC0-1,9,1,12).copyTo(st.getRange(ACB0-1,9,1,12));
  SpreadsheetApp.flush();
  st.getRange(ACB0-2,9).setValue(TITACB);
  SpreadsheetApp.flush();
  return ['Cuentas: '+n+' cupos (Settings I'+ACC0+':T'+ACCN+' e I'+ACB0+':T'+ACBN+').'];
}
/* Transactions W: fuera del presupuesto si se marcó a mano o si la cuenta es de dinero ajeno. */
function fueraF_(r,mas){
  const z=11+2*ACCB;
  return '=IF($B'+r+'="","",IF(OR($X'+r+'="Sí",'+(mas
    ? 'COUNTIFS(Accounts!$B$12:$B$'+z+',$J'+r+',Accounts!$L$12:$L$'+z+',"Sí")>0'
    : 'IFERROR(VLOOKUP($J'+r+',Settings!$I$'+ACC0+':$P$'+ACCN+',7,FALSE),"No")="Sí"')+'),"Sí","No"))';
}
function accNames_(st){
  return accLee_(st,9,1).flat().map(x=>String(x).trim());
}
function escribirCuenta_(st,r,v,tocarSaldo){
  st.getRange(r,9 ).setValue(String(v.name||'').trim());
  st.getRange(r,10).setValue(v.cur==='USD'?'USD':'COP');
  st.getRange(r,12).setValue(v.savings?'Sí':'No');
  st.getRange(r,15).setValue(v.ajeno?'Sí':'No');
  st.getRange(r,16).setValue(v.arch?'Sí':'No');
  const bol=(v.kind==='Bolsillo');
  st.getRange(r,17,1,3).setValues([[bol?'Bolsillo':'Cuenta', bol?String(v.parent||'').trim():'',
    v.savings?String(v.line||'').trim():'']]);
  if(!v.savings||v.ajeno) st.getRange(r,20).setValue('');      // solo el ahorro propio va para una meta
  /* El saldo inicial de algunas cuentas es una fórmula (Pre-arranque, Puntos):
     escribir un número encima las rompería en silencio. */
  const auto=!!st.getRange(r,11).getFormula();
  if(tocarSaldo && (!auto || v.desligar)) st.getRange(r,11).setValue(Number(v.opening)||0);
}
function addAccount(v){
  const l=lock_();
  try{
    ensureAjeno_();
    const st=SS().getSheetByName(S.set), name=String(v.name||'').trim();
    if(!name) throw new Error('Ponle un nombre a la cuenta.');
    const nom=accNames_(st);
    if(nom.indexOf(name)>=0) throw new Error('Ya existe una cuenta llamada "'+name+'".');
    let i=nom.indexOf('');
    if(i<0 && !accMas_(st)){ ensureMasCuentas_(); i=ACCB; }
    if(i<0) throw new Error('No quedan cupos: la hoja tiene '+nom.length+' cuentas. Borra una que no uses.');
    ensureBolsillos_();
    const av=validaBolsillo_(st,-1,v,name);
    escribirCuenta_(st,accFila_(st,i),v,true);
    SpreadsheetApp.flush();
    return {accounts:getAccounts(), aviso:av};
  } finally { l.releaseLock(); }
}
function saveAccount(i,v){
  const l=lock_();
  try{
    ensureAjeno_();
    const ss=SS(), st=ss.getSheetByName(S.set), r=accFila_(st,i);
    const viejo=String(st.getRange(r,9).getValue()).trim();
    const name=String(v.name||'').trim();
    if(!name) throw new Error('La cuenta necesita nombre. Para quitarla usa Borrar.');
    if(name!==viejo){
      const nom=accNames_(st); nom[Number(i)]='';
      if(nom.indexOf(name)>=0) throw new Error('Ya hay otra cuenta llamada "'+name+'".');
    }
    if(!v.confirma && String(st.getRange(r,12).getValue()).trim()==='Sí' && String(st.getRange(r,15).getValue()).trim()!=='Sí' && (!v.savings||v.ajeno)){
      const cambia=alQuitarAhorro_(ss,viejo);
      if(cambia) return {confirmar:cambia};                      // no se guardó nada: la app pregunta
    }
    ensureBolsillos_(ss);
    const avB=validaBolsillo_(st,Number(i),v,name);
    escribirCuenta_(st,r,v,true);
    let mov=0;
    if(viejo && name!==viejo){
      mov=renombrarCuenta_(ss,viejo,name);
      /* los bolsillos que vivían en la cuenta la siguen a su nombre nuevo */
      const pv=accLee_(st,18,1);
      let ch=0; pv.forEach(x=>{ if(String(x[0]).trim()===viejo){ x[0]=name; ch++; } });
      if(ch) accPon_(st,18,pv);
    }
    SpreadsheetApp.flush();
    const lista=getAccounts();
    const yo=lista.filter(a=>a.i===Number(i))[0];
    let av=avB+(mov?('Se renombró también en '+mov+' movimiento'+(mov===1?'':'s')+'. '):'');
    /* Archivar no saca la plata del total: si la cuenta todavía tiene saldo hay
       que decirlo, porque el número del hogar la sigue contando. */
    if(yo && yo.arch && Math.round(yo.cop)!==0)
      av+='Ojo: quedó en desuso con saldo y sigue sumando al total del hogar. Para pasarlo a otra cuenta, vuelve a ponerla en uso, haz el traslado y déjala en desuso otra vez.';
    return {accounts:lista, aviso:av};
  } finally { l.releaseLock(); }
}
/* Renombrar sin arrastrar los movimientos los deja huérfanos: el saldo de la
   cuenta nueva arranca en cero y el dinero desaparece sin ningún error. */
function renombrarCuenta_(ss,viejo,nuevo){
  const tx=ss.getSheetByName(S.tx), last=tx.getLastRow();
  let n=0;
  if(last>=TX0){
    const rg=tx.getRange(TX0,CC.acct,last-TX0+1,1), v=rg.getValues();
    for(let i=0;i<v.length;i++) if(String(v[i][0]).trim()===viejo){ v[i][0]=nuevo; n++; }
    if(n) rg.setValues(v);
    renombraNotas_(tx,viejo,nuevo);
  }
  const db=ss.getSheetByName(S.debt);
  if(db){
    const rg2=db.getRange(43,7,6,1), v2=rg2.getValues(), f2=rg2.getFormulas();
    let m=0;
    for(let i=0;i<v2.length;i++)
      if(!f2[i][0] && String(v2[i][0]).trim()===viejo){ v2[i][0]=nuevo; m++; }
    if(m) rg2.setValues(v2);
  }
  return n;
}
/* Las notas de los traslados dicen "hacia X", "desde X" o "pago X": al renombrar se
   corrigen también. Solo las que escribió la app (llevan código #TRF). */
function renombraNotas_(tx,viejo,nuevo){
  const last=tx.getLastRow(); if(last<TX0) return;
  const v=tx.getRange(TX0,CC.notes,last-TX0+1,1).getValues(), out={};
  for(let i=0;i<v.length;i++){
    const m=String(v[i][0]||'').match(/^(.*#TRF\d+ (?:hacia|desde|pago) )(.+?)( · traslado, no toca el presupuesto)?$/);
    if(m && m[2].trim()===viejo) out[i]=m[1]+nuevo+(m[3]||'');
  }
  let i=0;
  while(i<v.length){                                   // por tramos seguidos: menos escrituras
    if(out[i]===undefined){ i++; continue; }
    const a=i, tramo=[]; while(out[i]!==undefined){ tramo.push([out[i]]); i++; }
    tx.getRange(TX0+a,CC.notes,tramo.length,1).setValues(tramo);
  }
}
/* Pagos de tarjeta que salieron de esta cuenta. */
function pagosDesde_(ss,name){
  const tx=ss.getSheetByName(S.tx), last=tx.getLastRow(); if(last<TX0) return 0;
  return tx.getRange(TX0,2,last-TX0+1,16).getValues().filter(function(r){
    return String(r[8]).trim()===name && /#TRF\d+ pago /.test(String(r[15]||'')); }).length;
}
/* Quitar la marca de ahorro cambia el pasado: los pagos de tarjeta hechos desde
   esta cuenta dejan de contar como pagados con ahorro. Devuelve qué cambiaría, o null. */
function alQuitarAhorro_(ss,name){
  const pagos=pagosDesde_(ss,name), suma=function(o){ return Object.keys(o).reduce(function(a,k){ return a+o[k]; },0); };
  const dif=Math.round(suma(savingsCardCover_(name))-suma(savingsCardCover_()));
  return (pagos||dif)? {name:name, pagos:pagos, dif:dif} : null;
}
/* Archivar = dejar en desuso: no toca historial, saldos ni la marca de ahorro. */
function archiveAccount(i){
  const l=lock_();
  try{
    ensureAjeno_();
    const st=SS().getSheetByName(S.set), r=accFila_(st,i), name=String(st.getRange(r,9).getValue()).trim();
    if(!name) throw new Error('Esa cuenta ya no existe.');
    st.getRange(r,16).setValue('Sí'); SpreadsheetApp.flush();
    const lista=getAccounts(), yo=lista.filter(function(a){ return a.i===Number(i); })[0];
    return {accounts:lista, aviso:'"'+name+'" quedó archivada, con todo su historial.'+
      (yo&&Math.round(yo.cop)!==0?' Ojo: todavía tiene saldo y sigue sumando al total del hogar. Para pasarlo a otra cuenta, vuelve a ponerla en uso, haz el traslado y archívala otra vez.':'')};
  } finally { l.releaseLock(); }
}
/* Dos daños silenciosos en los movimientos:
     perdidas  la cuenta ya no existe (alguien le cambió el nombre en la hoja)
     moneda    el movimiento está en otra moneda que la de su cuenta: el saldo
               solo suma los de su propia moneda, así que ese no cuenta */
function revisaCuentas_(){
  const ss=SS(), tx=ss.getSheetByName(S.tx), last=tx.getLastRow(), out={perdidas:[],moneda:{n:0,rows:[]}};
  if(last<TX0) return out;
  const cta={}; accLee_(ss.getSheetByName(S.set),9,8).forEach(function(r){
    const n=String(r[0]).trim(); if(n) cta[n]={cur:String(r[1]).trim()==='USD'?'USD':'COP', arch:String(r[7]).trim()==='Sí'}; });
  const v=tx.getRange(TX0,2,last-TX0+1,9).getValues(), per={};
  for(let i=v.length-1;i>=0;i--){
    const r=v[i], n=String(r[8]||'').trim(); if(!n) continue;
    if(!cta[n]){ per[n]=(per[n]||0)+1; continue; }
    const cur=String(r[6]||'').trim();
    if(!cta[n].arch && cur && cur!==cta[n].cur && num_(r[5])){
      out.moneda.n++;
      if(out.moneda.rows.length<5) out.moneda.rows.push({row:TX0+i,date:iso_(r[1]),desc:String(r[2]||''),amount:num_(r[5]),cur:cur,account:n,acur:cta[n].cur});
    }
  }
  out.perdidas=Object.keys(per).map(function(k){ return {name:k,n:per[k]}; });
  return out;
}
function deleteAccount(i){
  const l=lock_();
  try{
    const ss=SS(), st=ss.getSheetByName(S.set), r=accFila_(st,i);
    const name=String(st.getRange(r,9).getValue()).trim();
    if(!name) return {accounts:getAccounts(), aviso:''};
    const tx=ss.getSheetByName(S.tx), last=tx.getLastRow();
    let usos=0;
    if(last>=TX0) tx.getRange(TX0,CC.acct,last-TX0+1,1).getValues()
      .forEach(x=>{ if(String(x[0]).trim()===name) usos++; });
    if(usos>0) throw new Error('"'+name+'" tiene '+usos+' movimiento'+(usos===1?'':'s')+
      ' registrado'+(usos===1?'':'s')+'. Borrarla dejaría ese historial colgado de un nombre que ya no existe. '+
      'Si no la vas a usar más, archívala: se va al final de las listas, conserva su historial y los saldos siguen cuadrando.');
    const hijos=accLee_(st,17,2)
      .filter(x=>String(x[0]).trim()==='Bolsillo'&&String(x[1]).trim()===name).length;
    if(hijos) throw new Error('"'+name+'" tiene '+hijos+' bolsillo'+(hijos===1?'':'s')+' adentro. Muévelos a otra cuenta o bórralos primero.');
    st.getRange(r,9,1,4).clearContent();
    st.getRange(r,15,1,6).clearContent();
    SpreadsheetApp.flush();
    return {accounts:getAccounts(), aviso:'Cuenta "'+name+'" borrada.'};
  } finally { l.releaseLock(); }
}

/* ═════════════ ahorro e inversiones ═════════════ */
function getSavings(){ return conMemo_(function(){ return getSavings__(); }); }
function getSavings__(){
  const ss=SS(), calc=ss.getSheetByName(S.calc);
  const grows=ss.getSheetByName(S.goals).getRange('B8:M13').getValues();
  const goals=grows.map(function(r,i){
    return r[0]? {i:i, name:r[0],target:nn_(r[1]),current:nn_(r[2]),
      date:iso_(r[3]),monthly:nn_(r[4]),pct:nn_(r[5]),
      remaining:nn_(r[7]),months:nn_(r[8]),required:nn_(r[9]),
      source:String(r[10]||'Manual')} : null;
  }).filter(Boolean);
  const freeSlot=(function(){ for(let i=0;i<grows.length;i++) if(!grows[i][0]) return i; return -1; })();
  const hist=calc.getRange('B7:R30').getValues().filter(r=>r[0]&&num_(r[1])>0)
    .map(r=>({p:per_(r[0]),saved:num_(r[5])+num_(r[6]),rate:num_(r[10]),cum:num_(r[16])}));
  const m=calc.getRange('C40:C76').getValues().flat();
  const aho=getAccounts().filter(a=>a.savings&&!a.ajeno);
  return { goals:goals, freeSlot:freeSlot, history:hist,
    accounts:aho.filter(a=>!a.arch),
    /* en desuso no se ofrecen, pero si les queda plata sigue sumando: hay que decirlo */
    desuso:aho.filter(a=>a.arch&&Math.round(a.cop)!==0).map(a=>({i:a.i,name:a.name,cop:a.cop,goal:a.goal})),
    total:num_(m[34]), emergencyTarget:num_(m[6]), emergencyCurrent:num_(m[7]),
    emergencyMonths:num_(m[8]), monthlyGoal:num_(ss.getSheetByName(S.set).getRange('C14').getValue()) };
}
/* Columna L = de dónde sale el "acumulado":
     Manual        -> lo escribe el usuario (columna M)
     Ahorro        -> saldo de las cuentas marcadas como ahorro
     Inversiones   -> valor de las inversiones
     Deuda pagada  -> cuánto ha bajado la deuda total desde el arranque
   Así una meta deja de marcar 0% para siempre por falta de mantenimiento. */
const GOAL0=8, GOALN=13;
function ensureGoals_(ss){
  ss=ss||SS();
  const sh=ss.getSheetByName(S.goals), log=[];
  if(String(sh.getRange(GOAL0-1,12).getValue()).indexOf('Fuente')>=0) return ensureMetaCuenta_(ss);
  sh.getRange(GOAL0-1,12).setValue('Fuente del acumulado');
  sh.getRange(GOAL0-1,13).setValue('Valor manual');
  sh.getRange(GOAL0-1,12,1,2).setWrap(true);
  for(let r=GOAL0;r<=GOALN;r++){
    if(!sh.getRange(r,12).getValue()) sh.getRange(r,12).setValue('Manual');
    sh.getRange(r,4).setFormula('=IF($B'+r+'="","",'+
      'IF($L'+r+'="Ahorro",_calc!$C$74,'+
      'IF($L'+r+'="Inversiones",_calc!$C$75,'+
      'IF($L'+r+'="Deuda pagada",MAX(0,Settings!$C$15-_calc!$C$51),N($M'+r+')))))');
  }
  const dv=SpreadsheetApp.newDataValidation()
    .requireValueInList(['Manual','Ahorro','Inversiones','Deuda pagada'],true).build();
  sh.getRange(GOAL0,12,GOALN-GOAL0+1,1).setDataValidation(dv);
  sh.getRange(GOAL0,13,GOALN-GOAL0+1,1).setNumberFormat('#,##0');
  log.push('Metas: agregadas las columnas Fuente y Valor manual.');
  return log.concat(ensureMetaCuenta_(ss));
}
/* Qué cuenta de ahorro va para qué meta. Settings T guarda el NÚMERO de la meta
   (1 = primera fila de Goals), no el nombre: así renombrar la meta no rompe nada.
     Cuentas -> la meta suma las cuentas que tengan su número
     Ahorro  -> el ahorro que no se le asignó a ninguna meta
   Una cuenta va para una sola meta, así ningún peso cuenta dos veces. */
const COLMETA=20, FUENTES=['Cuentas','Ahorro','Inversiones','Deuda pagada','Manual'];
function metaF_(mas){
  const z=mas? 11+2*ACCB : 11+ACCB;
  /* con dos bloques, la meta de cada cuenta se lee de Accounts N, que los junta */
  const metas=mas? 'Accounts!$N$12:$N$'+z : 'Settings!$T$'+ACC0+':$T$'+ACCN;
  const suma=function(cond){ return 'SUMIFS(Accounts!$G$12:$G$'+z+',Accounts!$H$12:$H$'+z+',"Sí",Accounts!$L$12:$L$'+z+',"No",'+metas+','+cond+')'; };
  const F=[];
  for(let r=GOAL0;r<=GOALN;r++)
    F.push(['=IF($B'+r+'="","",'+
      'IF($L'+r+'="Cuentas",'+suma(String(r-GOAL0+1))+','+
      'IF($L'+r+'="Ahorro",_calc!$C$74-'+suma('">0"')+','+
      'IF($L'+r+'="Inversiones",_calc!$C$75,'+
      'IF($L'+r+'="Deuda pagada",MAX(0,Settings!$C$15-_calc!$C$51),N($M'+r+'))))))']);
  return F;
}
function ensureMetaCuenta_(ss){
  const sh=ss.getSheetByName(S.goals), st=ss.getSheetByName(S.set), N=ACCN-ACC0+1;
  if(String(sh.getRange(GOAL0,4).getFormula()).indexOf('"Cuentas"')>=0
     && String(st.getRange(ACC0-1,COLMETA).getValue()).trim()==='Meta') return [];
  st.getRange(ACC0-1,COLMETA).setValue('Meta');
  st.getRange(ACC0,COLMETA,N,1).setNumberFormat('0');
  const F=metaF_(accMas_(st));
  sh.getRange(GOAL0,12,GOALN-GOAL0+1,1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(FUENTES,true).build());
  sh.getRange(GOAL0,4,F.length,1).setFormulas(F);
  SpreadsheetApp.flush();
  return ['Metas: cada cuenta de ahorro puede ir para una meta (Settings T).'];
}
/* Deja en la meta k exactamente las cuentas de la lista (índices de getAccounts). */
function cuentasDeMeta_(ss,k,lista,porCuentas){
  const st=ss.getSheetByName(S.set), v=accLee_(st,COLMETA,1);
  /* Las que están en desuso no salen en el formulario: conservan la meta que tenían. */
  const arch=porCuentas? accLee_(st,16,1).map(function(x){ return String(x[0]).trim()==='Sí'; }) : [];
  const si={}; (lista||[]).forEach(function(i){ si[Number(i)]=1; });
  v.forEach(function(x,i){ if(si[i]) x[0]=k; else if(Number(x[0])===k && !arch[i]) x[0]=''; });
  accPon_(st,COLMETA,v);
}
/* Desde la lista de Ahorro: esta cuenta va para la meta k (0 = ninguna en particular). */
function saveAccountGoal(i,k){
  const l=lock_();
  try{
    const ss=SS(); ensureGoals_(ss);
    const n=Number(i), m=Number(k)||0, sh=ss.getSheetByName(S.goals);
    const st=ss.getSheetByName(S.set), fila=accFila_(st,n);
    if(m){
      const r=GOAL0+m-1;
      if(r<GOAL0||r>GOALN||!String(sh.getRange(r,2).getValue()).trim()) throw new Error('Esa meta ya no existe.');
      const f=String(sh.getRange(r,12).getValue()||'Manual');
      if(f!=='Cuentas'&&f!=='Manual') throw new Error('Esa meta se llena con «'+f+'». Edítala y escoge "Cuentas de ahorro" primero.');
      sh.getRange(r,12).setValue('Cuentas'); sh.getRange(r,13).setValue('');
    }
    st.getRange(fila,COLMETA).setValue(m||'');
    SpreadsheetApp.flush(); return getSavings();
  } finally { try{l.releaseLock();}catch(e){} }
}
function saveGoal(i,g){
  const ss=SS(); ensureGoals_(ss);
  const sh=ss.getSheetByName(S.goals), r=GOAL0+Number(i);
  if (r<GOAL0||r>GOALN) throw new Error('Fila de meta inválida.');
  sh.getRange(r,2).setValue(g.name||'');
  if (g.target!=='' && g.target!=null) sh.getRange(r,3).setValue(Number(g.target));
  if (g.date) sh.getRange(r,5).setValue(new Date(g.date+'T12:00:00'));
  sh.getRange(r,6).setValue(Number(g.monthly)||0);
  const src=FUENTES.indexOf(g.source)>=0? g.source : 'Manual';
  sh.getRange(r,12).setValue(src);
  sh.getRange(r,13).setValue(src==='Manual' ? (Number(g.current)||0) : '');
  cuentasDeMeta_(ss, r-GOAL0+1, src==='Cuentas'?g.accounts:[], src==='Cuentas');
  SpreadsheetApp.flush(); return getSavings();
}
function deleteGoal(i){
  const ss=SS(); ensureGoals_(ss);
  const sh=ss.getSheetByName(S.goals), r=GOAL0+Number(i);
  if (r<GOAL0||r>GOALN) throw new Error('Fila de meta inválida.');
  sh.getRange(r,2).clearContent();
  sh.getRange(r,3).clearContent();
  sh.getRange(r,5).clearContent();
  sh.getRange(r,6).clearContent();
  sh.getRange(r,13).clearContent();
  sh.getRange(r,12).setValue('Manual');
  cuentasDeMeta_(ss, r-GOAL0+1, []);        // sus cuentas quedan libres
  SpreadsheetApp.flush(); return getSavings();
}
function getInvestments(){ return conMemo_(function(){ return getInvestments__(); }); }
/* ═════════════ inversiones: grupos, plataformas, precio en vivo, ganancia ═════════════
   Settings I..O (filas INV0..INVN) sigue igual: activo, tipo, cantidad, precio, moneda,
   valor, valor COP. Al lado se agregan:
     P  Plataforma      broker, exchange o protocolo (Hapi, Trii, Coinbase, Aave…)
     Q  Ticker          el de la lista o uno escrito a mano; con él se arma el precio en vivo
     R  Costo promedio  por unidad, en la moneda de la posición (el "precio promedio" del broker)
   El grupo sale del Tipo: Bolsa, Cripto, y todo lo demás (Fondo, CDT, Seguro, Otro) va a Otros.
   Cotizaciones de la lista: un bloque fijo de fórmulas en Settings I..J desde la fila QUO0,
   para mostrar el precio en vivo en el formulario ANTES de guardar, sin escribir nada. */
const QUOH=171, QUO0=172;
const INV_CAT=[
  {t:'VOO',  n:'Vanguard S&P 500',        g:'Bolsa', s:'ETFs'},
  {t:'SPY',  n:'SPDR S&P 500',            g:'Bolsa', s:'ETFs'},
  {t:'QQQ',  n:'Invesco Nasdaq 100',      g:'Bolsa', s:'ETFs'},
  {t:'VTI',  n:'Vanguard Total Market',   g:'Bolsa', s:'ETFs'},
  {t:'IVV',  n:'iShares Core S&P 500',    g:'Bolsa', s:'ETFs'},
  {t:'AAPL', n:'Apple',                   g:'Bolsa', s:'Acciones'},
  {t:'MSFT', n:'Microsoft',               g:'Bolsa', s:'Acciones'},
  {t:'NVDA', n:'Nvidia',                  g:'Bolsa', s:'Acciones'},
  {t:'GOOGL',n:'Alphabet',                g:'Bolsa', s:'Acciones'},
  {t:'AMZN', n:'Amazon',                  g:'Bolsa', s:'Acciones'},
  {t:'META', n:'Meta',                    g:'Bolsa', s:'Acciones'},
  {t:'TSLA', n:'Tesla',                   g:'Bolsa', s:'Acciones'},
  {t:'BRK.B',n:'Berkshire Hathaway',      g:'Bolsa', s:'Acciones'},
  {t:'BTC',  n:'Bitcoin',                 g:'Cripto',s:'Monedas',  f:'=GOOGLEFINANCE("CURRENCY:BTCUSD")'},
  {t:'ETH',  n:'Ethereum',                g:'Cripto',s:'Monedas',  f:'=GOOGLEFINANCE("CURRENCY:ETHUSD")'},
  {t:'cbBTC',n:'Coinbase BTC · precio de BTC', g:'Cripto',s:'Envueltas (precio 1:1)', f:'=GOOGLEFINANCE("CURRENCY:BTCUSD")'},
  {t:'WETH', n:'Wrapped ETH · precio de ETH',  g:'Cripto',s:'Envueltas (precio 1:1)', f:'=GOOGLEFINANCE("CURRENCY:ETHUSD")'},
  {t:'USDC', n:'USD Coin',                g:'Cripto',s:'Estables', f:1},
  {t:'USDT', n:'Tether',                  g:'Cripto',s:'Estables', f:1}
];
function invCat_(t){
  const k=String(t||'').trim().toUpperCase();
  for(let i=0;i<INV_CAT.length;i++) if(INV_CAT[i].t.toUpperCase()===k) return INV_CAT[i];
  return null;
}
function limpiaTicker_(t){ return String(t||'').trim().replace(/["\\]/g,'').slice(0,30); }
/* Lo que va en la celda del precio para un ticker: la fórmula de la lista, o
   GOOGLEFINANCE del ticker escrito a mano. Un número fijo (estables) no es fórmula. */
function precioDe_(t){
  const c=invCat_(t);
  if(c) return (c.f!==undefined)? c.f : '=GOOGLEFINANCE("'+c.t+'","price")';
  return '=GOOGLEFINANCE("'+limpiaTicker_(t)+'","price")';
}
/* Ticker que usa una fórmula ya existente (para reconocer posiciones viejas). */
function tickerDeFormula_(f){
  const s=String(f||'');
  let m=s.match(/CURRENCY:([A-Z0-9]+?)USD/i); if(m) return m[1].toUpperCase();
  m=s.match(/GOOGLEFINANCE\(\s*"([^"]+)"/i); if(m) return m[1].replace(/^[A-Z]+:/,'');
  m=s.match(/cryptoprices\.cc\/([A-Za-z0-9]+)/i); if(m) return m[1].toUpperCase();
  return '';
}
function grupoInv_(kind){ const k=String(kind||'').trim(); return (k==='Bolsa'||k==='Cripto')? k : 'Otro'; }

/* Columnas P..R y bloque de cotizaciones. Nunca escribe encima de algo que no reconoce. */
function ensureInvPlus_(st){
  const N=INVN-INV0+1;
  if(String(st.getRange(INVH,16).getValue()).trim()!=='Plataforma'){
    const v=st.getRange(INVH,16,N+1,3).getValues();
    if(v.some(function(r){ return r.some(function(x){ return String(x).trim()!==''; }); }))
      throw new Error('Settings P'+INVH+':R'+INVN+' tiene datos y ahí van Plataforma, Ticker y Costo promedio. '+
        'Muévelos a otro lado y vuelve a abrir Inversiones.');
    st.getRange(INVH,16,1,3).setValues([['Plataforma','Ticker','Costo promedio (por unidad)']])
      .setFontWeight('bold').setWrap(true);
    st.getRange(INV0,18,N,1).setNumberFormat('#,##0.00######');
  }
  const n=INV_CAT.length;
  if(st.getMaxRows()<QUO0+n+2) st.insertRowsAfter(st.getMaxRows(), QUO0+n+2-st.getMaxRows());
  const hd=String(st.getRange(QUOH,9).getValue()).trim();
  const tk=st.getRange(QUO0,9,n,1).getValues().map(function(r){ return String(r[0]); });
  const igual=INV_CAT.every(function(c,i){ return tk[i]===c.t; });
  if(hd==='Cotizaciones' && igual) return;
  if(hd!=='Cotizaciones'){
    const v=st.getRange(QUOH,9,n+1,3).getValues();
    if(v.some(function(r){ return r.some(function(x){ return String(x).trim()!==''; }); }))
      throw new Error('Settings I'+QUOH+':K'+(QUO0+n-1)+' tiene datos y ahí van las cotizaciones de la lista de inversiones.');
  }
  st.getRange(QUOH,9,1,3).setValues([['Cotizaciones','Precio USD','No editar: la app lee estos precios']])
    .setFontWeight('bold');
  st.getRange(QUO0,9,n,1).setValues(INV_CAT.map(function(c){ return [c.t]; }));
  INV_CAT.forEach(function(c,i){
    const f=precioDe_(c.t), cell=st.getRange(QUO0+i,10);
    if(typeof f==='string') cell.setFormula(f); else cell.setValue(f);
  });
  st.getRange(QUO0,10,n,1).setNumberFormat('#,##0.00');
  SpreadsheetApp.flush();
}

/* Valor y Valor COP de una fila del bloque de inversiones. */
function invFormulas_(r){
  return ['=IF($I'+r+'="","",N($K'+r+')*N($L'+r+'))',
          '=IF($I'+r+'="","",$N'+r+'*IF($M'+r+'="USD",$C$9,1))'];
}
/* Si a una fila le borraron las fórmulas de N/O (pasa al limpiar celdas a mano),
   esa posición vale 0 y desaparece del total sin avisar. Se reponen solas. */
function reparaInvFormulas_(st){
  const N=INVN-INV0+1, f=st.getRange(INV0,14,N,2).getFormulas();
  let n=0;
  for(let i=0;i<N;i++){
    const ok=invFormulas_(INV0+i);
    if(f[i][0]!==ok[0] || f[i][1]!==ok[1]){ st.getRange(INV0+i,14,1,2).setFormulas([ok]); n++; }
  }
  if(n) SpreadsheetApp.flush();
  return n;
}
function getInvestments__(){
  const ss=SS(), st=ss.getSheetByName(S.set);
  if(String(st.getRange(INVH,9).getValue()).trim()!=='Activo') ensureInv_(ss);
  ensureInvPlus_(st);
  const reparadas=reparaInvFormulas_(st);
  const N=INVN-INV0+1;
  const v=st.getRange(INV0,9,N,10).getValues();             // I..R
  /* Una fórmula en la columna del precio (GOOGLEFINANCE / IMPORTDATA) es un
     precio vivo. La app la muestra pero no la deja sobrescribir. */
  const fp=st.getRange(INV0,12,N,1).getFormulas();
  let free=-1;
  for(let i=0;i<v.length;i++){ if(!String(v[i][0]).trim()){ free=i; break; } }
  /* El total en dólares se deriva del total en pesos, no se suma aparte: así una
     posición cargada en COP no ensucia la cifra en USD ni las dos se contradicen. */
  const rate=num_(st.getRange('C9').getValue()), total=num_(st.getRange(INVN+1,15).getValue());
  const qv=st.getRange(QUO0,9,INV_CAT.length,2).getValues(), quotes={};
  qv.forEach(function(r){ const p=num_(r[1]); if(r[0] && p>0) quotes[String(r[0])]=p; });
  return { items:v.map((r,i)=>{
             const f=fp[i][0], tk=String(r[8]||'').trim()||tickerDeFormula_(f), c=invCat_(tk);
             return {i:i,name:r[0],kind:r[1],group:grupoInv_(r[1]),qty:num_(r[2]),price:num_(r[3]),
               cur:r[4],value:num_(r[5]),cop:num_(r[6]),
               platform:String(r[7]||'').trim(), ticker:c? c.t : tk, inCat:!!c, cost:num_(r[9]),
               /* una estable de la lista vale US$1 fijo: cuenta como precio automático */
               auto:!!f || !!(c && typeof c.f==='number'),
               src:f? fuentePrecio_(f) : ((c && typeof c.f==='number')? 'estable, US$1' : '')};
           }).filter(x=>x.name),
           total:total, totalUsd:(rate?total/rate:0),
           slots:N, free:free, rate:rate,
           catalog:INV_CAT.map(function(c){ return {t:c.t,n:c.n,g:c.g,s:c.s}; }), quotes:quotes,
           aviso:reparadas? ('Se repusieron las fórmulas de valor en '+reparadas+(reparadas===1?' fila':' filas')+
             ' de inversiones (Settings N/O): esas posiciones estaban sumando 0.') : '' };
}
/** v: {name, kind, platform, ticker, precio:'vivo'|'manual'|'igual', qty, price, cur, cost}
 *  precio 'igual' = no tocar la celda del precio (respeta fórmulas que ya existían). */
function saveInvestment(i,v){
  const ss=SS(), st=ss.getSheetByName(S.set), r=INV0+Number(i);
  if (r<INV0||r>INVN) throw new Error('No quedan cupos libres para inversiones ('+(INVN-INV0+1)+' máximo). '+
    'Borra una posición que ya no tengas o pídeme ampliar el bloque.');
  ensureInvPlus_(st);
  if(!v.name){                                  // borrar: libera el cupo completo
    st.getRange(r,9,1,5).clearContent();
    st.getRange(r,16,1,3).clearContent();
    SpreadsheetApp.flush(); return getInvestments();
  }
  const g=grupoInv_(v.kind), auto=!!st.getRange(r,12).getFormula();
  /* Cantidad negativa = deuda: un activo tomado prestado para apalancarse (Aave,
     margen). Resta del valor de la plataforma y del total, como debe ser. */
  const qty=Number(v.qty);
  if(!isFinite(qty)) throw new Error('La cantidad no es un número válido.');
  const cost=(v.cost===''||v.cost===null||v.cost===undefined)? '' : Number(v.cost);
  if(cost!=='' && (!isFinite(cost)||cost<0)) throw new Error('El costo promedio no es un número válido.');
  const tk=(g==='Otro')? '' : limpiaTicker_(v.ticker);
  let precio=v.precio||'manual';
  if(precio==='vivo' && !tk) throw new Error('Escoge el activo de la lista o escribe su ticker.');
  if(precio==='igual' && !auto) precio=invCat_(tk)? 'vivo' : 'manual';
  st.getRange(r,9 ).setValue(String(v.name).trim());
  st.getRange(r,14,1,2).setFormulas([invFormulas_(r)]);
  st.getRange(r,10).setValue(v.kind||'Otro');
  st.getRange(r,11).setValue(qty);
  st.getRange(r,13).setValue(precio==='vivo'? 'USD' : (v.cur||'USD'));
  st.getRange(r,16).setValue(String(v.platform||'').trim());
  st.getRange(r,17).setValue(tk);
  st.getRange(r,18).setValue(cost);
  let aviso='';
  if(precio==='vivo'){
    const f=precioDe_(tk), cell=st.getRange(r,12);
    if(typeof f==='string'){ if(cell.getFormula()!==f) cell.setFormula(f); } else cell.setValue(f);
    SpreadsheetApp.flush();
    /* Un ticker escrito a mano que Google Finance no reconoce deja #N/A: se cambia
       a precio manual para que el portafolio no quede en cero sin avisar. */
    const p=cell.getValue();
    if(!(typeof p==='number' && p>0)){
      cell.setValue(Number(v.price)||0);
      aviso='Google Finance no reconoció «'+tk+'». Quedó con precio manual'+
        (Number(v.price)>0?'':' en 0: ábrela y escribe el precio')+'. Si cotiza en otra bolsa, prueba con el prefijo (p. ej. NYSE:'+tk+').';
    }
  } else if(precio==='manual'){
    st.getRange(r,12).setValue(Number(v.price)||0);
  }
  SpreadsheetApp.flush();
  const out=getInvestments(); if(aviso) out.aviso=aviso; return out;
}
/* Le pone fecha a la cifra del extracto de cada tarjeta. Sin fecha, no hay
   forma de saber si esa cifra es del corte actual o de uno ya pagado. */
function ensureCorteStmt_(ss){
  ss=ss||SS();
  const st=ss.getSheetByName(S.set), N=CRDN-CRD0+1;
  if(String(st.getRange(CRD0-1,17).getValue()).trim()==='Corte de ese pago') return [];
  st.getRange(CRD0-1,17).setValue('Corte de ese pago').setWrap(true);
  st.getRange(CRD0,17,N,1).setNumberFormat('yyyy-mm-dd');
  return ['Tarjetas: columna Q con la fecha del corte al que pertenece "Pago del corte". '+
          'Si está vacía, la reserva se estima desde el saldo en vez de usar una cifra vieja.'];
}
/* Registra lo que pidió un extracto, con su fecha de corte. Las dos cosas
   van juntas siempre: una cifra sin fecha es la que causaba el problema. */
function setCardStatement(row, amount, cutIso){
  const l=lock_();
  try{
    ensureCorteStmt_();
    const st=SS().getSheetByName(S.set), r=Number(row);
    if(r<CRD0||r>CRDN) throw new Error('Fila de tarjeta inválida.');
    const a=Number(amount);
    if(!a || !cutIso){
      st.getRange(r,15).clearContent();
      st.getRange(r,17).clearContent();
      SpreadsheetApp.flush();
      return {ok:true, borrado:true};
    }
    if(!isFinite(a)||a<0) throw new Error('El monto del extracto debe ser un número.');
    st.getRange(r,15).setValue(a);
    st.getRange(r,17).setValue(toDate_(cutIso));
    SpreadsheetApp.flush();
    return {ok:true, monto:a, corte:cutIso};
  } finally { l.releaseLock(); }
}

/* Construye el bloque de bienes. Es puramente aditivo: escribe en filas que
   nadie más usa (156 en adelante) y solo toca una fórmula existente, la del
   patrimonio en _calc. Nunca borra datos que hayas escrito tú. */
function ensureBienes_(ss){
  ss=ss||SS();
  const st=ss.getSheetByName(S.set), log=[], N=BIENN-BIEN0+1;
  if(st.getMaxRows()<BIENN+3) st.insertRowsAfter(st.getMaxRows(), BIENN+3-st.getMaxRows());
  const nuevo=(String(st.getRange(BIENH,2).getValue()).trim()!=='Bien');

  st.getRange(BIENH-2,2).setValue('Bienes').setFontWeight('bold').setFontSize(13);
  st.getRange(BIENH-1,2).setValue(
    'Activos que no son inversión: el carro, y lo que venga. Suman al patrimonio pero NO al portafolio. '+
    'El valor se calcula solo desde el precio de compra: un valor escrito a mano se vuelve mentira en pocos meses, '+
    'porque la deuda baja cada mes y el activo no.')
    .setFontSize(8).setFontColor('#A8A29E').setWrap(true);
  st.getRange(BIENH,2,1,7).setValues([['Bien','Fecha de compra','Precio de compra',
    'Caída inicial','Deprec. mensual','Meses','Valor hoy']]).setFontWeight('bold').setWrap(true);

  const G=[], H=[];
  for(let i=0;i<N;i++){
    const r=BIEN0+i;
    G.push(['=IF($C'+r+'="","",MAX(0,IFERROR(DATEDIF($C'+r+',TODAY(),"M"),0)))']);
    H.push(['=IF($B'+r+'="","",MAX(0,N($D'+r+')*(1-N($E'+r+'))*POWER(MAX(0,1-N($F'+r+')),N($G'+r+'))))']);
  }
  st.getRange(BIEN0,7,N,1).setFormulas(G);
  st.getRange(BIEN0,8,N,1).setFormulas(H);

  st.getRange(BIEN0,3,N,1).setNumberFormat('yyyy-mm-dd');
  st.getRange(BIEN0,4,N,1).setNumberFormat('"$"#,##0');
  st.getRange(BIEN0,5,N,2).setNumberFormat('0.0%');
  st.getRange(BIEN0,7,N,1).setNumberFormat('0');
  st.getRange(BIEN0,8,N,1).setNumberFormat('"$"#,##0');

  st.getRange(BIENN+1,2).setValue('Total').setFontWeight('bold');
  st.getRange(BIENN+1,8).setFormula('=SUM($H$'+BIEN0+':$H$'+BIENN+')')
    .setNumberFormat('"$"#,##0').setFontWeight('bold');


  /* El patrimonio de la hoja pasa a incluir los bienes. Es la única fórmula
     que ya existía y que se toca; se busca por su etiqueta, no por su fila. */
  const cal=ss.getSheetByName(S.calc);
  if(cal){
    const b=cal.getRange(1,2,Math.max(cal.getLastRow(),90),1).getValues();
    for(let i=0;i<b.length;i++){
      if(String(b[i][0]).trim()==='Net worth (live)'){
        cal.getRange(i+1,3).setFormula('=$C$73+$C$75+N(Settings!$H$'+(BIENN+1)+')-$C$51');
        cal.getRange(i+1,4).setValue('Cuentas + inversiones + bienes - deuda total');
        break;
      }
    }
  }
  log.push('Bienes: '+N+' cupos en Settings B'+BIEN0+':H'+BIENN+', total en H'+(BIENN+1)+
           '. El patrimonio ya los incluye.');
  return log;
}

/* ═════════════ bienes: leer, crear, editar, borrar ═════════════
   Settings B..F son del usuario (bien, fecha de compra, precio, caída inicial,
   depreciación mensual). G (meses) y H (valor hoy) son fórmulas: nunca se pisan. */
function getAssets(){ return conMemo_(function(){ return getAssets__(); }); }
function getAssets__(){
  const ss=SS(), st=ss.getSheetByName(S.set);
  if(String(st.getRange(BIENH,2).getValue()).trim()!=='Bien') ensureBienes_(ss);
  const v=st.getRange(BIEN0,2,BIENN-BIEN0+1,7).getValues();      // B..H
  let free=-1;
  const items=[];
  v.forEach(function(r,i){
    if(!String(r[0]).trim()){ if(free<0) free=i; return; }
    items.push({i:i, name:String(r[0]), date:iso_(r[1]), price:nn_(r[2]),
      drop:nn_(r[3]), dep:nn_(r[4]), months:nn_(r[5]), value:nn_(r[6])});
  });
  const price=items.reduce(function(a,x){return a+x.price;},0);
  return {items:items, free:free, slots:BIENN-BIEN0+1,
    total:nn_(st.getRange(BIENN+1,8).getValue()), bought:price};
}
function saveAsset(i, v){
  const l=lock_();
  try{
    const st=SS().getSheetByName(S.set), r=BIEN0+Number(i);
    if(!(r>=BIEN0 && r<=BIENN)) throw new Error('No quedan cupos para bienes ('+(BIENN-BIEN0+1)+' máximo).');
    const name=String(v.name||'').trim();
    if(!name) throw new Error('Ponle nombre al bien.');
    const price=Number(v.price), drop=Number(v.drop), dep=Number(v.dep);
    if(!isFinite(price)||price<=0) throw new Error('El precio de compra debe ser mayor que cero.');
    if(!isFinite(drop)||drop<0||drop>=1) throw new Error('La caída inicial va de 0% a 99%.');
    if(!isFinite(dep)||dep<0||dep>=0.2) throw new Error('La depreciación mensual va de 0% a 19%.');
    if(!v.date) throw new Error('Falta la fecha de compra.');
    const otros=st.getRange(BIEN0,2,BIENN-BIEN0+1,1).getValues().flat().map(function(x){return String(x).trim();});
    otros[r-BIEN0]='';
    if(otros.indexOf(name)>=0) throw new Error('Ya hay otro bien llamado "'+name+'".');
    st.getRange(r,2,1,5).setValues([[name, toDate_(v.date), price, drop, dep]]);
    SpreadsheetApp.flush();
    return getAssets();
  } finally { try{l.releaseLock();}catch(e){} }
}
function deleteAsset(i){
  const l=lock_();
  try{
    const st=SS().getSheetByName(S.set), r=BIEN0+Number(i);
    if(!(r>=BIEN0 && r<=BIENN)) throw new Error('Fila de bien inválida.');
    limpiaSiNoFormula_(st.getRange(r,2,1,5));                     // B..F
    SpreadsheetApp.flush();
    return getAssets();
  } finally { try{l.releaseLock();}catch(e){} }
}

/* Encuentra el encabezado del bloque de inversiones esté donde esté:
   la primera fila cuya columna I diga "Activo" y la J "Tipo". */
function invHeader_(st){
  const n=Math.max(st.getLastRow(), INVN+2);
  const v=st.getRange(1,9,n,2).getValues();
  for(let i=0;i<n;i++){
    if(String(v[i][0]).trim()==='Activo' && String(v[i][1]).trim()==='Tipo') return i+1;
  }
  return 0;
}
/* Reconstruye el bloque de inversiones en su sitio fijo, con 25 cupos.
   Si lo encuentra en otra parte, se trae los datos (incluidas las fórmulas
   de precio, que es lo único irrecuperable) y limpia el sitio viejo. */
function ensureInv_(ss){
  ss=ss||SS();
  const st=ss.getSheetByName(S.set), log=[], N=INVN-INV0+1;
  if(st.getMaxRows()<INVN+3) st.insertRowsAfter(st.getMaxRows(), INVN+3-st.getMaxRows());

  const hdr=invHeader_(st);
  const yaEsta=(hdr===INVH);
  let datos=[], viejoFin=0;
  if(hdr){
    const n=Math.min(30, st.getMaxRows()-hdr);
    const vv=st.getRange(hdr+1,9,n,5).getValues();
    const ff=st.getRange(hdr+1,9,n,5).getFormulas();
    let ultimo=hdr+1;
    for(let i=0;i<n;i++){
      const nom=String(vv[i][0]).trim();
      if(nom.toLowerCase()==='total'){ viejoFin=hdr+1+i; break; }
      if(!nom) continue;
      ultimo=hdr+1+i;
      datos.push([0,1,2,3,4].map(function(j){ return ff[i][j] ? ff[i][j] : vv[i][j]; }));
    }
    /* Nunca borrar más allá de lo que de verdad es el bloque: debajo viven las
       cuotas heredadas (fila 105) y ahí sí hay fórmulas que no se pueden perder. */
    if(!viejoFin) viejoFin=ultimo;
    viejoFin=Math.min(viejoFin, hdr+30, (hdr<104?103:viejoFin));
    if(viejoFin<hdr+1) viejoFin=hdr+1;
  }
  if(datos.length>N){
    throw new Error('Hay '+datos.length+' posiciones de inversión y el bloque tiene '+N+' cupos. '+
      'Borra las que sobren antes de actualizar.');
  }
  if(hdr && !yaEsta){
    const r0=Math.max(1,hdr-2), nf=viejoFin-r0+1;
    st.getRange(r0,9,nf,7).clearContent().clearDataValidations();
    log.push('Bloque de inversiones movido de la fila '+hdr+' a la '+INVH+' ('+datos.length+' posiciones rescatadas).');
  }

  st.getRange(INVH-2,9).setValue('Investments').setFontWeight('bold').setFontSize(13);
  st.getRange(INVH-1,9).setValue('Precio unitario y cantidad; el valor se calcula solo. Hay '+N+
    ' cupos: si necesitas más NO insertes filas aquí — la app lee un rango fijo y se desalinea.')
    .setFontSize(8).setFontColor('#A8A29E');
  st.getRange(INVH,9,1,7).setValues([['Activo','Tipo','Cantidad','Precio unitario','Moneda','Valor','Valor COP']])
    .setFontWeight('bold').setWrap(true);

  const F=[];
  for(let i=0;i<N;i++){
    const r=INV0+i;
    F.push(['=IF($I'+r+'="","",N($K'+r+')*N($L'+r+'))',
            '=IF($I'+r+'="","",$N'+r+'*IF($M'+r+'="USD",$C$9,1))']);
  }
  st.getRange(INV0,14,N,2).setFormulas(F);

  const cuerpo=[];
  for(let i=0;i<N;i++) cuerpo.push(datos[i]||['','','','','']);
  st.getRange(INV0,9,N,5).setValues(cuerpo);

  const dvT=SpreadsheetApp.newDataValidation().requireValueInList(['Cripto','Bolsa','Fondo','Otro'],true)
    .setAllowInvalid(true).build();
  const dvM=SpreadsheetApp.newDataValidation().requireValueInList(['USD','COP'],true)
    .setAllowInvalid(false).build();
  st.getRange(INV0,10,N,1).setDataValidation(dvT);
  st.getRange(INV0,13,N,1).setDataValidation(dvM);
  st.getRange(INV0,11,N,1).setNumberFormat('#,##0.########');
  st.getRange(INV0,12,N,1).setNumberFormat('#,##0.00');
  st.getRange(INV0,14,N,1).setNumberFormat('#,##0.00');
  st.getRange(INV0,15,N,1).setNumberFormat('"$"#,##0');

  st.getRange(INVN+1,9).setValue('Total').setFontWeight('bold');
  st.getRange(INVN+1,15).setFormula('=SUM(O'+INV0+':O'+INVN+')')
    .setNumberFormat('"$"#,##0').setFontWeight('bold');
  /* En dólares = total en pesos / tasa. Sumar la columna N daría otra cifra
     en cuanto una posición esté cargada en COP. */
  st.getRange(INVN+1,14).setFormula('=IF(N($C$9)=0,"",$O$'+(INVN+1)+'/$C$9)')
    .setNumberFormat('#,##0.00').setFontWeight('bold');

  /* El KPI de inversiones y el patrimonio leen esta celda: se reapunta sola. */
  const cal=ss.getSheetByName(S.calc);
  if(cal){
    const b=cal.getRange(1,2,cal.getLastRow(),1).getValues();
    for(let i=0;i<b.length;i++){
      if(String(b[i][0]).trim()==='Investments (COP)'){
        cal.getRange(i+1,3).setFormula('=N(Settings!$O$'+(INVN+1)+')');
        break;
      }
    }
  }
  log.push('Inversiones: '+N+' cupos en Settings I'+INV0+':O'+INVN+', total en O'+(INVN+1)+'.');
  return log;
}
/* Traduce la fórmula del precio a algo legible en la app. */
function fuentePrecio_(f){
  if(!f) return '';
  const s=String(f);
  if(/GOOGLEFINANCE/i.test(s)){
    const m=s.match(/"([^"]+)"/);
    return 'Google Finance'+(m?(' · '+m[1]):'');
  }
  if(/IMPORTDATA/i.test(s)){
    const m=s.match(/cryptoprices\.cc\/([A-Za-z0-9]+)/);
    return 'cryptoprices.cc'+(m?(' · '+m[1]):'');
  }
  return 'fórmula de la hoja';
}

/* ═════════════ reparto de ingresos ═════════════ */
function getSplit(period){ return conMemo_(function(){ return getSplit__(period); }); }
function getSplit__(period){
  const ss=SS(), dash=ss.getSheetByName(S.dash);
  const p=per_(period||dash.getRange('E8').getValue());
  /* Budget!D se calcula contra ACTIVE_PERIOD: si el mes pedido es otro,
     las cifras vendrían del mes equivocado. */
  if(per_(dash.getRange('E8').getValue())!==p){
    dash.getRange('E8').setNumberFormat('@');
    dash.getRange('E8').setValue(p); SpreadsheetApp.flush();
  }
  const sh=ss.getSheetByName(S.tx), last=sh.getLastRow();
  const v=(last>=TX0)? sh.getRange(TX0,2,last-TX0+1,22).getValues() : [];
  const inc=[], paid={};
  /* las personas reales, sin el comodín "Both" */
  const PEOPLE2=col_(S.set,'B'+PPL0+':B'+PPLN)
    .map(String).filter(function(x){ return x!=='Both' && x!=='Ambos'; });
  v.forEach(function(r){
    if(per_(r[0])!==p) return;
    /* Lo que no es del hogar no reparte nada: ni suma al ingreso de nadie ni
       cuenta como algo que alguien pagó. */
    if(String(r[21]).trim()==='Sí') return;
    const t=r[4];
    const quien=String(r[10]||'').trim();
    if(t==='Income'){
      /* "Both" no es una tercera persona: es plata de los dos.
         Se parte en mitades para que cada columna del reparto cuadre. */
      if(quien==='Both'||quien==='Ambos'){
        PEOPLE2.forEach(function(p){
          inc.push({who:p,cat:r[3],desc:(r[2]||'')+' · mitad de '+quien,
            cop:num_(r[7])/2, amount:num_(r[5])/2, cur:r[6], date:fdate_(r[1]), split:true});
        });
      } else {
        inc.push({who:quien||'Sin asignar',cat:r[3],desc:r[2],cop:num_(r[7]),
                  amount:num_(r[5]),cur:r[6],date:fdate_(r[1])});
      }
    } else if(t && t!=='Transfer'){
      const cargo=(r[20]===''||r[20]===null)? num_(r[7]) : nn_(r[20]);   // cuota del mes
      if(quien==='Both'||quien==='Ambos'){
        PEOPLE2.forEach(function(p){ paid[p]=(paid[p]||0)+cargo/2; });
      } else {
        const k=quien||'Sin asignar'; paid[k]=(paid[k]||0)+cargo;
      }
    }
  });
  const st=ss.getSheetByName(S.set);
  /* El presupuesto sale de la hoja Budget, NO de Settings.
     Settings tiene el valor POR DEFECTO; Budget aplica el ajuste del mes y las
     categorías retiradas. Leer Settings aquí hacía que el Reparto mostrara
     categorías que ya habías quitado de ese mes. */
  const gmap={}, smap=shareMap_(st);
  st.getRange(CAT0,2,CATN-CAT0+1,6).getValues().forEach(function(r){
    if(r[0]) gmap[String(r[0]).trim()]=String(r[5]||'').trim();
  });
  const budget=ss.getSheetByName(S.bud).getRange(9,2,CATN-CAT0+1,3).getValues()
    .filter(function(r){ return r[0] && r[1]!=='Income' && r[1]!=='Transfer' && r[1]!=='Extra' && nn_(r[2])>0; })
    .map(function(r){ return {cat:r[0], type:r[1], budget:nn_(r[2]),
      group:gmap[String(r[0]).trim()]||'', share:smap[String(r[0]).trim()]}; });
  const m=ss.getSheetByName(S.calc).getRange('C40:C76').getValues().flat();
  const db=ss.getSheetByName(S.debt);
  const loans=db.getRange('B15:L22').getValues().filter(function(r){return r[0];})
    .map(function(r){return {name:r[0],balance:num_(r[1]),rateMonth:num_(r[4]),
      apr:num_(r[5]),payMonth:num_(r[7])};});
  return {period:p, incomes:inc, paidBy:paid, budget:budget, loans:loans,
    people:PEOPLE2,
    extraNow:num_(st.getRange('C12').getValue()),
    savingsGoal:num_(st.getRange('C14').getValue()),
    emergencyTarget:num_(m[6]), emergencyCurrent:num_(m[7]), fixedBase:num_(m[5])};
}

/* Ancla de los saldos de crédito.
   El saldo de un crédito NO se puede deducir del ledger sin equivocarse: la cuota
   mezcla capital, interés y seguro, y algunos créditos además se indexan al IPC. El extracto
   es la única fuente confiable. Igual que con las tarjetas: se ancla el saldo a una
   fecha, y a partir de ahí se muestra cuánto se ha registrado en pagos desde entonces
   para que se note cuándo el ancla quedó vieja. */
function ensureLoanAnchor_(ss){
  ss=ss||SS();
  const st=ss.getSheetByName(S.set), log=[];
  if(String(st.getRange(LN0-1,23).getValue()).indexOf('Fecha')>=0) return log;
  st.getRange(LN0-1,23).setValue('Fecha del saldo');
  st.getRange(LN0-1,24).setValue('Categoría del ledger');
  st.getRange(LN0-1,23,1,2).setWrap(true);
  st.getRange(LN0,23,LNN-LN0+1,1).setNumberFormat('yyyy-mm-dd');
  for(let r=LN0;r<=LNN;r++){
    if(st.getRange(r,9).getValue() && !st.getRange(r,23).getValue())
      st.getRange(r,23).setValue(new Date());
  }
  const dv=SpreadsheetApp.newDataValidation()
    .requireValueInList(col_(S.set,'B'+CAT0+':B'+CATN),true).build();
  st.getRange(LN0,24,LNN-LN0+1,1).setDataValidation(dv);
  log.push('Créditos: agregadas las columnas Fecha del saldo y Categoría del ledger (Settings W y X).');
  return log;
}
/* Devuelve, por crédito, cuánto se ha registrado en pagos DESPUÉS de la fecha del ancla. */
function loanTracking_(){
  const ss=SS(), st=ss.getSheetByName(S.set);
  const rows=st.getRange(LN0,9,LNN-LN0+1,16).getValues();   // I..X
  const tx=ss.getSheetByName(S.tx), last=tx.getLastRow();
  const v=(last>=TX0)? tx.getRange(TX0,2,last-TX0+1,8).getValues() : [];
  const hoy=new Date();
  return rows.map(function(r,i){
    if(!r[0]) return null;
    const anchor=(r[14] instanceof Date)? r[14] : null;
    const cat=String(r[15]||'').trim();
    let pagado=0, n=0;
    if(anchor && cat){
      for(let k=0;k<v.length;k++){
        const d=v[k][1];
        if(!(d instanceof Date)) continue;
        if(d<=anchor) continue;
        if(String(v[k][3]).trim()!==cat) continue;
        pagado+=nn_(v[k][7]); n++;
      }
    }
    const meses = anchor? Math.max(0,(hoy.getFullYear()*12+hoy.getMonth())-(anchor.getFullYear()*12+anchor.getMonth())) : null;
    return {row:LN0+i, name:r[0], balance:nn_(r[1]), cur:r[2],
            anchor:iso_(anchor), cat:cat, paid:pagado, count:n, monthsOld:meses,
            insurance:nn_(r[7])*nn_(r[5])};
  }).filter(Boolean);
}
/* Las tarjetas SÍ se mueven con el ledger: el saldo de hoy es
   ancla + todo lo que pasó después de la fecha del ancla. Funciona porque a una
   tarjeta se le debe el valor completo de la compra desde el primer día, y cada
   peso que abonas baja el saldo peso por peso. Aun así el ancla se vuelve vieja
   con los intereses de las compras financiadas: por eso se refresca con el extracto. */
function cardTracking_(){
  const ss=SS(), st=ss.getSheetByName(S.set), db=ss.getSheetByName(S.debt);
  const rows=st.getRange(CRD0,9,CRDN-CRD0+1,4).getValues();   // I..L
  const est=db.getRange(30,4,CRDN-CRD0+1,1).getValues();
  const tx=ss.getSheetByName(S.tx), last=tx.getLastRow();
  const v=(last>=TX0)? tx.getRange(TX0,2,last-TX0+1,10).getValues() : [];
  const hoy=new Date();
  return rows.map(function(r,i){
    if(!r[0]) return null;
    const anchor=(r[3] instanceof Date)? r[3] : null;
    let compras=0, abonos=0;
    if(anchor){
      for(let k=0;k<v.length;k++){
        const d=v[k][1];
        if(!(d instanceof Date) || d<=anchor) continue;
        if(String(v[k][9]).trim()!==String(r[0]).trim()) continue;
        const c=nn_(v[k][7]);
        if(c>=0) compras+=c; else abonos+=-c;
      }
    }
    const meses = anchor? Math.max(0,(hoy.getFullYear()*12+hoy.getMonth())-(anchor.getFullYear()*12+anchor.getMonth())) : null;
    return {row:CRD0+i, name:r[0], anchorBal:nn_(r[2]), anchor:iso_(anchor),
            today:nn_(est[i][0]), buys:compras, paid:abonos, monthsOld:meses};
  }).filter(Boolean);
}
/** Actualiza el saldo de una tarjeta y sella la fecha. */
function setCardBalance(row, balance, fecha){
  const l=lock_();
  try{
    const st=SS().getSheetByName(S.set), r=Number(row);
    if(r<CRD0||r>CRDN) throw new Error('Fila de tarjeta inválida.');
    const b=Number(balance);
    if(!isFinite(b)||b<0) throw new Error('El saldo debe ser un número mayor o igual a cero.');
    st.getRange(r,11).setValue(b);
    st.getRange(r,12).setValue(fecha? toDate_(fecha) : new Date());
    SpreadsheetApp.flush();
    return cardTracking_();
  } finally { try{l.releaseLock();}catch(e){} }
}

/** Abono a capital o pago total de un crédito, en un solo paso:
 *   1. registra el pago en la categoría del crédito, dentro o fuera del presupuesto
 *   2. baja el saldo del crédito (todo el abono va a capital) o lo deja en cero
 *   3. si es pago total, la cuota deja de esperarse en el presupuesto
 *  Fuera del presupuesto = plata de ahorros o de un ingreso extra: no infla la
 *  deuda pagada del mes ni el pilar Carga de deuda, y no compite con el plan. */
function addLoanPayment(t){
  const ss=SS(), st=ss.getSheetByName(S.set), r=Number(t.loanRow);
  if(r<LN0||r>LNN) throw new Error('Escoge el crédito.');
  const fila=st.getRange(r,9,1,16).getValues()[0];                  // I..X
  const nombre=String(fila[0]||'').trim();
  if(!nombre) throw new Error('Ese crédito ya no existe.');
  const saldo=nn_(fila[1]), curLoan=(String(fila[2]||'COP')==='USD')?'USD':'COP';
  const total=(t.mode==='total');
  const amt=Math.abs(Number(t.amount));
  if(!isFinite(amt)||amt<=0) throw new Error('Escribe cuánto pagaste.');
  if(!t.account) throw new Error('Escoge de qué cuenta salió la plata.');
  let cat=String(fila[15]||'').trim();
  if(!cat){                                       // sin categoría ligada: se crea una
    const l=lock_();
    try{
      cat=nuevaCategoriaDeuda_(st,'🏦 Cuota '+nombre.replace(/^[^\wÁÉÍÓÚÑáéíóúñ]+/,''),0);
      st.getRange(r,24).setValue(cat);
      SpreadsheetApp.flush();
    } finally { try{l.releaseLock();}catch(e){} }
  }
  const fuera=(t.origen!=='presupuesto');
  const res=addTransaction({period:t.period, date:t.date, desc:String(t.desc||'').trim()||
      ((total?'Pago total ':'Abono a capital ')+nombre),
    category:cat, amount:amt, currency:t.currency||curLoan, account:t.account, card:'',
    cuotas:1, rate:0, who:t.who||'', fuera:fuera,
    notes:(total?'Pago total del crédito ':'Abono a capital del crédito ')+nombre+
      (fuera?' · fuera del presupuesto (ahorro o ingreso extra)':'')});
  /* El abono va completo a capital: el saldo baja peso por peso, en la moneda del crédito. */
  const cur=(t.currency==='USD')?'USD':'COP';
  let enMoneda=amt;
  if(cur!==curLoan) enMoneda=(cur==='USD')? amt*fxRate_() : amt/fxRate_();
  const nuevo=total? 0 : Math.max(0, saldo-enMoneda);
  setLoanBalance(r, nuevo, t.date);
  let aviso='';
  if(total || nuevo===0){
    /* setLoanBalance ya dejó la cuota en 0 en el presupuesto (saldo en cero). */
    aviso='Crédito "'+nombre+'" en cero. Su cuota ya no se espera en el presupuesto de los meses siguientes. '+
          'Puedes borrarlo de Mis créditos cuando quieras: los pagos registrados se conservan.';
  } else {
    aviso='Saldo de "'+nombre+'": '+(curLoan==='USD'?('US$'+nuevo.toFixed(2)):money_(nuevo))+
          '. Cuando llegue el extracto, confírmalo en Créditos.';
  }
  res.aviso=aviso; res.nuevoSaldo=nuevo;
  return res;
}

/** Actualiza el saldo de un crédito y sella la fecha de hoy. */
/* Un crédito en cero no tiene cuota que esperar: el presupuesto por defecto de
   su categoría (Settings D) pasa a 0, así los meses siguientes no la piden.
   Sin lock: la llama quien ya lo tiene. Devuelve la categoría si cambió algo. */
function sinCuotaEnPresupuesto_(st, r){
  const cat=String(st.getRange(r,24).getValue()||'').trim(); if(!cat) return '';
  /* si otro crédito con saldo usa la misma categoría, su cuota sigue viva */
  const otros=st.getRange(LN0,9,LNN-LN0+1,16).getValues();                // I..X
  for(let i=0;i<otros.length;i++)
    if(LN0+i!==r && otros[i][0] && nn_(otros[i][1])>0 && String(otros[i][15]||'').trim()===cat) return '';
  const v=st.getRange(CAT0,2,CATN-CAT0+1,3).getValues();
  for(let i=0;i<v.length;i++){
    if(String(v[i][0]).trim()!==cat) continue;
    let tocado=false;
    if(nn_(v[i][2])!==0){ st.getRange(CAT0+i,4).setValue(0); tocado=true; }
    /* montos fijados "de aquí en adelante": los meses después del actual quedan en cero */
    try{
      const B=budCols_(), hoy=Utilities.formatDate(new Date(),tz_(),'yyyy-MM');
      const rg=B.sh.getRange(3+i,3,1,B.nper), f=rg.getValues()[0];
      B.pers.forEach(function(q,j){
        if(/^\d{4}-\d{2}$/.test(q) && q>hoy && nn_(f[j])>0){ B.sh.getRange(3+i,3+j).setValue(0); tocado=true; }
      });
    }catch(e){}
    return tocado?cat:'';
  }
  return '';
}
function setLoanBalance(row, balance, fecha){
  const l=lock_();
  try{
    ensureLoanAnchor_();
    const st=SS().getSheetByName(S.set), r=Number(row);
    if(r<LN0||r>LNN) throw new Error('Fila de crédito inválida.');
    const b=Number(balance);
    if(!isFinite(b)||b<0) throw new Error('El saldo debe ser un número mayor o igual a cero.');
    st.getRange(r,10).setValue(b);
    st.getRange(r,23).setValue(fecha? toDate_(fecha) : new Date());
    if(b===0) sinCuotaEnPresupuesto_(st, r);
    SpreadsheetApp.flush();
    return loanTracking_();
  } finally { try{l.releaseLock();}catch(e){} }
}
function setLoanCategory(row, cat){
  ensureLoanAnchor_();
  const st=SS().getSheetByName(S.set), r=Number(row);
  if(r<LN0||r>LNN) throw new Error('Fila de crédito inválida.');
  st.getRange(r,24).setValue(String(cat||''));
  if(nn_(st.getRange(r,10).getValue())===0) sinCuotaEnPresupuesto_(st, r);
  SpreadsheetApp.flush();
  return loanTracking_();
}

/* ═════════════ tarjetas y créditos: crear, editar, borrar ═════════════
   Antes solo se podían dar de alta escribiendo en Settings. Ahora la app
   escribe en las mismas celdas, con las mismas reglas que el resto:
   nunca pisa una fórmula y nunca borra algo que tenga historial colgando. */
const MAX_LOANS=5;   // los motores _avalanche y _snowball calculan 5 créditos
function limpiaSiNoFormula_(rg){
  const f=rg.getFormulas();
  for(let j=0;j<f[0].length;j++) if(!f[0][j]) rg.getCell(1,j+1).clearContent();
}
function getDebtConfig_(){
  const st=SS().getSheetByName(S.set);
  const c=st.getRange(CRD0,9,CRDN-CRD0+1,6).getValues();          // I..N
  const l=st.getRange(LN0,9,LNN-LN0+1,16).getValues();            // I..X
  const cats=st.getRange(CAT0,2,CATN-CAT0+1,2).getValues()
    .filter(function(r){return r[0] && String(r[1]).trim()==='Debt';}).map(function(r){return String(r[0]);});
  return {
    cards:c.map(function(r,i){ return r[0]? {row:CRD0+i, name:String(r[0]), limit:nn_(r[1]), balance:nn_(r[2]),
      date:iso_(r[3]), cut:nn_(r[4]), pay:nn_(r[5])} : null; }).filter(Boolean),
    loans:l.map(function(r,i){ return r[0]? {row:LN0+i, name:String(r[0]), balance:nn_(r[1]), cur:String(r[2]||'COP'),
      rate:nn_(r[3]), freq:String(r[4]||'Mensual'), pay:nn_(r[6]), ins:nn_(r[7]),
      date:iso_(r[14]), cat:String(r[15]||'')} : null; }).filter(Boolean),
    cardSlots:CRDN-CRD0+1, loanMax:MAX_LOANS, debtCats:cats,
    heredadas:herLeer_(st), herSlots:HERN-HER0+1
  };
}
/** Crea (row vacío o 0) o edita una tarjeta. */
function saveCardCfg(row, v){
  const l=lock_();
  try{
    ensureCorteStmt_();
    const ss=SS(), st=ss.getSheetByName(S.set), N=CRDN-CRD0+1;
    const name=String(v.name||'').trim();
    if(!name) throw new Error('Ponle nombre a la tarjeta.');
    const lim=Number(v.limit), bal=Number(v.balance), cut=Math.round(Number(v.cut)), pay=Math.round(Number(v.pay));
    if(!isFinite(lim)||lim<0) throw new Error('El cupo debe ser un número mayor o igual a cero.');
    if(!isFinite(bal)||bal<0) throw new Error('El saldo debe ser un número mayor o igual a cero (lo que debes).');
    if(!(cut>=1&&cut<=31)) throw new Error('El día de corte va de 1 a 31.');
    if(!(pay>=1&&pay<=31)) throw new Error('El día de pago va de 1 a 31.');
    if(!v.date) throw new Error('Falta la fecha del saldo.');
    const nom=st.getRange(CRD0,9,N,1).getValues().flat().map(function(x){return String(x).trim();});
    let r=Number(row)||0, viejo='';
    if(r){
      if(r<CRD0||r>CRDN) throw new Error('Fila de tarjeta inválida.');
      viejo=nom[r-CRD0]; nom[r-CRD0]='';
    } else {
      const i=nom.indexOf('');
      if(i<0) throw new Error('Ya hay '+N+' tarjetas, el máximo de la hoja. Borra una que no uses.');
      r=CRD0+i;
    }
    if(nom.indexOf(name)>=0) throw new Error('Ya hay otra tarjeta llamada "'+name+'".');
    if(accNames_(st).indexOf(name)>=0) throw new Error('Ya hay una cuenta llamada "'+name+'". Usa otro nombre: en los formularios aparecen juntas.');
    st.getRange(r,9,1,6).setValues([[name, lim, bal, toDate_(v.date), cut, pay]]);
    st.getRange(r,12).setNumberFormat('yyyy-mm-dd');
    let mov=0;
    if(viejo && viejo!==name) mov=renombrarTarjeta_(ss,viejo,name);
    SpreadsheetApp.flush();
    return {cfg:getDebtConfig_(), aviso:(mov?('También se renombró en '+mov+' movimiento'+(mov===1?'':'s')+'.'):'')};
  } finally { try{l.releaseLock();}catch(e){} }
}
/* Una tarjeta se nombra en los movimientos (columna K) y en las cuotas heredadas. */
function renombrarTarjeta_(ss,viejo,nuevo){
  const tx=ss.getSheetByName(S.tx), last=tx.getLastRow(); let n=0;
  if(last>=TX0){
    const rg=tx.getRange(TX0,CC.card,last-TX0+1,1), v=rg.getValues();
    for(let i=0;i<v.length;i++) if(String(v[i][0]).trim()===viejo){ v[i][0]=nuevo; n++; }
    if(n) rg.setValues(v);
    renombraNotas_(tx,viejo,nuevo);
  }
  const st=ss.getSheetByName(S.set), h=st.getRange(108,2,12,1), hv=h.getValues(); let m=0;
  for(let i=0;i<hv.length;i++) if(String(hv[i][0]).trim()===viejo){ hv[i][0]=nuevo; m++; }
  if(m) h.setValues(hv);
  return n;
}
function deleteCardCfg(row){
  const l=lock_();
  try{
    const ss=SS(), st=ss.getSheetByName(S.set), r=Number(row);
    if(r<CRD0||r>CRDN) throw new Error('Fila de tarjeta inválida.');
    const name=String(st.getRange(r,9).getValue()).trim();
    if(!name) return {cfg:getDebtConfig_(), aviso:''};
    const tx=ss.getSheetByName(S.tx), last=tx.getLastRow(); let usos=0;
    if(last>=TX0) tx.getRange(TX0,CC.card,last-TX0+1,1).getValues().forEach(function(x){ if(String(x[0]).trim()===name) usos++; });
    if(usos) throw new Error('"'+name+'" tiene '+usos+' movimiento'+(usos===1?'':'s')+'. Borrarla dejaría ese historial sin tarjeta. '+
      'Si ya no la usas, déjala con saldo cero.');
    const her=st.getRange(108,2,12,1).getValues().flat().filter(function(x){return String(x).trim()===name;}).length;
    if(her) throw new Error('"'+name+'" tiene '+her+' compra'+(her===1?'':'s')+' a cuotas heredada'+(her===1?'':'s')+' (Tarjetas → Mis tarjetas → Compras a cuotas que ya venían). Bórralas primero.');
    limpiaSiNoFormula_(st.getRange(r,9,1,9));                  // I..Q, sin tocar fórmulas
    SpreadsheetApp.flush();
    return {cfg:getDebtConfig_(), aviso:'Tarjeta "'+name+'" borrada.'};
  } finally { try{l.releaseLock();}catch(e){} }
}
/* El orden de pago sale de la tasa (avalancha) y del saldo (bola de nieve).
   Las hojas viejas lo tenían escrito a mano: aquí se vuelve fórmula. */
function ensureLoanOrder_(st){
  if(st.getRange(LN0,21).getFormula()) return;
  const U=[], V=[];
  for(let r=LN0;r<=LNN;r++){
    U.push(['=IF($I'+r+'="","",COUNTIFS($Q$'+LN0+':$Q$'+LNN+',">"&$Q'+r+',$I$'+LN0+':$I$'+LNN+',"<>")'+
            '+COUNTIFS($Q$'+LN0+':$Q'+r+',$Q'+r+',$I$'+LN0+':$I'+r+',"<>"))']);
    V.push(['=IF($I'+r+'="","",COUNTIFS($S$'+LN0+':$S$'+LNN+',"<"&$S'+r+',$I$'+LN0+':$I$'+LNN+',"<>")'+
            '+COUNTIFS($S$'+LN0+':$S'+r+',$S'+r+',$I$'+LN0+':$I'+r+',"<>"))']);
  }
  st.getRange(LN0,21,LNN-LN0+1,1).setFormulas(U);
  st.getRange(LN0,22,LNN-LN0+1,1).setFormulas(V);
}
/* Crea una categoría de tipo Deuda en la primera fila libre. Sin lock: la llama
   quien ya lo tiene. */
function nuevaCategoriaDeuda_(st,name,def){
  const v=st.getRange(CAT0,2,CATN-CAT0+1,1).getValues().flat().map(function(x){return String(x).trim();});
  if(v.indexOf(name)>=0) return name;
  const i=v.indexOf('');
  if(i<0) throw new Error('No hay filas libres para crear la categoría de la cuota.');
  st.getRange(CAT0+i,2,1,3).setValues([[name,'Debt',Math.round(Number(def)||0)]]);
  return name;
}
/** Crea (row vacío o 0) o edita un crédito.
 *  v.rate es la tasa POR PERIODO (mensual o quincenal) como fracción: 0.012 = 1,2%. */
function saveLoanCfg(row, v){
  const l=lock_();
  try{
    ensureLoanAnchor_();
    const ss=SS(), st=ss.getSheetByName(S.set), N=LNN-LN0+1;
    ensureLoanOrder_(st);
    const name=String(v.name||'').trim();
    if(!name) throw new Error('Ponle nombre al crédito.');
    const bal=Number(v.balance), rate=Number(v.rate), pay=Number(v.pay), ins=Number(v.ins)||0;
    const cur=(v.cur==='USD')?'USD':'COP', freq=(v.freq==='Quincenal')?'Quincenal':'Mensual';
    if(!isFinite(bal)||bal<0) throw new Error('El saldo debe ser un número mayor o igual a cero.');
    if(!isFinite(rate)||rate<0||rate>=0.2) throw new Error('La tasa no parece válida. Revisa si escribiste la anual donde va la mensual.');
    if(!isFinite(pay)||pay<=0) throw new Error('La cuota debe ser mayor que cero.');
    if(!isFinite(ins)||ins<0) throw new Error('El seguro debe ser cero o más.');
    if(!v.date) throw new Error('Falta la fecha del saldo.');
    const nom=st.getRange(LN0,9,N,1).getValues().flat().map(function(x){return String(x).trim();});
    let r=Number(row)||0;
    if(r){
      if(r<LN0||r>LNN) throw new Error('Fila de crédito inválida.');
      nom[r-LN0]='';
    } else {
      const usados=nom.filter(String).length;
      if(usados>=MAX_LOANS) throw new Error('Ya hay '+usados+' créditos. La estrategia de pago calcula hasta '+MAX_LOANS+
        ': con uno más, los meses y el interés saldrían mal sin avisar.');
      r=LN0+nom.indexOf('');
    }
    if(nom.indexOf(name)>=0) throw new Error('Ya hay otro crédito llamado "'+name+'".');
    let cat=String(v.cat||'').trim();
    if(cat==='__nueva__'){
      const porMes=pay*(freq==='Quincenal'?2:1)*(cur==='USD'?fxRate_():1);
      cat=nuevaCategoriaDeuda_(st,'🏦 Cuota '+name.replace(/^[^\wÁÉÍÓÚÑáéíóúñ]+/,''),porMes);
    }
    st.getRange(r,9,1,5).setValues([[name, bal, cur, rate, freq]]);   // I..M
    st.getRange(r,15,1,2).setValues([[pay, ins]]);                    // O..P
    st.getRange(r,23,1,2).setValues([[toDate_(v.date), cat]]);        // W..X
    if(bal===0) sinCuotaEnPresupuesto_(st, r);
    st.getRange(r,12).setNumberFormat('0.0000%');
    st.getRange(r,23).setNumberFormat('yyyy-mm-dd');
    SpreadsheetApp.flush();
    return {cfg:getDebtConfig_(), aviso:(String(v.cat)==='__nueva__'?('Categoría "'+cat+'" creada para registrar la cuota.'):'')};
  } finally { try{l.releaseLock();}catch(e){} }
}
function deleteLoanCfg(row){
  const l=lock_();
  try{
    const st=SS().getSheetByName(S.set), r=Number(row);
    if(r<LN0||r>LNN) throw new Error('Fila de crédito inválida.');
    const name=String(st.getRange(r,9).getValue()).trim();
    limpiaSiNoFormula_(st.getRange(r,9,1,8));      // I..P
    limpiaSiNoFormula_(st.getRange(r,23,1,2));     // W..X
    SpreadsheetApp.flush();
    return {cfg:getDebtConfig_(), aviso:name?('Crédito "'+name+'" borrado. Su categoría y los pagos ya registrados se conservan.'):''};
  } finally { try{l.releaseLock();}catch(e){} }
}

/* ═════════════ estrategia de deuda ═════════════ */
function getStrategy(){ return conMemo_(function(){ return getStrategy__(); }); }
/* Un crédito pagado (saldo 0) no tiene cuota ni seguro que esperar. Settings R y T
   los calculaban sin mirar el saldo, y por eso el compromiso mensual y el plan
   seguían contando la cuota liberada como si se abonara a los demás créditos.
   Corrige las fórmulas una sola vez; si el crédito vuelve a tener saldo, su
   cuota vuelve sola. */
function ensureCuotaPagada_(ss){
  ss=ss||SS();
  const st=ss.getSheetByName(S.set);
  if(st.getRange(LN0,18).getFormula().replace(/\s/g,'').indexOf('$J'+LN0+'<=0')>=0) return [];
  const R=[], T=[];
  for(let r=LN0;r<=LNN;r++){
    const f=function(c){ return ['=IF($I'+r+'="","",IF($J'+r+'<=0,0,$'+c+r+'*$N'+r+'*IF($K'+r+'="USD",$C$9,1)))']; };
    R.push(f('O')); T.push(f('P'));
  }
  st.getRange(LN0,18,R.length,1).setFormulas(R);
  st.getRange(LN0,20,T.length,1).setFormulas(T);
  SpreadsheetApp.flush();
  return ['Créditos: la cuota de un crédito en cero ya no cuenta en el compromiso ni en el plan.'];
}
/* Misma cuenta que los motores _avalanche y _snowball: interés, cuota, y lo que
   sobra (abono extra + cuotas de los que se van terminando) al primero de la fila. */
function simPlan_(loans, extra, avalancha){
  const L=loans.filter(function(l){return l.b>0;}).map(function(l){return {b:l.b,r:l.r,p:l.p,i:l.i};})
    .sort(function(a,b){ return (avalancha?(b.r-a.r):(a.b-b.b)) || (a.i-b.i); });
  if(!L.length) return {months:0,interest:0};
  const cuotas=L.reduce(function(a,l){return a+l.p;},0);
  let ti=0;
  for(let m=1;m<=480;m++){
    let pag=0;
    L.forEach(function(l){ const i=l.b*l.r; l.b+=i; ti+=i; const q=Math.min(l.b,l.p); l.b-=q; pag+=q; });
    let pool=extra+cuotas-pag;
    L.forEach(function(l){ const q=Math.min(Math.max(0,pool),l.b); l.b-=q; pool-=q; });
    if(L.every(function(l){return l.b<=1;})) return {months:m,interest:ti};
  }
  return {months:null,interest:null};     // la cuota no alcanza a cubrir el interés
}
/* Qué compra el abono extra, con los saldos de hoy. Antes eran cifras fijas en Debt B70:E73. */
function deudasSim_(st){
  return st.getRange(LN0,17,LNN-LN0+1,3).getValues()           // Q tasa/mes, R cuota/mes, S saldo COP
    .map(function(r,i){ return {r:nn_(r[0]),p:nn_(r[1]),b:nn_(r[2]),i:i}; }).filter(function(l){return l.b>0;});
}
function tablaExtra_(L, extra, avalancha){
  if(!L.length) return [];
  const xs=[0,500000,1000000,2000000];
  if(!xs.some(function(x){return Math.round(x)===Math.round(extra);})) xs.push(extra);
  xs.sort(function(a,b){return a-b;});
  const base=simPlan_(L,0,avalancha);
  return xs.map(function(x){ const s=simPlan_(L,x,avalancha);
    return {extra:x, months:s.months, interest:s.interest,
            saved:(x&&base.interest!==null&&s.interest!==null)?Math.max(0,base.interest-s.interest):0}; });
}
function getStrategy__(){
  const ss=SS(), st=ss.getSheetByName(S.set), db=ss.getSheetByName(S.debt);
  try{ ensureCuotaPagada_(ss); }catch(e){}
  const cmp=db.getRange('C59:E62').getValues();     // meses, fecha, interés, desembolso
  const extra=nn_(st.getRange('C12').getValue()), av=String(st.getRange('C13').getValue()||'Avalanche')==='Avalanche';
  const dI=nn_(cmp[2][1])-nn_(cmp[2][0]), dM=nn_(cmp[0][1])-nn_(cmp[0][0]);
  const deudas=deudasSim_(st);
  const mes=function(n){ return n+(n===1?' mes':' meses'); };
  return {
    strategy:String(st.getRange('C13').getValue()||'Avalanche'),
    extra:nn_(st.getRange('C12').getValue()),
    aval:{months:nn_(cmp[0][0]), date:iso_(cmp[1][0]), interest:nn_(cmp[2][0]), outflow:nn_(cmp[3][0])},
    snow:{months:nn_(cmp[0][1]), date:iso_(cmp[1][1]), interest:nn_(cmp[2][1]), outflow:nn_(cmp[3][1])},
    note:(dI>1)?('Con los saldos de hoy, atacar primero la tasa más alta cuesta menos interés'+(dM>0?(' y termina '+mes(dM)+' antes'):'')+' que empezar por el saldo más pequeño.')
              :'Con los saldos de hoy las dos cuestan casi lo mismo. Elige la que vayas a sostener.',
    loans:loanTracking_(),
    cards:cardTracking_(),
    cfg:getDebtConfig_(),
    sim:deudas,                                  // para simular en la app sin volver a la hoja
    table:tablaExtra_(deudas,extra,av)
  };
}
function setStrategy(name){
  if(['Avalanche','Snowball'].indexOf(name)<0) throw new Error('Estrategia inválida.');
  SS().getSheetByName(S.set).getRange('C13').setValue(name);
  SpreadsheetApp.flush(); return getStrategy();
}
function setExtra(n){
  const v=Number(n);
  if(!isFinite(v)||v<0) throw new Error('El abono extra debe ser un número mayor o igual a cero.');
  SS().getSheetByName(S.set).getRange('C12').setValue(v);
  SpreadsheetApp.flush(); return getStrategy();
}

/* Grupo de visualización de las categorías (Settings columna G).
   No toca ningún cálculo: solo cambia cómo se agrupan en Reparto.
   Sirve para juntar cosas que comparten naturaleza aunque tengan tipos distintos
   — por ejemplo seguro de vida, medicina prepagada y seguro del carro bajo "Seguros". */
function ensureGrupo_(ss){
  ss=ss||SS();
  const st=ss.getSheetByName(S.set), log=[];
  if(String(st.getRange(CAT0-1,7).getValue()).indexOf('Grupo')>=0) return log;
  st.getRange(CAT0-1,7).setValue('Grupo (opcional)');
  st.getRange(CAT0-1,7).setWrap(true);
  log.push('Categorías: columna G ahora es "Grupo (opcional)" para agrupar en Reparto.');
  return log;
}
/** Cambia el tipo y/o el grupo de una categoría existente. */
function saveCategoryMeta(cat, type, group){
  const l=lock_();
  try{
    ensureGrupo_();
    const st=SS().getSheetByName(S.set), N=CATN-CAT0+1;
    const v=st.getRange(CAT0,2,N,1).getValues().flat().map(function(x){return String(x).trim();});
    const i=v.indexOf(String(cat).trim());
    if(i<0) throw new Error('No encuentro la categoría "'+cat+'".');
    const ok=['Essential','Variable','Debt','Savings','Investment','Income','Extra'];
    if(type){
      if(ok.indexOf(type)<0) throw new Error('Tipo inválido.');
      st.getRange(CAT0+i,3).setValue(type);
    }
    st.getRange(CAT0+i,7).setValue(String(group||'').trim());
    SpreadsheetApp.flush();
    return true;
  } finally { try{l.releaseLock();}catch(e){} }
}

/* Reparto por persona. Dos naturalezas, dos modos:
     %  proporcional  — arriendo, mercado: cada uno pone una fracción del total.
                        Si el presupuesto cambia, el reparto se ajusta solo.
     $  monto fijo    — Pila, salud: cada uno tiene una cuota propia que no depende
                        del total. Se guarda lo de la persona 1 y lo de la 2 sale por resta,
                        lo que además valida que las dos partes sumen el presupuesto.
   Settings E = el número · Settings F = el modo. */
function ensureShare_(ss){
  ss=ss||SS();
  const st=ss.getSheetByName(S.set), log=[];
  if(String(st.getRange(CAT0-1,6).getValue()).indexOf('Modo')>=0) return log;
  st.getRange(CAT0-1,5).setValue('Parte de persona 1 (% o $)');
  st.getRange(CAT0-1,6).setValue('Modo del reparto');
  st.getRange(CAT0-1,5,1,2).setWrap(true);
  for(let r=CAT0;r<=CATN;r++){
    if(st.getRange(r,2).getValue()){
      if(st.getRange(r,5).getValue()==='') st.getRange(r,5).setValue(50);
      if(st.getRange(r,6).getValue()==='') st.getRange(r,6).setValue('%');
    }
  }
  const dv=SpreadsheetApp.newDataValidation().requireValueInList(['%','$'],true).build();
  st.getRange(CAT0,6,CATN-CAT0+1,1).setDataValidation(dv);
  log.push('Categorías: columnas E y F para repartir el presupuesto entre los dos (por % o por monto).');
  return log;
}
/* Lee el reparto de todas las categorías: {cat: {mode:'%'|'$', val:n}} */
function shareMap_(st){
  st=st||SS().getSheetByName(S.set);
  const out={};
  st.getRange(CAT0,2,CATN-CAT0+1,5).getValues().forEach(function(r){
    if(!r[0]) return;
    out[String(r[0]).trim()]={
      mode:(String(r[4]).trim()==='$')?'$':'%',
      val:(r[3]===''||r[3]===null)?50:nn_(r[3])
    };
  });
  return out;
}
function saveShare(cat, mode, value){
  const l=lock_();
  try{
    ensureShare_();
    const st=SS().getSheetByName(S.set), N=CATN-CAT0+1;
    const v=st.getRange(CAT0,2,N,1).getValues().flat().map(function(x){return String(x).trim();});
    const i=v.indexOf(String(cat).trim());
    if(i<0) throw new Error('No encuentro la categoría "'+cat+'".');
    const m=(mode==='$')?'$':'%';
    let p=Number(value);
    if(!isFinite(p)||p<0) p=0;
    if(m==='%') p=Math.max(0,Math.min(100,Math.round(p)));
    st.getRange(CAT0+i,5).setValue(p);
    st.getRange(CAT0+i,6).setValue(m);
    SpreadsheetApp.flush();
    return true;
  } finally { try{l.releaseLock();}catch(e){} }
}
/* Personas del hogar: Settings B79 y B80. B81 es "Both" (gastos de los dos) y no se toca.
   El reparto por categoría se guarda por posición (persona 1 / persona 2), no por nombre,
   pero los movimientos guardan el nombre en Quién: al renombrar se corrigen también,
   para que el reparto, el cierre y el presupuesto por persona los sigan encontrando. */
function savePeople(a, b){
  const l=lock_();
  try{
    const ss=SS(), st=ss.getSheetByName(S.set);
    const limpio=function(x){ return String(x==null?'':x).replace(/\s+/g,' ').trim(); };
    const nuevo=[limpio(a), limpio(b)];
    if(!nuevo[0]) throw new Error('Escribe el nombre de la primera persona.');
    nuevo.forEach(function(n){
      if(n.length>30) throw new Error('"'+n+'" es muy largo: máximo 30 letras.');
      if(/^(both|ambos|sin asignar)$/i.test(n)) throw new Error('"'+n+'" está reservado. Usa otro nombre.');
    });
    if(nuevo[1] && nuevo[0].toLowerCase()===nuevo[1].toLowerCase())
      throw new Error('Las dos personas no pueden llamarse igual.');
    const viejo=st.getRange(PPL0,2,2,1).getValues().map(function(r){ return limpio(r[0]); });
    const tx=ss.getSheetByName(S.tx), last=tx.getLastRow();
    const rg=(last>=TX0)? tx.getRange(TX0,CC.who,last-TX0+1,1) : null, v=rg? rg.getValues() : [];
    if(viejo[1] && !nuevo[1]){
      let k=0; v.forEach(function(r){ if(limpio(r[0])===viejo[1]) k++; });
      if(k) throw new Error(viejo[1]+' tiene '+k+' movimiento'+(k===1?'':'s')+'. Para quitarla, cámbiales primero el Quién en Movimientos.');
    }
    /* Los dos cambios a la vez: así también funciona intercambiar los nombres. */
    const mapa={};
    for(let i=0;i<2;i++) if(viejo[i] && nuevo[i] && viejo[i]!==nuevo[i]) mapa[viejo[i]]=nuevo[i];
    let n=0;
    if(Object.keys(mapa).length){
      v.forEach(function(r){ const k=limpio(r[0]); if(mapa.hasOwnProperty(k)){ r[0]=mapa[k]; n++; } });
      if(n) rg.setValues(v);
    }
    st.getRange(PPL0,2,2,1).setValues([[nuevo[0]],[nuevo[1]]]);
    if(limpio(st.getRange(PPLN,2).getValue())==='') st.getRange(PPLN,2).setValue('Both');
    SpreadsheetApp.flush();
    return { people: st.getRange(PPL0,2,PPLN-PPL0+1,1).getValues().flat().map(limpio).filter(String),
             aviso: n? ('También se corrigió en '+n+' movimiento'+(n===1?'':'s')+'.') : '' };
  } finally { try{ l.releaseLock(); }catch(e){} }
}

/* ═════════════ ajustes del hogar desde la app ═════════════
   Lo que antes había que escribir en Settings: tasa del dólar (C9), meses de
   colchón (C10), rentabilidad esperada (C11), abono extra (C12), meta de ahorro
   (C14), deuda al empezar (C15) y el mes de arranque (D79 en adelante). */
const TASA_VIVO_='GOOGLEFINANCE';
function getHogar(){ return conMemo_(function(){ return getHogar__(); }); }
function getHogar__(){
  const ss=SS(), st=ss.getSheetByName(S.set);
  const f9=String(st.getRange('C9').getFormula()||'');
  return {
    rate:nn_(st.getRange('C9').getValue()), rateLive:f9.toUpperCase().indexOf(TASA_VIVO_)>=0,
    months:nn_(st.getRange('C10').getValue()), ret:nn_(st.getRange('C11').getValue()),
    extra:nn_(st.getRange('C12').getValue()), goal:nn_(st.getRange('C14').getValue()),
    debtStart:nn_(st.getRange('C15').getValue()),
    first:per_(st.getRange(PER0,4).getValue()),
    txEmpty: nextRow_(ss.getSheetByName(S.tx))<=TX0,
    people:col_(S.set,'B'+PPL0+':B'+(PPL0+1)).map(String)
  };
}
function saveHogar(v){
  const l=lock_();
  try{
    v=v||{};
    const st=SS().getSheetByName(S.set);
    const num=function(x,nombre,min,max){
      const n=Number(x);
      if(x===''||x===null||x===undefined||!isFinite(n)) throw new Error('Falta '+nombre+'.');
      if(n<min||n>max) throw new Error(nombre.charAt(0).toUpperCase()+nombre.slice(1)+' debe estar entre '+min+' y '+max+'.');
      return n;
    };
    const months=num(v.months,'los meses de colchón',0,36);
    const goal=num(v.goal,'la meta de ahorro mensual',0,1e12);
    const extra=num(v.extra,'el abono extra mensual',0,1e12);
    const debt=num(v.debtStart,'la deuda al empezar',0,1e13);
    const ret=num(v.ret,'la rentabilidad esperada',-50,100)/100;
    if(v.rateLive){
      const hoy=nn_(st.getRange('C9').getValue())||4000;
      if(String(st.getRange('C9').getFormula()||'').toUpperCase().indexOf(TASA_VIVO_)<0)
        st.getRange('C9').setFormula('=IFERROR(GOOGLEFINANCE("CURRENCY:USDCOP"),'+Math.round(hoy)+')');
    } else {
      st.getRange('C9').setValue(num(v.rate,'la tasa del dólar',100,100000));
    }
    st.getRange('C10').setValue(months);
    st.getRange('C11').setValue(ret);
    st.getRange('C12').setValue(extra);
    st.getRange('C14').setValue(goal);
    st.getRange('C15').setValue(debt);
    SpreadsheetApp.flush();
    return getHogar__();
  } finally { try{ l.releaseLock(); }catch(e){} }
}
/* El mes de arranque: los 24 periodos empiezan en el mes escogido. Igual que
   el menú, solo con el registro vacío: con movimientos, mover los periodos
   dejaría meses con datos fuera de la lista. */
function empezarEnMes(p){
  const l=lock_();
  try{
    const m=String(p||'').match(/^(\d{4})-(\d{2})$/);
    if(!m || Number(m[2])<1 || Number(m[2])>12) throw new Error('Escoge un mes válido.');
    const ss=SS(), hoy=new Date(), d=new Date(Number(m[1]),Number(m[2])-1,1);
    const dif=(d.getFullYear()-hoy.getFullYear())*12+(d.getMonth()-hoy.getMonth());
    if(dif<-24||dif>3) throw new Error('El mes de arranque debe estar entre dos años atrás y tres meses adelante.');
    if(nextRow_(ss.getSheetByName(S.tx))>TX0)
      throw new Error('Ya hay movimientos registrados. El mes de arranque solo se cambia con el registro vacío.');
    return {first:periodosDesde_(ss,d)};
  } finally { try{ l.releaseLock(); }catch(e){} }
}

/* ═════════════ compras a cuotas heredadas (Settings B108:M119) ═════════════
   Las que ya venían en el extracto antes de la fecha del saldo de la tarjeta.
   B tarjeta · C compra · D fecha · E valor total · F cuotas · G cuotas ya
   facturadas en ese extracto · H tasa M.V.; I..M son fórmulas.
   La fórmula de I ("cortes desde el ancla") usaba la fecha del saldo de la
   PRIMERA tarjeta para todas las compras: ahora busca la de la tarjeta de cada
   compra. Se reescriben I..M de las 12 filas cada vez que se guarda una. */
const HER0=108, HERN=119;
function herFormulas_(r){
  const corte='MIN(IFERROR(INDEX($M$'+CRD0+':$M$'+CRDN+',MATCH($B'+r+',$I$'+CRD0+':$I$'+CRDN+',0)),31),DAY(EOMONTH(@,0)))';
  const ancla='IFERROR(INDEX($L$'+CRD0+':$L$'+CRDN+',MATCH($B'+r+',$I$'+CRD0+':$I$'+CRDN+',0)),TODAY())';
  const idx=function(x){ return '(YEAR('+x+')*12+MONTH('+x+')+IF(DAY('+x+')>='+corte.replace('@',x)+',1,0))'; };
  return [
    '=IF($B'+r+'="","",MAX(0,'+idx('TODAY()')+'-'+idx(ancla)+'))',
    '=IF($B'+r+'="","",MIN($F'+r+',$G'+r+'+$I'+r+'))',
    '=IF($B'+r+'="","",$F'+r+'-$J'+r+')',
    '=IF(OR($B'+r+'="",N($F'+r+')=0),"",$K'+r+'*$E'+r+'/$F'+r+')',
    '=IF(OR($B'+r+'="",N($F'+r+')=0),"",$H'+r+'*($E'+r+'/$F'+r+')*$K'+r+'*($K'+r+'+1)/2)'
  ];
}
function herLeer_(st){
  st=st||SS().getSheetByName(S.set);
  return st.getRange(HER0,2,HERN-HER0+1,12).getValues().map(function(r,i){
    if(!String(r[0]).trim()) return null;
    return {i:i, card:String(r[0]).trim(), desc:String(r[1]||''), date:iso_(r[2]), total:nn_(r[3]),
      cuotas:nn_(r[4]), billed:nn_(r[5]), rate:nn_(r[6]), left:nn_(r[9]), pending:nn_(r[10]), interest:nn_(r[11])};
  }).filter(Boolean);
}
function saveHeredada(i, v){
  const l=lock_();
  try{
    const ss=SS(), st=ss.getSheetByName(S.set), N=HERN-HER0+1;
    let k=Number(i);
    if(!(k>=0&&k<N)){
      const libres=st.getRange(HER0,2,N,1).getValues().map(function(x,j){return String(x[0]).trim()?-1:j;}).filter(function(j){return j>=0;});
      if(!libres.length) throw new Error('Ya están las '+N+' compras heredadas que caben. Borra una que ya haya terminado.');
      k=libres[0];
    }
    v=v||{};
    const card=String(v.card||'').trim();
    const tarjetas=st.getRange(CRD0,9,CRDN-CRD0+1,1).getValues().flat().map(function(x){return String(x).trim();}).filter(String);
    if(tarjetas.indexOf(card)<0) throw new Error('Escoge la tarjeta.');
    const desc=String(v.desc||'').trim(); if(!desc) throw new Error('Escribe qué compraste.');
    const total=Number(v.total), cuotas=Math.round(Number(v.cuotas)), billed=Math.round(Number(v.billed)), rate=Number(v.rate||0)/100;
    if(!(total>0)) throw new Error('El valor total debe ser mayor que cero.');
    if(!(cuotas>=2&&cuotas<=120)) throw new Error('Las cuotas van de 2 a 120.');
    if(!(billed>=0&&billed<cuotas)) throw new Error('Las cuotas ya cobradas van de 0 a '+(cuotas-1)+'. Si ya se pagaron todas, no hace falta registrarla.');
    if(!(rate>=0&&rate<0.1)) throw new Error('La tasa mensual va de 0% a 10%.');
    const m=String(v.date||'').match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if(!m) throw new Error('Falta la fecha de la compra.');
    const r=HER0+k;
    st.getRange(r,2,1,7).setValues([[card, desc, new Date(Number(m[1]),Number(m[2])-1,Number(m[3]),12), total, cuotas, billed, rate]]);
    for(let x=HER0;x<=HERN;x++) st.getRange(x,9,1,5).setFormulas([herFormulas_(x)]);
    SpreadsheetApp.flush();
    return {cfg:getDebtConfig_(), aviso:'Compra a cuotas guardada.'};
  } finally { try{ l.releaseLock(); }catch(e){} }
}
function deleteHeredada(i){
  const l=lock_();
  try{
    const k=Number(i), N=HERN-HER0+1;
    if(!(k>=0&&k<N)) throw new Error('Compra inválida.');
    SS().getSheetByName(S.set).getRange(HER0+k,2,1,7).clearContent();
    SpreadsheetApp.flush();
    return {cfg:getDebtConfig_(), aviso:'Compra a cuotas borrada.'};
  } finally { try{ l.releaseLock(); }catch(e){} }
}

/* ═════════════ presupuesto por mes ═════════════ */
/* Cuotas mes a mes.
   Una compra a N cuotas no se paga completa el mes que se hace. Tres columnas en
   Transactions dicen CUÁNDO cobra cada movimiento y CUÁNTO cobra cada mes:
     T = primer mes que cobra — del PERIODO, no de la fecha, para respetar los pagos anticipados
     U = último mes que cobra = T + cuotas - 1
     V = cuánto cobra cada mes = la cuota si son varias, el total si es una

   Las fórmulas apuntan al rango DIRECTO (Transactions!$T$7:$T$2406) y no a rangos
   con nombre. Un SUMIFS contra un nombre que no existe devuelve #NAME?, que el
   servidor lee como 0: todo el tablero se ve vacío sin un solo mensaje de error.
   Sin nombres de por medio, esa falla no puede ocurrir.

   Tampoco lleva guarda de "ya está hecho": correrla de nuevo repara. */
function ensureCuotas_(ss){
  ss=ss||SS();
  const tx=ss.getSheetByName(S.tx), log=[], TXN=2406;
  const R0='$'+TX0, R1='$'+TXN, T='Transactions!$T'+R0+':$T'+R1,
        U='Transactions!$U'+R0+':$U'+R1, V='Transactions!$V'+R0+':$V'+R1,
        CAT='Transactions!$E'+R0+':$E'+R1, TIP='Transactions!$F'+R0+':$F'+R1,
        WHO='Transactions!$L'+R0+':$L'+R1,
        FUE='Transactions!$W'+R0+':$W'+R1;
  if(tx.getMaxColumns()<24) tx.insertColumnsAfter(tx.getMaxColumns(),24-tx.getMaxColumns());
  tx.getRange(6,20,1,5).setValues([['Mes ini','Mes fin','Cargo del mes',
                                    'Fuera del presupuesto','No cuenta']]);
  tx.getRange(6,23,1,2).setWrap(true);
  const A=[],B=[],C=[],D=[], mas=accMas_(ss.getSheetByName(S.set));
  for(let r=TX0;r<=TXN;r++){
    A.push(['=IF($B'+r+'="","",IFERROR(VALUE(LEFT($B'+r+',4))*12+VALUE(MID($B'+r+',6,2)),""))']);
    B.push(['=IF(N($T'+r+')=0,"",$T'+r+'+MAX(1,N($M'+r+'))-1)']);
    C.push(['=IF($B'+r+'="","",IF(N($M'+r+')>1,N($O'+r+'),N($I'+r+')))']);
    /* Un movimiento queda FUERA del presupuesto si lo marcaste a mano (columna X)
       o si su cuenta está marcada como dinero ajeno. Lo segundo se recalcula solo:
       marcar una cuenta como ajena saca también su historial de las cifras. */
    D.push([fueraF_(r,mas)]);
  }
  tx.getRange(TX0,20,A.length,1).setFormulas(A);
  tx.getRange(TX0,21,B.length,1).setFormulas(B);
  tx.getRange(TX0,22,C.length,1).setFormulas(C);
  tx.getRange(TX0,22,C.length,1).setNumberFormat('#,##0');
  tx.getRange(TX0,23,D.length,1).setFormulas(D);

  const bs=ss.getSheetByName(S.bud), NC=CATN-CAT0+1;
  bs.getRange('B7').setValue('Mes índice');
  bs.getRange('C7').setFormula('=VALUE(LEFT(ACTIVE_PERIOD,4))*12+VALUE(MID(ACTIVE_PERIOD,6,2))');
  for(let i=0;i<NC;i++){
    const r=9+i, F=V+','+CAT+',$B'+r+','+T+',"<="&$C$7,'+U+',">="&$C$7,'+FUE+',"No"';
    bs.getRange(r,5 ).setFormula('=IF($B'+r+'="","",SUMIFS('+F+'))');
    bs.getRange(r,9 ).setFormula('=IF(OR($B'+r+'="",Settings!$B$'+PPL0+'=""),"",SUMIFS('+F+','+WHO+',Settings!$B$'+PPL0+'))');
    bs.getRange(r,10).setFormula('=IF(OR($B'+r+'="",Settings!$B$'+(PPL0+1)+'=""),"",SUMIFS('+F+','+WHO+',Settings!$B$'+(PPL0+1)+'))');
  }
  /* Los encabezados de esas dos columnas son los nombres de Settings: al
     cambiar un nombre allá, cambia aquí y en las fórmulas a la vez. */
  bs.getRange(8,9 ).setFormula('=IF(Settings!$B$'+PPL0+'="","Persona 1",Settings!$B$'+PPL0+')');
  bs.getRange(8,10).setFormula('=IF(Settings!$B$'+(PPL0+1)+'="","Persona 2",Settings!$B$'+(PPL0+1)+')');
  const cx=ss.getSheetByName(S.calc);
  cx.getRange(6,20).setValue('Mes índice');
  const TP={3:'Income',4:'Essential',5:'Variable',6:'Debt',7:'Savings',8:'Investment'};
  for(let i=0;i<24;i++){
    const r=7+i;
    cx.getRange(r,20).setFormula('=IF($B'+r+'="","",VALUE(LEFT($B'+r+',4))*12+VALUE(MID($B'+r+',6,2)))');
    Object.keys(TP).forEach(function(c){
      cx.getRange(r,Number(c)).setFormula('=SUMIFS('+V+','+T+',"<="&$T'+r+','+U+',">="&$T'+r+','+
        TIP+',"'+TP[c]+'",'+FUE+',"No")');
    });
    cx.getRange(r,9).setFormula('=SUMIFS('+V+','+T+',"<="&$T'+r+','+U+',">="&$T'+r+','+CAT+',"",'+FUE+',"No")');
  }
  SpreadsheetApp.flush();
  log.push('Motor de cuotas reconstruido. Columna W: lo que queda fuera del presupuesto '+
           '(marcado a mano en X, o por caer en una cuenta de dinero ajeno).');
  return log;
}

/* Crea y deja lista la maquinaria del presupuesto por mes.
   Es idempotente y se llama sola desde la app, así que nadie queda bloqueado
   por no haber corrido el menú. Devuelve un registro de lo que hizo. */
function ensureBud_(ss){
  ss=ss||SS();
  const log=[], NCAT=CATN-CAT0+1, NPER=PERN-PER0+1;
  let bu=ss.getSheetByName('_bud'), nueva=false;
  if(!bu){
    /* tolera nombres parecidos: "bud", "_Bud", "_bud " ... */
    const alias=ss.getSheets().filter(function(sh){
      return sh.getName().trim().toLowerCase().replace(/^_+/,'')==='bud';
    })[0];
    if(alias){ alias.setName('_bud'); bu=alias; log.push('La hoja "'+alias.getName()+'" se renombró a _bud.'); }
  }
  if(!bu){ bu=ss.insertSheet('_bud'); nueva=true; log.push('Hoja _bud creada.'); }

  bu.getRange('B1').setValue('PRESUPUESTO POR MES · vacío = usa el valor por defecto de Settings · número = presupuesto de ese mes · "x" = no aplica ese mes');
  bu.getRange(2,2).setValue('Categoría');
  for(let j=0;j<NPER;j++) bu.getRange(2,3+j).setFormula('=IF(Settings!$D$'+(PER0+j)+'="","",Settings!$D$'+(PER0+j)+')');
  bu.getRange(2,3,1,NPER).setNumberFormat('@');
  for(let i=0;i<NCAT;i++) bu.getRange(3+i,2).setFormula('=IF(Settings!$B$'+(CAT0+i)+'="","",Settings!$B$'+(CAT0+i)+')');
  bu.getRange(2,2,NCAT+1,NPER+1).setFontSize(9);
  bu.setColumnWidth(2,220);
  try{ bu.setFrozenRows(2); bu.setFrozenColumns(2); }catch(e){}
  if(nueva){
    try{
      ss.setActiveSheet(ss.getSheetByName(S.dash));   // no se puede ocultar la hoja activa
      bu.hideSheet();
      log.push('_bud quedó oculta. Para verla: clic derecho en una pestaña → Mostrar hoja.');
    }catch(e){
      log.push('_bud quedó VISIBLE. Ocúltala: clic derecho en su pestaña → Ocultar hoja.');
    }
  }

  /* Budget: M = ajuste del mes · N = estado · D = presupuesto efectivo */
  const bs=ss.getSheetByName(S.bud), LAST=String.fromCharCode(66+NPER);
  const yaEsta=String(bs.getRange(9,13).getFormula()||'').indexOf('_bud')>=0;
  if(!yaEsta){
    for(let i=0;i<NCAT;i++){
      const r=9+i, s2=CAT0+i;
      bs.getRange(r,13).setFormula('=IF($B'+r+'="","",IFERROR(INDEX(_bud!$C$3:$'+LAST+'$'+(2+NCAT)+
        ',MATCH($B'+r+',_bud!$B$3:$B$'+(2+NCAT)+',0),MATCH(ACTIVE_PERIOD,_bud!$C$2:$'+LAST+'$2,0)),""))');
      bs.getRange(r,14).setFormula('=IF($B'+r+'="","",IF($M'+r+'="","hereda",IF(LOWER($M'+r+')="x","no aplica","propio del mes")))');
      bs.getRange(r,4).setFormula('=IF($B'+r+'="","",IF($M'+r+'="",N(Settings!$D'+s2+
        '),IF(LOWER($M'+r+')="x",0,N($M'+r+'))))');
    }
    bs.getRange(8,13).setValue('Ajuste del mes');
    bs.getRange(8,14).setValue('¿Aplica?');
    bs.getRange(8,13,1,2).setWrap(true);
    bs.getRange(6,5).setValue('El presupuesto de cada mes se edita desde la app (pestaña Presupuesto). El valor por defecto vive en Settings columna Budget.');
    log.push('Budget conectado al presupuesto por mes (columnas M y N).');
  }
  SpreadsheetApp.flush();
  return log;
}

/* Radiografía del motor mensual. Cuando una cifra sale en cero y no se sabe por qué,
   esto dice exactamente en qué eslabón se rompió la cadena. */
function revisarMotor(){
  const ss=SS(), out=[];
  const tx=ss.getSheetByName(S.tx), cx=ss.getSheetByName(S.calc), st=ss.getSheetByName(S.set);
  const nombres=ss.getNamedRanges().map(function(n){return n.getName();});
  ['TX_TYPE','TX_CAT','TX_COP','TX_FLOW','ACTIVE_PERIOD'].forEach(function(n){
    out.push((nombres.indexOf(n)>=0?'OK   ':'FALTA') + '  rango con nombre ' + n);
  });
  out.push('');
  out.push('Transactions fila 7:');
  out.push('   B7 periodo = ' + JSON.stringify(tx.getRange(7,2).getValue()) +
           '  (formato ' + tx.getRange(7,2).getNumberFormat() + ')');
  out.push('   T7 mes ini = ' + JSON.stringify(tx.getRange(7,20).getValue()));
  out.push('   U7 mes fin = ' + JSON.stringify(tx.getRange(7,21).getValue()));
  out.push('   V7 cargo   = ' + JSON.stringify(tx.getRange(7,22).getValue()));
  out.push('   F7 tipo    = ' + JSON.stringify(tx.getRange(7,6).getValue()));
  out.push('');
  out.push('_calc fila 7 (' + JSON.stringify(cx.getRange(7,2).getValue()) + '):');
  out.push('   T7 índice   = ' + JSON.stringify(cx.getRange(7,20).getValue()));
  ['C ingreso','D esencial','E variable','F deuda','G ahorro','H inversión','M base fija']
    .forEach(function(lbl,i){
      const col=[3,4,5,6,7,8,13][i];
      out.push('   ' + lbl + ' = ' + JSON.stringify(cx.getRange(7,col).getValue()));
    });
  out.push('');
  out.push('Métricas:');
  [[31,'C31 suma de ingresos'],[32,'C32 periodos con datos'],[45,'C45 base fija promedio'],
   [46,'C46 meta del colchón'],[47,'C47 colchón actual'],[48,'C48 meses cubiertos'],
   [74,'C74 cuentas de ahorro']].forEach(function(p){
    out.push('   ' + p[1] + ' = ' + JSON.stringify(cx.getRange(p[0],3).getValue()));
  });
  out.push('   Settings C10 meses de colchón = ' + JSON.stringify(st.getRange('C10').getValue()));
  out.push('   Goals D8 acumulado = ' + JSON.stringify(ss.getSheetByName(S.goals).getRange('D8').getValue()));
  out.push('   Goals L8 fuente    = ' + JSON.stringify(ss.getSheetByName(S.goals).getRange('L8').getValue()));
  const msg=out.join('\n');
  try{ SpreadsheetApp.getUi().alert('Revisión del motor', msg, SpreadsheetApp.getUi().ButtonSet.OK); }catch(e){}
  Logger.log(msg);
  return msg;
}

/* Qué hojas ve el script. Útil cuando algo "no aparece". */
function diagnoseSheets(){
  const n=SS().getSheets().map(function(s){ return (s.isSheetHidden()?'(oculta) ':'')+'"'+s.getName()+'"'; });
  const msg='El script ve estas hojas:\n\n'+n.join('\n');
  try{ SpreadsheetApp.getUi().alert(msg); }catch(e){}
  return n;
}

function budCols_(){
  const ss=SS();
  let bu=ss.getSheetByName('_bud');
  if(!bu){ ensureBud_(ss); bu=ss.getSheetByName('_bud'); }   // se arma sola
  if(!bu) throw new Error('No pude crear la hoja _bud. Revisa que el script tenga permiso de editar la hoja de cálculo.');
  const NCAT=CATN-CAT0+1, NPER=PERN-PER0+1;
  return {sh:bu,ncat:NCAT,nper:NPER,
    cats:bu.getRange(3,2,NCAT,1).getValues().flat().map(String),
    pers:bu.getRange(2,3,1,NPER).getValues()[0].map(per_)};
}
function getBudget(period){ return conMemo_(function(){ return getBudget__(period); }); }
function getBudget__(period){
  const ss=SS(), dash=ss.getSheetByName(S.dash);
  const p=per_(period||dash.getRange('E8').getValue());
  /* Budget!D y E se calculan contra ACTIVE_PERIOD, así que el mes que se edita
     tiene que ser el mes activo o las cifras de "gastado" saldrían de otro mes. */
  if(per_(dash.getRange('E8').getValue())!==p){
    dash.getRange('E8').setNumberFormat('@');
    dash.getRange('E8').setValue(p); SpreadsheetApp.flush();
  }
  const st=ss.getSheetByName(S.set), bs=ss.getSheetByName(S.bud);
  const NCAT=CATN-CAT0+1;
  const base=st.getRange(CAT0,2,NCAT,6).getValues();          // nombre, tipo, default … grupo(G)
  const B=budCols_();
  const ci=B.pers.indexOf(p);
  const ov=(ci>=0)? B.sh.getRange(3,3+ci,NCAT,1).getValues().flat() : new Array(NCAT).fill('');
  const cur=bs.getRange(9,4,NCAT,2).getValues();              // presupuesto efectivo, gastado
  /* atajos del editor: lo planeado el mes anterior y el promedio de los 3 meses previos */
  const ovp=(ci>0)? B.sh.getRange(3,2+ci,NCAT,1).getValues().flat() : null;
  const prom=promGasto_(p,3);
  const items=[];
  for(let i=0;i<NCAT;i++){
    if(!base[i][0]) continue;
    if(base[i][1]==='Transfer') continue;
    const rp=ovp?String(ovp[i]==null?'':ovp[i]).trim():'';
    const cell=ov[i], raw=String(cell==null?'':cell).trim();
    const off=(raw.toLowerCase()==='x');
    const mode = raw==='' ? 'default' : (off ? 'off' : 'custom');
    items.push({i:i, cat:base[i][0], type:base[i][1], group:String(base[i][5]||'').trim(),
      def:nn_(base[i][2]),
      mode:mode,
      value: mode==='default' ? nn_(base[i][2]) : (off ? 0 : nn_(cell)),
      prev: ovp? (rp===''?nn_(base[i][2]):(rp.toLowerCase()==='x'?0:nn_(ovp[i]))) : null,
      avg: prom? Math.round(prom[String(base[i][0]).trim()]||0) : null,
      budget:nn_(cur[i][0]), actual:nn_(cur[i][1])});
  }
  const out=items.reduce(function(a,x){return a+(x.type==='Income'?0:x.value);},0);
  const inc=items.reduce(function(a,x){return a+(x.type==='Income'?x.value:0);},0);
  return {period:p, items:items, periods:B.pers, canEdit:(ci>=0),
          total:out, outflow:out, income:inc, net:inc-out};
}
/* Promedio mensual por categoría en los n meses anteriores a p. Mismo criterio que
   Budget!E: cargo del mes (V), entre mes inicial (T) y final (U), sin lo que va fuera
   del presupuesto (W). Los meses sin ningún registro no cuentan en el promedio. */
function promGasto_(p, n){
  const m=String(p).match(/^(\d{4})-(\d{2})$/); if(!m) return null;
  const k=Number(m[1])*12+Number(m[2]);
  const sh=SS().getSheetByName(S.tx), last=sh.getLastRow(); if(last<TX0) return null;
  const sum={}, hay={};
  sh.getRange(TX0,5,last-TX0+1,19).getValues().forEach(function(r){      // E..W
    const c=String(r[0]||'').trim(), a=Number(r[15]), b=Number(r[16]);
    if(!c || !a || !b || String(r[18]).trim()==='Sí') return;
    for(let q=Math.max(a,k-n);q<=Math.min(b,k-1);q++){ if(q===a) hay[q]=1; sum[c]=(sum[c]||0)+nn_(r[17]); }
  });
  const N=Object.keys(hay).length; if(!N) return null;
  Object.keys(sum).forEach(function(c){ sum[c]=sum[c]/N; });
  return sum;
}
/* mode: 'default' (hereda), 'custom' (valor propio del mes), 'off' (no aplica ese mes).
   adelante=true escribe lo mismo en ese mes y en todos los siguientes de la lista. Se
   escribe mes por mes, y no en el valor por defecto de Settings, porque los meses
   anteriores que heredan ese valor cambiarían también. */
function saveBudget(period, cat, mode, value, adelante){
  const l=lock_();
  try{
    const p=per_(period), B=budCols_();
    const ri=B.cats.indexOf(String(cat)), ci=B.pers.indexOf(p);
    if(ri<0) throw new Error('No encuentro la categoría "'+cat+'".');
    if(ci<0) throw new Error('El periodo '+p+' no está en la lista de Settings.');
    let n=1; if(adelante) while(ci+n<B.nper && B.pers[ci+n]>p) n++;
    const cell=B.sh.getRange(3+ri,3+ci,1,n);
    if(mode==='off') cell.setValue('x');
    else if(mode==='custom'){
      const x=Number(value);
      if(!isFinite(x)||x<0) throw new Error('El presupuesto debe ser un número mayor o igual a cero.');
      cell.setValue(x);
    } else cell.clearContent();
    SpreadsheetApp.flush();
    return getBudget(p);
  } finally { try{l.releaseLock();}catch(e){} }
}
/* Copia el presupuesto de un mes a otro, incluidas las categorías retiradas. */
function copyBudget(from, to){
  const l=lock_();
  try{
    const B=budCols_(), a=B.pers.indexOf(per_(from)), b=B.pers.indexOf(per_(to));
    if(a<0||b<0) throw new Error('Alguno de los dos periodos no existe.');
    if(a===b) throw new Error('Origen y destino son el mismo mes.');
    B.sh.getRange(3,3+b,B.ncat,1).setValues(B.sh.getRange(3,3+a,B.ncat,1).getValues());
    SpreadsheetApp.flush();
    return getBudget(per_(to));
  } finally { try{l.releaseLock();}catch(e){} }
}
/* Crea una categoría nueva. Con periodo, el monto queda en ese mes (y en los
   siguientes si adelante=true) y el valor por defecto en cero, para no meterle
   presupuesto a los meses que ya pasaron. Sin periodo, va a Settings. */
function addCategory(name, type, def, period, adelante){
  const l=lock_();
  try{
    const st=SS().getSheetByName(S.set), NCAT=CATN-CAT0+1;
    const v=st.getRange(CAT0,2,NCAT,1).getValues().flat().map(function(x){return String(x).trim();});
    const nm=String(name||'').trim();
    if(!nm) throw new Error('Ponle nombre a la categoría.');
    if(v.indexOf(nm)>=0) throw new Error('Ya existe una categoría con ese nombre.');
    const ok=['Essential','Variable','Debt','Savings','Investment','Income','Extra'];
    if(ok.indexOf(type)<0) throw new Error('Tipo inválido. Usa: '+ok.join(', '));
    let free=-1;
    for(let i=0;i<v.length;i++) if(!v[i]){ free=CAT0+i; break; }
    if(free<0) throw new Error('No hay filas libres en la tabla de categorías de Settings.');
    st.getRange(free,2).setValue(nm);
    st.getRange(free,3).setValue(type);
    st.getRange(free,4).setValue(period?0:(Number(def)||0));
    SpreadsheetApp.flush();
    if(period) return saveBudget(period,nm,(Number(def)>0?'custom':'default'),Number(def)||0,adelante);
    return getBudget(period);
  } finally { try{l.releaseLock();}catch(e){} }
}

/* ═════════════ movimientos ═════════════ */
/* Normaliza para buscar: minúsculas, sin tildes, sin signos. */
function norm_(v){
  return String(v==null?'':v).toLowerCase()
    .replace(/[áàäâã]/g,'a').replace(/[éèëê]/g,'e').replace(/[íìïî]/g,'i')
    .replace(/[óòöôõ]/g,'o').replace(/[úùüû]/g,'u').replace(/ñ/g,'n')
    .replace(/[^a-z0-9 ]/g,' ').replace(/\s+/g,' ').trim();
}
/* Un término de búsqueda puede ser:
   >50000 / <50000   monto
   2026-08-15 · 15/08 · 15-08   fecha
   cualquier otra cosa: texto contra descripción, categoría, cuenta, tarjeta, quién, notas y periodo. */
function matchTerm_(t, row){
  const m=t.match(/^([<>])\s*([\d.,]+)$/);
  if(m){
    const n=Number(String(m[2]).replace(/[.,]/g,''));
    if(isFinite(n)&&n>0){ const a=Math.abs(row.cop||row.amount||0);
      return m[1]==='>' ? a>n : a<n; }
  }
  const d=t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if(d) return row.iso===d[1]+'-'+('0'+d[2]).slice(-2)+'-'+('0'+d[3]).slice(-2);
  const dm=t.match(/^(\d{1,2})[\/\-](\d{1,2})$/);
  if(dm) return row.iso.slice(5)===('0'+dm[2]).slice(-2)+'-'+('0'+dm[1]).slice(-2);
  return row.hay.indexOf(norm_(t))>=0;
}

/* Búsqueda: recorre todo el registro, no solo el periodo activo.
   scope 'periodo' limita al periodo dado; 'todos' busca en la historia completa. */
/* sort: 'fila'  -> orden en que se agregaron (el último arriba)
         'fecha' -> por fecha del movimiento, más reciente arriba */
function searchTx(q, period, scope, filter, offset, limit, sort){ return conMemo_(function(){ return searchTx__(q, period, scope, filter, offset, limit, sort); }); }
function searchTx__(q, period, scope, filter, offset, limit, sort){
  offset=Number(offset)||0; limit=Number(limit)||20;
  const sh=SS().getSheetByName(S.tx), last=sh.getLastRow();
  if (last<TX0) return {items:[],total:0,more:false};
  const v=sh.getRange(TX0,2,last-TX0+1,23).getValues();
  const pw=(scope==='todos')? '' : per_(period||'');
  const terms=norm_(q).split(' ').filter(String);
  const raw=String(q||'').trim().split(/\s+/).filter(String);   // conserva > < / -
  const hits=[], fx=tasas_(v);
  for (let i=v.length-1;i>=0;i--){
    const r=v[i], type=r[4];
    if (!r[2] && !num_(r[5])) continue;
    if (pw && per_(r[0])!==pw) continue;
    if (filter==='gasto'    && (type==='Income'||type==='Transfer')) continue;
    if (filter==='ingreso'  && type!=='Income')   continue;
    if (filter==='traslado' && type!=='Transfer') continue;
    if (filter==='alerta'   && (r[16]==='OK'||r[16]==='')) continue;
    const row={ iso:iso_(r[1]), cop:num_(r[7]), amount:num_(r[5]),
      hay: norm_([r[2],r[3],r[4],r[8],r[9],r[10],r[15],per_(r[0]),iso_(r[1])].join(' ')) };
    let ok=true;
    for (let k=0;k<raw.length;k++){ if(!matchTerm_(raw[k],row)){ ok=false; break; } }
    if(!ok) continue;
    hits.push({row:TX0+i,date:fdate_(r[1]),iso:iso_(r[1]),desc:r[2],cat:r[3],type:type,
      period:per_(r[0]),
      amount:num_(r[5]),cur:r[6],cop:num_(r[7]),fx:fx(i),account:r[8],card:r[9],who:r[10],
      cuotas:num_(r[11]),rate:num_(r[12]),instalment:num_(r[13]),outstanding:num_(r[14]),
      notes:r[15],check:r[16],fuera:(String(r[21]).trim()==='Sí'),
      fmanual:(String(r[22]).trim()==='Sí')});
  }
  if(sort==='fecha'){
    hits.sort(function(a,b){
      if(a.iso===b.iso) return b.row-a.row;
      return (a.iso<b.iso)?1:-1;
    });
  }
  return {items:hits.slice(offset,offset+limit),total:hits.length,
          more:(offset+limit)<hits.length,
          sum:hits.reduce(function(a,x){return a+x.cop;},0)};
}

function getRecent(period, offset, limit, filter){ return conMemo_(function(){ return getRecent__(period, offset, limit, filter); }); }
function getRecent__(period, offset, limit, filter){
  offset=Number(offset)||0; limit=Number(limit)||10;
  const pw=period? per_(period) : '';
  const sh=SS().getSheetByName(S.tx), last=sh.getLastRow();
  if (last<TX0) return {items:[],total:0,more:false};
  const v=sh.getRange(TX0,2,last-TX0+1,23).getValues();   // B..X
  const hits=[], fx=tasas_(v);
  for (let i=v.length-1;i>=0;i--){
    const r=v[i];
    if (pw && per_(r[0])!==pw) continue;
    if (!r[2] && !num_(r[5])) continue;
    const type=r[4];
    if (filter==='gasto'    && (type==='Income'||type==='Transfer')) continue;
    if (filter==='ingreso'  && type!=='Income')   continue;
    if (filter==='traslado' && type!=='Transfer') continue;
    if (filter==='alerta'   && (r[16]==='OK'||r[16]==='')) continue;
    hits.push({row:TX0+i,date:fdate_(r[1]),desc:r[2],cat:r[3],type:type,
      amount:num_(r[5]),cur:r[6],cop:num_(r[7]),fx:fx(i),account:r[8],card:r[9],who:r[10],
      cuotas:num_(r[11]),rate:num_(r[12]),instalment:num_(r[13]),outstanding:num_(r[14]),
      notes:r[15],check:r[16],fuera:(String(r[21]).trim()==='Sí'),
      fmanual:(String(r[22]).trim()==='Sí')});
  }
  return {items:hits.slice(offset,offset+limit),total:hits.length,more:(offset+limit)<hits.length};
}
/* ═════════════ calendario ═════════════
   Trae los movimientos del PERIODO con su fecha real, más las marcas de
   vencimiento. Una sola llamada por mes: al tocar un día no se vuelve al
   servidor, todo se filtra en memoria. */
function getCalendar(period){ return conMemo_(function(){ return getCalendar__(period); }); }
function getCalendar__(period){
  const ss=SS(), p=per_(period||'');
  const sh=ss.getSheetByName(S.tx), last=sh.getLastRow();
  const items=[];
  if(last>=TX0){
    const v=sh.getRange(TX0,2,last-TX0+1,23).getValues(), fx=tasas_(v);
    for(let i=0;i<v.length;i++){
      const r=v[i];
      if(!r[2] && !num_(r[5])) continue;
      if(per_(r[0])!==p) continue;
      items.push({row:TX0+i, iso:iso_(r[1]), desc:r[2], cat:r[3], type:r[4],
        cop:num_(r[7]), amount:num_(r[5]), cur:r[6], fx:fx(i),
        account:r[8], card:r[9], who:r[10], period:p,
        fuera:(String(r[21]).trim()==='Sí')});
    }
  }
  return {period:p, items:items, marks:calMarks_(ss,p,items), today:iso_(new Date())};
}
/* Marcas: cortes y límites de tarjeta (el dato ya existe en Debt) y las fechas
   de pago por categoría (columna H de Settings). Cada una sabe si ya se cumplió. */
function calMarks_(ss,p,items){
  const out=[], hoy=iso_(new Date());
  const db=ss.getSheetByName(S.debt);
  if(db){
    cortes_().forEach(function(c){
      const cut=c.cutIso, due=c.dueIso, falta=c.reserve;
      if(cut) out.push({iso:cut, tipo:'cut', txt:'Corte '+c.name, est:'cierra el ciclo · no es un pago'});
      if(due) out.push({iso:due, tipo:(falta<=0?'paid':(due<hoy?'late':'due')),
        txt:'Límite '+c.name,
        est:(falta<=0)?'saldado':(money_(falta)+(due<hoy?' sin pagar':' por pagar'))});
    });
  }
  const st=ss.getSheetByName(S.set), N=CATN-CAT0+1;
  const cats=st.getRange(CAT0,2,N,7).getValues();   // B..H
  const gasto={};
  items.forEach(function(x){ const c=String(x.cat||'').trim(); if(c) gasto[c]=(gasto[c]||0)+1; });
  cats.forEach(function(r){
    const nom=String(r[0]).trim(); if(!nom) return;
    const d=Math.round(Number(r[6])||0); if(d<1||d>31) return;
    const iso=p+'-'+('0'+d).slice(-2);
    const pagado=!!gasto[nom];
    out.push({iso:iso, cat:nom,
      tipo: pagado?'paid':(iso<hoy?'late':'due'),
      txt:'Vence '+nom,
      est: pagado?'ya se registró este mes'
         : (iso<hoy?'venció y no hay movimiento':(iso===hoy?'vence hoy':'pendiente'))});
  });
  return out;
}
function money_(n){ return '$'+Math.round(Number(n)||0).toLocaleString('es-CO'); }
/* Día de pago por categoría: columna H, al lado del grupo. Vacío = sin fecha. */
function ensureDiaPago_(ss){
  ss=ss||SS();
  const st=ss.getSheetByName(S.set), N=CATN-CAT0+1;
  if(String(st.getRange(CAT0-1,8).getValue()).trim()==='Día de pago') return [];
  st.getRange(CAT0-1,8).setValue('Día de pago').setWrap(true);
  st.getRange(CAT0,8,N,1).setNumberFormat('0');
  return ['Categorías: columna H para el día de vencimiento (1 a 31). Vacío = sin fecha límite.'];
}
function saveDiaPago(cat, dia){
  const l=lock_();
  try{
    ensureDiaPago_();
    const st=SS().getSheetByName(S.set), N=CATN-CAT0+1;
    const v=st.getRange(CAT0,2,N,1).getValues().flat().map(function(x){return String(x).trim();});
    const i=v.indexOf(String(cat).trim());
    if(i<0) throw new Error('No encuentro la categoría "'+cat+'".');
    let d=Math.round(Number(dia)||0);
    if(d<1||d>31) st.getRange(CAT0+i,8).clearContent();
    else st.getRange(CAT0+i,8).setValue(d);
    SpreadsheetApp.flush();
    return {cat:String(cat).trim(), dia:(d>=1&&d<=31)?d:null};
  } finally { l.releaseLock(); }
}
function getTransaction(row){ return conMemo_(function(){ return getTransaction__(row); }); }
function getTransaction__(row){
  const sh=SS().getSheetByName(S.tx);
  const r=sh.getRange(row,2,1,23).getValues()[0];
  let linked=null;
  const tok=String(r[15]||'').match(/#TRF\d+/);
  if (tok){
    const last=sh.getLastRow();
    const notes=sh.getRange(TX0,CC.notes,last-TX0+1,1).getValues();
    for (let i=0;i<notes.length;i++){
      if (TX0+i!==row && String(notes[i][0]||'').indexOf(tok[0])>=0){ linked=TX0+i; break; }
    }
  }
  /* La otra pata del par: sin esto, corregir una sola fila deja el saldo de la
     cuenta de destino con el monto viejo y nadie se entera. */
  let lk=null;
  if(linked){
    const q=sh.getRange(linked,2,1,12).getValues()[0];
    lk={row:linked, type:q[4], amount:num_(q[5]), cur:q[6], account:q[8], cat:q[3],
        notes:String(sh.getRange(linked,CC.notes).getValue()||'')};
  }
  return {row:row,period:per_(r[0]),date:iso_(r[1]),desc:r[2],category:r[3],type:r[4],
          amount:num_(r[5]),currency:r[6],cop:num_(r[7]),account:r[8],card:r[9],who:r[10],
          cuotas:num_(r[11]),rate:num_(r[12])*100,notes:r[15],check:r[16],linked:linked,
          fuera:(String(r[22]).trim()==='Sí'),
          fueraCalc:(String(r[21]).trim()==='Sí'), link:lk};
}

/* ═════════════ escritura ═════════════ */
function toDate_(s){
  if (s instanceof Date && !isNaN(s.getTime())) return s;
  if (typeof s==='string'){
    const m=s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) return new Date(Number(m[1]),Number(m[2])-1,Number(m[3]),12,0,0);
    const d=new Date(s); if(!isNaN(d.getTime())) return d;
  }
  return new Date();
}
function nextRow_(sh){
  const last=sh.getLastRow();
  if (last<TX0) return TX0;
  const v=sh.getRange(TX0,2,last-TX0+1,6).getValues();
  for (let i=v.length-1;i>=0;i--){
    const b=v[i][0],d=v[i][2],g=v[i][5];
    if ((b!==''&&b!==null)||(d!==''&&d!==null)||(g!==''&&g!==null&&g!==0)) return TX0+i+1;
  }
  return TX0;
}
function formulas_(sh,row){
  sh.getRange(row,CC.type).setFormula(
    '=IF($E'+row+'="","",IFERROR(INDEX(Settings!$C$'+CAT0+':$C$'+CATN+
    ',MATCH($E'+row+',Settings!$B$'+CAT0+':$B$'+CATN+',0)),"⚠ unknown"))');
  /* Amount COP se congela como VALOR con la tasa del día en que se registra.
     Si fuera una fórmula viva, cada movimiento en USD del pasado se recalcularía
     mañana y los meses ya cerrados dejarían de cuadrar. */
  sh.getRange(row,CC.inst).setFormula(
    '=IF(OR($K'+row+'="",N($M'+row+')<=1),"",IF(N($N'+row+')=0,$I'+row+'/$M'+row+
    ',IFERROR(PMT($N'+row+',$M'+row+',-$I'+row+'),$I'+row+'/$M'+row+')))');
  sh.getRange(row,CC.out).setFormula(
    '=IF(OR($K'+row+'="",N($M'+row+')<=1),"",MAX(0,$M'+row+
    '-IFERROR(DATEDIF($C'+row+',TODAY(),"m"),0))*$O'+row+')');
  chkFormula_(sh,row);
  sh.getRange(row,CC.flow).setFormula(
    '=IF(N($G'+row+')=0,"",IF(OR($F'+row+'="Income",$F'+row+'="Transfer"),$G'+row+',-$G'+row+'))');
}
function writeRow_(sh,row,t){
  const isCard=!!t.card;
  const cuotas=isCard? Math.max(1,Math.round(Number(t.cuotas)||1)) : '';
  const rate  =isCard? (Number(t.rate)||0)/100 : '';
  sh.getRange(row,CC.per ).setNumberFormat('@');
  sh.getRange(row,CC.date).setNumberFormat('yyyy-mm-dd');
  sh.getRange(row,CC.amt ).setNumberFormat('#,##0.00');
  sh.getRange(row,CC.cur ).setNumberFormat('@');
  sh.getRange(row,CC.cuotas).setNumberFormat('0');
  sh.getRange(row,CC.rate).setNumberFormat('0.00%');
  const cur=String(t.currency||'COP');
  const amt=Number(t.amount);
  let cop=(cur==='USD')? Math.round(amt*fxRate_()) : amt;
  /* Valor en pesos escrito a mano: lo que de verdad cobró el banco por una
     compra en dólares. Solo cambia la cifra en pesos (presupuesto, patrimonio
     del mes); el saldo de la cuenta en dólares sigue moviéndose por el monto en USD.
     Se rechaza si implica una tasa absurda: casi siempre es un monto escrito en
     dólares donde iban pesos, o al revés. */
  if(cur==='USD' && t.cop!==undefined && t.cop!==null && String(t.cop).trim()!==''){
    const pesos=Number(t.cop);
    /* Al corregir, la tasa que la fila ya tenía siempre vale: un movimiento viejo
       puede estar lejos de la tasa de hoy sin que haya ningún error. */
    const ant=sh.getRange(row,CC.amt,1,3).getValues()[0];             // monto, moneda, pesos
    if(!t.tasaOk) revisaTasa_(amt,pesos,(ant[1]==='USD'&&num_(ant[0]))? Math.abs(num_(ant[2])/num_(ant[0])) : 0);
    cop=Math.round(pesos)*(amt<0?-1:1);
  }
  sh.getRange(row,CC.cop).setNumberFormat('#,##0');
  sh.getRange(row,2,1,16).setValues([[
    per_(t.period||''), toDate_(t.date), String(t.desc||''), String(t.category||''), '',
    amt, cur, cop,
    String(t.account||''), String(t.card||''), String(t.who||''),
    cuotas, rate, '', '', String(t.notes||'')
  ]]);
  /* Columna X: "no cuenta para el presupuesto". Un ingreso que entra a una
     cuenta ajena ya queda fuera solo; esto es para los demás casos. */
  if(t.fuera!==undefined) sh.getRange(row,24).setValue(t.fuera?'Sí':'');
  formulas_(sh,row);
}
function revisaTasa_(usd,pesos,previa){
  const fx=fxRate_();
  if(!isFinite(pesos)||pesos<=0) throw new Error('El valor en pesos no es un número válido.');
  const tasa=pesos/Math.abs(usd);
  if(!(previa && Math.abs(tasa/previa-1)<0.01) && (tasa<fx*0.7 || tasa>fx*1.3))
    throw new Error('El valor en pesos equivale a $'+Math.round(tasa).toLocaleString('es-CO')+
      ' por dólar y la tasa de Settings es $'+Math.round(fx).toLocaleString('es-CO')+
      '. Revisa que esté escrito en pesos.');
}
function fxRate_(){
  const r=Number(SS().getSheetByName(S.set).getRange('C9').getValue());
  if(!isFinite(r)||r<=0) throw new Error('La tasa USD->COP (Settings C9) no es válida.');
  return r;
}
function lock_(){
  const l=LockService.getDocumentLock();
  try{ l.waitLock(20000); }catch(e){ throw new Error('La hoja está ocupada. Intenta otra vez.'); }
  return l;
}
function ensureRows_(sh,row){ if (row>sh.getMaxRows()-5) sh.insertRowsAfter(sh.getMaxRows(),200); }

/** Gasto o compra con tarjeta. */
function addTransaction(t){
  const l=lock_();
  try{
    const sh=SS().getSheetByName(S.tx), row=nextRow_(sh);
    ensureRows_(sh,row);
    const a=Number(t.amount);
    if(!isFinite(a)||a===0) throw new Error('El monto no es un número válido.');
    writeRow_(sh,row,t); SpreadsheetApp.flush();
    const chk=sh.getRange(row,CC.chk).getValue();
    const res={row:row,ok:chk}; if(chk!=='OK') res.diag=diagnose(row);
    return res;
  } finally { try{l.releaseLock();}catch(e){} }
}
/** Reembolso: alguien te devuelve parte de un gasto que ya registraste completo.
 *  Se guarda como una fila NEGATIVA en la MISMA categoría del gasto.
 *  Resultado: la categoría queda en el costo real y la plata entra a la cuenta.
 *  No es un ingreso: tu patrimonio no subió, solo pagaste de menos. */
function addRefund(t){
  const a=Math.abs(Number(t.amount));
  if(!isFinite(a)||a<=0) throw new Error('El monto devuelto debe ser mayor que cero.');
  if(!t.account) throw new Error('Escoge a qué cuenta entró la plata.');
  if(!t.category) throw new Error('Escoge la MISMA categoría del gasto original.');
  return addTransaction(Object.assign({},t,{amount:-a,card:'',cuotas:1,rate:0,
    desc:(t.desc||'Reembolso'),
    notes:((t.notes?t.notes+' · ':'')+'Reembolso: netea contra el gasto original')}));
}

/** Ingreso: una sola fila que entra a una cuenta. */
function addIncome(t){
  t.card=''; t.cuotas=1; t.rate=0;
  if(!t.account) throw new Error('Un ingreso tiene que entrar a una cuenta.');
  if(!t.category) throw new Error('Escoge la categoría de ingreso.');
  return addTransaction(t);
}
/** Transferencia entre cuentas propias: dos filas ligadas. */
function addTransfer(t){
  const l=lock_();
  try{
    const sh=SS().getSheetByName(S.tx);
    const out=Number(t.amountOut), inn=Number(t.amountIn);
    if(!isFinite(out)||out<=0) throw new Error('El monto que sale debe ser mayor que cero.');
    if(!isFinite(inn)||inn<=0) throw new Error('El monto que llega debe ser mayor que cero.');
    if(!t.from||!t.to) throw new Error('Escoge cuenta de origen y de destino.');
    if(t.from===t.to) throw new Error('Origen y destino no pueden ser la misma cuenta.');
    /* El saldo de una cuenta solo suma movimientos en su moneda. */
    const stc=SS().getSheetByName(S.set);
    [[t.from,t.curOut],[t.to,t.curIn]].forEach(function(x){
      const m=monedaCuenta_(stc,x[0]);
      if(m && m!==(x[1]||'COP')) throw new Error('"'+x[0]+'" está en '+(m==='USD'?'dólares':'pesos')+'. Escribe su monto en esa moneda: si no, no se vería en su saldo.');
    });
    const tok='#TRF'+String(new Date().getTime());
    const base={period:t.period,date:t.date,category:TRF,who:t.who||'',card:'',cuotas:1,rate:0};
    let r1=nextRow_(sh); ensureRows_(sh,r1);
    writeRow_(sh,r1,Object.assign({},base,{desc:(t.desc||'Traslado')+' · sale',
      amount:-Math.abs(out),currency:t.curOut||'COP',account:t.from,
      notes:tok+' hacia '+t.to}));
    SpreadsheetApp.flush();
    let r2=nextRow_(sh); ensureRows_(sh,r2);
    writeRow_(sh,r2,Object.assign({},base,{desc:(t.desc||'Traslado')+' · entra',
      amount:Math.abs(inn),currency:t.curIn||'COP',account:t.to,
      notes:tok+' desde '+t.from}));
    SpreadsheetApp.flush();
    return {row:r1,row2:r2,ok:sh.getRange(r2,CC.chk).getValue(),token:tok};
  } finally { try{l.releaseLock();}catch(e){} }
}
/** Ahorro: dos filas ligadas.
 *  Pierna 1  categoría de ahorro (tipo Savings) saliendo de la cuenta de origen
 *            -> baja el saldo disponible y suma a la tasa de ahorro del mes.
 *  Pierna 2  ↔ Transfer entrando a la cuenta de ahorro (o al bolsillo virtual)
 *            -> sube el saldo de ahorro y alimenta el fondo de emergencia.
 *  El efectivo neto del hogar no cambia: la plata cambió de bolsillo, no se fue. */
function addSaving(t){
  const l=lock_();
  try{
    const sh=SS().getSheetByName(S.tx);
    const a=Math.abs(Number(t.amount));
    if(!isFinite(a)||a<=0) throw new Error('El monto debe ser mayor que cero.');
    if(!t.from) throw new Error('Escoge de qué cuenta sale el ahorro.');
    if(!t.to)   throw new Error('Escoge a qué cuenta de ahorro entra.');
    if(t.from===t.to) throw new Error('Origen y destino no pueden ser la misma cuenta. Crea un bolsillo en Cuentas → + Bolsillo y úsalo como destino.');
    /* Dos naturalezas distintas:
         presupuesto = sí  -> la pata que sale lleva categoría de Ahorro/Inversión
                              y ejecuta esa línea del presupuesto del mes.
         presupuesto = no  -> es un traslado puro entre cuentas propias. No hay
                              categoría que valga: no consumió ingreso del mes. */
    const alPresupuesto=(t.presupuesto!==false);
    if(alPresupuesto && !t.category) throw new Error('Escoge contra qué línea del presupuesto va este ahorro.');
    const tok='#TRF'+String(new Date().getTime());
    const base={period:t.period,date:t.date,who:t.who||'',card:'',cuotas:1,rate:0};
    const P=partesAhorro_(t,a);
    let r1=nextRow_(sh); ensureRows_(sh,r1);
    writeRow_(sh,r1,Object.assign({},base,P.extra,{desc:(t.desc||'Ahorro')+' · aparta',
      category:alPresupuesto? t.category : TRF,
      amount:alPresupuesto? a : -a,
      currency:P.out,account:t.from,
      notes:tok+' hacia '+t.to+(alPresupuesto?'':' · traslado, no toca el presupuesto')}));
    SpreadsheetApp.flush();
    let r2=nextRow_(sh); ensureRows_(sh,r2);
    writeRow_(sh,r2,Object.assign({},base,P.extra,{desc:(t.desc||'Ahorro')+' · entra',
      category:TRF,amount:P.inn,currency:P.ent,account:t.to,
      notes:tok+' desde '+t.from}));
    SpreadsheetApp.flush();
    return {row:r1,row2:r2,ok:sh.getRange(r2,CC.chk).getValue(),token:tok};
  } finally { try{l.releaseLock();}catch(e){} }
}
/* Monedas y montos de las dos partes de un ahorro. Lo que entra va SIEMPRE en la
   moneda de la cuenta de destino: su saldo solo suma movimientos en esa moneda.
   Si las monedas son distintas, manda el valor que llegó de verdad, y la parte en
   dólares toma ese mismo valor en pesos (así el presupuesto usa la tasa real).
   Se revisa todo antes de escribir, para no dejar guardada una sola de las dos. */
function partesAhorro_(t,a,previa){
  const out=t.curOut||'COP', ent=monedaCuenta_(SS().getSheetByName(S.set),t.to)||t.curIn||out;
  const dado=(t.amountIn!==''&&t.amountIn!=null);
  if(!dado && ent!==out) throw new Error('"'+t.to+'" está en '+(ent==='USD'?'dólares':'pesos')+': escribe cuánto llegó en '+(ent==='USD'?'dólares.':'pesos.'));
  const inn=dado? Math.abs(Number(t.amountIn)) : a;
  if(!isFinite(inn)||inn<=0) throw new Error('El monto que llega debe ser mayor que cero.');
  if(ent===out) return {out:out,ent:ent,inn:inn,extra:{}};
  const pesos=out==='USD'? inn : a;
  revisaTasa_(out==='USD'?a:inn, pesos, previa||0);
  return {out:out,ent:ent,inn:inn,extra:{cop:pesos,tasaOk:true}};
}
/** Líneas de ahorro del presupuesto con lo que llevan en el periodo (hb21).
 *  Para el formulario de Ahorrar: presupuesto, ahorrado, y la cuenta o bolsillo
 *  ligado. Si el periodo es el activo se lee Budget sin mover nada. */
function getSaveLines(period){ return conMemo_(function(){ return saveLines_(period); }); }
function saveLines_(period){
  const ss=SS(), st=ss.getSheetByName(S.set), N=CATN-CAT0+1;
  const act=per_(ss.getSheetByName(S.dash).getRange('E8').getValue());
  const p=per_(period||act);
  let items;
  if(p===act){
    const base=st.getRange(CAT0,2,N,2).getValues(), cur=ss.getSheetByName(S.bud).getRange(9,4,N,2).getValues();
    items=[];
    for(let i=0;i<N;i++) if(base[i][0]&&base[i][1]==='Savings')
      items.push({cat:String(base[i][0]).trim(),budget:nn_(cur[i][0]),actual:nn_(cur[i][1])});
  } else {
    items=getBudget__(p).items.filter(x=>x.type==='Savings')
      .map(x=>({cat:String(x.cat).trim(),budget:x.budget,actual:x.actual}));
  }
  const links={};
  accLee_(st,9,11).forEach(function(r){
    const n=String(r[0]).trim(), l=String(r[10]||'').trim();
    if(n && l && String(r[3]).trim()==='Sí' && String(r[7]).trim()!=='Sí' && !links[l]) links[l]=n;
  });
  return {period:p, lines:items.map(x=>Object.assign(x,{to:links[x.cat]||''}))};
}
/** Pago de tarjeta: sale de una cuenta y baja el saldo de la tarjeta. */
function addCardPayment(t){
  const l=lock_();
  try{
    const sh=SS().getSheetByName(S.tx);
    const a=Math.abs(Number(t.amount));
    if(!isFinite(a)||a<=0) throw new Error('El monto debe ser mayor que cero.');
    if(!t.card) throw new Error('Escoge la tarjeta.');
    if(!t.from) throw new Error('Escoge la cuenta de donde sale la plata.');
    const tok='#TRF'+String(new Date().getTime());
    const base={period:t.period,date:t.date,who:t.who||'',cuotas:1,rate:0};
    let r1=nextRow_(sh); ensureRows_(sh,r1);
    writeRow_(sh,r1,Object.assign({},base,{desc:(t.desc||'Pago tarjeta')+' · sale de cuenta',
      category:TRF,amount:-a,currency:t.currency||'COP',account:t.from,card:'',
      notes:tok+' pago '+t.card}));
    SpreadsheetApp.flush();
    let r2=nextRow_(sh); ensureRows_(sh,r2);
    writeRow_(sh,r2,Object.assign({},base,{desc:(t.desc||'Pago tarjeta')+' · abono a tarjeta',
      category:PAY,amount:-a,currency:t.currency||'COP',account:'',card:t.card,
      notes:tok+' desde '+t.from}));
    SpreadsheetApp.flush();
    return {row:r1,row2:r2,ok:sh.getRange(r2,CC.chk).getValue(),token:tok};
  } finally { try{l.releaseLock();}catch(e){} }
}
/** Corrige un movimiento existente. */
function updateTransaction(row,t){
  const l=lock_();
  try{
    const sh=SS().getSheetByName(S.tx);
    if (row<TX0) throw new Error('Fila inválida.');
    const a=Number(t.amount);
    if(!isFinite(a)||a===0) throw new Error('El monto no es un número válido.');
    writeRow_(sh,row,t); SpreadsheetApp.flush();
    const chk=sh.getRange(row,CC.chk).getValue();
    const res={row:row,ok:chk}; if(chk!=='OK') res.diag=diagnose(row);
    return res;
  } finally { try{l.releaseLock();}catch(e){} }
}
/* Corrige las DOS filas de un ahorro a la vez. Editar solo una era la vía
   directa a que la cuenta de destino quedara con el monto viejo. */
function updateSaving(row,t){
  const l=lock_();
  try{
    const sh=SS().getSheetByName(S.tx);
    if(row<TX0) throw new Error('Fila inválida.');
    const a=Math.abs(Number(t.amount));
    if(!isFinite(a)||a<=0) throw new Error('El monto debe ser mayor que cero.');
    if(!t.from||!t.to) throw new Error('Falta la cuenta de origen o la de destino.');
    if(t.from===t.to) throw new Error('Origen y destino no pueden ser la misma cuenta.');
    const alPresupuesto=(t.presupuesto!==false);
    if(alPresupuesto && !t.category) throw new Error('Escoge contra qué línea del presupuesto va este ahorro.');
    const notas=String(sh.getRange(row,CC.notes).getValue()||'');
    const tok=(notas.match(/#TRF\d+/)||[])[0];
    let otra=null;
    if(tok){
      const last=sh.getLastRow();
      const nn=sh.getRange(TX0,CC.notes,last-TX0+1,1).getValues();
      for(let i=0;i<nn.length;i++){
        if(TX0+i!==row && String(nn[i][0]||'').indexOf(tok)>=0){ otra=TX0+i; break; }
      }
    }
    const base={period:t.period,date:t.date,who:t.who||'',card:'',cuotas:1,rate:0};
    const d=(t.desc||'Ahorro');
    /* tasa que ya tenía la pareja */
    const lee=function(r){ const x=sh.getRange(r,CC.amt,1,3).getValues()[0]; return {m:Math.abs(num_(x[0])),c:x[1],p:Math.abs(num_(x[2]))}; };
    const v1=lee(row), v2=otra?lee(otra):null, us=[v1,v2].filter(function(x){return x&&x.c==='USD'&&x.m;})[0],
          co=[v1,v2].filter(function(x){return x&&x.c!=='USD';})[0];
    const P=otra? partesAhorro_(t,a,us?((co?co.p:us.p)/us.m):0) : {out:t.curOut||'COP',extra:{}};
    writeRow_(sh,row,Object.assign({},base,P.extra,{desc:d+' · aparta',
      category:alPresupuesto? t.category : TRF,
      amount:alPresupuesto? a : -a,
      currency:P.out,account:t.from,
      notes:(tok||'')+' hacia '+t.to+(alPresupuesto?'':' · traslado, no toca el presupuesto')}));
    if(otra){
      writeRow_(sh,otra,Object.assign({},base,P.extra,{desc:d+' · entra',
        category:TRF,amount:P.inn,currency:P.ent,account:t.to,
        notes:(tok||'')+' desde '+t.from}));
    }
    SpreadsheetApp.flush();
    const chk=sh.getRange(row,CC.chk).getValue();
    return {row:row,row2:otra,ok:chk,pareja:!!otra};
  } finally { try{l.releaseLock();}catch(e){} }
}
function deleteTransaction(row,alsoLinked){
  const l=lock_();
  try{
    const sh=SS().getSheetByName(S.tx);
    const info=getTransaction(row);
    sh.getRange(row,2,1,18).clearContent();
    if (alsoLinked && info.linked) sh.getRange(info.linked,2,1,18).clearContent();
    SpreadsheetApp.flush();
    return {deleted:row, linked:(alsoLinked?info.linked:null)};
  } finally { try{l.releaseLock();}catch(e){} }
}
function diagnose(row){
  const sh=SS().getSheetByName(S.tx);
  const v=sh.getRange(row,2,1,18).getValues()[0];
  const f=sh.getRange(row,2,1,18).getNumberFormats()[0];
  const n=['B Period','C Date','D Desc','E Category','F Type','G Amount','H Cur','I AmountCOP',
           'J Account','K Card','L Who','M Cuotas','N Rate','O Instalment','P Outstanding',
           'Q Notes','R Check','S Flow'];
  const out=[];
  for(let i=0;i<18;i++) out.push({col:n[i],
    value:(v[i] instanceof Date? v[i].toISOString(): v[i]),
    type:(v[i] instanceof Date?'date':typeof v[i]), format:f[i]});
  return {row:row,cells:out,timezone:tz_(),lastRow:sh.getLastRow(),maxRows:sh.getMaxRows()};
}

/* ═════════════ menú ═════════════ */

/***********************************************************************
 * ACTUALIZAR HOJA — aplica todos los cambios estructurales sin reimportar.
 * Es idempotente: puedes correrla las veces que quieras. Nunca toca tus
 * movimientos ni tus datos; solo crea o reescribe celdas de estructura.
 * Menú: Home Budget → Actualizar hoja
 ***********************************************************************/
function actualizarHoja(){
  const ss=SS(), log=[];
  const st=ss.getSheetByName(S.set), db=ss.getSheetByName(S.debt), tx=ss.getSheetByName(S.tx);
  if(!st||!db||!tx) throw new Error('Faltan hojas. ¿Es el archivo correcto?');

  /* — 0. anclas: si la estructura se movió, abortar antes de dañar algo — */
  const chk=[[st,'B22','Category'],[st,'I22','Account'],[st,'I52','Card'],
             [st,'I63','Loan'],[st,'D78','Periods'],[db,'B29','Tarjeta'],[db,'B42','Tarjeta']];
  for (const c of chk){
    const got=String(c[0].getRange(c[1]).getValue()).trim();
    if(got!==c[2]) throw new Error('La celda '+c[0].getName()+'!'+c[1]+' debería decir "'+c[2]+
      '" y dice "'+got+'". Alguien movió filas o columnas; no aplico nada para no dañar datos.');
  }
  /* Las cuotas heredadas viven en un rango fijo (fila 105). Si alguien insertó
     filas más arriba se corrieron, y reescribir ahí duplicaría los planes.
     Se aborta diciendo exactamente cuántas filas sobran y dónde. */
  const TIT='Compras a cuotas heredadas';
  if(String(st.getRange('B105').getValue()).trim()!==TIT){
    const col=st.getRange(1,2,Math.max(st.getLastRow(),160),1).getValues();
    let f=0;
    for(let i=0;i<col.length;i++){ if(String(col[i][0]).trim()===TIT){ f=i+1; break; } }
    if(f>105) throw new Error('El bloque "'+TIT+'" está en la fila '+f+' y debería estar en la 105: '+
      'se insertaron '+(f-105)+' filas más arriba en Settings. Elimina esas '+(f-105)+
      ' filas (selecciona el número de fila → clic derecho → Eliminar filas) y vuelve a correr esto. '+
      'No aplico nada para no duplicar los planes a cuotas.');
    if(f && f<105) throw new Error('El bloque "'+TIT+'" está en la fila '+f+' y debería estar en la 105: '+
      'se borraron '+(105-f)+' filas de Settings. Deshaz ese borrado antes de continuar.');
  }

  /* — 1. periodos como texto — */
  fixPeriods_(ss); log.push('Periodos normalizados a texto.');

  /* — 2. cuentas puente — */
  let acc=accLee_(st,9,4);
  const AUTOCERO=function(r){ return '=-SUMIFS(TX_FLOW,TX_ACCOUNT,$I'+r+',TX_CUR,$J'+r+')'; };
  function ensureAcct(name,cur,opening,ahorro){
    for(let i=0;i<acc.length;i++) if(String(acc[i][0]).trim()===name){
      if(typeof opening==='function') { const r=accFila_(st,i); st.getRange(r,11).setFormula(opening(r)); }
      return false;
    }
    for(let i=0;i<acc.length;i++) if(!acc[i][0]){
      const r=accFila_(st,i);
      st.getRange(r,9).setValue(name); st.getRange(r,10).setValue(cur);
      if(typeof opening==='function') st.getRange(r,11).setFormula(opening(r));
      else st.getRange(r,11).setValue(opening);
      st.getRange(r,12).setValue(ahorro);
      acc[i][0]=name; log.push('Cuenta creada: '+name); return true;
    }
    if(!accMas_(st)){ log.push.apply(log,ensureMasCuentas_(ss)); acc=accLee_(st,9,4); return ensureAcct(name,cur,opening,ahorro); }
    throw new Error('No hay filas libres en la tabla de cuentas (Settings).');
  }
  ensureAcct('🧾 Pre-arranque','COP',AUTOCERO,'No');
  ensureAcct('🎁 Puntos y recompensas','COP',AUTOCERO,'No');

  /* — 3. columna Check más estricta en TODAS las filas — */
  const last=Math.max(tx.getLastRow(),TX0);
  for(let r=TX0;r<=last;r++) chkFormula_(tx,r);
  log.push('Columna Check actualizada en '+(last-TX0+1)+' filas.');

  const CUO=105;

  /* — 4. cortes y reservas: "ya pagado" y "total del corte" — */
  db.getRange('J42').setValue('Ya pagado de este corte');
  db.getRange('K42').setValue('Total que pidió el corte');
  db.getRange('J42:K42').setWrap(true);
  for(let i=0;i<6;i++){
    const r=43+i, s=CRD0+i, d=30+i;
    db.getRange(r,10).setFormula('=IF($B'+r+'="","",-SUMIFS(TX_COP,TX_CARD,$B'+r+
      ',TX_DATE,">"&$C'+r+',TX_TYPE,"Transfer"))');
    /* RESERVAR = lo que el corte cerrado pidió, menos lo ya abonado.
       Si no hay cifra del extracto, se estima: saldo de hoy
         - compras hechas DESPUÉS del corte (esas van al corte siguiente)
         - capital pendiente en cuotas (eso NO lo cobra este corte).
       Sin el tercer término la estimación confunde "cuotas por venir"
       con "deuda vencida", que es justo lo que pasaba antes. */
    const CUOB='Settings!$B$'+(CUO+3)+':$B$'+(CUO+14), CUOL='Settings!$L$'+(CUO+3)+':$L$'+(CUO+14);
    /* La cifra del extracto (Settings O) solo se usa si su fecha de corte
       (Settings Q) es la del corte que se está evaluando o posterior. Sin esa
       condición, al rodar el corte la cifra vieja revivía como reserva
       fantasma: los abonos que la cancelaban quedaban ANTES del corte nuevo
       y dejaban de restar. */
    /* No se puede deber un corte que todavía no cerró: si la fecha de corte es
       futura, la reserva de ESE corte es cero y su saldo acumulado vive en
       "Ciclo en curso". El Disponible real resta la deuda total de la tarjeta,
       así que la plata no se pierde del cálculo por estar en la otra columna. */
    db.getRange(r,6).setFormula('=IF($B'+r+'="","",IF($C'+r+'>TODAY(),0,MAX(0,'+
      'IF(AND(N(Settings!$O'+s+')>0,N(Settings!$Q'+s+')>=N($C'+r+')),Settings!$O'+s+'-$J'+r+
      ',$D$'+d+'-SUMIFS(TX_COP,TX_CARD,$B'+r+',TX_DATE,">"&$C'+r+',TX_TYPE,"<>Transfer")'+
      '-SUMIF('+CUOB+',$B'+r+','+CUOL+')))))');
    /* Ciclo en curso = lo que debes menos lo que ya pidió el corte cerrado.
       Por definición reserva + ciclo = saldo de la tarjeta: nunca se pierde un peso. */
    db.getRange(r,8).setFormula('=IF($B'+r+'="","",MAX(0,$D$'+d+'-$F'+r+'))');
    db.getRange(r,11).setFormula('=IF($B'+r+'="","",$F'+r+'+$J'+r+')');
  }
  db.getRange('J49').setFormula('=SUM(J43:J48)');
  db.getRange('K49').setFormula('=SUM(K43:K48)');
  db.getRange('J43:K49').setNumberFormat('#,##0');
  db.getRange('B53').setValue('Reserva + Ciclo en curso = saldo de la tarjeta, siempre. La reserva es lo que pidió el corte '+
    'ya cerrado; el ciclo en curso es lo que se acumuló después y se cobrará en el corte siguiente. '+
    'El Disponible real de la app resta los dos.');
  db.getRange('B52').setValue('La cifra de "Pago del corte" (Settings columna O) solo cuenta si su fecha '+
    '(Settings columna Q) corresponde al corte que se está evaluando. Así una cifra vieja no revive cuando el corte rueda.');
  db.getRange('B51').setValue('RESERVAR = lo que TODAVÍA falta del corte ya cerrado. "Ya pagado de este corte" son los abonos hechos después de la fecha de corte; "Total que pidió el corte" es la suma de los dos. Si RESERVAR queda en cero, ese corte está saldado.');
  log.push('Bloque de cortes actualizado (columnas J y K).');

  /* — 5. compras a cuotas heredadas — */
  if(String(st.getRange(CUO,2).getValue()).indexOf('Compras a cuotas')<0){
    st.getRange(CUO,2).setValue('Compras a cuotas heredadas');
    st.getRange(CUO+1,2).setValue('Compras a plazos que vienen de extractos ANTERIORES al ancla del saldo de cada tarjeta. Ya están dentro de ese saldo: no suman deuda nueva, definen la cuota mínima de cada mes.');
    log.push('Tabla de cuotas heredadas creada en Settings fila '+CUO+'.');
  }
  const HDR=['Tarjeta','Compra','Fecha','Valor total','Cuotas','Facturadas al ancla','Tasa M.V.',
             'Cortes desde el ancla','Facturadas hoy','Faltan','Capital pendiente','Interés que falta','Cuota del mes'];
  st.getRange(CUO+2,2,1,HDR.length).setValues([HDR]);
  st.getRange(CUO+2,2,1,14).setWrap(true);
  st.getRange(CUO+2,15).clearContent();
  const ANC='Settings!$L$'+CRD0;   // fecha del saldo de la 1ª tarjeta = ancla común
  for(let i=0;i<12;i++){
    const r=CUO+3+i;
    const cut='IFERROR(INDEX($M$'+CRD0+':$M$'+CRDN+',MATCH($B'+r+',$I$'+CRD0+':$I$'+CRDN+',0)),31)';
    const A='$L$'+CRD0;
    st.getRange(r,9).setFormula('=IF($B'+r+'="","",MAX(0,'+
      '(YEAR(TODAY())*12+MONTH(TODAY())+IF(DAY(TODAY())>=MIN('+cut+',DAY(EOMONTH(TODAY(),0))),1,0))'+
      '-(YEAR('+A+')*12+MONTH('+A+')+IF(DAY('+A+')>=MIN('+cut+',DAY(EOMONTH('+A+',0))),1,0))))');
    st.getRange(r,10).setFormula('=IF($B'+r+'="","",MIN($F'+r+',$G'+r+'+$I'+r+'))');
    st.getRange(r,11).setFormula('=IF($B'+r+'="","",$F'+r+'-$J'+r+')');
    st.getRange(r,12).setFormula('=IF(OR($B'+r+'="",N($F'+r+')=0),"",$K'+r+'*$E'+r+'/$F'+r+')');
    st.getRange(r,13).setFormula('=IF(OR($B'+r+'="",N($F'+r+')=0),"",$H'+r+'*($E'+r+'/$F'+r+')*$K'+r+'*($K'+r+'+1)/2)');
    st.getRange(r,14).setFormula('=IF(OR($B'+r+'="",N($K'+r+')=0),"",$E'+r+'/$F'+r+'+$H'+r+'*$L'+r+')');
  }
  st.getRange(CUO+15,2).setValue('Total');
  st.getRange(CUO+15,12).setFormula('=SUM(L'+(CUO+3)+':L'+(CUO+14)+')');
  st.getRange(CUO+15,13).setFormula('=SUM(M'+(CUO+3)+':M'+(CUO+14)+')');
  st.getRange(CUO+15,14).setFormula('=SUM(N'+(CUO+3)+':N'+(CUO+14)+')');
  st.getRange(CUO+3,5,12,1).setNumberFormat('#,##0');
  st.getRange(CUO+3,8,12,1).setNumberFormat('0.0000%');
  st.getRange(CUO+3,4,12,1).setNumberFormat('yyyy-mm-dd');
  st.getRange(CUO+3,12,13,3).setNumberFormat('#,##0');
  /* La tabla arranca vacía: cada hogar escribe sus propios planes a cuotas
     (Settings filas 108 a 119), copiados de su último extracto. */

  /* — 6. bloque de cuotas en la hoja Debt — */
  const DR=76, DH=78, S0=CUO+3;
  db.getRange(DR,2).setValue('Compras a cuotas ya comprometidas');
  db.getRange(DR+1,2).setValue('Verificado contra los extractos. Este capital ya está dentro del saldo de cada tarjeta; lo que define es cuánto hay que pagar cada mes.');
  db.getRange(DH,2,1,11).setValues([['Tarjeta','Compra','Valor','Cuotas','Faltan','Cuota capital',
    'Tasa M.V.','Tasa E.A.','Capital pendiente','Interés que falta','Cuota del mes']]);
  db.getRange(DH,2,1,11).setWrap(true);
  for(let i=0;i<12;i++){
    const r=DH+1+i, s=S0+i;
    db.getRange(r,2).setFormula('=IF(Settings!$B'+s+'="","",Settings!$B'+s+')');
    db.getRange(r,3).setFormula('=IF($B'+r+'="","",Settings!$C'+s+')');
    db.getRange(r,4).setFormula('=IF($B'+r+'="","",Settings!$E'+s+')');
    db.getRange(r,5).setFormula('=IF($B'+r+'="","",Settings!$F'+s+')');
    db.getRange(r,6).setFormula('=IF($B'+r+'="","",Settings!$K'+s+')');
    db.getRange(r,7).setFormula('=IF($B'+r+'="","",Settings!$E'+s+'/Settings!$F'+s+')');
    db.getRange(r,8).setFormula('=IF($B'+r+'="","",Settings!$H'+s+')');
    db.getRange(r,9).setFormula('=IF($B'+r+'="","",(1+Settings!$H'+s+')^12-1)');
    db.getRange(r,10).setFormula('=IF($B'+r+'="","",Settings!$L'+s+')');
    db.getRange(r,11).setFormula('=IF($B'+r+'="","",Settings!$M'+s+')');
    db.getRange(r,12).setFormula('=IF($B'+r+'="","",Settings!$N'+s+')');
  }
  db.getRange(DH+13,2).setValue('Total');
  ['J','K','L'].forEach(function(L,i){
    db.getRange(DH+13,10+i).setFormula('=SUM('+L+(DH+1)+':'+L+(DH+12)+')');
  });
  db.getRange(DH+1,4,13,1).setNumberFormat('#,##0');
  db.getRange(DH+1,8,12,1).setNumberFormat('0.0000%');
  db.getRange(DH+1,9,12,1).setNumberFormat('0.00%');
  db.getRange(DH+1,10,13,3).setNumberFormat('#,##0');

  const P=DH+15;
  db.getRange(P,2).setValue('Carga mensual de cuotas por tarjeta');
  db.getRange(P+1,2).setValue('"Heredada" viene de los extractos; "registradas en la app" son las compras a cuotas que ya están en Transactions. No se solapan.');
  db.getRange(P+2,2,1,8).setValues([['Tarjeta','Planes activos','Capital pendiente','Interés que falta',
    'Cuota mensual heredada','Meses hasta terminar','Cuotas registradas en la app','CUOTA TOTAL DEL MES']]);
  db.getRange(P+2,2,1,8).setWrap(true);
  for(let i=0;i<3;i++){
    const r=P+3+i, s=CRD0+i, rng='$B$'+(DH+1)+':$B$'+(DH+12), fr='$F$'+(DH+1)+':$F$'+(DH+12);
    db.getRange(r,2).setFormula('=IF(Settings!$I'+s+'="","",Settings!$I'+s+')');
    db.getRange(r,3).setFormula('=IF($B'+r+'="","",COUNTIFS('+rng+',$B'+r+','+fr+',">0"))');
    db.getRange(r,4).setFormula('=IF($B'+r+'="","",SUMIF('+rng+',$B'+r+',$J$'+(DH+1)+':$J$'+(DH+12)+'))');
    db.getRange(r,5).setFormula('=IF($B'+r+'="","",SUMIF('+rng+',$B'+r+',$K$'+(DH+1)+':$K$'+(DH+12)+'))');
    db.getRange(r,6).setFormula('=IF($B'+r+'="","",SUMIF('+rng+',$B'+r+',$L$'+(DH+1)+':$L$'+(DH+12)+'))');
    db.getRange(r,7).setFormula('=IF($B'+r+'="","",MAXIFS('+fr+','+rng+',$B'+r+'))');
    db.getRange(r,8).setFormula('=IF($B'+r+'="","",SUMIF(TX_CARD,$B'+r+',TX_INSTALMENT))');
    db.getRange(r,9).setFormula('=IF($B'+r+'="","",$F'+r+'+$H'+r+')');
  }
  db.getRange(P+6,2).setValue('Total');
  ['D','E','F','H','I'].forEach(function(L){
    const col=L.charCodeAt(0)-64;
    db.getRange(P+6,col).setFormula('=SUM('+L+(P+3)+':'+L+(P+5)+')');
  });
  db.getRange(P+3,4,4,6).setNumberFormat('#,##0');
  db.getRange(P+8,2).setFormula('=IF($E$'+(P+6)+'<=0,"Ninguna compra a cuotas está generando intereses.","Hay "&TEXT($E$'+(P+6)+',"$#,##0")&" de intereses pendientes en compras a cuotas. Esa es la tasa más alta de todas sus deudas.")');
  db.getRange('B39').setValue('Revisa el extracto: no todo es a una cuota ni todo a 0%. Las compras diferidas con interés van en el bloque de compras a cuotas más abajo.');
  db.getRange('B50').setValue('RESERVAR ya descuenta el capital pendiente en cuotas: ese saldo NO lo cobra el corte que está por vencer. Es lo que los extractos llaman "Deuda restante" o "Capital pendiente por facturar".');
  log.push('Bloque de cuotas creado en Debt fila '+DR+'.');

  log.push.apply(log, ensureCuotas_(ss));
  log.push.apply(log, ensureBud_(ss));
  log.push.apply(log, ensureGoals_(ss));
  log.push.apply(log, ensureExtra_(ss));
  log.push.apply(log, ensureGrupo_(ss));
  log.push.apply(log, ensureShare_(ss));
  log.push.apply(log, ensureLoanAnchor_(ss));
  log.push.apply(log, ensureInv_(ss));
  log.push.apply(log, ensureAjeno_(ss));
  log.push.apply(log, ensureBolsillos_(ss));
  log.push.apply(log, ensureCuotaPagada_(ss));
  log.push.apply(log, ensureBienes_(ss));
  log.push.apply(log, ensureDiaPago_(ss));
  log.push.apply(log, ensureCorteStmt_(ss));

  /* — 7b. conciliación contra el banco — */
  const ah=ss.getSheetByName(S.acc);
  st.getRange(ACC0-1,13).setValue('Saldo real (banco)');
  st.getRange(ACC0-1,14).setValue('Fecha del dato');
  st.getRange(ACC0,13,ACCN-ACC0+1,1).setNumberFormat('#,##0.00');
  st.getRange(ACC0,14,ACCN-ACC0+1,1).setNumberFormat('yyyy-mm-dd');
  if(ah){
    ah.getRange(11,9).setValue('Saldo real');
    ah.getRange(11,10).setValue('Diferencia');
    ah.getRange(11,11).setValue('Diferencia COP');
    ah.getRange(11,9,1,3).setWrap(true);
    const nc=accTot_(st), rt=12+nc;                              // fila del TOTAL
    for(let i=0;i<nc;i++){
      const r=12+i, s2=accFila_(st,i);
      ah.getRange(r,9 ).setFormula('=IF($B'+r+'="","",IF(Settings!$M'+s2+'="","",Settings!$M'+s2+'))');
      ah.getRange(r,10).setFormula('=IF(OR($B'+r+'="",$I'+r+'=""),"",$F'+r+'-$I'+r+')');
      ah.getRange(r,11).setFormula('=IF($J'+r+'="","",$J'+r+'*IF($C'+r+'="USD",Settings!$C$9,1))');
    }
    ah.getRange(rt,9).setValue('Descuadre total');
    ah.getRange(rt,11).setFormula('=SUM(K12:K'+(rt-1)+')');
    ah.getRange(12,9,nc+1,1).setNumberFormat('#,##0.00');
    ah.getRange(12,10,nc+1,1).setNumberFormat('#,##0.00');
    ah.getRange(12,11,nc+1,1).setNumberFormat('#,##0;[RED]-#,##0;–');
    ah.getRange(rt+2,2).setValue('Escribe en Settings columna "Saldo real (banco)" lo que dice el banco hoy. Diferencia = lo que calcula la hoja menos lo que hay de verdad. Positiva: sobra plata en el modelo, falta registrar una salida. Negativa: falta plata, falta registrar una entrada. Las cuentas que dejes en blanco no se concilian.');
    log.push('Conciliación agregada: Settings columna M y Accounts columnas I, J, K.');
  }

  /* — 8. documentación de reembolsos en Notes — */
  const nt=ss.getSheetByName('Notes');
  if(nt){
    const base=nt.getLastRow()+2;
    const ya=nt.getRange(1,3,base,1).getValues().some(function(x){ return String(x[0]).indexOf('Reembolsos')===0; });
    if(!ya){                                            // una sola vez, aunque se corra de nuevo
      const filas=[
        ['Reembolsos — cuando alguien te repone parte de un gasto',''],
        ['La regla','Una fila NEGATIVA en la MISMA categoría del gasto, con la cuenta por donde entró la plata. Nunca una categoría de ingreso.'],
        ['Por qué','La categoría queda en el costo real que asumió el hogar, la cuenta sube por la plata que entró, y el ingreso del mes no se infla con algo que no es ingreso.'],
        ['Ejemplo','Cena de 105.000 pagada con la cuenta del banco; un amigo repone 40.000 en efectivo. Fila 1: 105.000 en Restaurantes desde la cuenta. Fila 2: -40.000 en Restaurantes a Efectivo. La categoría queda en 65.000, la cuenta baja 105.000 y el efectivo sube 40.000.'],
        ['Lo que NO hay que hacer','Registrar los 40.000 como ingreso: infla ingresos y gastos a la vez, y daña la tasa de ahorro y el puntaje. Tampoco registrar solo 65.000: la cuenta quedaría con 40.000 de más.'],
        ['Si el reembolso llega otro mes','Deja la FECHA del día en que entró la plata y cambia el PERIODO al mes del gasto. Si no, un mes queda inflado y el otro con un gasto negativo suelto.'],
        ['En la app','Botón + → "Me devolvieron". Escribe el monto en positivo y él lo guarda en negativo, para no equivocarse con el signo.'],
        ['Dónde se ve','En Presupuesto y en la pestaña Cierre, cualquier categoría con reembolsos muestra el bruto y lo devuelto debajo del neto.'],
        ['',''],
        ['Conciliación con el banco',''],
        ['Por qué existe','Un movimiento que falta, uno duplicado o un traslado con una sola pata NO producen un error: producen un número plausible y equivocado. La única forma de detectarlos es comparar el saldo calculado contra el saldo real del banco.'],
        ['Cómo se usa','Settings, columna "Saldo real (banco)": escribe lo que dice el banco al frente de cada cuenta. La hoja Accounts calcula la diferencia y la app la muestra en Cuentas → Conciliación.'],
        ['Cómo se lee','Diferencia POSITIVA: la hoja cree que hay más plata de la que hay — falta registrar una salida o sobra una entrada. NEGATIVA: falta registrar una entrada. Cero (menos de mil pesos): esa cuenta está limpia.'],
        ['Cadencia','Una vez por semana toma dos minutos. Una vez al mes toma dos horas. Conciliar seguido es lo que hace que el modelo sirva para decidir y no solo para mirar.'],
        ['Cuando no encuentres la causa','Ajusta el Saldo inicial de esa cuenta en Settings y deja escrito aquí por cuánto y por qué. Un ajuste documentado vale más que un descuadre que nadie entiende. Lo que no se vale es dejarlo descuadrado y seguir.'],
        ['Traslados','Chequeo aparte, en Cuentas → Traslados del periodo: la suma de los traslados debe dar cero. Si no da, falta una pata o sobra una fila.']];
      for(let i=0;i<filas.length;i++){
        const r=base+i;
        nt.getRange(r,3).setValue(filas[i][0]).setFontWeight('bold').setFontSize((i===0||filas[i][0]==='Conciliación con el banco')?15:9);
        if(filas[i][1]) nt.getRange(r,4).setValue(filas[i][1]).setFontSize(9).setWrap(true);
      }
      log.push('Notes: agregada la sección de reembolsos.');
    }
  }

  SpreadsheetApp.flush();
  const msg=log.join('\n• ');
  try{ SpreadsheetApp.getUi().alert('Hoja actualizada\n\n• '+msg+'\n\nRecarga la app.'); }catch(e){}
  return log;
}

function chkFormula_(sh,row){
  sh.getRange(row,CC.chk).setFormula(
    '=IF(AND($D'+row+'="",N($G'+row+')=0),"",'+
    'IF($B'+row+'="","Missing period",'+
    'IF(NOT(ISNUMBER($C'+row+')),"Missing date",'+
    'IF($E'+row+'="","Missing category",'+
    'IF($F'+row+'="⚠ unknown","Category not in Settings",'+
    'IF(AND($J'+row+'="",$K'+row+'=""),"Missing account or card",'+
    'IF(AND($K'+row+'<>"",$J'+row+'="",$F'+row+'="Transfer",'+
      'ISERROR(SEARCH("#TRF",$Q'+row+'))),"Pago de tarjeta sin cuenta de origen",'+
    'IF(AND($L'+row+'="",$F'+row+'<>"Transfer"),"Missing who","OK"))))))))');
}

function onOpen(){
  SpreadsheetApp.getUi().createMenu('Home Budget')
    .addItem('Abrir la app','showAppUrl')
    .addItem('Revisar errores del registro','checkLedger')
    .addItem('Reparar periodos','fixPeriods')
    .addItem('Empezar periodos en el mes actual','empezarEsteMes')
    .addItem('Actualizar hoja','actualizarHoja')
    .addItem('Ver hojas que detecta el script','diagnoseSheets')
    .addItem('Revisar el motor','revisarMotor')
    .addItem('Revisar disponible real','revisarDisponible').addToUi();
}

/* Convierte a texto plano toda celda que guarde un periodo.
   Úsalo si el desplegable PERIODO marca "Input must fall within specified range"
   o si la app no carga. Es idempotente: puedes correrlo las veces que quieras. */
function fixPeriodRange_(sh,row,col,n){
  if (!sh) return 0;
  const rg=sh.getRange(row,col,n,1);
  const vals=rg.getValues(), fx=rg.getFormulas();
  const out=[]; let hits=0;
  for (let i=0;i<n;i++){
    if (fx[i][0]){ out.push([fx[i][0]]); continue; }          // no tocar fórmulas
    const raw=vals[i][0];
    if (raw===''||raw===null){ out.push(['']); continue; }
    const p=per_(raw);
    if (p!==String(raw)) hits++;
    out.push([p]);
  }
  rg.setNumberFormat('@');
  rg.setValues(out);
  return hits;
}
function fixPeriods(){
  const r=fixPeriods_(SS());
  try{ SpreadsheetApp.getUi().alert('Periodos reparados.\n\nCeldas corregidas: '+r.fixed+'\nPeriodo activo: '+r.active+'\n\nRecarga la app.'); }catch(e){}
  return r;
}
function fixPeriods_(ss){
  let n=0;
  n+=fixPeriodRange_(ss.getSheetByName(S.set), PER0,4, PERN-PER0+1);
  n+=fixPeriodRange_(ss.getSheetByName(S.calc),7,2, 24);
  n+=fixPeriodRange_(ss.getSheetByName(S.nw),  8,2, 24);
  const tx=ss.getSheetByName(S.tx), last=tx.getLastRow();
  if (last>=TX0) n+=fixPeriodRange_(tx,TX0,CC.per,last-TX0+1);
  const dash=ss.getSheetByName(S.dash), e8=dash.getRange('E8');
  const p=per_(e8.getValue());
  e8.setNumberFormat('@'); e8.setValue(p);
  SpreadsheetApp.flush();
  return {fixed:n,active:p};
}
function showAppUrl(){
  const url=ScriptApp.getService().getUrl();
  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutput('<p style="font:14px/1.5 -apple-system,sans-serif">Abre la app aquí:<br>'+
      '<a href="'+url+'" target="_blank">'+url+'</a></p>').setWidth(460).setHeight(140),'Home Budget');
}
function checkLedger(){
  const sh=SS().getSheetByName(S.tx);
  const v=sh.getRange(TX0,CC.chk,sh.getLastRow()-TX0+1,1).getValues().flat();
  let n=0,first=-1;
  v.forEach((x,i)=>{ if(x&&x!=='OK'){n++; if(first<0) first=i+TX0;} });
  if(!n){ SS().toast('Registro limpio.'); return; }
  sh.activate(); sh.setActiveRange(sh.getRange(first,2,1,18));
  SpreadsheetApp.getUi().alert(n+' filas necesitan atención. Te dejo en la primera (fila '+first+').');
}

/* Reescribe la lista de periodos (24 meses) empezando en el mes de "desde".
   Solo pisa celdas escritas a mano: si _calc o Net Worth leen los periodos
   con fórmulas, esas fórmulas se quedan y siguen a Settings. */
function periodosDesde_(ss, desde){
  const st=ss.getSheetByName(S.set), N=PERN-PER0+1;
  const lista=[];
  for(let i=0;i<N;i++){
    const d=new Date(desde.getFullYear(), desde.getMonth()+i, 1);
    lista.push(Utilities.formatDate(d,tz_(),'yyyy-MM'));
  }
  function escribe(sh,row,col,n){
    if(!sh) return;
    const rg=sh.getRange(row,col,n,1), f=rg.getFormulas();
    for(let i=0;i<n;i++) if(!f[i][0]) sh.getRange(row+i,col).setNumberFormat('@').setValue(lista[i]||'');
  }
  escribe(st, PER0, 4, N);
  escribe(ss.getSheetByName(S.calc), 7, 2, 24);
  escribe(ss.getSheetByName(S.nw), 8, 2, 24);
  const e8=ss.getSheetByName(S.dash).getRange('E8');
  e8.setNumberFormat('@'); e8.setValue(lista[0]);
  SpreadsheetApp.flush();
  return lista[0];
}
/* Menú: para un hogar que arranca en un mes distinto al de la plantilla.
   Solo funciona con el registro vacío: con movimientos, mover los periodos
   dejaría meses con datos fuera de la lista. */
function empezarEsteMes(){
  const ss=SS(), tx=ss.getSheetByName(S.tx);
  if(nextRow_(tx)>TX0) throw new Error('Ya hay movimientos registrados. Los periodos solo se reinician con el registro vacío.');
  const p=periodosDesde_(ss, new Date());
  try{ SpreadsheetApp.getUi().alert('Listo: los periodos empiezan en '+p+' y ese es el mes activo. Recarga la app.'); }catch(e){}
  return p;
}
