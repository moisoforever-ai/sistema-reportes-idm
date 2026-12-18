"""
precios.py — Historial de precios del catálogo.

Problema que resuelve: los estudios del sábado/domingo se procesan el lunes. Si el
lunes se actualizan los precios del catálogo, esos estudios saldrían con los precios
nuevos. Con este módulo cada cambio de precio queda guardado con su fecha en la hoja
HISTORIAL_PRECIOS (dentro del mismo Google Sheets donde ya escribe el cargador), y el
reporte usa por defecto el precio vigente EN LA FECHA DEL ESTUDIO.

Hoja HISTORIAL_PRECIOS (se crea sola): Fecha | Empresa | Producto | Marca | Precio
  - Fecha en formato yyyy-mm-dd (fecha en que esos precios empezaron a regir).
  - Solo se guardan CAMBIOS (producto nuevo, precio distinto, o retirado = precio 0).
  - Si hay varias filas del mismo producto y fecha, manda la última.

Regla de lectura: para un producto y una fecha D, se usa su última fila con Fecha <= D.
Si el producto no tiene ninguna fila anterior a D, se usa su fila más antigua.

Si la hoja no existe, está vacía o Google falla, el reporte sigue como antes
(precios actuales del catálogo): este módulo nunca debe romper un reporte.
"""
import io
import re
import threading
import time
import urllib.request
from datetime import datetime, timedelta, timezone
from urllib.parse import quote

from flask import jsonify, request, Response

HOJA = 'HISTORIAL_PRECIOS'
ENCABEZADO = ['Fecha', 'Empresa', 'Producto', 'Marca', 'Precio']
EMPRESAS = ['ddaka', 'ddamasco', 'mmultimax']
HOJA_CTRL = 'HISTORIAL_CONTROL'     # una fila por cada revisión del catálogo (aunque no haya cambios)
ENC_CTRL = ['Fecha', 'Hora', 'Empresa', 'Cambios', 'Origen']
_TTL = 120

_lock = threading.RLock()
_cache = {"t": 0.0, "datos": None}      # datos: {empresa: {producto: [(iso, precio, marca, orden)]}}


# ---------------------------------------------------------------- utilidades
def hoy_iso():
    return datetime.now(timezone(timedelta(hours=-4))).strftime('%Y-%m-%d')


def a_iso(v):
    """Fecha en cualquier formato razonable -> 'yyyy-mm-dd' (o None)."""
    if v is None or v == '':
        return None
    if isinstance(v, (int, float)):                   # número de serie de Sheets
        try:
            return (datetime(1899, 12, 30) + timedelta(days=int(v))).strftime('%Y-%m-%d')
        except Exception:
            return None
    s = str(v).strip()
    m = re.match(r'^(\d{4})-(\d{1,2})-(\d{1,2})', s)
    if m:
        return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    m = re.match(r'^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})', s)
    if m:
        return f"{int(m.group(3)):04d}-{int(m.group(2)):02d}-{int(m.group(1)):02d}"
    return None


def iso_a_ddmmyyyy(iso):
    y, m, d = iso.split('-')
    return f"{d}/{m}/{y}"


def _num(v):
    try:
        if isinstance(v, (int, float)):
            return float(v)
        return float(str(v).replace(' ', '').replace('$', '').replace(',', '.'))
    except Exception:
        return 0.0


def emp_clave(txt):
    t = str(txt or '').lower()
    if 'damasco' in t:
        return 'ddamasco'
    if 'multimax' in t:
        return 'mmultimax'
    return 'ddaka'


# ---------------------------------------------------------------- Google Sheets
def _disponible():
    try:
        from cargador import sheets_configurado
        return sheets_configurado()
    except Exception:
        return False


def _leer_filas():
    """Filas crudas de la hoja (sin encabezado). [] si la hoja no existe."""
    from cargador import _api
    try:
        j = _api('GET', f"/values/{quote(HOJA + '!A:E')}?valueRenderOption=UNFORMATTED_VALUE")
    except RuntimeError as e:
        if '400' in str(e) or '404' in str(e):         # la hoja todavía no existe
            return []
        raise
    filas = j.get('values', [])
    return filas[1:] if filas else []


def _asegurar_hoja():
    from cargador import _api, _ids_hojas
    if HOJA in _ids_hojas():
        return
    _api('POST', ':batchUpdate', json={"requests": [{"addSheet": {"properties": {"title": HOJA}}}]})
    _api('PUT', f"/values/{quote(HOJA + '!A1')}?valueInputOption=RAW", json={"values": [ENCABEZADO]})


def _agregar(filas):
    from cargador import _api
    _asegurar_hoja()
    _api('POST', f"/values/{quote(HOJA + '!A:E')}:append?valueInputOption=RAW&insertDataOption=INSERT_ROWS",
         json={"values": filas})
    with _lock:
        _cache["t"] = 0.0


def _registrar_revision(resumen, origen):
    """Anota que hoy se revisó el catálogo (haya o no cambios). Nunca debe romper nada."""
    try:
        from cargador import _api, _ids_hojas
        if HOJA_CTRL not in _ids_hojas():
            _api('POST', ':batchUpdate', json={"requests": [{"addSheet": {"properties": {"title": HOJA_CTRL}}}]})
            _api('PUT', f"/values/{quote(HOJA_CTRL + '!A1')}?valueInputOption=RAW", json={"values": [ENC_CTRL]})
        ahora = datetime.now(timezone(timedelta(hours=-4)))
        filas = [[ahora.strftime('%Y-%m-%d'), ahora.strftime('%H:%M'), emp,
                  v['nuevos'] + v['cambios'] + v['retirados'], origen] for emp, v in resumen.items()]
        if filas:
            _api('POST', f"/values/{quote(HOJA_CTRL + '!A:E')}:append?valueInputOption=RAW&insertDataOption=INSERT_ROWS",
                 json={"values": filas})
    except Exception as e:
        print(f"[precios] no se pudo anotar la revisión: {e}", flush=True)


def cambiar_fecha(actual, nueva, emp=None):
    """Cambia la fecha de las filas guardadas con fecha `actual` (todas las empresas o solo `emp`).
    Devuelve cuántas filas cambió."""
    from cargador import _api
    a, n = a_iso(actual), a_iso(nueva)
    if not a or not n:
        raise ValueError('Fecha no válida.')
    if n > hoy_iso():
        raise ValueError('La fecha nueva no puede ser futura.')
    with _lock:
        j = _api('GET', f"/values/{quote(HOJA + '!A:E')}?valueRenderOption=UNFORMATTED_VALUE")
        filas = j.get('values', [])[1:]
        col, movidas = [], 0
        for f in filas:
            f = list(f) + [''] * (5 - len(f))
            v = f[0]
            if a_iso(v) == a and (emp is None or emp_clave(f[1]) == emp):
                v, movidas = n, movidas + 1
            col.append([v])
        if movidas:
            _api('PUT', f"/values/{quote(HOJA + '!A2:A' + str(len(col) + 1))}?valueInputOption=RAW", json={"values": col})
            _cache["t"] = 0.0
        return movidas


def estado():
    """Por empresa: fecha del último cambio de precios guardado y última revisión del catálogo."""
    h = historial(forzar=True) or {}
    rev = {}
    try:
        from cargador import _api
        try:
            j = _api('GET', f"/values/{quote(HOJA_CTRL + '!A:E')}?valueRenderOption=UNFORMATTED_VALUE")
            for f in (j.get('values', [])[1:]):
                f = list(f) + [''] * (5 - len(f))
                iso = a_iso(f[0])
                if iso:
                    rev[emp_clave(f[2])] = {'fecha': iso, 'hora': str(f[1]), 'cambios': f[3]}   # la última fila manda
        except RuntimeError:
            pass                                    # la hoja de control todavía no existe
    except Exception as e:
        print(f"[precios] no se pudo leer el control: {e}", flush=True)
    hoy = hoy_iso()
    out = {}
    for emp in EMPRESAS:
        fechas = {r[0] for regs in h.get(emp, {}).values() for r in regs}
        ult = max((f for f in fechas if f <= hoy), default=None)
        out[emp] = {'ultimo_cambio': ult, 'revision': rev.get(emp)}
    return {'hoy': hoy, 'empresas': out}


def historial(forzar=False):
    """{empresa: {producto: [(iso, precio, marca, orden), ...]}} ordenado. None si no se puede leer."""
    if not _disponible():
        return None
    with _lock:
        if not forzar and _cache["datos"] is not None and time.time() - _cache["t"] < _TTL:
            return _cache["datos"]
    try:
        filas = _leer_filas()
    except Exception as e:
        print(f"[precios] no se pudo leer el historial: {e}", flush=True)
        with _lock:
            return _cache["datos"]            # último bueno, o None
    datos = {e: {} for e in EMPRESAS}
    for i, f in enumerate(filas):
        f = list(f) + [''] * (5 - len(f))
        iso, emp, prod = a_iso(f[0]), emp_clave(f[1]), str(f[2]).strip()
        if not iso or not prod:
            continue
        datos[emp].setdefault(prod, []).append((iso, _num(f[4]), str(f[3]).strip(), i))
    for e in datos:
        for p in datos[e]:
            datos[e][p].sort(key=lambda x: (x[0], x[3]))
    with _lock:
        _cache["datos"], _cache["t"] = datos, time.time()
    return datos


# ---------------------------------------------------------------- lógica de precios
def estado_a_fecha(hist_emp, iso):
    """{producto: (precio, marca, es_real)} vigente en la fecha iso.
    es_real=False -> el producto aún no existía y se usa su primera fila."""
    out = {}
    for prod, regs in hist_emp.items():
        ant = [r for r in regs if r[0] <= iso]
        if ant:
            r = ant[-1]
            out[prod] = (r[1], r[2], True)
        else:
            r = regs[0]
            out[prod] = (r[1], r[2], False)
    return out


def estado_actual(hist_emp):
    return estado_a_fecha(hist_emp, '9999-12-31')


def aplicar_a_df(df_maestro, empresa, fecha_estudio, fecha_precios=None):
    """Devuelve (df_maestro con los precios de la fecha, fecha_efectiva_iso | None)."""
    import pandas as pd
    try:
        iso = a_iso(fecha_precios) or a_iso(fecha_estudio)
        hist = historial()
        emp = emp_clave(empresa)
        if not iso or not hist or not hist.get(emp):
            return df_maestro, None
        estado = estado_a_fecha(hist[emp], iso)
        df = df_maestro.copy()
        prods = df['PRODUCTO'].astype(str).str.strip()
        nuevo = prods.map(lambda p: estado[p][0] if p in estado and estado[p][0] > 0 else None)
        usar = nuevo.notna()
        if usar.any():
            df['PRECIO DE REFERENCIA'] = df['PRECIO DE REFERENCIA'].astype(object)
            df.loc[usar, 'PRECIO DE REFERENCIA'] = nuevo[usar].astype(float)
        # el producto tiene precio 0 (retirado) en esa fecha -> sale del universo
        retirado = prods.map(lambda p: p in estado and estado[p][2] and estado[p][0] <= 0)
        df = df[~retirado]
        # productos que existían en esa fecha pero ya no están en el catálogo actual
        faltan = [(p, v) for p, v in estado.items() if v[2] and v[0] > 0 and p not in set(prods)]
        if faltan:
            extra = pd.DataFrame([{'PRODUCTO': p, 'MARCA': v[1], 'PRECIO DE REFERENCIA': v[0]} for p, v in faltan])
            df = pd.concat([df, extra], ignore_index=True)
        return df, iso
    except Exception as e:
        print(f"[precios] no se aplicó el historial (se usan precios actuales): {e}", flush=True)
        return df_maestro, None


def _estado_catalogo(df):
    """{producto: (precio, marca)} del catálogo vivo (última fila de cada producto, como hace el reporte)."""
    out = {}
    if df is None or 'PRODUCTO' not in df.columns:
        return out
    for _, r in df.iterrows():
        p = str(r.get('PRODUCTO', '')).strip()
        if not p or p.lower() == 'nan':
            continue
        pr = _num(r.get('PRECIO DE REFERENCIA'))
        if pr <= 0:
            continue
        mk = r.get('MARCA')
        out[p] = (pr, '' if mk is None or str(mk) == 'nan' else str(mk).strip())
    return out


def registrar(dfs, fecha_iso=None, origen='manual'):
    """Compara el catálogo vivo de cada empresa con lo último guardado y escribe SOLO los cambios.
    dfs: {empresa: DataFrame}. Devuelve {empresa: {'nuevos','cambios','retirados'}}."""
    fecha_iso = a_iso(fecha_iso) or hoy_iso()
    if not _disponible():
        raise RuntimeError('Falta configurar GOOGLE_SERVICE_ACCOUNT_JSON y SPREADSHEET_ID en Render.')
    with _lock:
        hist = historial(forzar=True)
        if hist is None:
            raise RuntimeError('No se pudo leer HISTORIAL_PRECIOS.')
        filas, resumen = [], {}
        for emp, df in dfs.items():
            vivo = _estado_catalogo(df)
            if not vivo:
                continue                                   # lectura vacía: no se toca nada
            ult = {p: v for p, v in estado_actual(hist.get(emp, {})).items()}
            n = c = r = 0
            for p, (pr, mk) in vivo.items():
                if p not in ult or ult[p][0] <= 0:
                    filas.append([fecha_iso, emp, p, mk, pr]); n += 1
                elif abs(ult[p][0] - pr) > 0.004:
                    filas.append([fecha_iso, emp, p, mk, pr]); c += 1
            for p, v in ult.items():
                if p not in vivo and v[0] > 0:
                    filas.append([fecha_iso, emp, p, v[1], 0]); r += 1
            resumen[emp] = {'nuevos': n, 'cambios': c, 'retirados': r}
        if filas:
            _agregar(filas)
        if resumen:
            _registrar_revision(resumen, origen)
        return resumen


def hay_cambios_sin_registrar(emp, df):
    """True si el catálogo vivo difiere de lo último guardado (o no hay historial)."""
    try:
        hist = historial()
        if hist is None:
            return False
        vivo = _estado_catalogo(df)
        if not vivo:
            return False
        ult = estado_actual(hist.get(emp_clave(emp), {}))
        if not ult:
            return True
        for p, (pr, _) in vivo.items():
            if p not in ult or abs(ult[p][0] - pr) > 0.004:
                return True
        return any(p not in vivo and v[0] > 0 for p, v in ult.items())
    except Exception:
        return False


def registrar_si_cambio(empresa, df_vivo):
    """Para usar al generar un reporte: si el catálogo cambió y nadie lo registró, lo registra con la fecha de hoy."""
    try:
        emp = emp_clave(empresa)
        if hay_cambios_sin_registrar(emp, df_vivo):
            registrar({emp: df_vivo}, origen='reporte')
    except Exception as e:
        print(f"[precios] no se pudo registrar automáticamente: {e}", flush=True)


# ---------------------------------------------------------------- rutas
_PAGINA = r"""<!doctype html><html lang="es"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>Historial de precios</title>
<link href="https://fonts.googleapis.com/css2?family=Anton&family=Inter:wght@400;500;600&family=JetBrains+Mono&display=swap" rel="stylesheet">
<style>
*{box-sizing:border-box}body{margin:0;background:#08090d;color:#e9e9ee;font:15px Inter,system-ui,sans-serif}
.w{max-width:760px;margin:0 auto;padding:36px 20px}
h1{font:400 34px Anton,sans-serif;letter-spacing:.04em;margin:0 0 6px;text-transform:uppercase}
p.s{color:#9a9aa8;margin:0 0 26px;line-height:1.5}
.c{background:#0f1117;border:1px solid #1d2030;border-radius:14px;padding:22px;margin-bottom:18px}
label{display:block;font:11px 'JetBrains Mono',monospace;letter-spacing:.12em;color:#e08a55;text-transform:uppercase;margin-bottom:8px}
input{background:#151823;border:1px solid #262a3d;color:#fff;border-radius:10px;padding:12px 14px;font:inherit;width:100%;max-width:240px}
button{background:#c85a1e;color:#fff;border:0;border-radius:999px;padding:13px 26px;font:600 15px Inter;cursor:pointer;margin-top:16px}
button:hover{background:#d96a2b}button:disabled{opacity:.5;cursor:wait}
a{color:#e08a55}#r{margin-top:16px;line-height:1.7}.ok{color:#7fd69a}.er{color:#ff8a7a}
table{width:100%;border-collapse:collapse;font-size:14px}td,th{padding:9px 6px;border-bottom:1px solid #1d2030;text-align:left}
th{font:11px 'JetBrains Mono',monospace;color:#9a9aa8;letter-spacing:.1em;text-transform:uppercase}
</style></head><body><div class="w">
<a href="/">← Volver al sistema</a>
<h1 style="margin-top:14px">Historial de precios</h1>
<p class="s">Cada vez que cambias los precios del catálogo, guarda aquí una “foto” con su fecha. Los estudios usarán los precios vigentes en la fecha en que se hicieron.</p>
<div class="c" id="est" style="display:none"><label>Estado de los precios</label><div id="eh"></div></div>
<div class="c"><label for="f">Fecha de estos precios</label><input type="date" id="f">
<p class="s" style="margin:10px 0 0;font-size:13px">Normalmente es hoy. Se guardan solo los precios que cambiaron.</p>
<button id="b">Registrar precios del catálogo</button><div id="r"></div></div>
<div class="c"><label>Fechas guardadas</label><div id="h">Cargando…</div><div id="ed"></div></div>
</div><script>
const $=id=>document.getElementById(id);
let ADM=false;
const f=(iso)=>iso.split('-').reverse().join('/');
async function lista(){
  try{const j=await (await fetch('/api/precios/resumen')).json();
  if(!j.success){$('h').textContent=j.error||'No disponible';return}
  $('f').value=j.hoy;
  if(!j.fechas.length){$('h').textContent='Todavía no hay fechas guardadas. Pulsa el botón para guardar la primera.';return}
  $('h').innerHTML='<table><tr><th>Fecha</th><th>Daka</th><th>Damasco</th><th>Multimax</th>'+(ADM?'<th></th>':'')+'</tr>'+
   j.fechas.map(x=>`<tr><td>${f(x.fecha)}</td><td>${x.ddaka||'—'}</td><td>${x.ddamasco||'—'}</td><td>${x.mmultimax||'—'}</td>${ADM?`<td><a href="#" onclick="ed('${x.fecha}');return false">Cambiar fecha</a></td>`:''}</tr>`).join('')+'</table>'+
   '<p class="s" style="margin:10px 0 0;font-size:13px">Cantidad de productos con precio nuevo o cambiado ese día.</p>';
  }catch(e){$('h').textContent='No se pudo cargar.'}
}
$('b').onclick=async()=>{
  $('b').disabled=true;$('r').textContent='Guardando…';
  try{const j=await (await fetch('/api/precios/capturar',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({fecha:$('f').value})})).json();
    if(!j.success){$('r').innerHTML='<span class="er">'+(j.error||'Error')+'</span>'}
    else{const n=Object.values(j.resumen).reduce((a,x)=>a+x.nuevos+x.cambios+x.retirados,0);
      $('r').innerHTML=n?'<span class="ok">Listo. Se guardaron '+n+' cambios con fecha '+f(j.fecha)+'.</span>':'<span class="ok">Nada nuevo: los precios son iguales a los ya guardados.</span>'}
  }catch(e){$('r').innerHTML='<span class="er">No se pudo conectar.</span>'}
  $('b').disabled=false;lista();
};
const NOM={ddaka:'Daka',ddamasco:'Damasco',mmultimax:'Multimax'};
function dias(a,b){return Math.round((new Date(b+'T12:00')-new Date(a+'T12:00'))/864e5)}
async function estado(){
  try{const j=await (await fetch('/api/precios/estado')).json();
  if(!j.success)return;
  ADM=true;
  const e=j.empresas, hoy=j.hoy;
  const filas=Object.keys(NOM).map(k=>{const x=e[k]||{};const u=x.ultimo_cambio;
    const ok=u===hoy;const d=u?dias(u,hoy):null;
    const t=!u?'Sin precios guardados':ok?'Precios de hoy ya cargados':'Usa los precios del '+f(u)+(d===1?' (ayer)':' (hace '+d+' días)');
    const r=x.revision?'Última revisión: '+f(x.revision.fecha)+' '+x.revision.hora+' ('+(x.revision.cambios||0)+' cambios)':'Sin revisiones';
    return `<tr><td>${NOM[k]}</td><td style="color:${ok?'#7fd69a':'#e0b055'}">● ${t}</td><td style="color:#9a9aa8">${r}</td></tr>`}).join('');
  $('eh').innerHTML='<table><tr><th>Empresa</th><th>Precios que usa el sistema hoy</th><th>Catálogo</th></tr>'+filas+'</table>';
  $('est').style.display='block';
  }catch(e){}
}
function ed(fecha){
  $('ed').innerHTML=`<div style="margin-top:16px;padding-top:16px;border-top:1px solid #1d2030">
  <label>Cambiar la fecha del ${f(fecha)} a</label>
  <input type="date" id="nf" value="${fecha}" style="margin-right:10px">
  <select id="ne" style="background:#151823;border:1px solid #262a3d;color:#fff;border-radius:10px;padding:12px 14px;font:inherit"><option value="">Todas las empresas</option><option value="ddaka">Solo Daka</option><option value="ddamasco">Solo Damasco</option><option value="mmultimax">Solo Multimax</option></select><br>
  <button id="ng">Guardar fecha</button> <a href="#" onclick="$('ed').innerHTML='';return false" style="margin-left:14px">Cancelar</a><div id="nr" style="margin-top:12px"></div></div>`;
  $('ng').onclick=async()=>{
    $('ng').disabled=true;$('nr').textContent='Guardando…';
    try{const j=await (await fetch('/api/precios/cambiar_fecha',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({fecha_actual:fecha,nueva_fecha:$('nf').value,empresa:$('ne').value})})).json();
      if(j.success){$('ed').innerHTML='<p class="ok" style="margin-top:14px">Listo. Se cambió la fecha de '+j.cambiadas+' precios.</p>';lista();estado()}
      else{$('nr').innerHTML='<span class="er">'+(j.error||'Error')+'</span>';$('ng').disabled=false}
    }catch(e){$('nr').innerHTML='<span class="er">No se pudo conectar.</span>';$('ng').disabled=false}
  };
}
(async()=>{await estado();lista()})();
</script></body></html>"""

_JS = r"""(function(){
  var f=document.getElementById('fecha'); if(!f||document.getElementById('fecha_precios')) return;
  var of=window.fetch;
  window.fetch=function(u,o){
    try{ if(typeof u==='string'&&u.indexOf('/api/generate')===0&&o&&typeof o.body==='string'){
      var s=document.getElementById('fecha_precios');
      if(s&&s.value){var b=JSON.parse(o.body);b.fecha_precios=s.value;o=Object.assign({},o,{body:JSON.stringify(b)});}
    }}catch(e){}
    return of.call(this,u,o);
  };
  var g=f.closest('.form-group')||f.parentElement;
  var box=document.createElement('div'); box.className=g.className;
  box.innerHTML='<label for="fecha_precios">Precios de</label>'+
   '<select id="fecha_precios"><option value="">Automático (los de la fecha del estudio)</option></select>'+
   '<span style="display:block;margin-top:6px;font-size:12px;opacity:.7"><a href="/precios" style="color:inherit">Historial de precios</a></span>';
  g.parentNode.insertBefore(box,g.nextSibling);
  var e=document.getElementById('empresa'), s=document.getElementById('fecha_precios');
  function carga(){
    var v=(e&&e.value)||'daka';
    of('/api/precios/fechas?empresa='+encodeURIComponent(v)).then(function(r){return r.json()}).then(function(j){
      s.length=1; (j.fechas||[]).forEach(function(x){var o=document.createElement('option');o.value=x;o.textContent='Precios del '+x.split('-').reverse().join('/');s.appendChild(o);});
    }).catch(function(){});
  }
  if(e) e.addEventListener('change',carga); carga();
  var NOM={ddaka:'Daka',ddamasco:'Damasco',mmultimax:'Multimax'};
  function fd(i){return i.split('-').reverse().join('/')}
  function dd(a,b){return Math.round((new Date(b+'T12:00')-new Date(a+'T12:00'))/864e5)}
  of('/api/precios/estado').then(function(r){return r.ok?r.json():null}).then(function(j){
    if(!j||!j.success) return;
    var form=document.getElementById('report-form'); if(!form) return;
    var todos=true, partes=Object.keys(NOM).map(function(k){
      var x=j.empresas[k]||{}, u=x.ultimo_cambio, ok=u===j.hoy; if(!ok) todos=false;
      var txt=!u?'sin precios':ok?'hoy':fd(u)+(dd(u,j.hoy)===1?' (ayer)':'');
      var rv=x.revision?' · revisado '+fd(x.revision.fecha).slice(0,5)+' '+x.revision.hora:'';
      return '<span style="white-space:nowrap"><b style="color:'+(ok?'#7fd69a':'#e0b055')+'">●</b> '+NOM[k]+': <b>'+txt+'</b><span style="opacity:.6">'+rv+'</span></span>';
    });
    var d=document.createElement('div');
    d.style.cssText='margin:0 0 16px;padding:12px 16px;border-radius:12px;background:rgba(255,255,255,.04);border:1px solid rgba(255,255,255,.1);font-size:13px;line-height:1.7;display:flex;flex-wrap:wrap;gap:6px 22px;align-items:center';
    d.innerHTML='<span style="opacity:.7">Precios que usa el sistema'+(todos?' (actualizados hoy)':'')+':</span>'+partes.join('')+' <a href="/precios" style="color:inherit;opacity:.7;margin-left:auto">Ver historial</a>';
    form.parentNode.insertBefore(d,form);
  }).catch(function(){});
})();"""


def init_precios(app, G):
    def logueado():
        return G['is_logged_in']()

    @app.route('/precios')
    def precios_pagina():
        if not logueado():
            return G['redirect'](G['url_for']('login_page'))
        return Response(_PAGINA, mimetype='text/html')

    @app.route('/precios_ui.js')
    def precios_js():
        return Response(_JS, mimetype='application/javascript', headers={'Cache-Control': 'no-cache'})

    @app.after_request
    def _inyectar(resp):
        # Agrega el selector "Precios de" a la página principal sin tocar index.html.
        try:
            if request.path == '/' and resp.status_code == 200 and resp.mimetype == 'text/html':
                h = resp.get_data(as_text=True)
                if 'precios_ui.js' not in h and '</body>' in h:
                    h = h.replace('</body>', '<script src="/precios_ui.js"></script></body>', 1)
                    resp.set_data(h)
                    resp.headers.pop('Content-Length', None)
        except Exception:
            pass
        return resp

    @app.route('/api/precios/fechas')
    def precios_fechas():
        if not logueado():
            return jsonify({'success': False, 'error': 'No autorizado.'}), 401
        h = historial()
        emp = emp_clave(request.args.get('empresa'))
        fechas = sorted({r[0] for regs in (h or {}).get(emp, {}).values() for r in regs}, reverse=True)
        return jsonify({'success': True, 'fechas': fechas})

    @app.route('/api/precios/estado')
    def precios_estado():
        if not logueado():
            return jsonify({'success': False, 'error': 'No autorizado.'}), 401
        if not G['is_admin']():
            return jsonify({'success': False, 'admin': False}), 403
        if not _disponible():
            return jsonify({'success': False, 'admin': True, 'error': 'Historial no configurado.'})
        try:
            return jsonify(dict(success=True, admin=True, **estado()))
        except Exception as e:
            return jsonify({'success': False, 'admin': True, 'error': str(e)})

    @app.route('/api/precios/cambiar_fecha', methods=['POST'])
    def precios_cambiar_fecha():
        if not logueado():
            return jsonify({'success': False, 'error': 'No autorizado.'}), 401
        if not G['is_admin']():
            return jsonify({'success': False, 'error': 'Solo el administrador puede cambiar fechas.'}), 403
        try:
            d = request.json or {}
            emp = d.get('empresa') or None
            n = cambiar_fecha(d.get('fecha_actual'), d.get('nueva_fecha'), emp_clave(emp) if emp else None)
            if not n:
                return jsonify({'success': False, 'error': 'No había precios guardados con esa fecha.'})
            return jsonify({'success': True, 'cambiadas': n})
        except ValueError as e:
            return jsonify({'success': False, 'error': str(e)})
        except Exception as e:
            app.logger.error('Error cambiando fecha de precios', exc_info=True)
            return jsonify({'success': False, 'error': f'No se pudo cambiar: {e}'}), 400

    @app.route('/api/precios/resumen')
    def precios_resumen():
        if not logueado():
            return jsonify({'success': False, 'error': 'No autorizado.'}), 401
        if not _disponible():
            return jsonify({'success': False, 'error': 'Falta configurar GOOGLE_SERVICE_ACCOUNT_JSON y SPREADSHEET_ID en Render.'})
        h = historial(forzar=True)
        if h is None:
            return jsonify({'success': False, 'error': 'No se pudo leer el historial. Intenta de nuevo.'})
        cuenta = {}
        for emp, prods in h.items():
            for regs in prods.values():
                for r in regs:
                    cuenta.setdefault(r[0], {}).setdefault(emp, 0)
                    cuenta[r[0]][emp] += 1
        fechas = [dict(fecha=k, **v) for k, v in sorted(cuenta.items(), reverse=True)]
        return jsonify({'success': True, 'hoy': hoy_iso(), 'fechas': fechas})

    @app.route('/api/precios/capturar', methods=['POST'])
    def precios_capturar():
        if not logueado():
            return jsonify({'success': False, 'error': 'No autorizado.'}), 401
        try:
            import pandas as pd
            fecha = a_iso((request.json or {}).get('fecha')) or hoy_iso()
            gids = {'ddaka': G['GID_BASE_DAKA'], 'ddamasco': G['GID_BASE_DAMASCO'], 'mmultimax': G['GID_BASE_MULTIMAX']}
            dfs = {}
            for emp, gid in gids.items():          # lectura fresca de cada catálogo
                url = f"https://docs.google.com/spreadsheets/d/e/{G['PUBLISH_DOC_TOKEN']}/pub?gid={gid}&single=true&output=csv"
                req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
                with urllib.request.urlopen(req, timeout=60) as r:
                    dfs[emp] = pd.read_csv(io.StringIO(r.read().decode('utf-8')))
            resumen = registrar(dfs, fecha)
            return jsonify({'success': True, 'fecha': fecha, 'resumen': resumen})
        except Exception as e:
            app.logger.error('Error registrando precios', exc_info=True)
            return jsonify({'success': False, 'error': f'No se pudo guardar: {e}'}), 400
