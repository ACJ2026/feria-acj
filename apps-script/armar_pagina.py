# Genera la página estática de GitHub (feria-acj/index.html) a partir de Index.html
import sys
API = 'https://script.google.com/macros/s/AKfycbzTb_SfTWiWBYS-185zIslQ-ImcFyG-sBHFRcWFMSoS-tTJ3gesgl7q0qGyPDlT2OP4/exec'
shim = """<script>
/* Conecta la página con la planilla (Apps Script) sin pantallas de Google. */
var API_URL = '%s';
function api(accion, args){
  var url = API_URL + '?accion=' + encodeURIComponent(accion) + '&args=' + encodeURIComponent(JSON.stringify(args || [])) + '&_=' + Date.now();
  return fetch(url, { redirect: 'follow' })
    .then(function(r){ if (!r.ok) throw new Error('No se pudo conectar (' + r.status + ')'); return r.json(); })
    .then(function(j){ if (!j.ok) throw new Error(j.error); return j.data; });
}
window.google = { script: {} };
Object.defineProperty(google.script, 'run', { get: function(){
  var ok = function(){}, fail = function(){};
  var base = {
    withSuccessHandler: function(f){ ok = f; return proxy; },
    withFailureHandler: function(f){ fail = f; return proxy; }
  };
  var proxy = new Proxy(base, { get: function(t, name){
    if (name in t) return t[name];
    return function(){ var args = Array.prototype.slice.call(arguments); api(name, args).then(function(d){ ok(d); }, function(e){ fail(e); }); };
  }});
  return proxy;
}});
</script>
""" % API
html = open('Index.html', encoding='utf-8').read()
html = html.replace('<base target="_top">\n', '')
html = html.replace('<meta charset="utf-8">', '<meta charset="utf-8">\n<meta name="viewport" content="width=device-width, initial-scale=1">\n<title>Feria ACJ</title>\n'
  '<meta name="description" content="Guardias de feria de la Agencia de Comunicación Judicial. Tocá tu nombre y anotate.">\n'
  '<meta property="og:title" content="Feria ACJ">\n'
  '<meta property="og:description" content="Guardias de feria · Agencia de Comunicación Judicial. Tocá tu nombre y anotate.">\n'
  '<meta property="og:url" content="https://acj2026.github.io/feria-acj/">\n'
  '<meta property="og:type" content="website">', 1)
html = html.replace('https://cdn.jsdelivr.net/npm/jspdf@2.5.2/dist/jspdf.umd.min.js', 'jspdf.umd.min.js')
i = html.index('<script>')
html = html[:i] + shim + html[i:]
open(sys.argv[1], 'w', encoding='utf-8').write(html)
print('ok', len(html))
