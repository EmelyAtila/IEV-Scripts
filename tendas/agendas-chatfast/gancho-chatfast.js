// instala um gancho no XHR do ChatFast: guarda (na própria página) o cabeçalho Authorization e registra as URLs chamadas
if (!window.__cfGancho) {
  window.__cfGancho = true;
  window.__cfLog = [];
  const abrir = XMLHttpRequest.prototype.open;
  const cab = XMLHttpRequest.prototype.setRequestHeader;
  const enviar = XMLHttpRequest.prototype.send;
  XMLHttpRequest.prototype.open = function (m, u) { this.__m = m; this.__u = u; return abrir.apply(this, arguments); };
  XMLHttpRequest.prototype.setRequestHeader = function (k, v) {
    if (/^authorization$/i.test(k) && /api\.app\.chatfast\.chat/.test(this.__u || '')) window.__cfAuth = v;
    return cab.apply(this, arguments);
  };
  XMLHttpRequest.prototype.send = function (b) {
    const x = this;
    x.addEventListener('load', () => {
      if (/api\.app\.chatfast\.chat/.test(x.__u || '')) window.__cfLog.push({ m: x.__m, u: x.__u, b: typeof b === 'string' ? b.slice(0, 500) : null, st: x.status, r: String(x.responseText || '').slice(0, 1500) });
    });
    return enviar.apply(this, arguments);
  };
}
return 'ok';
