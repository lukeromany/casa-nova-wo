// Guarda a lista no Google Drive da própria pessoa e uma cópia neste aparelho.
// Cada item leva a hora da última mudança (u). Ao juntar duas cópias, vale a mudança mais nova.
'use strict';
function juntar(a, b) {
  const r = { ...a };
  for (const id in b) if (!r[id] || (b[id].u || 0) > (r[id].u || 0)) r[id] = b[id];
  return r;
}
const igual = (a, b) => { const k = Object.keys(a); return k.length === Object.keys(b).length && k.every(i => b[i] && (a[i].u || 0) === (b[i].u || 0)); };
const Casa = (() => {
  const CHAVE = 'casa-nova-wo', API = 'https://www.googleapis.com';
  let S = {}, token = '', vence = 0, arq = '', cb = [], st = [], cli, rodando = false, denovo = false, estado = '';
  try { S = JSON.parse(localStorage.getItem(CHAVE) || '{}'); } catch { S = {}; }
  const guarda = () => { try { localStorage.setItem(CHAVE, JSON.stringify(S)); } catch { throw Error('sem espaço neste aparelho'); } };
  const vivos = () => Object.entries(S).filter(([, d]) => !d.fora);
  const emite = () => cb.forEach(f => f({ metadata: { fromCache: false }, docs: vivos().map(([id, d]) => ({ id, data: () => d })) }));
  const diz = s => { estado = s; st.forEach(f => f(s)); };
  const pede = async (u, o = {}) => {
    const r = await fetch(API + u, { ...o, headers: { Authorization: 'Bearer ' + token, ...(o.headers || {}) } });
    if (r.status === 401) { token = ''; throw Object.assign(Error('entrar'), { entrar: 1 }); }
    if (!r.ok) throw Error('Drive ' + r.status);
    return r;
  };
  async function acha() {
    if (arq) return arq;
    const q = encodeURIComponent("appProperties has { key='casaNovaWO' and value='1' } and trashed=false");
    const l = (await (await pede(`/drive/v3/files?q=${q}&orderBy=createdTime&pageSize=10&fields=files(id)`)).json()).files || [];
    if (l.length) return arq = l[0].id;
    const m = JSON.stringify({ name: 'Casa Nova WO.json', mimeType: 'application/json', appProperties: { casaNovaWO: '1' } }), x = 'casa' + Date.now();
    const corpo = `--${x}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${m}\r\n--${x}\r\nContent-Type: application/json\r\n\r\n{"v":1,"itens":{}}\r\n--${x}--`;
    return arq = (await (await pede('/upload/drive/v3/files?uploadType=multipart&fields=id', { method: 'POST', headers: { 'Content-Type': 'multipart/related; boundary=' + x }, body: corpo })).json()).id;
  }
  async function sincroniza() {
    if (rodando) { denovo = true; return; }
    if (!token || Date.now() > vence) { token = ''; diz(navigator.onLine ? 'entrar' : 'offline'); return; }
    rodando = true;
    try {
      do {
        denovo = false; diz('salvando');
        const id = await acha();
        const t = await (await pede(`/drive/v3/files/${id}?alt=media`, { cache: 'no-store' })).text();
        let remoto; try { remoto = JSON.parse(t).itens; } catch { }
        if (!remoto || typeof remoto !== 'object') throw Error('arquivo do Drive estragado');
        const j = juntar(remoto, S), mudou = !igual(j, S);
        S = j; guarda(); if (mudou) emite();
        if (!igual(j, remoto)) await pede(`/upload/drive/v3/files/${id}?uploadType=media`, { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ v: 1, itens: j }) });
      } while (denovo);
      diz('ok');
    } catch (e) { console.error(e); diz(e.entrar ? 'entrar' : navigator.onLine ? 'erro' : 'offline'); }
    rodando = false;
  }
  let tm; const logo = () => { clearTimeout(tm); tm = setTimeout(sincroniza, 600); };
  const mexe = (id, d) => { const antes = S[id]; S = { ...S, [id]: { ...d, u: Math.max(Date.now(), (antes?.u || 0) + 1) } }; try { guarda(); } catch (e) { S = { ...S }; if (antes) S[id] = antes; else delete S[id]; throw e; } emite(); logo(); };
  return {
    temLista: () => vivos().length > 0, estado: () => estado, logado: () => !!token,
    ouve: f => { st.push(f); }, sincroniza,
    db: { collection: () => ({ onSnapshot: f => { cb.push(f); emite(); } }), doc: p => { const i = p.split('/')[1]; return { set: async d => { const { u, fora, ...o } = d; mexe(i, o); }, update: async d => { if (!S[i] || S[i].fora) throw Error('item não existe'); mexe(i, { ...S[i], ...d }); }, delete: async () => mexe(i, { fora: 1 }) }; } },
    importa(o) { const n = {}; for (const [id, d] of Object.entries(o)) if (/^[\w-]{1,64}$/.test(id) && d && typeof d.item === 'string' && typeof d.preco === 'number' && !(S[id] && !S[id].fora)) n[id] = { ...d, u: Date.now() }; const k = Object.keys(n).length; if (k) { S = { ...S, ...n }; guarda(); emite(); logo(); } return k; },
    entra(id) {
      if (!window.google?.accounts?.oauth2) return Promise.reject(Error('Sem conexão com o Google. Confira a internet.'));
      return new Promise((ok, nao) => {
        cli = google.accounts.oauth2.initTokenClient({ client_id: id, scope: 'https://www.googleapis.com/auth/drive.file',
          callback: r => { if (r.error || !google.accounts.oauth2.hasGrantedAllScopes(r, 'https://www.googleapis.com/auth/drive.file')) return nao(Error('O Google não liberou o acesso ao Drive. Entre de novo e marque a permissão.')); token = r.access_token; vence = Date.now() + (r.expires_in - 60) * 1000; try { localStorage.setItem(CHAVE + '-ja', '1'); } catch { } ok(); sincroniza(); },
          error_callback: e => nao(Error(e.type === 'popup_failed_to_open' ? 'O navegador bloqueou a janela do Google. Permita pop-ups e tente de novo.' : 'A entrada foi cancelada.')) });
        cli.requestAccessToken({ prompt: '' });
      });
    },
    sai() { token = ''; arq = ''; S = {}; try { localStorage.removeItem(CHAVE); localStorage.removeItem(CHAVE + '-ja'); } catch { } emite(); diz('entrar'); }
  };
})();
if (typeof module !== 'undefined') module.exports = { juntar, igual };
