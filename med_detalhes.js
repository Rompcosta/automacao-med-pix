async (cfg) => {
  // Abre cada MED (pesquisa pelo End-to-end ID, escolhe a linha pelo Identificador) e devolve o texto do painel
  // "Detalhes da infração". O Python faz a leitura dos campos (data/hora do MED Analyzer, valores, origem, destino).
  const itens = cfg.itens || [];
  window.PARAR_MED = false;
  const sleep = ms => new Promise(r => setTimeout(r, ms));

  const documentos = () => {
    const docs = [document];
    for (const f of document.querySelectorAll("iframe")) {
      try { if (f.contentDocument) docs.push(f.contentDocument); } catch (_) {}
    }
    return docs;
  };
  let D = document;
  const W = () => D.defaultView || window;
  const todos = (sel, raiz = D) => {
    const out = [...raiz.querySelectorAll(sel)];
    for (const el of raiz.querySelectorAll("*")) if (el.shadowRoot) out.push(...todos(sel, el.shadowRoot));
    return out;
  };
  const visivel = el => {
    if (!el || !el.isConnected) return false;
    const st = (el.ownerDocument.defaultView || window).getComputedStyle(el);
    if (st.display === "none" || st.visibility === "hidden" || st.opacity === "0") return false;
    const r = el.getBoundingClientRect();
    return r.width > 0 && r.height > 0;
  };
  const waitFor = async (fn, timeout = 10000, passo = 120) => {
    const t0 = Date.now();
    while (Date.now() - t0 < timeout) {
      if (window.PARAR_MED) throw new Error("PARADO");
      const v = fn();
      if (v) return v;
      await sleep(passo);
    }
    return null;
  };
  const clicar = el => {
    el.scrollIntoView({ block: "center" });
    for (const t of ["pointerdown", "mousedown", "pointerup", "mouseup", "click"])
      el.dispatchEvent(new MouseEvent(t, { bubbles: true, cancelable: true, view: W() }));
  };
  const setValor = (el, v) => {
    Object.getOwnPropertyDescriptor(W().HTMLInputElement.prototype, "value").set.call(el, v);
    el.dispatchEvent(new Event("input", { bubbles: true }));
    el.dispatchEvent(new Event("change", { bubbles: true }));
  };
  const tecla = (el, key, keyCode) => ["keydown", "keypress", "keyup"].forEach(t =>
    el.dispatchEvent(new KeyboardEvent(t, { key, code: key, keyCode, which: keyCode, bubbles: true })));

  const acharCampoBusca = () => {
    for (const doc of documentos()) {
      const ins = todos("input", doc).filter(i => visivel(i) && ["text", "search", ""].includes((i.getAttribute("type") || "").toLowerCase()) && !i.readOnly && !i.disabled);
      const dica = i => [i.placeholder, i.getAttribute("aria-label")].join(" ").toLowerCase();
      ins.sort((a, b) => (/end.?to.?end|buscar|pesquis/.test(dica(b)) ? 1 : 0) - (/end.?to.?end|buscar|pesquis/.test(dica(a)) ? 1 : 0));
      if (ins.length) { D = doc; return ins[0]; }
    }
    return null;
  };
  const tituloDrawer = () => todos("body *").find(e =>
    e.childElementCount === 0 && (e.textContent || "").trim() === "Detalhes da infração" && visivel(e));
  const caixaDrawer = () => {
    let el = tituloDrawer();
    while (el && el !== D.body && !(el.innerText || "").includes("Dados da Transação")) el = el.parentElement;
    return el && el !== D.body ? el : null;
  };
  const textoDrawer = () => (caixaDrawer() || {}).innerText || "";
  const fecharDrawer = async () => {
    for (let i = 0; i < 3 && tituloDrawer(); i++) {
      tecla(D.activeElement || D.body, "Escape", 27); tecla(D, "Escape", 27);
      await sleep(250);
      if (!tituloDrawer()) break;
      let el = tituloDrawer();
      for (let k = 0; k < 5 && el; k++, el = el.parentElement) {
        const bs = [...el.querySelectorAll("button")];
        const x = bs.find(b => /fechar|close/i.test(b.getAttribute("aria-label") || "") || ["×", "✕", "X"].includes(b.textContent.trim()))
               || bs.find(b => b.textContent.trim() === "" && b.querySelector("svg"));
        if (x) { clicar(x); break; }
      }
      await sleep(300);
    }
    return !tituloDrawer();
  };
  const linhasDoE2E = e2e => {
    const pre = e2e.slice(0, 12), suf = e2e.slice(-4);
    const bate = t => t.includes(e2e) || new RegExp(pre + "(…|\\.\\.\\.)" + suf).test(t);
    return todos("tr, [role='row']").filter(r => visivel(r) && bate(r.innerText || ""));
  };
  const bateId = (texto, id) => {
    if (!id) return true;
    const t = texto.toLowerCase(), u = id.toLowerCase();
    return t.includes(u) || (t.includes(u.slice(0, 8)) && t.includes(u.slice(-12)));
  };

  const resultados = [];
  for (const it of itens) {
    let r = { id: it.id, e2e: it.e2e, ok: false, erro: "", texto: "" };
    try {
      if (tituloDrawer()) await fecharDrawer();
      const inp = await waitFor(acharCampoBusca, 5000);
      if (!inp) throw new Error("campo de pesquisa não encontrado");
      inp.focus(); setValor(inp, ""); setValor(inp, it.e2e); tecla(inp, "Enter", 13);
      const rows = await waitFor(() => { const x = linhasDoE2E(it.e2e); return x.length ? x : null; }, 10000);
      if (!rows) throw new Error("NAO_ENCONTRADO");
      await sleep(150);
      const atuais = linhasDoE2E(it.e2e);
      const linha = atuais.find(l => bateId(l.innerText || "", it.id)) || (atuais.length === 1 ? atuais[0] : null);
      if (!linha) throw new Error("LINHA_DO_ID_NAO_ENCONTRADA");
      clicar(linha);
      if (!(await waitFor(tituloDrawer, 3000))) {
        const alvo = [...linha.querySelectorAll("button, svg")].pop();
        if (alvo) clicar(alvo);
      }
      const ok = await waitFor(() => textoDrawer().includes(it.e2e), 8000);
      if (!ok) throw new Error("E2E_DIVERGENTE");
      await waitFor(() => /ORIGEM/i.test(textoDrawer()) && /DESTINO/i.test(textoDrawer()), 4000);
      await sleep(100);
      const t = textoDrawer();
      if (!bateId(t, it.id) && /[0-9a-f]{8}-[0-9a-f]{4}-/i.test(t)) throw new Error("ID_DIVERGENTE");
      r.texto = t; r.ok = true;
    } catch (e) {
      if (e && e.message === "PARADO") break;
      r.erro = (e && e.message) || "ERRO";
    }
    resultados.push(r);
    await fecharDrawer();
    await sleep(120);
  }
  return { ok: true, resultados };
}
