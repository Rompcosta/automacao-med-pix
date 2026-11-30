async (cfg) => {
  // Script de recusa de MED (mesma lógica do script original do console).
  // Recebe a configuração e a lista de E2E do Python (main.py) e devolve os resultados.
  // ======================= CONFIG (vem do config.ini) =======================
  const DRY_RUN = cfg.dryRun;
  const VALOR_MAXIMO = cfg.valorMaximo;
  const JUSTIFICATIVA = cfg.justificativa;
  const LISTA = (cfg.lista || []).join("\n");
  const norm = t => String(t || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().replace(/_/g, " ").replace(/\s+/g, " ");
  const STATUS = (cfg.statusValidos || ["Recebida"]).map(norm);
  const LIMITES = cfg.limites || {};                 // limite por E2E (cadastro do cliente); sem entrada = VALOR_MAXIMO
  const ESPERA_BUSCA = (cfg.esperaBuscaSeg || 25) * 1000;   // a busca do Backoffice às vezes demora
  const MAX_NAO_ENC = cfg.maxNaoEncontradosSeguidos || 6;   // muitos seguidos = tela travada -> Python recarrega
  // ==========================================================================

  window.PARAR_MED = false; // o Python liga isso para interromper (PARAR.txt ou tempo máximo)
  const sleep = ms => new Promise(r => setTimeout(r, ms));

  // ---------- lista: só E2E no formato certo, sem repetidos ----------
  const brutos = LISTA.split(/\s+/).map(s => s.trim()).filter(Boolean);
  const E2ES = [...new Set(brutos.filter(s => /^[ED]\d{8}\d{12}[A-Za-z0-9]{11}$/.test(s)))];
  const invalidos = brutos.filter(s => !/^[ED]\d{8}\d{12}[A-Za-z0-9]{11}$/.test(s));
  if (invalidos.length) console.warn("Ignorados (fora do formato de E2E):", invalidos);

  // ---------- onde está a tela: página principal ou iframe ----------
  const documentos = () => {
    const docs = [document];
    for (const f of document.querySelectorAll("iframe")) {
      try { if (f.contentDocument) docs.push(f.contentDocument); } catch (_) { /* iframe de outro domínio */ }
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

  const waitFor = async (fn, timeout = 10000, passo = 200, ignorarParar = false) => {
    const t0 = Date.now();
    while (Date.now() - t0 < timeout) {
      if (window.PARAR_MED && !ignorarParar) throw new Error("PARADO");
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
  const textoBotao = b => (b.innerText || b.textContent || "").replace(/\s+/g, " ").trim();
  const botao = (txt, raiz = D) => todos("button, [role='button']", raiz)
    .find(b => textoBotao(b) === txt && !b.disabled && b.getAttribute("aria-disabled") !== "true" && visivel(b));
  const setValor = (el, v) => {
    const proto = el.tagName === "TEXTAREA" ? W().HTMLTextAreaElement.prototype : W().HTMLInputElement.prototype;
    Object.getOwnPropertyDescriptor(proto, "value").set.call(el, v);
    el.dispatchEvent(new Event("input", { bubbles: true }));
    el.dispatchEvent(new Event("change", { bubbles: true }));
  };
  const tecla = (el, key, keyCode) => ["keydown", "keypress", "keyup"].forEach(t =>
    el.dispatchEvent(new KeyboardEvent(t, { key, code: key, keyCode, which: keyCode, bubbles: true })));

  // ---------- campo de pesquisa ----------
  const TIPOS_TEXTO = ["text", "search", ""];
  const camposTexto = doc => todos("input", doc).filter(i =>
    visivel(i) && TIPOS_TEXTO.includes((i.getAttribute("type") || "").toLowerCase()) && !i.readOnly && !i.disabled);
  const pontuar = i => {
    const dica = [i.placeholder, i.getAttribute("aria-label"), i.name, i.id].join(" ").toLowerCase();
    if (/^E\w{31}$/.test(i.value)) return 3;
    if (/end.?to.?end|e2e|pesquis|busca|buscar|search|identificador/.test(dica)) return 2;
    return 0;
  };
  const acharCampoBusca = () => {
    for (const doc of documentos()) {
      const ins = camposTexto(doc).sort((a, b) => pontuar(b) - pontuar(a));
      if (ins.length) { D = doc; return ins[0]; }
    }
    return null;
  };

  // ---------- painel de detalhes ----------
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
      tecla(D.activeElement || D.body, "Escape", 27);
      tecla(D, "Escape", 27);
      await sleep(700);
      if (!tituloDrawer()) break;
      let el = tituloDrawer();
      for (let k = 0; k < 5 && el; k++, el = el.parentElement) {
        const bs = [...el.querySelectorAll("button")];
        const x = bs.find(b => /fechar|close/i.test(b.getAttribute("aria-label") || "") || ["×", "✕", "X"].includes(b.textContent.trim()))
               || bs.find(b => b.textContent.trim() === "" && b.querySelector("svg"));
        if (x) { clicar(x); break; }
      }
      await sleep(700);
    }
    return !tituloDrawer();
  };

  // todas as linhas da tabela com esse E2E (pode haver mais de uma notificação por E2E)
  const linhasDoE2E = e2e => {
    const pre = e2e.slice(0, 12), suf = e2e.slice(-4);
    const bate = t => t.includes(e2e) || new RegExp(pre + "(…|\\.\\.\\.)" + suf).test(t);
    const rows = todos("tr, [role='row']").filter(r => visivel(r) && bate(r.innerText || ""));
    if (rows.length) return { tabela: true, linhas: rows };
    const folha = todos("body *").find(e => e.childElementCount <= 1 && visivel(e) && bate(e.textContent || ""));
    let el = folha;
    while (el && el !== D.body && !(el.innerText || "").includes("R$")) el = el.parentElement;
    return { tabela: false, linhas: el && el !== D.body ? [el] : [] };
  };
  // identificador da notificação na linha (ex.: NI-5e3e2f87-464b8a583f7c)
  const idDaLinha = r => {
    const t = r.innerText || "";
    const m = t.match(/NI-([0-9a-f]{8})[0-9a-f-]*?-([0-9a-f]{12})/i);
    return m ? { chave: m[0], ini: m[1].toLowerCase(), fim: m[2].toLowerCase() } : { chave: t.replace(/\s+/g, " ").slice(0, 80) };
  };
  const statusPendente = r => STATUS.some(st => norm(r.innerText).includes(st));

  // ---------- checagem antes de começar ----------
  const campo0 = await waitFor(acharCampoBusca, 8000);
  if (!campo0) return { ok: false, erro: "CAMPO_PESQUISA_NAO_ENCONTRADO", resultados: [] };

  const resultados = [];
  window.RESULTADO_MED = resultados;
  window.TENTADOS_MED = [];
  let falhasSeguidas = 0;
  let parado = false;
  console.log(`MED: ${E2ES.length} E2Es | limite R$ ${VALOR_MAXIMO.toFixed(2)} | ${DRY_RUN ? "DRY_RUN (simulação)" : "PRODUÇÃO - RECUSA DE VERDADE"}`);

  const processar = async (e2e, feitos) => {
    let res = "", det = "", id = null;
    try {
      if (tituloDrawer() && !(await fecharDrawer())) throw new Error("não consegui fechar o painel anterior");

      // 1) pesquisa
      const inp = await waitFor(acharCampoBusca, 5000);
      if (!inp) throw new Error("campo de pesquisa não encontrado");
      const pesquisar = () => { inp.focus(); setValor(inp, ""); setValor(inp, e2e); tecla(inp, "Enter", 13); };
      pesquisar();

      // 2) próxima linha pendente desse E2E que ainda não foi tratada nesta execução
      //    (a busca pode demorar: espera até ESPERA_BUSCA e repete a pesquisa 2 vezes no caminho)
      let achado = null;
      for (let k = 0; k < 3 && !achado; k++) {
        achado = await waitFor(() => { const r = linhasDoE2E(e2e); return r.linhas.length ? r : null; }, ESPERA_BUSCA / 3);
        if (!achado && k < 2) pesquisar();
      }
      if (!achado) { res = "NAO_ENCONTRADO"; throw 0; }
      await sleep(400);
      const atual = linhasDoE2E(e2e);
      const candidatas = atual.linhas.filter(r => !feitos.has(idDaLinha(r).chave) && (!atual.tabela || statusPendente(r)));
      if (!candidatas.length) { res = "SEM_PENDENTE"; throw 0; }
      const linha = candidatas[0];
      id = idDaLinha(linha);
      const duplicado = atual.linhas.length > 1;
      if (duplicado && !id.ini) { res = "DUPLICADO_SEM_ID"; throw 0; }   // sem ID não dá para garantir qual é qual
      feitos.add(id.chave);
      det = atual.linhas.length > 1 ? id.chave + " " : "";

      clicar(linha);
      if (!(await waitFor(tituloDrawer, 3000))) {
        const alvo = [...linha.querySelectorAll("button, svg")].pop();
        if (alvo) clicar(alvo);
      }

      // 3) validação: painel mostra o E2E completo (e, se mostrar o ID, que é a mesma notificação)
      const ok = await waitFor(() => textoDrawer().includes(e2e), 8000);
      if (!ok) { res = "E2E_DIVERGENTE"; throw 0; }
      const mesmaNotificacao = () => {
        if (!id.ini) return true;
        const t = textoDrawer().toLowerCase();
        if (t.includes(id.ini) && t.includes(id.fim)) return true;
        if (duplicado) return false;                       // várias notificações: o painel tem de mostrar o ID desta
        const outroNi = (t.match(/ni-([0-9a-f]{8})/g) || []).some(x => x !== "ni-" + id.ini);
        return !outroNi;                                   // só diverge se o painel mostrar OUTRA notificação
      };
      if (!mesmaNotificacao()) { res = "ID_DIVERGENTE"; throw 0; }

      // 4) validação: valor requerido (centavos inteiros)
      const m = await waitFor(() => textoDrawer().match(/Requerido\s*R\$\s*([\d.]+,\d{2})/), 6000);
      const centavos = m ? parseInt(m[1].replace(/\D/g, ""), 10) : NaN;
      det += isNaN(centavos) ? "valor?" : `R$ ${(centavos / 100).toFixed(2)}`;
      if (isNaN(centavos)) { res = "VALOR_NAO_LIDO"; throw 0; }
      const limiteE2E = (LIMITES[e2e] !== undefined && LIMITES[e2e] !== null) ? LIMITES[e2e] : VALOR_MAXIMO;
      if (isNaN(centavos) || centavos > Math.round(limiteE2E * 100)) { res = "PULADO_VALOR"; throw 0; }

      // 5) botão recusar (só dentro do painel desta notificação)
      const caixa = caixaDrawer();
      const bRecusar = await waitFor(() => botao("Recusar notificação", caixa || D), 4000);
      if (!bRecusar) { res = "SEM_BOTAO_RECUSAR"; throw 0; }
      if (DRY_RUN) { res = "SIMULADO_OK"; throw 0; }

      // dupla checagem logo antes de recusar
      if (!textoDrawer().includes(e2e) || !mesmaNotificacao()) { res = "E2E_DIVERGENTE"; throw 0; }

      clicar(bRecusar);
      const txt = await waitFor(() => todos("textarea").find(visivel), 5000);
      if (!txt) { res = "SEM_CAMPO_JUSTIFICATIVA"; throw 0; }
      txt.focus();
      setValor(txt, JUSTIFICATIVA);
      await sleep(300);
      if (txt.value !== JUSTIFICATIVA) { res = "JUSTIFICATIVA_NAO_PREENCHIDA"; throw 0; }

      let modal = txt;
      for (let k = 0; k < 8 && modal && !botao("Confirmar", modal); k++) modal = modal.parentElement;
      const bConf = modal ? botao("Confirmar", modal) : null;
      if (!bConf) { res = "SEM_BOTAO_CONFIRMAR"; throw 0; }
      clicar(bConf);

      // depois do clique em Confirmar não interrompe (senão a recusa acontece e não fica registrada)
      let fechou = await waitFor(() => !todos("textarea").some(visivel), 10000, 200, true);
      if (!fechou) {                       // Backoffice lento: dá mais tempo antes de considerar erro
        fechou = await waitFor(() => !todos("textarea").some(visivel), 20000, 200, true);
        if (fechou) { res = "RECUSADO"; det += " (confirmação lenta)"; throw 0; }
        const bCanc = botao("Cancelar") || botao("Fechar");
        if (bCanc) clicar(bCanc); else tecla(D, "Escape", 27);
        await sleep(1500);
        res = "ERRO_CONFIRMAR"; throw 0;
      }
      res = "RECUSADO";
    } catch (e) {
      if (e && e.message === "PARADO") throw e;
      if (e && e.message) { res = res || "ERRO"; det = (det + " " + e.message).trim(); }
    }
    return { res, det: det.trim(), id };
  };

  const OK_SEGUE = ["RECUSADO", "SIMULADO_OK", "PULADO_VALOR"];
  const tentados = [];                   // E2Es que chegaram a ser tentados (o Python sabe o que sobrou)
  let naoEncSeguidos = 0, buscaTravada = false;
  let n = 0;
  externo:
  for (const [i, e2e] of E2ES.entries()) {
    tentados.push(e2e);
    window.TENTADOS_MED = tentados;
    const feitos = new Set();           // notificações deste E2E já tratadas nesta execução
    let recusadasDoE2E = 0;
    for (let rodada = 0; rodada < 10; rodada++) {   // até 10 notificações por E2E
      let r;
      try {
        for (let tentativa = 1; tentativa <= 2; tentativa++) {   // 2ª tentativa se o painel não bater
          r = await processar(e2e, feitos);
          if (r.res !== "E2E_DIVERGENTE" && r.res !== "ID_DIVERGENTE") break;
          if (r.id) feitos.delete(r.id.chave);
          await fecharDrawer();
          await sleep(2000);
        }
        // depois de recusar uma notificação do E2E, a tabela recarrega: se sumiu, espera e procura de novo
        if (rodada > 0 && r.res === "NAO_ENCONTRADO") {
          await sleep(4000);
          r = await processar(e2e, feitos);
          if (r.res === "NAO_ENCONTRADO") r.res = "SEM_PENDENTE";   // as demais já saíram da lista
        }
      } catch (e) {
        if (e && e.message === "PARADO") { parado = true; console.warn("Interrompido."); break externo; }
      }
      if (r.res === "SEM_PENDENTE" && rodada > 0) break;   // já tratou todas as notificações desse E2E

      n++;
      if (r.res === "RECUSADO") recusadasDoE2E++;
      window.RESULTADO_MED = resultados;                 // o Python lê daqui se a página cair no meio
      resultados.push({ n, e2e, resultado: r.res, detalhe: r.det, notificacao: r.id ? r.id.chave : "",
                        hora: new Date().toLocaleTimeString("pt-BR") });
      console.log(`${i + 1}/${E2ES.length} ${e2e} -> ${r.res} ${r.det}`);
      await fecharDrawer();
      await sleep(800);

      if (r.res === "NAO_ENCONTRADO") {
        if (++naoEncSeguidos >= MAX_NAO_ENC) { buscaTravada = true; console.warn("Busca não encontra nada há vários E2E: recarregar a tela."); break externo; }
      } else naoEncSeguidos = 0;
      if ([...OK_SEGUE, "NAO_ENCONTRADO", "SEM_BOTAO_RECUSAR", "SEM_PENDENTE", "DUPLICADO_SEM_ID"].includes(r.res)) falhasSeguidas = 0;
      else if (++falhasSeguidas >= 3) { console.warn("Parando: falhas seguidas."); break externo; }
      if (!OK_SEGUE.includes(r.res)) break;   // erro nesse E2E: não insiste nas outras linhas dele
    }
  }

  const resumo = resultados.reduce((a, r) => (a[r.resultado] = (a[r.resultado] || 0) + 1, a), {});
  window.RESULTADO_MED = resultados;
  return { ok: true, parado, buscaTravada, falhasSeguidas: falhasSeguidas >= 3, tentados, resultados, resumo };
}
