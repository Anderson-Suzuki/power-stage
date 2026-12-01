/* Painel do Power Stage */
(function () {
  "use strict";
  const $ = (s, r) => (r || document).querySelector(s);
  const $$ = (s, r) => Array.from((r || document).querySelectorAll(s));

  let toastTimer = null;
  PS.notify = function (msg) {
    const t = $("#toast");
    t.textContent = msg;
    t.classList.add("on");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => t.classList.remove("on"), 5000);
  };

  function go(page) {
    $$("section").forEach((s) => s.classList.toggle("on", s.dataset.page === page));
    $("#nav").value = page;
    if (page === "visuals-all") loadLib("visuais", $('section[data-page="visuals-all"]'));
    if (page === "visuals-models") loadLib("modelos", $('section[data-page="visuals-models"]'));
    if (page === "visuals-my") renderMine();
    if (page === "tamanho") readSize();
  }

  Office.onReady(() => {
    const page = new URLSearchParams(location.search).get("p") || "painel";
    $("#nav").onchange = (e) => go(e.target.value);
    $$("[data-go]").forEach((b) => (b.onclick = () => go(b.dataset.go)));
    buildPalettes();
    wire();
    const v = ["1.4", "1.5", "1.8", "1.10"].filter((x) => PS.supports(x)).pop() || "anterior a 1.4";
    $("#apiInfo").textContent = "PowerPoint com PowerPointApi " + v + (PS.supports("1.10") ? " (todas as funções disponíveis)." : " — atualize o Office para liberar todas as funções.");
    $("#aboutVer").textContent = "Versão " + (window.PS_VERSION || "") + " · PowerPointApi " + v;
    go(page);
  });

  // ------------------------------------------------ Paleta
  let colorTarget = "fill";
  function buildPalettes() {
    const pal = $("#palette"), mini = $("#rcPalette");
    PS.COLORS.forEach(([name, hex]) => {
      const b = document.createElement("button");
      b.className = "swatch"; b.style.background = hex; b.title = name + " " + hex; b.setAttribute("aria-label", name);
      b.onclick = () => PS.applyColor(colorTarget, hex);
      pal.appendChild(b);
      const m = b.cloneNode();
      m.onclick = () => { const f = $("#rcFrom"); (f.value ? $("#rcTo") : f).value = hex; };
      mini.appendChild(m);
    });
    $$("#colorTarget button").forEach((b) => (b.onclick = () => {
      colorTarget = b.dataset.t;
      $$("#colorTarget button").forEach((x) => x.classList.toggle("on", x === b));
    }));
  }

  // ------------------------------------------------ Ações simples
  const num = (id) => parseFloat(($(id).value || "").replace(",", "."));
  function wire() {
    $("#crRun").onclick = () => { const v = num("#crVal"); if (isNaN(v) || v < 0 || v > 100) return PS.notify("Use um valor de 0 a 100."); PS.roundCorners(v); };
    $("#caRun").onclick = () => { const v = num("#caVal"); if (isNaN(v) || v < 0 || v > 100) return PS.notify("Use um valor de 0 a 100."); PS.chevronAngle(v); };
    $("#hbRun").onclick = () => { const v = num("#hbVal"); if (isNaN(v) || v < 0 || v > 100) return PS.notify("Use um valor de 0 a 100."); PS.harveyBall(v); };
    $("#msRun").onclick = () => { const v = parseInt($("#msVal").value, 10); if (!(v > 0)) return PS.notify("Informe o número do slide."); PS.miniSlide(v); };
    $("#sizeRead").onclick = readSize;
    $("#sizeApply").onclick = () => PS.setSizeCm(num("#sizeW"), num("#sizeH"), $("#sizeRatio").checked);
    $("#rcRun").onclick = () => {
      const ok = (h) => /^#?[0-9a-f]{6}$/i.test(h);
      let a = $("#rcFrom").value.trim(), b = $("#rcTo").value.trim();
      if (!ok(a) || !ok(b)) return PS.notify("Use cores no formato #RRGGBB.");
      if (a[0] !== "#") a = "#" + a; if (b[0] !== "#") b = "#" + b;
      PS.replaceColor(a, b, $("#rcScope").value);
    };
    $("#checkRun").onclick = runCheck;
    $("#mySave").onclick = saveMine;
    $("#ssRun").onclick = saveSlides;
  }

  async function readSize() {
    const s = await PS.getSizeCm();
    if (!s) return;
    $("#sizeW").value = s.w.toFixed(2); $("#sizeH").value = s.h.toFixed(2);
    $("#sizeInfo").textContent = s.n > 1 ? "(" + s.n + " formas; valores da primeira)" : "";
  }

  // ------------------------------------------------ Biblioteca (All Visuals / Modelos)
  const libCache = {}, fileCache = {};
  async function loadLib(kind, sec) {
    if (sec.dataset.loaded) return;
    sec.dataset.loaded = "1";
    let data;
    try { data = await (await fetch("biblioteca/" + kind + ".json", { cache: "no-cache" })).json(); }
    catch (e) { $(".lib-grid", sec).textContent = "Não consegui carregar a biblioteca."; return; }
    libCache[kind] = data;
    const cats = Array.from(new Set(data.map((d) => d.cat)));
    const chips = $(".lib-cats", sec);
    let cat = "";
    ["Todos"].concat(cats).forEach((c, i) => {
      const b = document.createElement("button");
      b.className = "chip" + (i === 0 ? " on" : ""); b.textContent = c;
      b.onclick = () => { cat = i === 0 ? "" : c; $$(".chip", chips).forEach((x) => x.classList.toggle("on", x === b)); render(); };
      chips.appendChild(b);
    });
    const search = $(".lib-search", sec);
    search.oninput = render;
    function render() {
      const q = search.value.trim().toLowerCase();
      const grid = $(".lib-grid", sec);
      grid.innerHTML = "";
      data.filter((d) => (!cat || d.cat === cat) && (!q || (d.name + " " + d.tags + " " + d.title + " " + d.cat).toLowerCase().includes(q)))
        .forEach((d) => {
          const b = document.createElement("button");
          b.className = "card"; b.title = d.hint || d.title || d.name;
          const img = document.createElement("img"); img.loading = "lazy"; img.alt = ""; img.src = "biblioteca/" + d.miniatura;
          const sp = document.createElement("span"); sp.textContent = d.name;
          b.append(img, sp);
          b.onclick = () => insertFromLib(d);
          grid.appendChild(b);
        });
    }
    render();
  }

  async function fileBase64(path) {
    if (fileCache[path]) return fileCache[path];
    const buf = await (await fetch("biblioteca/" + path)).arrayBuffer();
    const bytes = new Uint8Array(buf);
    let bin = "";
    for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    fileCache[path] = btoa(bin);
    return fileCache[path];
  }

  async function insertFromLib(d) {
    PS.notify("Inserindo “" + d.name + "”...");
    try {
      const b64 = await fileBase64(d.arquivo);
      const ok = await PS.insertSlidesFromBase64(b64, [d.sldId + "#"]);
      if (ok) PS.notify("“" + d.name + "” inserido depois do slide atual." + (d.hint ? " " + d.hint : ""));
    } catch (e) { PS.notify("Não consegui inserir: " + e.message); }
  }

  // ------------------------------------------------ My Visuals (IndexedDB local)
  function db() {
    return new Promise((res, rej) => {
      const r = indexedDB.open("PowerStage", 1);
      r.onupgradeneeded = () => r.result.createObjectStore("mine", { keyPath: "id" });
      r.onsuccess = () => res(r.result);
      r.onerror = () => rej(r.error);
    });
  }
  async function store(mode, fn) {
    const d = await db();
    return new Promise((res, rej) => {
      const tx = d.transaction("mine", mode), st = tx.objectStore("mine");
      const out = fn(st);
      tx.oncomplete = () => res(out && out.result !== undefined ? out.result : out);
      tx.onerror = () => rej(tx.error);
    });
  }
  async function saveMine() {
    const name = $("#myName").value.trim() || "Meu visual";
    const r = await PS.exportCurrentSlide();
    if (!r) return;
    try {
      await store("readwrite", (st) => st.put({ id: Date.now(), name, pptx: r.pptx, img: r.img }));
      $("#myName").value = "";
      PS.notify("Salvo em My Visuals.");
      renderMine();
    } catch (e) { PS.notify("Não consegui salvar (espaço do navegador cheio?)."); }
  }
  async function renderMine() {
    const grid = $("#myGrid");
    let list = [];
    try { list = await store("readonly", (st) => st.getAll()); } catch (e) { list = []; }
    grid.innerHTML = list.length ? "" : '<p class="muted">Nenhum visual salvo ainda.</p>';
    (list || []).sort((a, b) => b.id - a.id).forEach((v) => {
      const c = document.createElement("div");
      c.className = "card";
      const img = document.createElement("img"); img.src = "data:image/png;base64," + v.img; img.alt = "";
      const sp = document.createElement("span"); sp.textContent = v.name;
      const del = document.createElement("button"); del.className = "del"; del.textContent = "Excluir";
      del.onclick = async (e) => { e.stopPropagation(); await store("readwrite", (st) => st.delete(v.id)); renderMine(); };
      c.append(img, sp, del);
      c.onclick = async () => { if (await PS.insertSlidesFromBase64(v.pptx)) PS.notify("Inserido."); };
      grid.appendChild(c);
    });
  }

  // ------------------------------------------------ Check
  async function runCheck() {
    const out = $("#checkOut");
    out.innerHTML = '<p class="muted">Verificando...</p>';
    const list = await PS.check();
    if (!list) { out.innerHTML = ""; return; }
    out.innerHTML = list.length ? "" : "<p>Nada a corrigir. 👍</p>";
    list.forEach((it) => {
      const b = document.createElement("button");
      b.className = "issue";
      const strong = document.createElement("b"); strong.textContent = "Slide " + it.slide + " · " + it.tipo;
      const det = document.createElement("div"); det.className = "small muted"; det.textContent = it.detalhe || "";
      b.append(strong, det);
      b.onclick = () => PS.goTo(it.slideId, it.shapeId);
      out.appendChild(b);
    });
  }

  // ------------------------------------------------ Salvar slides selecionados
  async function saveSlides() {
    const b64 = await PS.exportSelectedSlides();
    if (!b64) return;
    const bin = atob(b64), bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    const blob = new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.presentationml.presentation" });
    const url = URL.createObjectURL(blob);
    const name = ($("#ssName").value.trim() || "Slides selecionados").replace(/[\\/:*?"<>|]/g, "-") + ".pptx";
    const a = document.createElement("a");
    a.href = url; a.download = name; a.textContent = "Baixar " + name;
    const o = $("#ssOut"); o.innerHTML = ""; o.appendChild(a);
    try { a.click(); } catch (e) { /* o link fica visível */ }
    PS.notify("Arquivo gerado. Se o download não abrir sozinho, clique no link.");
  }
})();
