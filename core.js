/* Power Stage para Mac / Windows / Web (Office.js)
 * Núcleo de funções. Usado pelo ribbon (commands.js) e pelo painel (taskpane.js).
 * Medidas em pontos (1 cm = 28,3465 pt). Requer PowerPointApi 1.4+; várias funções usam 1.5, 1.8 ou 1.10
 * e avisam quando o PowerPoint do usuário é antigo demais.
 */
(function (global) {
  "use strict";

  const CM = 28.3465;
  const PS = {};
  global.PS = PS;

  // ---------------------------------------------------------------- Constantes Stage (iguais ao Windows)
  PS.COLORS = [
    ["Roxo Stage", "#6D23F8"], ["Roxo profundo", "#6200EE"], ["Roxo escuro de marca", "#19003C"],
    ["Lilás", "#9F79FF"], ["Lilás claro", "#D0BCFF"], ["Lavanda", "#EADDFF"],
    ["Teal", "#03DAD5"], ["Verde-petróleo", "#006B5F"], ["Magenta", "#A400B6"],
    ["Vermelho (erro)", "#BA1B1B"], ["Verde-água claro", "#D1FAF5"], ["Roxo 95%", "#F6EEFF"],
    ["Preto", "#000000"], ["Cinza escuro", "#48454E"], ["Cinza médio", "#7A757F"],
    ["Cinza claro", "#CAC4D0"], ["Cinza borda", "#E6E1E5"], ["Branco", "#FFFFFF"]
  ];
  const FONT = "Open Sans";
  const GRID = { marginX: 1.27 * CM, trackerTop: 0.6 * CM, titleTop: 1.1 * CM, titleH: 1.6 * CM, bottom: 0.5 * CM };
  const SIZE = { title: 24, tracker: 10, source: 9 };
  const ALLOWED_FONTS = ["open sans", "open sans light", "open sans semibold", "open sans extrabold",
    "futura heavy", "futura-heavy", "wingdings", "wingdings 2", "wingdings 3", "symbol", "webdings", "marlett"];
  const TEXT_TYPES = ["GeometricShape", "TextBox", "Placeholder"];

  // ---------------------------------------------------------------- Infra
  class PsError extends Error {}
  PS.PsError = PsError;
  function fail(msg) { throw new PsError(msg); }

  function need(version) {
    if (!Office.context.requirements.isSetSupported("PowerPointApi", version)) {
      fail("Esta função precisa de um PowerPoint mais novo (PowerPointApi " + version +
        "). Atualize o Office: no Mac, Ajuda > Verificar Atualizações.");
    }
  }
  PS.need = need;
  PS.supports = (v) => Office.context.requirements.isSetSupported("PowerPointApi", v);

  // Mensagens: o ribbon e o painel registram seu próprio "notify"
  PS.notify = (msg) => console.log(msg);

  PS.run = async function (fn) {
    try {
      return await PowerPoint.run(fn);
    } catch (e) {
      if (PS.strict) throw e; // autoteste: deixa o erro subir
      const msg = e instanceof PsError ? e.message : "Não foi possível concluir: " + (e && e.message ? e.message : e);
      PS.notify(msg);
      return undefined;
    }
  };

  async function slideSize(ctx) {
    if (PS.supports("1.10")) {
      try {
        const ps = ctx.presentation.pageSetup;
        ps.load("slideWidth,slideHeight");
        await ctx.sync();
        return { w: ps.slideWidth, h: ps.slideHeight };
      } catch (e) { /* segue para o padrão */ }
    }
    return { w: 960, h: 540 }; // 16:9 padrão (33,867 x 19,05 cm)
  }

  function loadItems(coll, props) {
    coll.load(props.split(",").map((p) => "items/" + p.trim()).join(","));
  }

  async function selected(ctx, min, props) {
    need("1.5");
    const sc = ctx.presentation.getSelectedShapes();
    loadItems(sc, props || "id,name,type,left,top,width,height");
    await ctx.sync();
    if (sc.items.length < (min || 1)) {
      fail(min > 1 ? "Selecione pelo menos " + min + " formas." : "Selecione uma forma primeiro.");
    }
    return sc.items;
  }

  async function currentSlide(ctx) {
    need("1.5");
    const ss = ctx.presentation.getSelectedSlides();
    ss.load("items/id");
    await ctx.sync();
    if (!ss.items.length) fail("Abra um slide (modo de edição Normal).");
    return ss.items[0];
  }

  async function targetSlides(ctx) {
    need("1.5");
    const ss = ctx.presentation.getSelectedSlides();
    ss.load("items/id");
    await ctx.sync();
    if (!ss.items.length) fail("Selecione um slide.");
    return ss.items;
  }

  async function allSlides(ctx) {
    const s = ctx.presentation.slides;
    s.load("items/id");
    await ctx.sync();
    return s.items;
  }

  async function shapesOf(ctx, slide, props) {
    const c = slide.shapes;
    loadItems(c, props || "id,name,type,left,top,width,height");
    await ctx.sync();
    return c.items;
  }

  async function findByName(ctx, slide, name) {
    const items = await shapesOf(ctx, slide, "id,name");
    return items.find((s) => s.name === name) || null;
  }

  // Carrega o texto das formas que têm caixa de texto. Em lote; se falhar, uma a uma.
  async function withText(ctx, shapes) {
    const cand = shapes.filter((s) => TEXT_TYPES.indexOf(s.type) >= 0);
    const ok = [];
    try {
      cand.forEach((s) => s.textFrame.textRange.load("text"));
      await ctx.sync();
      return cand;
    } catch (e) {
      for (const s of cand) {
        try {
          s.textFrame.textRange.load("text");
          await ctx.sync();
          ok.push(s);
        } catch (e2) { /* forma sem texto (imagem em placeholder etc.) */ }
      }
      return ok;
    }
  }
  PS._withText = withText;

  // Aplica trocas de texto [{start,len,text}] de trás para frente, preservando a formatação do resto
  function applyEdits(range, edits) {
    edits.sort((a, b) => b.start - a.start).forEach((e) => {
      range.getSubstring(e.start, e.len).text = e.text;
    });
  }

  function bbox(items) {
    const l = Math.min(...items.map((s) => s.left));
    const t = Math.min(...items.map((s) => s.top));
    const r = Math.max(...items.map((s) => s.left + s.width));
    const b = Math.max(...items.map((s) => s.top + s.height));
    return { l, t, r, b, cx: (l + r) / 2, cy: (t + b) / 2 };
  }

  function textBox(slide, name, text, left, top, width, height, size, bold, color) {
    const sh = slide.shapes.addTextBox(text, { left, top, width, height });
    sh.name = name;
    const f = sh.textFrame.textRange.font;
    f.name = FONT; f.size = size; f.bold = !!bold; f.color = color;
    sh.textFrame.textRange.paragraphFormat.horizontalAlignment = "Left";
    return sh;
  }

  function tag(sh) { // marca formas criadas pelo Power Stage
    try { sh.tags.add("POWERSTAGE", "1"); } catch (e) { /* tags: 1.3 */ }
  }

  // ---------------------------------------------------------------- Alinhar
  function alignFactory(kind) {
    return () => PS.run(async (ctx) => {
      const items = await selected(ctx, 1);
      let ref;
      if (items.length === 1) {
        const ss = await slideSize(ctx);
        ref = { l: 0, t: 0, r: ss.w, b: ss.h, cx: ss.w / 2, cy: ss.h / 2 };
      } else ref = bbox(items);
      items.forEach((s) => {
        if (kind === "left") s.left = ref.l;
        if (kind === "center") s.left = ref.cx - s.width / 2;
        if (kind === "right") s.left = ref.r - s.width;
        if (kind === "top") s.top = ref.t;
        if (kind === "middle") s.top = ref.cy - s.height / 2;
        if (kind === "bottom") s.top = ref.b - s.height;
      });
      await ctx.sync();
    });
  }
  PS.alignLeft = alignFactory("left");
  PS.alignCenter = alignFactory("center");
  PS.alignRight = alignFactory("right");
  PS.alignTop = alignFactory("top");
  PS.alignMiddle = alignFactory("middle");
  PS.alignBottom = alignFactory("bottom");

  function distribute(horizontal) {
    return () => PS.run(async (ctx) => {
      const items = await selected(ctx, 3);
      const pos = horizontal ? "left" : "top", dim = horizontal ? "width" : "height";
      items.sort((a, b) => a[pos] - b[pos]);
      const first = items[0], last = items[items.length - 1];
      const total = items.reduce((acc, s) => acc + s[dim], 0);
      const gap = (last[pos] + last[dim] - first[pos] - total) / (items.length - 1);
      let cur = first[pos];
      items.forEach((s) => { s[pos] = cur; cur += s[dim] + gap; });
      await ctx.sync();
    });
  }
  PS.distributeH = distribute(true);
  PS.distributeV = distribute(false);

  function gap(horizontal, delta) {
    return () => PS.run(async (ctx) => {
      const items = await selected(ctx, 2);
      const pos = horizontal ? "left" : "top";
      items.sort((a, b) => a[pos] - b[pos]);
      items.forEach((s, i) => { s[pos] = s[pos] + i * delta; });
      await ctx.sync();
    });
  }
  PS.gapHInc = gap(true, 0.1 * CM);
  PS.gapHDec = gap(true, -0.1 * CM);
  PS.gapVInc = gap(false, 0.1 * CM);
  PS.gapVDec = gap(false, -0.1 * CM);

  // ---------------------------------------------------------------- Posição
  function stack(dir) {
    return () => PS.run(async (ctx) => {
      const items = await selected(ctx, 2);
      if (dir === "left") {
        items.sort((a, b) => a.left - b.left);
        for (let i = 1; i < items.length; i++) items[i].left = items[i - 1].left + items[i - 1].width;
      } else if (dir === "right") {
        items.sort((a, b) => (b.left + b.width) - (a.left + a.width));
        for (let i = 1; i < items.length; i++) items[i].left = items[i - 1].left - items[i].width;
      } else if (dir === "top") {
        items.sort((a, b) => a.top - b.top);
        for (let i = 1; i < items.length; i++) items[i].top = items[i - 1].top + items[i - 1].height;
      } else {
        items.sort((a, b) => (b.top + b.height) - (a.top + a.height));
        for (let i = 1; i < items.length; i++) items[i].top = items[i - 1].top - items[i].height;
      }
      await ctx.sync();
    });
  }
  PS.stackLeft = stack("left");
  PS.stackRight = stack("right");
  PS.stackTop = stack("top");
  PS.stackBottom = stack("bottom");

  function swap(mode) {
    return () => PS.run(async (ctx) => {
      const items = await selected(ctx, 2);
      if (items.length !== 2) fail("Selecione exatamente 2 formas.");
      const [a, b] = items;
      const A = { l: a.left, t: a.top, w: a.width, h: a.height }, B = { l: b.left, t: b.top, w: b.width, h: b.height };
      if (mode === "center") {
        a.left = B.l + B.w / 2 - A.w / 2; a.top = B.t + B.h / 2 - A.h / 2;
        b.left = A.l + A.w / 2 - B.w / 2; b.top = A.t + A.h / 2 - B.h / 2;
      } else if (mode === "right") {
        a.left = B.l + B.w - A.w; a.top = B.t;
        b.left = A.l + A.w - B.w; b.top = A.t;
      } else {
        a.left = B.l; a.top = B.t; b.left = A.l; b.top = A.t;
      }
      await ctx.sync();
    });
  }
  PS.swap = swap("topleft");
  PS.swapCenter = swap("center");
  PS.swapRight = swap("right");

  function swapText(withFormat) {
    return () => PS.run(async (ctx) => {
      const items = await selected(ctx, 2);
      if (items.length !== 2) fail("Selecione exatamente 2 formas com texto.");
      const t = await withText(ctx, items);
      if (t.length !== 2) fail("As 2 formas precisam ter texto.");
      const fonts = t.map((s) => { const f = s.textFrame.textRange.font; f.load("name,size,color,bold,italic,underline"); return f; });
      await ctx.sync();
      const texts = t.map((s) => s.textFrame.textRange.text);
      const fmt = fonts.map((f) => ({ name: f.name, size: f.size, color: f.color, bold: f.bold, italic: f.italic, underline: f.underline }));
      t[0].textFrame.textRange.text = texts[1];
      t[1].textFrame.textRange.text = texts[0];
      if (withFormat) {
        [[0, 1], [1, 0]].forEach(([dst, src]) => {
          const f = t[dst].textFrame.textRange.font, s = fmt[src];
          Object.keys(s).forEach((k) => { if (s[k] !== null && s[k] !== undefined) f[k] = s[k]; });
        });
      }
      await ctx.sync();
    });
  }
  PS.swapText = swapText(false);
  PS.swapFormattedText = swapText(true);

  function mirror(horizontal) {
    return () => PS.run(async (ctx) => {
      const items = await selected(ctx, 1);
      let axis;
      if (items.length === 1) { const ss = await slideSize(ctx); axis = horizontal ? ss.w / 2 : ss.h / 2; }
      else { const b = bbox(items); axis = horizontal ? b.cx : b.cy; }
      items.forEach((s) => {
        if (horizontal) s.left = 2 * axis - s.left - s.width;
        else s.top = 2 * axis - s.top - s.height;
      });
      await ctx.sync();
    });
  }
  PS.mirrorH = mirror(true);
  PS.mirrorV = mirror(false);

  // ---------------------------------------------------------------- Tamanho
  // Referência = SEGUNDA forma selecionada (com 3 ou mais, a última) — igual ao Windows 1.0.0.20
  function same(w, h) {
    return () => PS.run(async (ctx) => {
      const items = await selected(ctx, 2);
      const ref = items[items.length - 1];
      items.forEach((s) => { if (w) s.width = ref.width; if (h) s.height = ref.height; });
      await ctx.sync();
    });
  }
  PS.sameWidth = same(true, false);
  PS.sameHeight = same(false, true);
  PS.sameSize = same(true, true);

  function nudgeSize(dim, delta) {
    return () => PS.run(async (ctx) => {
      const items = await selected(ctx, 1);
      items.forEach((s) => { s[dim] = Math.max(1, s[dim] + delta); });
      await ctx.sync();
    });
  }
  PS.widthInc = nudgeSize("width", 2);
  PS.widthDec = nudgeSize("width", -2);
  PS.heightInc = nudgeSize("height", 2);
  PS.heightDec = nudgeSize("height", -2);

  PS.getSizeCm = () => PS.run(async (ctx) => {
    const items = await selected(ctx, 1);
    return { w: items[0].width / CM, h: items[0].height / CM, n: items.length };
  });
  PS.setSizeCm = (wCm, hCm, keepRatio) => PS.run(async (ctx) => {
    const items = await selected(ctx, 1);
    items.forEach((s) => {
      const r = s.height / s.width;
      if (wCm > 0) { s.width = wCm * CM; if (keepRatio && !(hCm > 0)) s.height = s.width * r; }
      if (hCm > 0) { s.height = hCm * CM; if (keepRatio && !(wCm > 0)) s.width = s.height / r; }
    });
    await ctx.sync();
  });

  // ---------------------------------------------------------------- Marca (cores)
  PS.applyColor = (target, hex) => PS.run(async (ctx) => {
    const items = await selected(ctx, 1);
    if (target === "font") {
      const sel = await selectedTextRange(ctx);
      if (sel) { sel.font.color = hex; await ctx.sync(); return; }
      const t = await withText(ctx, items);
      t.forEach((s) => { s.textFrame.textRange.font.color = hex; });
    } else {
      items.forEach((s) => {
        if (target === "fill") { if (s.type !== "Line") s.fill.setSolidColor(hex); }
        else { s.lineFormat.visible = true; s.lineFormat.color = hex; }
      });
    }
    await ctx.sync();
  });

  async function selectedTextRange(ctx) {
    if (!PS.supports("1.5")) return null;
    const r = ctx.presentation.getSelectedTextRangeOrNullObject();
    r.load("text,length");
    await ctx.sync();
    if (r.isNullObject || !r.length) return null;
    return r;
  }

  PS.replaceColor = (fromHex, toHex, scope) => PS.run(async (ctx) => {
    const norm = (c) => (c || "").toString().toUpperCase();
    const from = norm(fromHex), to = toHex;
    const slides = scope === "selected" ? await targetSlides(ctx) : await allSlides(ctx);
    let n = 0;
    for (const sl of slides) {
      const shapes = await shapesOf(ctx, sl, "id,type");
      const fills = [], lines = [];
      shapes.forEach((s) => {
        if (s.type !== "Line" && s.type !== "Group") { s.fill.load("type,foregroundColor"); fills.push(s); }
        if (s.type !== "Group") { s.lineFormat.load("visible,color"); lines.push(s); }
      });
      try { await ctx.sync(); } catch (e) { continue; }
      fills.forEach((s) => { if (s.fill.type === "Solid" && norm(s.fill.foregroundColor) === from) { s.fill.setSolidColor(to); n++; } });
      lines.forEach((s) => { if (s.lineFormat.visible && norm(s.lineFormat.color) === from) { s.lineFormat.color = to; n++; } });
      const t = await withText(ctx, shapes);
      t.forEach((s) => s.textFrame.textRange.font.load("color"));
      await ctx.sync();
      t.forEach((s) => { if (norm(s.textFrame.textRange.font.color) === from) { s.textFrame.textRange.font.color = to; n++; } });
      await ctx.sync();
    }
    PS.notify(n + " troca(s) de cor feita(s).");
  });

  PS.stageTable = () => PS.run(async (ctx) => {
    need("1.8");
    const slide = await currentSlide(ctx);
    const items = await (async () => { try { return await selected(ctx, 1); } catch (e) { return []; } })();
    let tableShape = items.find((s) => s.type === "Table");
    const ss = await slideSize(ctx);
    if (!tableShape) {
      tableShape = slide.shapes.addTable(4, 3, {
        left: GRID.marginX, top: GRID.titleTop + GRID.titleH + 0.5 * CM, width: ss.w - 2 * GRID.marginX,
        values: [["Coluna 1", "Coluna 2", "Coluna 3"], ["", "", ""], ["", "", ""], ["", "", ""]]
      });
      await ctx.sync();
    }
    const table = tableShape.getTable();
    table.load("rowCount,columnCount");
    await ctx.sync();
    for (let r = 0; r < table.rowCount; r++) {
      for (let c = 0; c < table.columnCount; c++) {
        const cell = table.getCellOrNullObject(r, c);
        try {
          cell.font.name = FONT; cell.font.size = r === 0 ? 11 : 10;
          cell.font.bold = r === 0; cell.font.color = r === 0 ? "#FFFFFF" : "#000000";
          if (PS.supports("1.9")) cell.fill.setSolidColor(r === 0 ? "#6D23F8" : (r % 2 ? "#FFFFFF" : "#F6EEFF"));
        } catch (e) { /* formatação de célula: 1.9 */ }
      }
    }
    await ctx.sync();
  });

  // Agenda: o Office.js não expõe seções; usa os textos dos trackers (ou os títulos) dos slides
  PS.agenda = () => PS.run(async (ctx) => {
    need("1.8");
    const slides = await allSlides(ctx);
    const items = [];
    for (const sl of slides) {
      const shapes = await shapesOf(ctx, sl, "id,name,type");
      const tr = shapes.find((s) => s.name === "PS_Tracker");
      if (tr) {
        tr.textFrame.textRange.load("text"); await ctx.sync();
        const t = tr.textFrame.textRange.text.trim();
        if (t && items.indexOf(t) < 0) items.push(t);
      }
    }
    if (!items.length) fail("Não encontrei trackers. Use o botão Tracker nos slides de abertura de cada parte (o Mac não tem acesso às seções).");
    const cur = await currentSlide(ctx);
    cur.load("index"); cur.layout.load("id"); cur.slideMaster.load("id");
    await ctx.sync();
    ctx.presentation.slides.add({ layoutId: cur.layout.id, slideMasterId: cur.slideMaster.id, index: cur.index + 1 });
    await ctx.sync();
    const all = await allSlides(ctx);
    const ns = all[cur.index + 1];
    const ss = await slideSize(ctx);
    textBox(ns, "PS_ActionTitle", "Agenda", GRID.marginX, GRID.titleTop, ss.w - 2 * GRID.marginX, GRID.titleH, SIZE.title, true, "#000000");
    const body = textBox(ns, "PS_Agenda", items.map((t, i) => (i + 1) + ".  " + t).join("\n"),
      GRID.marginX, GRID.titleTop + GRID.titleH + 0.8 * CM, ss.w - 2 * GRID.marginX, ss.h * 0.6, 18, false, "#19003C");
    tag(body);
    await ctx.sync();
  });

  // ---------------------------------------------------------------- Elementos do slide
  async function titleShape(ctx, slide, create) {
    const shapes = await shapesOf(ctx, slide, "id,name,type");
    let t = shapes.find((s) => s.name === "PS_ActionTitle") || null;
    if (!t && PS.supports("1.8")) {
      const ph = shapes.filter((s) => s.type === "Placeholder");
      ph.forEach((s) => s.placeholderFormat.load("type"));
      await ctx.sync();
      t = ph.find((s) => s.placeholderFormat.type === "Title" || s.placeholderFormat.type === "CenterTitle") || null;
    }
    if (!t && create) {
      t = slide.shapes.addTextBox("Título de ação: a mensagem principal do slide em uma frase", { left: 0, top: 0, width: 100, height: 40 });
      t.name = "PS_ActionTitle";
      tag(t);
      await ctx.sync();
    }
    return t;
  }

  async function styleTitle(ctx, t) {
    const ss = await slideSize(ctx);
    t.left = GRID.marginX; t.top = GRID.titleTop; t.width = ss.w - 2 * GRID.marginX; t.height = GRID.titleH;
    const tf = t.textFrame;
    tf.autoSizeSetting = "AutoSizeNone"; tf.wordWrap = true; tf.verticalAlignment = "Top";
    tf.leftMargin = 0; tf.rightMargin = 0; tf.topMargin = 0; tf.bottomMargin = 0;
    tf.textRange.paragraphFormat.horizontalAlignment = "Left";
    const f = tf.textRange.font; f.name = FONT; f.size = SIZE.title; f.bold = true; f.color = "#000000";
  }

  PS.actionTitle = () => PS.run(async (ctx) => {
    for (const sl of await targetSlides(ctx)) {
      const t = await titleShape(ctx, sl, true);
      await styleTitle(ctx, t);
    }
    await ctx.sync();
  });

  PS.reapplyTitles = () => PS.run(async (ctx) => {
    let n = 0;
    for (const sl of await allSlides(ctx)) {
      const t = await titleShape(ctx, sl, false);
      if (t) { await styleTitle(ctx, t); n++; }
    }
    await ctx.sync();
    PS.notify("Título padronizado em " + n + " slide(s).");
  });

  PS.tracker = () => PS.run(async (ctx) => {
    const ss = await slideSize(ctx);
    for (const sl of await targetSlides(ctx)) {
      let sh = await findByName(ctx, sl, "PS_Tracker");
      if (!sh) { sh = textBox(sl, "PS_Tracker", "Seção do documento", 0, 0, 100, 14, SIZE.tracker, false, "#6D23F8"); tag(sh); }
      sh.left = GRID.marginX; sh.top = GRID.trackerTop; sh.width = ss.w - 2 * GRID.marginX;
      const f = sh.textFrame.textRange.font; f.name = FONT; f.size = SIZE.tracker; f.color = "#6D23F8";
      if (PS.supports("1.8")) f.allCaps = true;
    }
    await ctx.sync();
  });

  // Sem seções no Office.js: copia o texto do tracker do slide atual para os slides seguintes até o próximo tracker
  PS.syncTrackers = () => PS.run(async (ctx) => {
    const slides = await allSlides(ctx);
    let current = null, n = 0;
    for (const sl of slides) {
      const sh = await findByName(ctx, sl, "PS_Tracker");
      if (!sh) continue;
      sh.textFrame.textRange.load("text"); await ctx.sync();
      const t = sh.textFrame.textRange.text;
      if (t && t.trim() && t !== "Seção do documento") current = t;
      else if (current) { sh.textFrame.textRange.text = current; n++; }
    }
    await ctx.sync();
    PS.notify(n + " tracker(s) atualizado(s) com o texto do tracker anterior.");
  });

  PS.source = () => PS.run(async (ctx) => {
    const ss = await slideSize(ctx);
    for (const sl of await targetSlides(ctx)) {
      let sh = await findByName(ctx, sl, "PS_Source");
      if (!sh) { sh = textBox(sl, "PS_Source", "Fonte: ", 0, 0, 100, 14, SIZE.source, false, "#48454E"); tag(sh); }
      sh.textFrame.autoSizeSetting = "AutoSizeShapeToFitText";
      sh.textFrame.verticalAlignment = "Bottom";
      sh.left = GRID.marginX; sh.width = ss.w - 2 * GRID.marginX;
      sh.load("height"); await ctx.sync();
      sh.top = ss.h - GRID.bottom - sh.height;
    }
    await ctx.sync();
  });

  PS.unit = () => PS.run(async (ctx) => {
    const sl = await currentSlide(ctx);
    const ss = await slideSize(ctx);
    let ref = null;
    try { ref = (await selected(ctx, 1))[0]; } catch (e) { ref = null; }
    const gap = 0.15 * CM;
    const sh = textBox(sl, "PS_Unit_" + Date.now(), "R$ milhões", 0, 0, 120, 14, SIZE.source, false, "#7A757F");
    tag(sh);
    sh.textFrame.autoSizeSetting = "AutoSizeShapeToFitText";
    sh.load("height"); await ctx.sync();
    if (ref) { sh.left = ref.left; sh.width = ref.width; sh.top = ref.top - sh.height - gap; }
    else { sh.left = GRID.marginX; sh.width = ss.w / 3; sh.top = GRID.titleTop + GRID.titleH + gap; }
    await ctx.sync();
    try { sl.setSelectedShapes([sh.id]); await ctx.sync(); } catch (e) { /* ok */ }
  });

  PS.sticky = () => PS.run(async (ctx) => {
    const sl = await currentSlide(ctx);
    const ss = await slideSize(ctx);
    const w = 5.5 * CM, h = 2.5 * CM;
    const sh = sl.shapes.addGeometricShape("RoundRectangle", { left: ss.w - GRID.marginX - w, top: GRID.titleTop + GRID.titleH + 0.3 * CM, width: w, height: h });
    sh.name = "PS_StickyNote_" + Date.now(); tag(sh);
    sh.fill.setSolidColor("#EADDFF"); sh.lineFormat.visible = false;
    const tf = sh.textFrame;
    tf.wordWrap = true; tf.autoSizeSetting = "AutoSizeNone"; tf.verticalAlignment = "Top";
    tf.leftMargin = 0.25 * CM; tf.rightMargin = 0.25 * CM; tf.topMargin = 0.2 * CM; tf.bottomMargin = 0.2 * CM;
    tf.textRange.text = "Nota: ";
    tf.textRange.paragraphFormat.horizontalAlignment = "Left";
    const f = tf.textRange.font; f.name = FONT; f.size = 10; f.bold = false; f.color = "#380094";
    await ctx.sync();
    if (PS.supports("1.10")) { try { sh.adjustments.set(0, 0.08); await ctx.sync(); } catch (e) { /* ok */ } }
  });

  function stamp(text) {
    return () => PS.run(async (ctx) => {
      const ss = await slideSize(ctx);
      const w = 3.8 * CM, h = 0.7 * CM;
      for (const sl of await targetSlides(ctx)) {
        const old = await findByName(ctx, sl, "PS_Stamp");
        if (old) old.delete();
        const sh = sl.shapes.addGeometricShape("RoundRectangle", { left: ss.w - GRID.marginX - w, top: GRID.trackerTop - 0.1 * CM, width: w, height: h });
        sh.name = "PS_Stamp"; tag(sh);
        sh.fill.setSolidColor("#FFFFFF");
        sh.lineFormat.visible = true; sh.lineFormat.color = "#6D23F8"; sh.lineFormat.weight = 1;
        const tf = sh.textFrame;
        tf.wordWrap = false; tf.leftMargin = 0; tf.rightMargin = 0; tf.topMargin = 0; tf.bottomMargin = 0;
        tf.verticalAlignment = "Middle";
        tf.textRange.text = text;
        tf.textRange.paragraphFormat.horizontalAlignment = "Center";
        const f = tf.textRange.font; f.name = FONT; f.size = 9; f.bold = true; f.color = "#6D23F8";
        await ctx.sync();
        if (PS.supports("1.10")) { try { sh.adjustments.set(0, 0.5); await ctx.sync(); } catch (e) { /* ok */ } }
      }
    });
  }
  PS.stampDraft = stamp("RASCUNHO");
  PS.stampConfidential = stamp("CONFIDENCIAL");
  PS.stampPreliminary = stamp("PRELIMINAR");
  PS.stampDiscussion = stamp("PARA DISCUSSÃO");

  // Mini Slide: imagem do slide N preenchendo um retângulo (o Office.js estável não insere imagem solta)
  PS.miniSlide = (slideNumber) => PS.run(async (ctx) => {
    need("1.8");
    const slides = await allSlides(ctx);
    const src = slides[slideNumber - 1];
    if (!src) fail("Não existe o slide " + slideNumber + ".");
    const img = src.getImageAsBase64({ width: 960 });
    const sl = await currentSlide(ctx);
    await ctx.sync();
    const ss = await slideSize(ctx);
    const w = ss.w / 4, h = w * ss.h / ss.w;
    const sh = sl.shapes.addGeometricShape("Rectangle", { left: ss.w - GRID.marginX - w, top: ss.h - GRID.bottom - h - 0.8 * CM, width: w, height: h });
    sh.name = "PS_MiniSlide_" + slideNumber; tag(sh);
    sh.fill.setImage(img.value);
    sh.lineFormat.visible = true; sh.lineFormat.color = "#CAC4D0"; sh.lineFormat.weight = 0.75;
    await ctx.sync();
  });

  // ---------------------------------------------------------------- Pincel de formatação (guarda no navegador do add-in)
  const FP_KEY = "PS_FORMAT_PAINTER";
  function copyFormat(withShape, withText) {
    return () => PS.run(async (ctx) => {
      const s = (await selected(ctx, 1, "id,name,type"))[0];
      const data = {};
      if (withShape) {
        if (s.type !== "Line") s.fill.load("type,foregroundColor,transparency");
        s.lineFormat.load("visible,color,weight,dashStyle");
        await ctx.sync();
        if (s.type !== "Line") data.fill = { type: s.fill.type, color: s.fill.foregroundColor, transparency: s.fill.transparency };
        data.line = { visible: s.lineFormat.visible, color: s.lineFormat.color, weight: s.lineFormat.weight, dashStyle: s.lineFormat.dashStyle };
      }
      if (withText) {
        const t = await withText(ctx, [s]);
        if (t.length) {
          const tf = s.textFrame;
          tf.load("autoSizeSetting,wordWrap,verticalAlignment,leftMargin,rightMargin,topMargin,bottomMargin");
          tf.textRange.font.load("name,size,color,bold,italic,underline");
          tf.textRange.paragraphFormat.load("horizontalAlignment");
          await ctx.sync();
          const f = tf.textRange.font;
          data.text = {
            font: { name: f.name, size: f.size, color: f.color, bold: f.bold, italic: f.italic, underline: f.underline },
            align: tf.textRange.paragraphFormat.horizontalAlignment,
            frame: { autoSizeSetting: tf.autoSizeSetting, wordWrap: tf.wordWrap, verticalAlignment: tf.verticalAlignment,
              leftMargin: tf.leftMargin, rightMargin: tf.rightMargin, topMargin: tf.topMargin, bottomMargin: tf.bottomMargin }
          };
        }
      }
      try { localStorage.setItem(FP_KEY, JSON.stringify(data)); } catch (e) { fail("Não consegui guardar o formato."); }
      PS.notify("Formato copiado. Selecione as formas e clique em Paste Format.");
    });
  }
  PS.copyFormat = copyFormat(true, true);
  PS.copyShapeFormat = copyFormat(true, false);
  PS.copyTextFormat = copyFormat(false, true);

  PS.pasteFormat = () => PS.run(async (ctx) => {
    let data = null;
    try { data = JSON.parse(localStorage.getItem(FP_KEY) || "null"); } catch (e) { data = null; }
    if (!data) fail("Copie um formato primeiro (Copy Format).");
    const items = await selected(ctx, 1);
    const clean = (o) => { const r = {}; Object.keys(o).forEach((k) => { if (o[k] !== null && o[k] !== undefined && o[k] !== "Mixed") r[k] = o[k]; }); return r; };
    items.forEach((s) => {
      if (data.fill && s.type !== "Line") {
        if (data.fill.type === "NoFill") s.fill.clear();
        else if (data.fill.color) { s.fill.setSolidColor(data.fill.color); if (data.fill.transparency !== null) s.fill.transparency = data.fill.transparency; }
      }
      if (data.line) {
        s.lineFormat.visible = !!data.line.visible;
        if (data.line.visible) Object.assign(s.lineFormat, clean({ color: data.line.color, weight: data.line.weight, dashStyle: data.line.dashStyle }));
      }
    });
    await ctx.sync();
    if (data.text) {
      const t = await withText(ctx, items);
      t.forEach((s) => {
        Object.assign(s.textFrame.textRange.font, clean(data.text.font));
        if (data.text.align && data.text.align !== "Mixed") s.textFrame.textRange.paragraphFormat.horizontalAlignment = data.text.align;
        Object.assign(s.textFrame, clean(data.text.frame));
      });
      await ctx.sync();
    }
  });

  // ---------------------------------------------------------------- Estilo
  PS.zoomFormat = () => PS.run(async (ctx) => {
    const items = await selected(ctx, 1);
    const ss = await slideSize(ctx);
    const h = 0.5 * CM, w = h * ss.w / ss.h;
    items.forEach((s) => {
      const cx = s.left + s.width / 2, cy = s.top + s.height / 2;
      s.width = w; s.height = h; s.left = cx - w / 2; s.top = cy - h / 2;
      s.lineFormat.visible = true; s.lineFormat.color = "#D0BCFF"; s.lineFormat.weight = 0.75;
    });
    await ctx.sync();
  });

  PS.legendDefault = () => PS.run(async (ctx) => {
    const sl = await currentSlide(ctx);
    const sh = sl.shapes.addGeometricShape("RoundRectangle", { left: 1 * CM, top: 0, width: 0.3 * CM, height: 0.4 * CM });
    sh.name = "PS_Legend_" + Date.now(); tag(sh);
    sh.lineFormat.visible = false; sh.fill.setSolidColor("#BD91FF");
    const tf = sh.textFrame;
    tf.textRange.text = "LoremIpsum"; tf.wordWrap = false; tf.leftMargin = 0.9 * CM;
    tf.textRange.paragraphFormat.horizontalAlignment = "Left";
    const f = tf.textRange.font; f.size = 8; f.color = "#000000"; f.name = FONT;
    await ctx.sync();
  });

  PS.internalMargin = () => PS.run(async (ctx) => {
    const items = await withText(ctx, await selected(ctx, 1));
    if (!items.length) fail("A forma selecionada não tem texto.");
    const tf0 = items[0].textFrame; tf0.load("leftMargin,rightMargin,topMargin,bottomMargin");
    await ctx.sync();
    const has = tf0.leftMargin > 0 || tf0.rightMargin > 0 || tf0.topMargin > 0 || tf0.bottomMargin > 0;
    const m = has ? 0 : 0.5 * CM;
    items.forEach((s) => { const tf = s.textFrame; tf.leftMargin = m; tf.rightMargin = m; tf.topMargin = m; tf.bottomMargin = m; });
    await ctx.sync();
  });

  PS.removeOutline = () => PS.run(async (ctx) => {
    const items = await selected(ctx, 1);
    items.forEach((s) => { if (s.type !== "Line") s.lineFormat.visible = false; });
    await ctx.sync();
  });

  const RECT_NAME = /^(rectangle|retângulo|retangulo|rectángulo|textbox|text box|caixa ?de ?texto|cuadro ?de ?texto)\b/i;
  const ROUND_NAME = /(rounded|arredondado|redondeado|round)/i;
  const CHEVRON_NAME = /(chevron|divisa|pentagon|pentágono|pentagono|seta: pentágono|arrow: pentagon|home ?plate)/i;

  // Cantos arredondados em QUALQUER retângulo. Retângulos comuns são recriados como retângulo arredondado
  // (o Office.js não troca o tipo de forma); placeholders ficam de fora. Valor 0–100 (100 = máximo).
  PS.roundCorners = (pct) => PS.run(async (ctx) => {
    need("1.10");
    const ratio = Math.max(0, Math.min(100, pct)) / 200; // 0..0,5 (mesma escala do Windows)
    const items = await selected(ctx, 1);
    items.forEach((s) => s.adjustments.load("count"));
    await ctx.sync();
    let done = 0, skipped = 0;
    const sl = await currentSlide(ctx);
    for (const s of items) {
      const isRound = s.adjustments.count >= 1 && ROUND_NAME.test(s.name);
      if (isRound) { s.adjustments.set(0, ratio); done++; continue; }
      const isRect = (s.type === "TextBox") || (s.type === "GeometricShape" && s.adjustments.count === 0 && RECT_NAME.test(s.name));
      if (!isRect) { skipped++; continue; }
      await replaceWithRoundRect(ctx, sl, s, ratio);
      done++;
    }
    await ctx.sync();
    if (!done) PS.notify("Nenhuma forma selecionada é retângulo.");
    else if (skipped) PS.notify(skipped + " forma(s) não são retângulos e foram ignoradas.");
  });

  async function replaceWithRoundRect(ctx, slide, s, ratio) {
    s.load("id,name,left,top,width,height,type,zOrderPosition");
    const isText = s.type !== "Line";
    s.fill.load("type,foregroundColor,transparency");
    s.lineFormat.load("visible,color,weight,dashStyle");
    let hasText = false;
    try {
      const tf = s.textFrame;
      tf.load("autoSizeSetting,wordWrap,verticalAlignment,leftMargin,rightMargin,topMargin,bottomMargin,hasText");
      tf.textRange.load("text");
      tf.textRange.font.load("name,size,color,bold,italic,underline");
      tf.textRange.paragraphFormat.load("horizontalAlignment");
      await ctx.sync();
      hasText = isText && tf.hasText;
    } catch (e) { await ctx.sync(); }
    let rot = 0;
    if (PS.supports("1.10")) { try { s.load("rotation"); await ctx.sync(); rot = s.rotation; } catch (e) { rot = 0; } }
    const n = slide.shapes.addGeometricShape("RoundRectangle", { left: s.left, top: s.top, width: s.width, height: s.height });
    if (s.fill.type === "Solid" && s.fill.foregroundColor) { n.fill.setSolidColor(s.fill.foregroundColor); n.fill.transparency = s.fill.transparency || 0; }
    else if (s.fill.type === "NoFill") n.fill.clear();
    n.lineFormat.visible = !!s.lineFormat.visible;
    if (s.lineFormat.visible) { n.lineFormat.color = s.lineFormat.color; n.lineFormat.weight = s.lineFormat.weight; if (s.lineFormat.dashStyle) n.lineFormat.dashStyle = s.lineFormat.dashStyle; }
    if (hasText) {
      const tf = s.textFrame, ntf = n.textFrame;
      ntf.textRange.text = tf.textRange.text;
      ["autoSizeSetting", "wordWrap", "verticalAlignment", "leftMargin", "rightMargin", "topMargin", "bottomMargin"].forEach((k) => { if (tf[k] !== null && tf[k] !== "Mixed") ntf[k] = tf[k]; });
      const f = tf.textRange.font, nf = ntf.textRange.font;
      ["name", "size", "color", "bold", "italic", "underline"].forEach((k) => { if (f[k] !== null && f[k] !== undefined) nf[k] = f[k]; });
      const al = tf.textRange.paragraphFormat.horizontalAlignment;
      if (al && al !== "Mixed") ntf.textRange.paragraphFormat.horizontalAlignment = al;
    } else {
      try { n.textFrame.textRange.text = ""; } catch (e) { /* ok */ }
    }
    if (rot) n.rotation = rot;
    const oldName = s.name, oldZ = s.zOrderPosition;
    await ctx.sync();
    n.adjustments.set(0, ratio);
    s.delete();
    await ctx.sync();
    n.name = oldName;
    if (PS.supports("1.8")) {
      n.load("zOrderPosition"); await ctx.sync();
      for (let i = n.zOrderPosition; i > oldZ; i--) n.setZOrder("SendBackward");
    }
    await ctx.sync();
  }

  PS.chevronAngle = (pct) => PS.run(async (ctx) => {
    need("1.10");
    const items = await selected(ctx, 1);
    items.forEach((s) => s.adjustments.load("count"));
    await ctx.sync();
    let skipped = 0;
    items.forEach((s) => {
      if (s.adjustments.count >= 1 && CHEVRON_NAME.test(s.name)) s.adjustments.set(0, pct / 100);
      else skipped++;
    });
    await ctx.sync();
    if (skipped) PS.notify(skipped + " forma(s) não são chevron/pentágono e foram ignoradas.");
  });

  // ---------------------------------------------------------------- Texto
  PS.mergeText = () => PS.run(async (ctx) => {
    const items = await withText(ctx, await selected(ctx, 2));
    if (items.length < 2) fail("Selecione pelo menos 2 formas com texto.");
    const first = items[0];
    const merged = items.map((s) => s.textFrame.textRange.text).filter((t) => t && t.length).join("\n");
    first.textFrame.textRange.text = merged;
    items.slice(1).forEach((s) => s.delete());
    await ctx.sync();
  });

  PS.linesToShapes = () => PS.run(async (ctx) => {
    const sl = await currentSlide(ctx);
    const items = await withText(ctx, await selected(ctx, 1));
    for (const s of items) {
      const text = s.textFrame.textRange.text.replace(/\r\n?/g, "\n");
      const paras = text.split("\n").filter((p) => p.trim().length);
      if (paras.length < 2) continue;
      s.textFrame.textRange.font.load("name,size,color,bold,italic");
      await ctx.sync();
      const f = s.textFrame.textRange.font;
      const h = s.height / paras.length;
      paras.forEach((p, i) => {
        const n = sl.shapes.addTextBox(p, { left: s.left, top: s.top + i * h, width: s.width, height: h });
        const nf = n.textFrame.textRange.font;
        ["name", "size", "color", "bold", "italic"].forEach((k) => { if (f[k] !== null && f[k] !== undefined) nf[k] = f[k]; });
      });
      s.delete();
    }
    await ctx.sync();
  });

  PS.removeText = () => PS.run(async (ctx) => {
    const items = await withText(ctx, await selected(ctx, 1));
    items.forEach((s) => { s.textFrame.textRange.text = ""; });
    await ctx.sync();
  });

  PS.toggleWordWrap = () => PS.run(async (ctx) => {
    const items = await withText(ctx, await selected(ctx, 1));
    if (!items.length) return;
    items[0].textFrame.load("wordWrap"); await ctx.sync();
    const v = !items[0].textFrame.wordWrap;
    items.forEach((s) => { s.textFrame.wordWrap = v; });
    await ctx.sync();
  });

  function autofit(setting) {
    return () => PS.run(async (ctx) => {
      const items = await withText(ctx, await selected(ctx, 1));
      items.forEach((s) => { s.textFrame.autoSizeSetting = setting; });
      await ctx.sync();
    });
  }
  PS.autofitNone = autofit("AutoSizeNone");
  PS.autofitShape = autofit("AutoSizeShapeToFitText");
  PS.autofitText = autofit("AutoSizeTextToFitShape");

  // Maiúsculas/minúsculas trocando só os trechos que mudam (preserva negrito, cores etc.)
  const CASES = {
    upper: (t) => t.toLocaleUpperCase("pt-BR"),
    lower: (t) => t.toLocaleLowerCase("pt-BR"),
    title: (t) => t.toLocaleLowerCase("pt-BR").replace(/(^|[\s\-("'“‘\/])(\p{L})/gu, (m, a, b) => a + b.toLocaleUpperCase("pt-BR")),
    sentence: (t) => t.toLocaleLowerCase("pt-BR").replace(/(^\s*|[.!?\n]\s*)(\p{L})/gu, (m, a, b) => a + b.toLocaleUpperCase("pt-BR")),
    toggle: (t) => Array.from(t).map((c) => (c === c.toLocaleUpperCase("pt-BR") ? c.toLocaleLowerCase("pt-BR") : c.toLocaleUpperCase("pt-BR"))).join("")
  };
  function diffEdits(oldT, newT) {
    const edits = [];
    if (oldT.length !== newT.length) return [{ start: 0, len: oldT.length, text: newT }];
    let i = 0;
    while (i < oldT.length) {
      if (oldT[i] !== newT[i]) {
        let j = i;
        while (j < oldT.length && oldT[j] !== newT[j]) j++;
        edits.push({ start: i, len: j - i, text: newT.slice(i, j) });
        i = j;
      } else i++;
    }
    return edits;
  }
  function changeCase(kind) {
    return () => PS.run(async (ctx) => {
      const sel = await selectedTextRange(ctx);
      if (sel) { applyEdits(sel, diffEdits(sel.text, CASES[kind](sel.text))); await ctx.sync(); return; }
      const items = await withText(ctx, await selected(ctx, 1));
      items.forEach((s) => { const r = s.textFrame.textRange; applyEdits(r, diffEdits(r.text, CASES[kind](r.text))); });
      await ctx.sync();
    });
  }
  PS.caseUpper = changeCase("upper");
  PS.caseLower = changeCase("lower");
  PS.caseTitle = changeCase("title");
  PS.caseSentence = changeCase("sentence");
  PS.caseToggle = changeCase("toggle");

  function script(prop) {
    return () => PS.run(async (ctx) => {
      need("1.8");
      let range = await selectedTextRange(ctx);
      const ranges = [];
      if (range) ranges.push(range);
      else (await withText(ctx, await selected(ctx, 1))).forEach((s) => ranges.push(s.textFrame.textRange));
      ranges.forEach((r) => r.font.load(prop));
      await ctx.sync();
      ranges.forEach((r) => { r.font[prop] = !(r.font[prop] === true); });
      await ctx.sync();
    });
  }
  PS.superscript = script("superscript");
  PS.subscript = script("subscript");

  // ---------------------------------------------------------------- Selecionar semelhantes
  const SIMILAR = {
    type: { load: () => {}, key: (s) => s.type + "|" + s.name.replace(/\s*\d+$/, "") },
    fill: { load: (s) => s.fill.load("type,foregroundColor"), key: (s) => s.fill.type + ":" + s.fill.foregroundColor },
    fillTransparency: { load: (s) => s.fill.load("type,foregroundColor,transparency"), key: (s) => s.fill.type + ":" + s.fill.foregroundColor + ":" + s.fill.transparency },
    height: { load: () => {}, key: (s) => Math.round(s.height * 10) },
    width: { load: () => {}, key: (s) => Math.round(s.width * 10) },
    size: { load: () => {}, key: (s) => Math.round(s.width * 10) + "x" + Math.round(s.height * 10) },
    lineColor: { load: (s) => s.lineFormat.load("visible,color"), key: (s) => s.lineFormat.visible + ":" + s.lineFormat.color },
    dash: { load: (s) => s.lineFormat.load("visible,dashStyle"), key: (s) => s.lineFormat.visible + ":" + s.lineFormat.dashStyle },
    lineWeight: { load: (s) => s.lineFormat.load("visible,weight"), key: (s) => s.lineFormat.visible + ":" + s.lineFormat.weight },
    fontColor: { text: true, load: (s) => s.textFrame.textRange.font.load("color"), key: (s) => s.textFrame.textRange.font.color },
    fontSize: { text: true, load: (s) => s.textFrame.textRange.font.load("size"), key: (s) => s.textFrame.textRange.font.size },
    fontName: { text: true, load: (s) => s.textFrame.textRange.font.load("name"), key: (s) => s.textFrame.textRange.font.name },
    text: { text: true, load: () => {}, key: (s) => (s.textFrame.textRange.text || "").trim() },
    name: { load: () => {}, key: (s) => s.name.replace(/\s*\d+$/, "") },
    rotation: { v: "1.10", load: (s) => s.load("rotation"), key: (s) => Math.round(s.rotation) }
  };
  PS.selectSimilar = (crit) => PS.run(async (ctx) => {
    const c = SIMILAR[crit];
    if (c.v) need(c.v);
    const ref = (await selected(ctx, 1, "id,name,type,left,top,width,height"))[0];
    const sl = await currentSlide(ctx);
    let shapes = await shapesOf(ctx, sl, "id,name,type,left,top,width,height");
    if (c.text) shapes = await withText(ctx, shapes);
    else if (crit === "fill" || crit === "fillTransparency") shapes = shapes.filter((s) => s.type !== "Line" && s.type !== "Group");
    shapes.forEach((s) => c.load(s));
    await ctx.sync();
    const refShape = shapes.find((s) => s.id === ref.id);
    if (!refShape) fail("A forma selecionada não tem esse atributo.");
    const k = c.key(refShape);
    const ids = shapes.filter((s) => c.key(s) === k && k !== null && k !== undefined).map((s) => s.id);
    sl.setSelectedShapes(ids);
    await ctx.sync();
  });

  // ---------------------------------------------------------------- Formas e slides
  PS.straightenLines = () => PS.run(async (ctx) => {
    const items = await selected(ctx, 1);
    items.filter((s) => s.type === "Line").forEach((s) => {
      if (s.width >= s.height) { const y = s.top + s.height / 2; s.height = 0; s.top = y; }
      else { const x = s.left + s.width / 2; s.width = 0; s.left = x; }
    });
    await ctx.sync();
  });

  PS.harveyBall = (pct) => PS.run(async (ctx) => {
    const sl = await currentSlide(ctx);
    const d = 40, x = 100, y = 100;
    const circle = sl.shapes.addGeometricShape("Ellipse", { left: x, top: y, width: d, height: d });
    circle.fill.setSolidColor("#FFFFFF"); circle.lineFormat.weight = 0.5; circle.lineFormat.color = "#000080";
    circle.name = "PS_Harvey_Base"; tag(circle);
    const ids = [circle];
    if (pct >= 100) {
      const full = sl.shapes.addGeometricShape("Ellipse", { left: x, top: y, width: d, height: d });
      full.fill.setSolidColor("#000080"); full.lineFormat.visible = false; ids.push(full);
    } else if (pct > 0) {
      need("1.10");
      const pie = sl.shapes.addGeometricShape("Pie", { left: x, top: y, width: d, height: d });
      pie.fill.setSolidColor("#000080"); pie.lineFormat.visible = false;
      pie.rotation = 270;
      await ctx.sync();
      pie.adjustments.set(0, 0);
      pie.adjustments.set(1, pct * 3.6);
      ids.push(pie);
    }
    await ctx.sync();
    if (ids.length > 1 && PS.supports("1.8")) {
      ids.forEach((s) => s.load("id")); await ctx.sync();
      const g = sl.shapes.addGroup(ids.map((s) => s.id));
      g.name = "PS_HarveyBall_" + pct; await ctx.sync();
    }
  });

  PS.exportSelectedSlides = () => PS.run(async (ctx) => {
    need("1.10");
    const ss = ctx.presentation.getSelectedSlides();
    const r = ss.exportAsBase64Presentation();
    await ctx.sync();
    return r.value;
  });

  // ---------------------------------------------------------------- Limpeza
  PS.deleteEmptyPlaceholders = () => PS.run(async (ctx) => {
    let n = 0;
    for (const sl of await targetSlides(ctx)) {
      const shapes = (await shapesOf(ctx, sl, "id,type")).filter((s) => s.type === "Placeholder");
      const t = await withText(ctx, shapes);
      t.forEach((s) => { if (!s.textFrame.textRange.text.trim()) { s.delete(); n++; } });
    }
    await ctx.sync();
    PS.notify(n + " placeholder(s) vazio(s) apagado(s).");
  });

  async function eachText(ctx, fn) {
    let n = 0;
    for (const sl of await allSlides(ctx)) {
      const t = await withText(ctx, await shapesOf(ctx, sl, "id,name,type,left,top,width,height"));
      for (const s of t) n += (await fn(s, sl)) || 0;
      await ctx.sync();
    }
    return n;
  }

  PS.removeDoubleSpaces = () => PS.run(async (ctx) => {
    const n = await eachText(ctx, (s) => {
      const r = s.textFrame.textRange, t = r.text, edits = [];
      const re = / {2,}/g; let m;
      while ((m = re.exec(t))) edits.push({ start: m.index + 1, len: m[0].length - 1, text: "" });
      applyEdits(r, edits);
      return edits.length;
    });
    PS.notify(n + " espaço(s) duplo(s) corrigido(s).");
  });

  const DOUBLE_WORD = /(^|[^\p{L}\d])(\p{L}{2,})(\s+)\2(?![\p{L}\d])/giu;
  PS.fixDoubleWords = () => PS.run(async (ctx) => {
    const n = await eachText(ctx, (s) => {
      const r = s.textFrame.textRange, t = r.text, edits = [];
      let m;
      DOUBLE_WORD.lastIndex = 0;
      while ((m = DOUBLE_WORD.exec(t))) {
        if (m[2].toLowerCase() !== t.substr(m.index + m[1].length + m[2].length + m[3].length, m[2].length).toLowerCase()) continue;
        edits.push({ start: m.index + m[1].length + m[2].length, len: m[3].length + m[2].length, text: "" });
      }
      applyEdits(r, edits);
      return edits.length;
    });
    PS.notify(n + " palavra(s) repetida(s) corrigida(s).");
  });

  PS.deleteFileInfo = () => PS.run(async (ctx) => {
    need("1.7");
    const p = ctx.presentation.properties;
    ["author", "category", "comments", "company", "keywords", "manager", "subject", "title"].forEach((k) => { p[k] = ""; });
    await ctx.sync();
    PS.notify("Propriedades do arquivo limpas (autor, título, assunto, empresa...).");
  });

  PS.removeReviewMarks = () => PS.run(async (ctx) => {
    let n = 0;
    for (const sl of await allSlides(ctx)) {
      (await shapesOf(ctx, sl, "id,name")).forEach((s) => {
        if (/^PS_(StickyNote|Stamp)/.test(s.name)) { s.delete(); n++; }
      });
    }
    await ctx.sync();
    PS.notify(n + " nota(s)/carimbo(s) removido(s).");
  });

  PS.removeOffSlide = () => PS.run(async (ctx) => {
    const ss = await slideSize(ctx);
    let n = 0;
    for (const sl of await allSlides(ctx)) {
      (await shapesOf(ctx, sl)).forEach((s) => {
        if (s.left >= ss.w || s.top >= ss.h || s.left + s.width <= 0 || s.top + s.height <= 0) { s.delete(); n++; }
      });
    }
    await ctx.sync();
    PS.notify(n + " objeto(s) fora do slide apagado(s).");
  });

  PS.removeStrikethrough = () => PS.run(async (ctx) => {
    need("1.8");
    const n = await eachText(ctx, async (s) => {
      const r = s.textFrame.textRange;
      r.font.load("strikethrough"); await ctx.sync();
      if (r.font.strikethrough === false) return 0;
      if (r.font.strikethrough === true) { r.text = ""; return 1; }
      const t = r.text, chars = [];
      for (let i = 0; i < t.length; i++) { const c = r.getSubstring(i, 1); c.font.load("strikethrough"); chars.push(c); }
      await ctx.sync();
      const edits = []; let i = 0;
      while (i < chars.length) {
        if (chars[i].font.strikethrough) { let j = i; while (j < chars.length && chars[j].font.strikethrough) j++; edits.push({ start: i, len: j - i, text: "" }); i = j; } else i++;
      }
      applyEdits(r, edits);
      return edits.length;
    });
    PS.notify(n + " trecho(s) tachado(s) apagado(s).");
  });

  PS.unifyFonts = () => PS.run(async (ctx) => {
    let n = 0;
    await eachText(ctx, async (s) => {
      const r = s.textFrame.textRange;
      r.font.load("name"); await ctx.sync();
      const name = r.font.name;
      if (name && ALLOWED_FONTS.indexOf(name.toLowerCase()) >= 0) return 0;
      if (name) { r.font.name = FONT; n++; return 1; }
      const t = r.text, chars = [];
      for (let i = 0; i < t.length; i++) { const c = r.getSubstring(i, 1); c.font.load("name"); chars.push(c); }
      await ctx.sync();
      chars.forEach((c) => { if (c.font.name && ALLOWED_FONTS.indexOf(c.font.name.toLowerCase()) < 0 && !c.font.name.startsWith("+")) { c.font.name = FONT; n++; } });
      return 0;
    });
    PS.notify("Fontes fora do padrão trocadas por Open Sans (" + n + " trecho(s)).");
  });

  // Check: lista problemas. Devolve [{slide, shapeId, slideId, tipo, detalhe}]
  PS.check = () => PS.run(async (ctx) => {
    const ss = await slideSize(ctx);
    const out = [];
    const slides = await allSlides(ctx);
    for (let i = 0; i < slides.length; i++) {
      const sl = slides[i];
      const shapes = await shapesOf(ctx, sl, "id,name,type,left,top,width,height");
      shapes.forEach((s) => {
        if (s.left >= ss.w || s.top >= ss.h || s.left + s.width <= 0 || s.top + s.height <= 0)
          out.push({ slide: i + 1, slideId: sl.id, shapeId: s.id, tipo: "Fora do slide", detalhe: s.name });
        if (/^PS_(StickyNote|Stamp)/.test(s.name))
          out.push({ slide: i + 1, slideId: sl.id, shapeId: s.id, tipo: "Nota/carimbo de revisão", detalhe: s.name });
      });
      if (PS.supports("1.10")) {
        const pics = shapes.filter((s) => s.type === "Image");
        pics.forEach((s) => s.load("altTextDescription,isDecorative"));
        if (pics.length) {
          await ctx.sync();
          pics.forEach((s) => { if (!s.isDecorative && !(s.altTextDescription || "").trim()) out.push({ slide: i + 1, slideId: sl.id, shapeId: s.id, tipo: "Imagem sem texto alternativo", detalhe: s.name }); });
        }
      }
      const t = await withText(ctx, shapes);
      t.forEach((s) => s.textFrame.textRange.font.load("name"));
      await ctx.sync();
      t.forEach((s) => {
        const txt = s.textFrame.textRange.text || "";
        const fn = s.textFrame.textRange.font.name;
        if (s.type === "Placeholder" && !txt.trim()) out.push({ slide: i + 1, slideId: sl.id, shapeId: s.id, tipo: "Placeholder vazio", detalhe: s.name });
        if (fn && ALLOWED_FONTS.indexOf(fn.toLowerCase()) < 0 && !fn.startsWith("+")) out.push({ slide: i + 1, slideId: sl.id, shapeId: s.id, tipo: "Fonte fora do padrão", detalhe: fn });
        if (fn === null) out.push({ slide: i + 1, slideId: sl.id, shapeId: s.id, tipo: "Fontes misturadas (conferir)", detalhe: s.name });
        if (/ {2,}/.test(txt)) out.push({ slide: i + 1, slideId: sl.id, shapeId: s.id, tipo: "Espaço duplo", detalhe: txt.slice(0, 40) });
        DOUBLE_WORD.lastIndex = 0;
        const m = DOUBLE_WORD.exec(txt);
        if (m) out.push({ slide: i + 1, slideId: sl.id, shapeId: s.id, tipo: "Palavra repetida", detalhe: m[2] + " " + m[2] });
      });
    }
    return out;
  });

  PS.goTo = (slideId, shapeId) => PS.run(async (ctx) => {
    ctx.presentation.setSelectedSlides([slideId]);
    await ctx.sync();
    if (shapeId) {
      const sl = ctx.presentation.slides.getItem(slideId);
      sl.setSelectedShapes([shapeId]);
      await ctx.sync();
    }
  });

  // ---------------------------------------------------------------- Visuals (biblioteca)
  PS.insertSlidesFromBase64 = (b64, sourceIds) => PS.run(async (ctx) => {
    let target;
    try { target = (await currentSlide(ctx)).id; } catch (e) { target = undefined; }
    const opt = { formatting: "KeepSourceFormatting" };
    if (target) opt.targetSlideId = target;
    if (sourceIds && sourceIds.length) opt.sourceSlideIds = sourceIds;
    ctx.presentation.insertSlidesFromBase64(b64, opt);
    await ctx.sync();
    return true;
  });

  PS.exportCurrentSlide = () => PS.run(async (ctx) => {
    need("1.8");
    const sl = await currentSlide(ctx);
    const pptx = sl.exportAsBase64();
    const img = sl.getImageAsBase64({ width: 320 });
    await ctx.sync();
    return { pptx: pptx.value, img: img.value };
  });

  PS.CM = CM;
})(typeof window !== "undefined" ? window : globalThis);
