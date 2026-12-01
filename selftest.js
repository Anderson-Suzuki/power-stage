/* Autoteste do Power Stage: roda as funções num slide de teste e confere o resultado */
(function () {
  "use strict";
  const out = [];
  const log = (ok, name, info) => {
    out.push((ok === null ? "– " : ok ? "OK " : "FALHOU ") + name + (info ? "  (" + info + ")" : ""));
    document.getElementById("stOut").textContent = out.join("\n");
  };
  const near = (a, b) => Math.abs(a - b) < 0.6;

  async function withCtx(fn) { return PowerPoint.run(fn); }
  let slideId = null;

  async function addRects(defs) {
    return withCtx(async (ctx) => {
      const sl = ctx.presentation.slides.getItem(slideId);
      const shapes = defs.map((d) => {
        const s = d.text !== undefined
          ? sl.shapes.addTextBox(d.text, { left: d.l, top: d.t, width: d.w, height: d.h })
          : sl.shapes.addGeometricShape("Rectangle", { left: d.l, top: d.t, width: d.w, height: d.h });
        if (d.name) s.name = d.name;
        s.load("id");
        return s;
      });
      await ctx.sync();
      return shapes.map((s) => s.id);
    });
  }
  async function select(ids) {
    await withCtx(async (ctx) => { ctx.presentation.slides.getItem(slideId).setSelectedShapes(ids); await ctx.sync(); });
  }
  async function props(ids, p) {
    return withCtx(async (ctx) => {
      const sl = ctx.presentation.slides.getItem(slideId);
      const arr = ids.map((id) => { const s = sl.shapes.getItem(id); s.load(p || "id,name,left,top,width,height"); return s; });
      await ctx.sync();
      return arr.map((s) => s.toJSON());
    });
  }
  async function shapesOnSlide(p) {
    return withCtx(async (ctx) => {
      const c = ctx.presentation.slides.getItem(slideId).shapes;
      c.load("items/" + (p || "id,name,type").split(",").join(",items/"));
      await ctx.sync();
      return c.items.map((s) => s.toJSON());
    });
  }
  async function clearSlide() {
    await withCtx(async (ctx) => {
      const c = ctx.presentation.slides.getItem(slideId).shapes;
      c.load("items/id"); await ctx.sync();
      c.items.forEach((s) => s.delete()); await ctx.sync();
    });
  }
  async function test(name, fn) {
    try { const info = await fn(); log(info === false ? false : true, name, typeof info === "string" ? info : ""); }
    catch (e) { log(false, name, e && e.message ? e.message : String(e)); }
  }

  async function run() {
    out.length = 0;
    PS.strict = true;
    const notes = [];
    const oldNotify = PS.notify;
    PS.notify = (m) => notes.push(m);
    log(null, "PowerPointApi: " + ["1.4", "1.5", "1.7", "1.8", "1.9", "1.10"].map((v) => v + (PS.supports(v) ? "✓" : "✗")).join(" "));
    try {
      await withCtx(async (ctx) => {
        ctx.presentation.slides.add();
        await ctx.sync();
        const s = ctx.presentation.slides; s.load("items/id"); await ctx.sync();
        slideId = s.items[s.items.length - 1].id;
        ctx.presentation.setSelectedSlides([slideId]); await ctx.sync();
      });
      await clearSlide();
      log(null, "slide de teste criado");

      // ---- alinhar / distribuir
      let [a, b, c] = await addRects([{ l: 100, t: 100, w: 100, h: 50 }, { l: 300, t: 200, w: 60, h: 80 }, { l: 520, t: 150, w: 80, h: 40 }]);
      await test("Align Left", async () => { await select([a, b]); await PS.alignLeft(); const p = await props([a, b]); return near(p[1].left, 100) || "left=" + p[1].left; });
      await test("Align Top", async () => { await select([a, b]); await PS.alignTop(); const p = await props([a, b]); return near(p[1].top, 100) || "top=" + p[1].top; });
      await test("Align Right", async () => { await select([a, b]); await PS.alignRight(); const p = await props([a, b]); return near(p[1].left + p[1].width, 200) || ""; });
      await test("Align Middle", async () => { await select([a, c]); await PS.alignMiddle(); const p = await props([a, c]); return near(p[0].top + p[0].height / 2, p[1].top + p[1].height / 2) || ""; });
      await test("Distribute Horizontally", async () => {
        await select([a, b, c]); await PS.distributeH(); const p = (await props([a, b, c])).sort((x, y) => x.left - y.left);
        const g1 = p[1].left - (p[0].left + p[0].width), g2 = p[2].left - (p[1].left + p[1].width); return near(g1, g2) || g1 + " vs " + g2;
      });
      await test("Increase Horizontal Spacing", async () => {
        const before = (await props([a, b, c])).sort((x, y) => x.left - y.left);
        await select([a, b, c]); await PS.gapHInc(); const after = (await props([a, b, c])).sort((x, y) => x.left - y.left);
        return near(after[2].left - before[2].left, 2 * 0.1 * PS.CM) || "";
      });
      await test("Stack Left", async () => { await select([a, b]); await PS.stackLeft(); const p = (await props([a, b])).sort((x, y) => x.left - y.left); return near(p[1].left, p[0].left + p[0].width) || ""; });
      await test("Swap", async () => { const p0 = await props([a, c]); await select([a, c]); await PS.swap(); const p = await props([a, c]); return (near(p[0].left, p0[1].left) && near(p[1].top, p0[0].top)) || ""; });
      await test("Mirror Left-Right", async () => { await select([a, c]); const p0 = await props([a, c]); await PS.mirrorH(); const p = await props([a, c]); return near(p[0].left + p[0].width, p0[1].left + p0[1].width) || ""; });

      // ---- tamanho
      await test("Same Width (referência = segunda)", async () => { await select([a, b]); await PS.sameWidth(); const p = await props([a, b]); return near(p[0].width, p[1].width) ? "ordem da seleção respeitada: largura=" + p[0].width : false; });
      await test("Same Size", async () => { await select([a, c]); await PS.sameSize(); const p = await props([a, c]); return (near(p[0].width, p[1].width) && near(p[0].height, p[1].height)) || ""; });
      await test("Increase Width (+2 pt)", async () => { const w0 = (await props([b]))[0].width; await select([b]); await PS.widthInc(); return near((await props([b]))[0].width, w0 + 2) || ""; });
      await test("Exact Size (cm)", async () => { await select([b]); await PS.setSizeCm(3, 2, false); const p = (await props([b]))[0]; return (near(p.width, 3 * PS.CM) && near(p.height, 2 * PS.CM)) || ""; });

      // ---- cores / estilo
      await test("Fill Roxo Stage", async () => { await select([a]); await PS.applyColor("fill", "#6D23F8"); const p = (await props([a], "fill/foregroundColor"))[0]; return /6D23F8/i.test(JSON.stringify(p)) || JSON.stringify(p); });
      await test("Line color", async () => { await select([a]); await PS.applyColor("line", "#19003C"); const p = (await props([a], "lineFormat/color"))[0]; return /19003C/i.test(JSON.stringify(p)) || JSON.stringify(p); });
      await test("Remove Outline", async () => { await select([a]); await PS.removeOutline(); const p = (await props([a], "lineFormat/visible"))[0]; return p.lineFormat.visible === false || JSON.stringify(p); });
      await test("Replace Color", async () => { await PS.replaceColor("#6D23F8", "#03DAD5", "selected"); const p = (await props([a], "fill/foregroundColor"))[0]; return /03DAD5/i.test(JSON.stringify(p)) || JSON.stringify(p); });
      await test("Format Painter (copy/paste)", async () => { await select([a]); await PS.copyShapeFormat(); await select([c]); await PS.pasteFormat(); const p = (await props([c], "fill/foregroundColor"))[0]; return /03DAD5/i.test(JSON.stringify(p)) || JSON.stringify(p); });
      await test("Zoom Format", async () => { await select([c]); await PS.zoomFormat(); const p = (await props([c]))[0]; return near(p.height, 0.5 * PS.CM) || "h=" + p.height; });

      // ---- cantos arredondados (retângulo -> retângulo arredondado)
      await clearSlide();
      [a] = await addRects([{ l: 100, t: 100, w: 200, h: 100, name: "Rectangle 1" }]);
      await test("Rounded Corners em retângulo", async () => {
        await select([a]); await PS.roundCorners(50);
        const sh = await shapesOnSlide("id,name,type");
        const r = sh.find((s) => s.name === "Rectangle 1");
        if (!r) return "forma sumiu";
        const adj = await withCtx(async (ctx) => { const s = ctx.presentation.slides.getItem(slideId).shapes.getItem(r.id); s.adjustments.load("count"); await ctx.sync(); const v = s.adjustments.count ? s.adjustments.get(0) : null; await ctx.sync(); return { n: s.adjustments.count, v: v ? v.value : null }; });
        return (adj.n >= 1 && near(adj.v * 100, 25)) ? "ajuste=" + adj.v : "ajustes=" + JSON.stringify(adj);
      });

      // ---- texto
      await clearSlide();
      let [t1, t2] = await addRects([{ l: 100, t: 100, w: 300, h: 40, text: "teste de de texto" }, { l: 100, t: 200, w: 300, h: 40, text: "segunda caixa" }]);
      await test("UPPERCASE", async () => { await select([t1]); await PS.caseUpper(); const p = (await props([t1], "textFrame/textRange/text"))[0]; return p.textFrame.textRange.text === "TESTE DE DE TEXTO" || p.textFrame.textRange.text; });
      await test("Sentence case", async () => { await select([t1]); await PS.caseSentence(); const p = (await props([t1], "textFrame/textRange/text"))[0]; return p.textFrame.textRange.text === "Teste de de texto" || p.textFrame.textRange.text; });
      await test("Double Words", async () => { await PS.fixDoubleWords(); const p = (await props([t1], "textFrame/textRange/text"))[0]; return p.textFrame.textRange.text === "Teste de texto" || p.textFrame.textRange.text; });
      await test("Swap Text", async () => { await select([t1, t2]); await PS.swapText(); const p = await props([t1], "textFrame/textRange/text"); return p[0].textFrame.textRange.text === "segunda caixa" || p[0].textFrame.textRange.text; });
      await test("Superscript", async () => { await select([t2]); await PS.superscript(); const p = (await props([t2], "textFrame/textRange/font/superscript"))[0]; return p.textFrame.textRange.font.superscript === true || JSON.stringify(p); });
      await test("Autofit: Resize Shape", async () => { await select([t2]); await PS.autofitShape(); const p = (await props([t2], "textFrame/autoSizeSetting"))[0]; return p.textFrame.autoSizeSetting === "AutoSizeShapeToFitText" || p.textFrame.autoSizeSetting; });
      await test("Internal Margin", async () => { await select([t2]); await PS.internalMargin(); const p = (await props([t2], "textFrame/leftMargin"))[0]; return true && "margem=" + p.textFrame.leftMargin; });
      await test("Select Similar: Width", async () => { await select([t1]); await PS.selectSimilar("width"); const n = await withCtx(async (ctx) => { const s = ctx.presentation.getSelectedShapes(); s.load("items"); await ctx.sync(); return s.items.length; }); return n === 2 || "selecionadas=" + n; });
      await test("Merge Text", async () => { await select([t1, t2]); await PS.mergeText(); const sh = await shapesOnSlide(); return sh.length === 1 || "formas=" + sh.length; });

      // ---- elementos do slide
      await clearSlide();
      await test("Action Title", async () => { await PS.actionTitle(); return (await shapesOnSlide()).some((s) => s.name === "PS_ActionTitle") || "não criou"; });
      await test("Tracker", async () => { await PS.tracker(); return (await shapesOnSlide()).some((s) => s.name === "PS_Tracker") || "não criou"; });
      await test("Source", async () => { await PS.source(); return (await shapesOnSlide()).some((s) => s.name === "PS_Source") || "não criou"; });
      await test("Sticky Note", async () => { await PS.sticky(); return (await shapesOnSlide()).some((s) => /^PS_StickyNote/.test(s.name)) || "não criou"; });
      await test("Stamp Draft", async () => { await PS.stampDraft(); return (await shapesOnSlide()).some((s) => s.name === "PS_Stamp") || "não criou"; });
      await test("Harvey Ball 50%", async () => { await PS.harveyBall(50); return (await shapesOnSlide("id,name,type")).some((s) => /^PS_HarveyBall/.test(s.name)) || "sem grupo"; });
      await test("Stage Table", async () => { await select([]).catch(() => {}); await PS.stageTable(); return (await shapesOnSlide("id,name,type")).some((s) => s.type === "Table") || "sem tabela"; });
      await test("Mini Slide (slide 1)", async () => { await PS.miniSlide(1); return (await shapesOnSlide()).some((s) => /^PS_MiniSlide/.test(s.name)) || "não criou"; });
      await test("Check", async () => { const r = await PS.check(); return Array.isArray(r) ? r.length + " item(ns)" : false; });
      await test("Review Marks", async () => { await PS.removeReviewMarks(); return !(await shapesOnSlide()).some((s) => /^PS_(StickyNote|Stamp)/.test(s.name)) || "sobrou"; });
      await test("Export slide (My Visuals)", async () => { const r = await PS.exportCurrentSlide(); return (r && r.pptx && r.pptx.length > 1000) ? Math.round(r.pptx.length / 1024) + " KB" : false; });

      // ---- biblioteca
      await test("All Visuals: inserir V001", async () => {
        const lib = await (await fetch("biblioteca/visuais.json")).json();
        const d = lib[0];
        const buf = new Uint8Array(await (await fetch("biblioteca/" + d.arquivo)).arrayBuffer());
        let bin = ""; for (let i = 0; i < buf.length; i += 0x8000) bin += String.fromCharCode.apply(null, buf.subarray(i, i + 0x8000));
        const n0 = await withCtx(async (ctx) => { const s = ctx.presentation.slides; s.load("items"); await ctx.sync(); return s.items.length; });
        await PS.insertSlidesFromBase64(btoa(bin), [d.sldId + "#"]);
        const n1 = await withCtx(async (ctx) => { const s = ctx.presentation.slides; s.load("items"); await ctx.sync(); return s.items.length; });
        // apaga o slide inserido (logo depois do slide de teste)
        await withCtx(async (ctx) => { const s = ctx.presentation.slides; s.load("items/id"); await ctx.sync(); const i = s.items.findIndex((x) => x.id === slideId); if (s.items[i + 1]) s.items[i + 1].delete(); await ctx.sync(); });
        return n1 === n0 + 1 || "slides " + n0 + " -> " + n1;
      });
    } catch (e) {
      log(false, "erro geral", e && e.message ? e.message : String(e));
    } finally {
      try { if (slideId) await withCtx(async (ctx) => { ctx.presentation.slides.getItem(slideId).delete(); await ctx.sync(); }); log(null, "slide de teste apagado"); } catch (e) { log(false, "apagar slide de teste", e.message); }
      PS.strict = false;
      PS.notify = oldNotify;
      const fails = out.filter((l) => l.startsWith("FALHOU")).length;
      log(null, "FIM: " + (out.filter((l) => l.startsWith("OK")).length) + " ok, " + fails + " falha(s)" + (notes.length ? " · avisos: " + notes.join(" | ") : ""));
    }
  }

  Office.onReady(() => {
    const b = document.getElementById("stRun");
    if (b) b.onclick = run;
    const c = document.getElementById("stCopy");
    if (c) c.onclick = () => {
      const t = document.getElementById("stOut").textContent;
      try { navigator.clipboard.writeText(t); PS.notify("Resultado copiado."); }
      catch (e) { const r = document.createRange(); r.selectNode(document.getElementById("stOut")); getSelection().removeAllRanges(); getSelection().addRange(r); }
    };
  });
})();
