/* Liga os botões do ribbon (ExecuteFunction) às funções do core.js */
(function () {
  "use strict";

  // Mensagem curta numa janelinha (o ribbon não tem onde mostrar texto)
  let dialog = null;
  PS.notify = function (msg) {
    const url = new URL("msg.html", location.href);
    url.hash = encodeURIComponent(msg);
    try {
      Office.context.ui.displayDialogAsync(url.toString(), { height: 22, width: 30, displayInIframe: true }, (r) => {
        if (r.status !== Office.AsyncResultStatus.Succeeded) return;
        dialog = r.value;
        dialog.addEventHandler(Office.EventType.DialogMessageReceived, () => { try { dialog.close(); } catch (e) { /* ok */ } });
      });
    } catch (e) { console.log(msg); }
  };

  const MAP = {
    stageTable: PS.stageTable, agenda: PS.agenda,
    alignLeft: PS.alignLeft, alignCenter: PS.alignCenter, alignRight: PS.alignRight,
    alignTop: PS.alignTop, alignMiddle: PS.alignMiddle, alignBottom: PS.alignBottom,
    distributeH: PS.distributeH, distributeV: PS.distributeV,
    gapHInc: PS.gapHInc, gapHDec: PS.gapHDec, gapVInc: PS.gapVInc, gapVDec: PS.gapVDec,
    stackLeft: PS.stackLeft, stackRight: PS.stackRight, stackTop: PS.stackTop, stackBottom: PS.stackBottom,
    swap: PS.swap, swapCenter: PS.swapCenter, swapRight: PS.swapRight, swapText: PS.swapText, swapFormattedText: PS.swapFormattedText,
    mirrorH: PS.mirrorH, mirrorV: PS.mirrorV,
    sameWidth: PS.sameWidth, sameHeight: PS.sameHeight, sameSize: PS.sameSize,
    widthInc: PS.widthInc, widthDec: PS.widthDec, heightInc: PS.heightInc, heightDec: PS.heightDec,
    actionTitle: PS.actionTitle, reapplyTitles: PS.reapplyTitles, tracker: PS.tracker, syncTrackers: PS.syncTrackers,
    source: PS.source, unit: PS.unit, sticky: PS.sticky,
    stampDraft: PS.stampDraft, stampConfidential: PS.stampConfidential, stampPreliminary: PS.stampPreliminary, stampDiscussion: PS.stampDiscussion,
    copyFormat: PS.copyFormat, copyShapeFormat: PS.copyShapeFormat, copyTextFormat: PS.copyTextFormat, pasteFormat: PS.pasteFormat,
    zoomFormat: PS.zoomFormat, legendDefault: PS.legendDefault, internalMargin: PS.internalMargin, removeOutline: PS.removeOutline,
    roundLow: () => PS.roundCorners(5), roundMedium: () => PS.roundCorners(25), roundHigh: () => PS.roundCorners(50),
    angleNarrow: () => PS.chevronAngle(50), angleMedium: () => PS.chevronAngle(30), angleWide: () => PS.chevronAngle(15),
    mergeText: PS.mergeText, linesToShapes: PS.linesToShapes, removeText: PS.removeText, toggleWordWrap: PS.toggleWordWrap,
    autofitNone: PS.autofitNone, autofitShape: PS.autofitShape, autofitText: PS.autofitText,
    caseSentence: PS.caseSentence, caseLower: PS.caseLower, caseUpper: PS.caseUpper, caseTitle: PS.caseTitle, caseToggle: PS.caseToggle,
    superscript: PS.superscript, subscript: PS.subscript,
    selType: () => PS.selectSimilar("type"), selFill: () => PS.selectSimilar("fill"), selFillTransparency: () => PS.selectSimilar("fillTransparency"),
    selLineColor: () => PS.selectSimilar("lineColor"), selDash: () => PS.selectSimilar("dash"), selLineWeight: () => PS.selectSimilar("lineWeight"),
    selFontColor: () => PS.selectSimilar("fontColor"), selFontSize: () => PS.selectSimilar("fontSize"), selFontName: () => PS.selectSimilar("fontName"),
    selWidth: () => PS.selectSimilar("width"), selHeight: () => PS.selectSimilar("height"), selSize: () => PS.selectSimilar("size"),
    selRotation: () => PS.selectSimilar("rotation"), selText: () => PS.selectSimilar("text"), selName: () => PS.selectSimilar("name"),
    straightenLines: PS.straightenLines,
    harvey0: () => PS.harveyBall(0), harvey25: () => PS.harveyBall(25), harvey50: () => PS.harveyBall(50),
    harvey75: () => PS.harveyBall(75), harvey100: () => PS.harveyBall(100),
    cleanEmptyPlaceholders: PS.deleteEmptyPlaceholders, cleanDoubleSpaces: PS.removeDoubleSpaces, cleanDoubleWords: PS.fixDoubleWords,
    cleanStrikethrough: PS.removeStrikethrough, cleanUnifyFonts: PS.unifyFonts, cleanOffSlide: PS.removeOffSlide,
    cleanReviewMarks: PS.removeReviewMarks, cleanFileInfo: PS.deleteFileInfo
  };
  // Cores da paleta: color_fill_0 ... color_font_17
  ["fill", "line", "font"].forEach((target) => {
    PS.COLORS.forEach((c, i) => { MAP["color_" + target + "_" + i] = () => PS.applyColor(target, c[1]); });
  });

  // Registra as funções JÁ, no carregamento do arquivo (não dentro do onReady):
  // no 1º clique o PowerPoint chama a função assim que a página abre; se o registro
  // esperar o onReady, aparece "não foi possível encontrar a função" e só o 2º clique funciona.
  Object.keys(MAP).forEach((name) => {
    Office.actions.associate(name, async (event) => {
      try { await Office.onReady(); await MAP[name](); }
      catch (e) { try { PS.notify("Erro: " + (e && e.message ? e.message : e)); } catch (x) { /* ok */ } }
      finally { event.completed(); }
    });
  });
  Office.onReady(() => {});

  window.PS_COMMANDS = Object.keys(MAP); // usado pelo build para conferir o manifesto
})();
