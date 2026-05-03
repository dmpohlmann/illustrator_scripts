//Bryan Jones. 2023.
//
// Get swatches
var doc = app.activeDocument;
var swatches = doc.swatches.getSelected();

if (swatches.length === 0) {
  alert("No swatches selected. Select one or more swatches in the Swatches panel and run again.");
} else {

  var EN = " "; // en-space

  var fontRegular = findFont("Regular");
  var fontMedium  = findFont("Medium");
  if (!fontRegular || !fontMedium) {
    alert("Roboto SemiCondensed Regular and Medium are both required. Install both and run again.");
  } else {

    // Probe app.convertSampleColor: expects 0-100 CMYK in, 0-255 RGB out.
    var probe = null;
    try {
      probe = app.convertSampleColor(
        ImageColorSpace.CMYK, [0, 0, 0, 0],
        ImageColorSpace.RGB,  ColorConvertPurpose.previewpurpose);
    } catch (e) {
      alert("app.convertSampleColor failed: " + e.message);
    }

    if (probe && probe[0] > 200) {
      buildColourData(doc, swatches, fontRegular, fontMedium, EN);
    } else if (probe) {
      alert("Unexpected colour-conversion scale (RGB white probed as " + probe.join(", ") + "). Aborting.");
    }
  }
}

function buildColourData(doc, swatches, fontRegular, fontMedium, EN) {
  // Layout — start at top-left of active artboard
  var ab = doc.artboards[doc.artboards.getActiveArtboardIndex()];
  var abRect = ab.artboardRect; // [left, top, right, bottom]
  var cursorX = abRect[0];
  var topY    = abRect[1];
  var gap = 20;
  var tabStopPt = 8.389 * 72 / 25.4; // 8.389 mm

  // Pass 1: compute colour data per swatch.
  var entries = [];
  for (var i = 0; i < swatches.length; i++) {
    var swatch = swatches[i];
    var color = swatch.color;
    if (color.typename === "SpotColor") color = color.spot.color;

    var rgb, cmyk, lab;
    if (color.typename === "CMYKColor") {
      cmyk = [color.cyan, color.magenta, color.yellow, color.black];
      rgb  = convertColor(ImageColorSpace.CMYK, cmyk, ImageColorSpace.RGB);
      lab  = convertColor(ImageColorSpace.CMYK, cmyk, ImageColorSpace.LAB);
    } else if (color.typename === "RGBColor") {
      rgb  = [color.red, color.green, color.blue];
      cmyk = convertColor(ImageColorSpace.RGB, rgb, ImageColorSpace.CMYK);
      lab  = convertColor(ImageColorSpace.RGB, rgb, ImageColorSpace.LAB);
    } else if (color.typename === "GrayColor") {
      var v = 255 * (1 - color.gray / 100);
      rgb  = [v, v, v];
      cmyk = convertColor(ImageColorSpace.RGB, rgb, ImageColorSpace.CMYK);
      lab  = convertColor(ImageColorSpace.RGB, rgb, ImageColorSpace.LAB);
    } else {
      continue;
    }

    var R = Math.round(rgb[0]),  G = Math.round(rgb[1]),  B = Math.round(rgb[2]);
    var C = Math.round(cmyk[0]), M = Math.round(cmyk[1]), Y = Math.round(cmyk[2]), K = Math.round(cmyk[3]);
    var Lstar = Math.round(lab[0]), Astar = Math.round(lab[1]), Bstar = Math.round(lab[2]);

    // HSB from RGB
    var rn = R / 255, gn = G / 255, bn = B / 255;
    var maxC = Math.max(rn, gn, bn), minC = Math.min(rn, gn, bn);
    var dC = maxC - minC;
    var h = 0;
    if (dC !== 0) {
      if (maxC === rn)      h = ((gn - bn) / dC) % 6;
      else if (maxC === gn) h = (bn - rn) / dC + 2;
      else                  h = (rn - gn) / dC + 4;
      h *= 60;
      if (h < 0) h += 360;
    }
    var sat = maxC === 0 ? 0 : (dC / maxC) * 100;
    var H = Math.round(h), S = Math.round(sat), Bri = Math.round(maxC * 100);

    // HEX from RGB
    var hex = ((R << 16) | (G << 8) | B).toString(16).toUpperCase();
    while (hex.length < 6) hex = "0" + hex;

    var valContent =
      "LAB\t"  + Lstar + EN + Astar + EN + Bstar + "\r" +
      "HSB\t"  + H + EN + S + EN + Bri + "\r" +
      "CMYK\t" + C + EN + M + EN + Y + EN + K + "\r" +
      "RGB\t"  + R + EN + G + EN + B + "\r" +
      "HEX\t#" + EN + hex;

    entries.push({ name: swatch.name, valContent: valContent, L: lab[0] });
  }

  // Sort lightest → darkest (highest LAB L* first).
  // Hand-rolled because ExtendScript's Array.sort with a comparator is unreliable.
  for (var s1 = 0; s1 < entries.length - 1; s1++) {
    var maxIdx = s1;
    for (var s2 = s1 + 1; s2 < entries.length; s2++) {
      if (entries[s2].L > entries[maxIdx].L) maxIdx = s2;
    }
    if (maxIdx !== s1) {
      var tmp = entries[s1];
      entries[s1] = entries[maxIdx];
      entries[maxIdx] = tmp;
    }
  }

  // Pass 2: lay out text frames.
  var placeholderPref = "text/useAutoSampleText";
  var hadPlaceholder = app.preferences.getBooleanPreference(placeholderPref);
  app.preferences.setBooleanPreference(placeholderPref, false);

  for (var j = 0; j < entries.length; j++) {
    var entry = entries[j];

    var nameTf = doc.textFrames.pointText([cursorX, topY]);
    nameTf.contents = entry.name;
    applyFont(nameTf, fontRegular);

    var valTf = doc.textFrames.pointText([cursorX, topY - nameTf.height - 4]);
    valTf.contents = entry.valContent;
    applyFont(valTf, fontRegular);
    applyTabStop(valTf, tabStopPt);
    applyLabelWeight(valTf, fontMedium);

    cursorX += Math.max(nameTf.width, valTf.width) + gap;
  }

  app.preferences.setBooleanPreference(placeholderPref, hadPlaceholder);
}

function findFont(style) {
  var stylelc = style.toLowerCase();
  var candidates = [
    "RobotoSemiCondensed-" + style,
    "Roboto_SemiCondensed-" + style,
    "RobotoSemiCondensed" + style,
    "Roboto-SemiCondensed" + style,
    "Roboto-SemiCondensed-" + style
  ];
  for (var i = 0; i < candidates.length; i++) {
    try {
      return app.textFonts.getByName(candidates[i]);
    } catch (e) {}
  }
  var otherWeights = ["regular", "medium", "bold", "light", "thin", "black"];
  for (var j = 0; j < app.textFonts.length; j++) {
    var ft = app.textFonts[j];
    var n = String(ft.name).toLowerCase().replace(/\s+/g, "");
    if (n.indexOf("roboto") === -1) continue;
    if (n.indexOf("semicondensed") === -1) continue;
    if (n.indexOf(stylelc) === -1) continue;
    if (n.indexOf("italic") !== -1) continue;
    var skip = false;
    for (var k = 0; k < otherWeights.length; k++) {
      if (otherWeights[k] !== stylelc && n.indexOf(otherWeights[k]) !== -1) {
        skip = true; break;
      }
    }
    if (skip) continue;
    return ft;
  }
  return null;
}

function applyFont(tf, font) {
  var ca = tf.textRange.characterAttributes;
  ca.textFont = font;
  ca.size = 7.5;
}

function applyLabelWeight(tf, mediumFont) {
  var paragraphs = tf.paragraphs;
  for (var p = 0; p < paragraphs.length; p++) {
    var paraText = String(paragraphs[p].contents);
    var tabIdx = paraText.indexOf("\t");
    if (tabIdx < 0) continue;
    for (var c = 0; c < tabIdx; c++) {
      paragraphs[p].characters[c].characterAttributes.textFont = mediumFont;
    }
  }
}

function applyTabStop(tf, position) {
  var ts;
  try {
    ts = new TabStopInfo();
    ts.alignment = TabStopAlignment.Left;
    ts.position = position;
  } catch (e) {
    ts = { alignment: TabStopAlignment.Left, position: position };
  }
  tf.textRange.paragraphAttributes.tabStops = [ts];
}

function convertColor(srcSpace, srcArr, dstSpace) {
  return app.convertSampleColor(srcSpace, srcArr, dstSpace, ColorConvertPurpose.previewpurpose);
}
