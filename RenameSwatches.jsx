// RenameSwatches.jsx
// Renames selected swatches as: prefix + (per-swatch middle) + suffix.

var doc = app.activeDocument;
var swatches = doc.swatches.getSelected();

if (swatches.length === 0) {
  alert("No swatches selected. Select one or more swatches in the Swatches panel and run again.");
} else {
  var probe = null;
  try {
    probe = app.convertSampleColor(
      ImageColorSpace.CMYK, [0, 0, 0, 0],
      ImageColorSpace.RGB,  ColorConvertPurpose.previewpurpose);
  } catch (e) {
    alert("app.convertSampleColor failed: " + e.message);
  }

  if (probe && probe[0] > 200) {
    var rgbs = computeRgbs(swatches);
    showDialog(swatches, rgbs);
  } else if (probe) {
    alert("Unexpected colour-conversion scale (RGB white probed as " + probe.join(", ") + "). Aborting.");
  }
}

function computeRgbs(swatches) {
  var out = [];
  for (var i = 0; i < swatches.length; i++) {
    out.push(swatchToRgb01(swatches[i]));
  }
  return out;
}

function swatchToRgb01(swatch) {
  var color = swatch.color;
  if (color.typename === "SpotColor") color = color.spot.color;

  var rgb;
  if (color.typename === "CMYKColor") {
    rgb = app.convertSampleColor(
      ImageColorSpace.CMYK, [color.cyan, color.magenta, color.yellow, color.black],
      ImageColorSpace.RGB, ColorConvertPurpose.previewpurpose);
  } else if (color.typename === "RGBColor") {
    rgb = [color.red, color.green, color.blue];
  } else if (color.typename === "GrayColor") {
    var v = 255 * (1 - color.gray / 100);
    rgb = [v, v, v];
  } else {
    rgb = [128, 128, 128];
  }
  return [rgb[0] / 255, rgb[1] / 255, rgb[2] / 255];
}

function showDialog(swatches, rgbs) {
  var w = new Window("dialog", "Rename Swatches");
  w.alignChildren = "fill";
  w.spacing = 8;
  w.margins = 16;

  // Prefix / Suffix
  var fixGroup = w.add("group");
  fixGroup.orientation = "row";
  fixGroup.alignChildren = "center";
  fixGroup.spacing = 8;
  fixGroup.add("statictext", undefined, "Prefix:");
  var prefixField = fixGroup.add("edittext", undefined, "");
  prefixField.characters = 16;
  fixGroup.add("statictext", undefined, "    Suffix:");
  var suffixField = fixGroup.add("edittext", undefined, "");
  suffixField.characters = 16;

  // Divider
  var divider = w.add("panel");
  divider.alignment = "fill";
  divider.preferredSize.height = 2;

  // Rows
  var rowsPanel = w.add("group");
  rowsPanel.orientation = "column";
  rowsPanel.alignChildren = "left";
  rowsPanel.spacing = 4;

  var middleFields = [];
  var previews = [];

  for (var i = 0; i < swatches.length; i++) {
    var row = rowsPanel.add("group");
    row.orientation = "row";
    row.alignChildren = "center";
    row.spacing = 8;

    // Colour patch
    var patch = row.add("group");
    patch.preferredSize = [16, 16];
    (function (rgb) {
      patch.onDraw = function () {
        var fill = this.graphics.newBrush(this.graphics.BrushType.SOLID_COLOR, [rgb[0], rgb[1], rgb[2], 1]);
        this.graphics.rectPath(0, 0, this.size[0], this.size[1]);
        this.graphics.fillPath(fill);
        var pen = this.graphics.newPen(this.graphics.PenType.SOLID_COLOR, [0.4, 0.4, 0.4, 1], 1);
        this.graphics.rectPath(0.5, 0.5, this.size[0] - 1, this.size[1] - 1);
        this.graphics.strokePath(pen);
      };
    })(rgbs[i]);

    // Current swatch name
    var nameLabel = row.add("statictext", undefined, swatches[i].name);
    nameLabel.preferredSize.width = 170;

    row.add("statictext", undefined, "Middle:");
    var midField = row.add("edittext", undefined, "");
    midField.characters = 16;
    middleFields.push(midField);

    row.add("statictext", undefined, "→");
    var preview = row.add("statictext", undefined, "");
    preview.preferredSize.width = 220;
    previews.push(preview);
  }

  function updatePreviews() {
    var pre = prefixField.text;
    var suf = suffixField.text;
    for (var k = 0; k < middleFields.length; k++) {
      previews[k].text = pre + middleFields[k].text + suf;
    }
  }

  prefixField.onChanging = updatePreviews;
  suffixField.onChanging = updatePreviews;
  for (var j = 0; j < middleFields.length; j++) {
    middleFields[j].onChanging = updatePreviews;
  }

  // Buttons
  var btnGroup = w.add("group");
  btnGroup.alignment = "right";
  btnGroup.add("button", undefined, "Cancel", { name: "cancel" });
  var okBtn = btnGroup.add("button", undefined, "OK", { name: "ok" });

  var applied = false;

  okBtn.onClick = function () {
    var pre = prefixField.text;
    var suf = suffixField.text;
    var emptyRows = [];
    var finals = [];
    for (var k = 0; k < middleFields.length; k++) {
      var mid = middleFields[k].text;
      if (mid === "") emptyRows.push(k + 1);
      finals.push(pre + mid + suf);
    }

    if (emptyRows.length > 0) {
      alert("Middle field is empty for row(s): " + emptyRows.join(", ") + ".\nFill in all rows before continuing.");
      return;
    }

    var dupes = findDuplicates(finals);
    if (dupes.length > 0) {
      var msg = "These names appear more than once:\n  " + dupes.join("\n  ") + "\n\nApply anyway?";
      if (!confirm(msg)) return;
    }

    applied = true;
    applyRenames(swatches, finals);
    w.close(1);
  };

  updatePreviews();
  prefixField.active = true;
  w.show();
}

function findDuplicates(arr) {
  var seen = {};
  var dupes = {};
  for (var i = 0; i < arr.length; i++) {
    if (seen[arr[i]]) dupes[arr[i]] = true;
    seen[arr[i]] = true;
  }
  var out = [];
  for (var k in dupes) if (dupes.hasOwnProperty(k)) out.push(k);
  return out;
}

function applyRenames(swatches, finals) {
  for (var i = 0; i < swatches.length; i++) {
    try {
      swatches[i].name = finals[i];
    } catch (e) {
      // Skip unrenameable swatches (e.g. None, Registration); other swatches still rename.
    }
  }
}
