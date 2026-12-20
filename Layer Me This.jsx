/**
 * Layer Splitter with Smart Naming and Safe Layer Deletion
 * Author: Jerron Smith
 * Updated: 2025-05-21
 *
 * Prompts user for a prefix, respects spaces and underscores, and moves each
 * selected object to a new top-level layer. Deletes original layer only if empty.
 */

function runLayerSplitter() {
    if (app.documents.length === 0) {
        alert("Please open a document first.");
        return;
    }

    var doc = app.activeDocument;
    var selectionArray = doc.selection;

    if (selectionArray.length === 0) {
        alert("Please select one or more objects on the same layer.");
        return;
    }

    // Input dialog
    var dialog = new Window("dialog", "Layer Splitter - Name Prefix");
    dialog.orientation = "column";
    dialog.alignChildren = ["fill", "top"];
    dialog.margins = 16;

    dialog.add("statictext", undefined, "Enter layer name prefix:");
    var nameInput = dialog.add("edittext", undefined, "");
    nameInput.characters = 20;

    var buttonGroup = dialog.add("group");
    buttonGroup.alignment = "right";
    var okBtn = buttonGroup.add("button", undefined, "OK", { name: "ok" });
    var cancelBtn = buttonGroup.add("button", undefined, "Cancel", { name: "cancel" });

    var confirmed = false;
    okBtn.onClick = function () {
        confirmed = true;
        dialog.close();
    };
    cancelBtn.onClick = function () {
        dialog.close();
    };

    dialog.show();

    if (!confirmed) {
        return;
    }

    // Trim leading only, preserve trailing spaces/symbols
    function trimLeading(str) {
        return str.replace(/^\s+/, "");
    }

    var rawPrefix = trimLeading(nameInput.text);
    var prefix = rawPrefix !== "" ? rawPrefix : "layer";

    // If last character is alphanumeric, add underscore
    var lastChar = prefix.charAt(prefix.length - 1);
    if (/[a-zA-Z0-9]$/.test(lastChar)) {
        prefix += "_";
    }

    var parentLayer = selectionArray[0].layer;
    var totalItems = selectionArray.length;

    // Reverse to preserve stacking order
    var orderedSelection = [];
    for (var i = selectionArray.length - 1; i >= 0; i--) {
        orderedSelection.push(selectionArray[i]);
    }

    for (var j = 0; j < orderedSelection.length; j++) {
        var item = orderedSelection[j];
        var newLayer = doc.layers.add();
        newLayer.name = prefix + (j + 1);
        item.move(newLayer, ElementPlacement.PLACEATBEGINNING);
        item.selected = false;
    }

    // Only delete the original layer if it's empty
    if (parentLayer.pageItems.length === 0) {
        parentLayer.remove();
        alert("Moved " + totalItems + " item(s). Original layer was empty and has been deleted.");
    } else {
        alert("Moved " + totalItems + " item(s). Original layer was not empty and was preserved.");
    }
}

runLayerSplitter();
