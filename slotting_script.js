// Get list of layer names from active document
function getLayerNames() {
    var layerNames = [];
    if (app.documents.length > 0) {
        var doc = app.activeDocument;
        for (var i = 0; i < doc.layers.length; i++) {
            layerNames.push(doc.layers[i].name);
        }
    }
    return layerNames;
}


function expandStrokes(strokeWidth, targetLayer) {
    if (app.documents.length > 0) {
        var doc = app.activeDocument;
        
        // Convert mm to points (1mm = 2.83465 points)
        var strokeWidthPt = strokeWidth * 2.83465;
        
        // Create a new layer for the modified paths
        var newLayer = doc.layers.add();
        newLayer.name = targetLayer + "_temp";

        // Copy all paths from target layer to new layer
        var targetLayerObj = doc.layers.getByName(targetLayer);
        for (var i = 0; i < targetLayerObj.pathItems.length; i++) {
            var path = targetLayerObj.pathItems[i];
            var newPath = path.duplicate(newLayer);
        }

        // Set the new layer as active
        doc.activeLayer = newLayer;
        targetLayer = newLayer.name;
        // Get the target layer
        var layer = doc.layers.getByName(targetLayer);
        doc.activeLayer = layer;
        
        // Select all paths in the layer
        
        for (var i = 0; i < layer.pathItems.length; i++) {
            var path = layer.pathItems[i];
            path.strokeWidth = strokeWidthPt;
        }

        for (var i = 0; i < layer.pathItems.length; i++) {
            layer.pathItems[i].selected = true;
        }
        try {
            app.executeMenuCommand('Expand3');
        } catch(e) {
            alert("Error expanding path: " + e);
        }

    } else {
        alert("No document open!");
    }
    return targetLayer; // Return the modified layer name
}

function subtractLines(sourceLayer, targetLayer, outputLayerName) {

    // make sure nothing is selected
    app.activeDocument.selection = null;
    if (app.documents.length > 0) {
        var doc = app.activeDocument;
        
        // Get the source and target layers
        var source = doc.layers.getByName(sourceLayer);
        var target = doc.layers.getByName(targetLayer);
        var outputLayer = doc.layers.add();
        outputLayer.name = outputLayerName;
        
        // Convert all non-path shapes to paths
        app.activeDocument.selection = null;
        try {
            // Select all rectangles
            for (var i = 0; i < target.rectangles.length; i++) {
                target.rectangles[i].selected = true;
            }
            // Select all ellipses
            for (var i = 0; i < target.ellipses.length; i++) {
                target.ellipses[i].selected = true;
            }
            // Select all polygons
            for (var i = 0; i < target.polygonItems.length; i++) {
                target.polygonItems[i].selected = true;
            }
            // Select all compound paths
            for (var i = 0; i < target.compoundPathItems.length; i++) {
                target.compoundPathItems[i].selected = true;
            }
            // Convert to outlines if any objects are selected
            if (app.activeDocument.selection.length > 0) {
                app.executeMenuCommand('expandStyle');
            }
        } catch(e) {
            alert("Error converting to paths: " + e);
        }
        app.activeDocument.selection = null;

        // Select all paths in the target layer
        var targetPaths = [];
        for (var j = 0; j < target.pathItems.length; j++) {  
            doc.activeLayer = target;
            var path = target.pathItems[j];
            path.selected = true;
            targetPaths.push(path);

            for (var i = 0; i < source.groupItems.length; i++) {
                var path_src = source.groupItems[i];
                path_src.selected = true;
            }

            // Copy selected paths to output layer
            app.executeMenuCommand('copy');
            doc.activeLayer = outputLayer; 
            app.executeMenuCommand('pasteInPlace');
            app.executeMenuCommand('group');

            try {
                app.executeMenuCommand('Live Pathfinder Subtract');
            } catch(e) {
                alert("Error subtracting paths: " + e);
            }
            app.executeMenuCommand('deselectall');
        }
    } else {
        alert("No document open!");
    }
}

// Populate dropdowns with layer names
var layer_list = getLayerNames();

/*
Code for Import https://scriptui.joonas.me — (Triple click to select): 
{"activeId":14,"items":{"item-0":{"id":0,"type":"Dialog","parentId":false,"style":{"enabled":true,"varName":null,"windowType":"Dialog","creationProps":{"su1PanelCoordinates":false,"maximizeButton":false,"minimizeButton":false,"independent":false,"closeButton":true,"borderless":false,"resizeable":false},"text":"Dialog","preferredSize":[154,0],"margins":16,"orientation":"row","spacing":10,"alignChildren":["center","top"]}},"item-1":{"id":1,"type":"Button","parentId":7,"style":{"enabled":true,"varName":null,"text":"Run","justify":"center","preferredSize":[0,0],"alignment":null,"helpTip":null}},"item-7":{"id":7,"type":"Group","parentId":0,"style":{"enabled":true,"varName":null,"preferredSize":[0,0],"margins":0,"orientation":"column","spacing":10,"alignChildren":["left","center"],"alignment":null}},"item-8":{"id":8,"type":"Button","parentId":7,"style":{"enabled":true,"varName":null,"text":"Cancel","justify":"center","preferredSize":[0,0],"alignment":null,"helpTip":null}},"item-9":{"id":9,"type":"Group","parentId":0,"style":{"enabled":true,"varName":null,"preferredSize":[0,0],"margins":0,"orientation":"column","spacing":10,"alignChildren":["left","center"],"alignment":null}},"item-10":{"id":10,"type":"StaticText","parentId":9,"style":{"enabled":true,"varName":null,"creationProps":{"truncate":"none","multiline":false,"scrolling":false},"softWrap":false,"text":"Slots Layer","justify":"left","preferredSize":[0,0],"alignment":null,"helpTip":null}},"item-11":{"id":11,"type":"StaticText","parentId":9,"style":{"enabled":true,"varName":null,"creationProps":{"truncate":"none","multiline":false,"scrolling":false},"softWrap":false,"text":"Parts Layer","justify":"left","preferredSize":[0,0],"alignment":null,"helpTip":null}},"item-12":{"id":12,"type":"DropDownList","parentId":9,"style":{"enabled":true,"varName":null,"text":"DropDownList","listItems":"Item 1, -, Item 2","preferredSize":[0,0],"alignment":null,"selection":0,"helpTip":null}},"item-13":{"id":13,"type":"DropDownList","parentId":9,"style":{"enabled":true,"varName":null,"text":"DropDownList","listItems":"Item 1, -, Item 2","preferredSize":[0,0],"alignment":null,"selection":0,"helpTip":null}},"item-14":{"id":14,"type":"EditText","parentId":16,"style":{"enabled":true,"varName":null,"creationProps":{"noecho":false,"readonly":false,"multiline":false,"scrollable":false,"borderless":false,"enterKeySignalsOnChange":false},"softWrap":false,"text":"1","justify":"left","preferredSize":[39,0],"alignment":null,"helpTip":null}},"item-15":{"id":15,"type":"StaticText","parentId":9,"style":{"enabled":true,"varName":null,"creationProps":{"truncate":"none","multiline":false,"scrolling":false},"softWrap":false,"text":"Slot Thickness","justify":"left","preferredSize":[0,0],"alignment":null,"helpTip":null}},"item-16":{"id":16,"type":"Group","parentId":9,"style":{"enabled":true,"varName":null,"preferredSize":[0,0],"margins":0,"orientation":"row","spacing":10,"alignChildren":["left","center"],"alignment":null}},"item-17":{"id":17,"type":"StaticText","parentId":16,"style":{"enabled":true,"varName":null,"creationProps":{"truncate":"none","multiline":false,"scrolling":false},"softWrap":false,"text":"mm","justify":"left","preferredSize":[0,0],"alignment":null,"helpTip":null}}},"order":[0,9,15,16,14,17,10,12,11,13,7,1,8],"settings":{"importJSON":true,"indentSize":false,"cepExport":false,"includeCSSJS":true,"showDialog":true,"functionWrapper":false,"afterEffectsDockable":false,"itemReferenceList":"None"}}
*/ 

// DIALOG
// ======
var dialog = new Window("dialog"); 
    dialog.text = "Dialog"; 
    dialog.preferredSize.width = 154; 
    dialog.alignChildren = ["center","top"]; 
    dialog.spacing = 16; 
    dialog.margins = 16; 

// GROUP1
// ======
var group1 = dialog.add("group", undefined, {name: "group1"}); 
    group1.orientation = "column"; 
    group1.alignChildren = ["left","center"]; 
    group1.spacing = 10; 
    group1.margins = 0; 

var statictext1 = group1.add("statictext", undefined, undefined, {name: "statictext1"}); 
    statictext1.text = "Slot Thickness"; 

// GROUP2
// ======
var group2 = group1.add("group", undefined, {name: "group2"}); 
    group2.orientation = "row"; 
    group2.alignChildren = ["left","center"]; 
    group2.spacing = 10; 
    group2.margins = 0; 

var edittext1 = group2.add('edittext {properties: {name: "edittext1"}}'); 
    edittext1.text = "1"; 
    edittext1.preferredSize.width = 39; 

var statictext2 = group2.add("statictext", undefined, undefined, {name: "statictext2"}); 
    statictext2.text = "mm"; 

// GROUP1
// ======
var statictext3 = group1.add("statictext", undefined, undefined, {name: "statictext3"}); 
    statictext3.text = "Slot Layer"; 

var dropdown1_array = layer_list; 
var dropdown1 = group1.add("dropdownlist", undefined, undefined, {name: "dropdown1", items: dropdown1_array}); 
    dropdown1.selection = 0; 
    dropdown1.preferredSize.width = 100;
    dropdown1.add("item", "added item"); // weird hack to show all items in the dropdown

var statictext4 = group1.add("statictext", undefined, undefined, {name: "statictext4"}); 
    statictext4.text = "Parts Layer"; 

var dropdown2_array = layer_list; 
var dropdown2 = group1.add("dropdownlist", undefined, undefined, {name: "dropdown2", items: dropdown2_array}); 
    dropdown2.selection = 0; 
    dropdown2.preferredSize.width = 100;
    dropdown2.add("item", "added item"); // weird hack to show all items in the dropdown

var statictext5 = group1.add("statictext", undefined, undefined, {name: "statictext5"}); 
    statictext5.text = "Output Layer Name"; 

var edittext2 = group1.add('edittext {properties: {name: "edittext2"}}'); 
    edittext2.preferredSize.width = 100;
    edittext2.text = "Output"; 

// GROUP3
// ======
var group3 = dialog.add("group", undefined, {name: "group3"}); 
    group3.orientation = "column"; 
    group3.alignChildren = ["left","center"]; 
    group3.spacing = 10; 
    group3.margins = 0; 

var button1 = group3.add("button", undefined, undefined, {name: "button1"}); 
    button1.text = "Run"; 

var button2 = group3.add("button", undefined, undefined, {name: "button2"}); 
    button2.text = "Cancel"; 

// EVENT HANDLERS
button1.onClick = function() {
    
    if(dropdown1.selection >= dropdown2.selection) {
        alert("Please select different layers for Slot Layer and Parts Layer.");
    } else {
        dialog.close();
        var targetLayer = expandStrokes(parseFloat(edittext1.text), dropdown1.selection.text); // Example: set stroke width from input for selected slot layer
        subtractLines(targetLayer, dropdown2.selection.text, edittext2.text); // Example: subtract lines
        app.activeDocument.layers.getByName(targetLayer).remove();
    }
}
    button2.onClick = function() {
    dialog.close();
}

// Finally, show the dialog
dialog.show();