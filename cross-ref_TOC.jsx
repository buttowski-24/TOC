

var myDoc = app.activeDocument;
var xRefForm = myDoc.crossReferenceFormats.itemByName('JI_TOC');

if(!xRefForm.isValid){
    var xRefForm = myDoc.crossReferenceFormats.add ('JI_TOC');
    xRefForm.buildingBlocks.add({blockType: BuildingBlockTypes.PAGE_NUMBER_BUILDING_BLOCK})
}

var tocEntriesPstyles = []
var CrossSource;
var CrossRefDest;
var leftBehind = []
var lostentry = []
var failedEntries = []
// var fails = []
var count = 0;
var myAPath = app.activeDocument.filePath;
var myDName = app.activeDocument.name;
var myToolName = ""
var mylogref = myDName.split(".indd").join("_TocCrossRefLog.log");
mylogref = File(myAPath+"/"+mylogref);
mylogref.open("w");
mylogref.encoding = "UTF-8"
mylogref.write("Tool Name: "+myToolName +"\rApp Path: "+ decodeURI(myAPath) +"\rDoc Name: "+ myDName +"\rStart at: "+new Date())

try {
    var tocEntries = app.selection[0].paragraphs;
} catch (error) {
    alert("please select the toc entries and try again.");
    exit(0)
}

if(tocEntries.length == 1){
    alert("Selection wasn't done. Tool exit!!!");
    exit(0)
}
//cleanup Discretionary hyphen and discretionary line break
app.findGrepPreferences = app.changeGrepPreferences = NothingEnum.nothing;
app.findChangeGrepOptions.includeFootnotes = true;
app.findChangeGrepOptions.includeHiddenLayers = false;
app.findChangeGrepOptions.includeLockedLayersForFind = false;
app.findChangeGrepOptions.includeLockedStoriesForFind = false;
app.findChangeGrepOptions.includeMasterPages = false;
app.findGrepPreferences.findWhat = '\[~k~-\]';
app.changeGrepPreferences.changeTo = '';
Fnds = app.selection[0].changeGrep();

var myCstyles = myDoc.characterStyles.everyItem().name;
var myPstyles = myDoc.paragraphStyles.everyItem().name;

myPstyles = myPstyles.sort()
myCstyles = myCstyles.sort()


for (var i = 0; i < tocEntries.length; i++) {

    if(tocEntries[i].paragraphs[0].contents.match(/\S/) == null){continue}
    if(tocEntries[i].paragraphs[0].words[-1].contents.match(/\b000\b/) != null){
        if(tocEntries[i].paragraphs[0].contents.match(/\t?000\r?/) == null){
            alert("Please setup TOC entries as below and try again.\rTOC ENTRY'[TAB]'000");
            exit(0)
        }
        count = i+1;
        tocEntriesPstyles.push(count+'. '+tocEntries[i].paragraphs[0].appliedParagraphStyle.name+' -'+tocEntries[i].paragraphs[0].contents);

    }
}
var entriesLen = tocEntriesPstyles.length;
mylogref.write("\rTOC_Entries count: "+ entriesLen+"\r==================================================\r")
tocEntriesPstyles = unique(tocEntriesPstyles);

mylogref.write("\rUnique entry Pstyles: \r"+tocEntriesPstyles.join("\r"))
mylogref.write("\r\r=============================\r\rTOC ENTRY PARASTYLE -- INSIDE STYLE")

for (var j = tocEntriesPstyles.length-1; j >= 0 ; j--) {
    
    var eachentryPstyle = tocEntriesPstyles[j]
    //selecting corresponding PStyle for each style(User input)
    var w = new Window('dialog{text:" Select Style for: '+eachentryPstyle+' (multi select)", alignChildren: "fill"}')
    var picked = type_ahead1(myPstyles);

    mylogref.write("\r"+eachentryPstyle+" -- "+picked)

    for (var l = tocEntries.length-1; l >= 0 ; l--) {
            try {
                $.writeln(tocEntries[l].contents+" -- "+l)
            } catch (error) {
                leftBehind.push(eachentryPstyle);
                continue;
            }
        if(tocEntries[l].paragraphs[0].contents.match(/\S/) == null){continue}
        if (tocEntries[l].paragraphs[0].words[-1].contents === '000') {
            if (tocEntries[l].paragraphs[0].appliedParagraphStyle.name == eachentryPstyle) {
                var eachentry = String(tocEntries[l].contents)
                eachentry = eachentry.replace(/^[\t~m~>\s]*(\d+)*\.*[\t~m~>\s]*/g, "")
                eachentry = eachentry.replace(/\t000\r/g, "")
                eachentry = eachentry.replace(/\n|\s/g, " ")
                eachentry = eachentry.replace(/  /g, " ")
                eachentry = eachentry.replace(/\s?000\r?/g, "")
                
                try {
                    CrossSource = myDoc.crossReferenceSources.add (tocEntries[l].paragraphs[0].insertionPoints[-2], xRefForm);
                } catch (error) {
                    // alert(error)
                    tocEntries[l].paragraphs[0].findHyperlinks()[0].remove()
                    CrossSource = myDoc.crossReferenceSources.add (tocEntries[l].paragraphs[0].insertionPoints[-2], xRefForm);
                }
                
                app.findTextPreferences = NothingEnum.nothing;
                app.changeTextPreferences = NothingEnum.nothing;
                app.findChangeTextOptions.caseSensitive = false;
                app.findChangeTextOptions.includeFootnotes = true;
                app.findChangeTextOptions.includeHiddenLayers = false;
                app.findChangeTextOptions.includeLockedLayersForFind = false;
                app.findChangeTextOptions.includeLockedStoriesForFind = false;
                app.findChangeTextOptions.includeMasterPages = false;
                app.findChangeTextOptions.wholeWord = false;
                app.findTextPreferences.appliedParagraphStyle = myDoc.paragraphStyles.item(String(picked[0]))
                app.findTextPreferences.findWhat = eachentry;
                var myFoundItems = myDoc.findText();

                if (myFoundItems.length > 0) {
                    addCrossRef(myFoundItems, l)
                    tocEntries[l].paragraphs[0].insertionPoints[-3].contents = " - "
                }
              
                //if not found by above style
                if (myFoundItems.length == 0 && picked.length > 1) {
                    var foundDests1 = ["[NOT IN THIS LIST]"]
                    app.findTextPreferences = NothingEnum.nothing;
                    app.changeTextPreferences = NothingEnum.nothing;
                    app.findTextPreferences.appliedParagraphStyle = myDoc.paragraphStyles.item(String(picked[1]))
                    app.findTextPreferences.findWhat = eachentry;
                    var myFoundItems = myDoc.findText();

                    if (myFoundItems.length > 0) {
                        addCrossRef(myFoundItems, l)
                        tocEntries[l].paragraphs[0].insertionPoints[-3].contents = " - "
                    }
                    
                    //if not found by any styles, get selected by the user,
                    if (myFoundItems.length == 0) {
                        alert("Not Found directly!\rSelect the style to find all occurences for '"+eachentry+"'.")

                        var w = new Window('dialog{text:"Select style from below", alignChildren: "fill"}')
                        var picked1 = type_ahead1(picked)

                        app.findTextPreferences = NothingEnum.nothing;
                        app.changeTextPreferences = NothingEnum.nothing;
                        app.findTextPreferences.appliedParagraphStyle = myDoc.paragraphStyles.item(String(picked1))
                        var myFoundItems = myDoc.findText();

                        for (var m = 0; m < myFoundItems.length; m++) {
                            foundDests1.push(myFoundItems[m].contents)
                        }
                        alert('Interior text not found!\rStyle: '+String(picked[0])+" - "+eachentry)
                        
                        var w = new Window('dialog{text:" Select the interior text!", alignChildren: "fill"}')
                        var myDest = type_ahead1(foundDests1);
                        if(String(myDest) == "[NOT IN THIS LIST]"){
                            lostentry.push(tocEntries[l].contents)
                            continue;
                        }else{
                            app.findTextPreferences = NothingEnum.nothing;
                            app.changeTextPreferences = NothingEnum.nothing;
                            app.findTextPreferences.appliedParagraphStyle = myDoc.paragraphStyles.item(String(picked1))
                            app.findTextPreferences.findWhat = String(myDest);
                            var myFoundItems = myDoc.findText();
                            addCrossRef(myFoundItems, l)
                            tocEntries[l].paragraphs[0].insertionPoints[-3].contents = " - "
                            }
                    }
                }else{
                    continue;
                }

            }
        }
    }
}


app.findGrepPreferences = NothingEnum.nothing;
app.changeGrepPreferences = NothingEnum.nothing;
app.findGrepPreferences.findWhat = "(?<=\\t)000 - ";
app.changeGrepPreferences.changeTo = "";
var myFoundItems = myDoc.changeGrep();
// alert(leftBehind.length);
if (leftBehind.length > 0) {
    app.findTextPreferences = NothingEnum.nothing;
    app.changeTextPreferences = NothingEnum.nothing;
    // app.findTextPreferences.appliedParagraphStyle = myDoc.paragraphStyles.item(String(leftBehind[0]))
    app.findTextPreferences.findWhat = "\t000";
    var myFoundItems = myDoc.findText();
    if (myFoundItems.length > 0) {
        for (var p = 0; p < myFoundItems.length; p++) {
            var lastStyleName = myFoundItems[p].appliedParagraphStyle.name

            eachentry = myFoundItems[p].paragraphs[0].contents
            eachentry = eachentry.replace(/^[\t~m~>\s]*(\d+)*\.*[\t~m~>\s]*/g, "")
            eachentry = eachentry.replace(/\t000\r/g, "")
            eachentry = eachentry.replace(/\n|\s/g, " ")
            eachentry = eachentry.replace(/  /g, " ")
            eachentry = eachentry.replace(/\s?000\r?/g, "");

            $.writeln(myFoundItems[p].paragraphs[0].contents);

            CrossSource = myDoc.crossReferenceSources.add(myFoundItems[p].paragraphs[0].insertionPoints[-2], xRefForm);
            var foundDests2 = []

            var w = new Window('dialog{text:" Select Style for: ' + lastStyleName + ' (multi select)", alignChildren: "fill"}')
            var picked = type_ahead1(myPstyles);

            // alert(lastStyleName)
            // alert(eachentry)
            app.findTextPreferences = NothingEnum.nothing;
            app.changeTextPreferences = NothingEnum.nothing;
            app.findTextPreferences.appliedParagraphStyle = myDoc.paragraphStyles.item(String(picked[0]))
            app.findTextPreferences.findWhat = eachentry;
            var myFoundItems1 = myDoc.findText();

            if (myFoundItems1.length > 0) {
                addCrossRef(myFoundItems1, p+'_')
            } else {
                app.findTextPreferences = NothingEnum.nothing;
                app.changeTextPreferences = NothingEnum.nothing;
                app.findTextPreferences.appliedParagraphStyle = myDoc.paragraphStyles.item(String(picked[0]))
                var myFoundItems1 = myDoc.findText();

                for (var n = 0; n < myFoundItems1.length; n++) {
                    foundDests2.push(myFoundItems1[n].contents)
                }
                alert('Interior text not found!\rStyle: ' + String(picked[0]) + " - " + eachentry)

                var w = new Window('dialog{text:" Select the interior text!", alignChildren: "fill"}')
                var myDest1 = type_ahead1(foundDests2);

                app.findTextPreferences = NothingEnum.nothing;
                app.changeTextPreferences = NothingEnum.nothing;
                app.findTextPreferences.appliedParagraphStyle = myDoc.paragraphStyles.item(String(picked[0]))
                app.findTextPreferences.findWhat = String(myDest1);
                var myFoundItems1 = myDoc.findText();
                if(myFoundItems1.length > 0){addCrossRef(myFoundItems1, p+'_')}else{lostentry.push(tocEntries[l].contents);}
            }

        }
    }
    app.findGrepPreferences = NothingEnum.nothing;
    app.changeGrepPreferences = NothingEnum.nothing;
    app.findGrepPreferences.findWhat = "(?<=\t)000";
    app.changeGrepPreferences.changeTo = "";
    var myFoundItems = myDoc.changeGrep();
}
if(lostentry.length > 0){
    mylogref.write("\r\r=============================\r\rMissed entries!!!\r"+lostentry.join("\r"))
    mylogref.write("\r\rPlease check and add manually!!!")
}

mylogref.close()

alert(lostentry.length)

if(lostentry.length == entriesLen){
    alert("NO Cross reference was added.\rPlease check the styles and Crosscheck with 'TOC' entries and 'Interior text'.")
    exit(0);
}

if(lostentry.length > 0){
    alert("Process Completed with some missed entries!!!\rPlease check the log report.")
}else{
    alert("Process Completed!!!")
}
/////////////////////////////////////////////////////////////////////////////////////////////////////////

function unique(reportPages){
    newArray=new Array();
    label:for(var i=0;i<reportPages.length;i++){
        for(var x=0;x<newArray.length;x++){
            if(newArray[x]==reportPages[i])continue label;
        }
    newArray[newArray.length]=reportPages[i];
    }
    return newArray;
}

function type_ahead1(styles){
    // var w = new Window('dialog{text:"EndnoteStyle", alignChildren: "fill"}')
    var entry = w.add('edittext{active:true}')
    var list = w.add('listbox',[0,0,350,350], styles, {multiselect: true});
    list.selection = 0;
    entry.onChanging = function(){
        var temp = this.text;
        list.removeAll();
        for(var k =0; k<styles.length; k++){
            if(styles[k].toLowerCase().indexOf(temp)==0){
                list.add('item', styles[k])
            }
        }
        if(list.items.length > 0){
            list.selection = 0;
        }
    }
    w.add('button',undefined,'Ok',{name:'Ok'})
    if(w.show()!=2){
        selected = [];
        for (var i = 0; i < list.selection.length; i++) {
            selected.push (list.selection[i].text);
        }
        return selected;
        // $.writeln(list.selection.text)
        // return list.selection.text;
    }else{alert("Process Cancelled.");exit(0)}
    w.close();
}

function addCrossRef(found, x){
    CrossRefDest = myDoc.hyperlinkTextDestinations.add (found[0], {name: 'dest_'+x});
    myDoc.hyperlinks.add (CrossSource, CrossRefDest);
}