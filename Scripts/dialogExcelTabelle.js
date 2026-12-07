function excelTabelle() {
    showDialog('ProfD\\excelTool\\dialogExcelTabelle.html', 200, 100, 800, 800);
}

function __excelGetFileContent(o) {
    return utility.sentDataToDialog(__excelGetDefinitions(o.etDirectory, o.etFilePath, o.noComments, o.noBlanks));
}

function __excelGetDefinitions(dir, path, noCommentsFlag, noBlanksFlag) {
    var zeile,
        inhaltsLines = [],
        defInpFile = utility.newFileInput();
        // normalize incoming path: accept forward slashes and optional leading backslashes
        var normPath = String(path || '').replace(/\//g, '\\');

        if (normPath.charAt(0) !== '\\') normPath = '\\' + normPath;

        if (!defInpFile.openSpecial(dir, normPath)) {
        alert('Die Datei ' + path + ' konnte nicht gefunden werden!');
        return '';
    }

    for (zeile = ""; !defInpFile.isEOF();) {
        zeile = defInpFile.readLine();
        if (noCommentsFlag == '1' && zeile.substring(0, 2) === "//") {
            continue;
        }
        // filter blank lines (preserve existing behaviour or conditionalize if needed)
        if (noBlanksFlag == '1' && zeile.length === 0) {
            continue;
        }
        inhaltsLines.push(zeile);
    }
    defInpFile.close();
    return inhaltsLines.join("\n");
}

function __excelWriteAuswahl(o) {
    var newContents = utility.restoreStringData(o.idAuswahlZeilen),
        out = utility.newFileOutput();
    out.createSpecial('ProfD', 'user\\csvDefinitionUser.txt');
    out.setTruncate(true);
    out.write(newContents);
    out.close();
    return utility.sentDataToDialog(newContents);
}

function __excelWriteAuswahlAs(o) {
    // o.idAuswahlZeilen contains the textarea content, o.idSaveAsFileName contains the desired filename
    //alert('Attempting to save file with name: ' + o.idSaveAsFileName);
    var newContents = utility.restoreStringData(o.idAuswahlZeilen || '');
    //alert('Text to save:\n' + newContents + '\nFilename:\n' + o.idSaveAsFileName);
    var fname = String(o.idSaveAsFileName || 'csvDefinitionUser.txt').replace(/\\|\//g, '');
    if (fname.indexOf('.') < 0) fname += '.txt';
    var rel = 'user\\' + fname;
    var out = utility.newFileOutput();
    out.createSpecial('ProfD', rel);
    out.setTruncate(true);
    out.write(newContents);
    out.close();
    try {
        // remember last used user file in profile for next dialog open
        application.writeProfileString('Exceltool', 'LastUserFile', fname);
    } catch (e) {
        // non-fatal
    }
    return utility.sentDataToDialog(rel);
}

function __wikiWinibw() {
    shellExecute('https://wiki.k10plus.de/spaces/K10PLUS/pages/716865541/WinIBW4-Handbuch', 'open', '');
}

function __wikiAnzeigen2() {
    shellExecute('https://wiki.k10plus.de/x/agDUAw#Excel-Tabelleerstellen-KonfigurationdesExcel-Werkzeugs', 'open', '');
}


function __wikiAnzeigen3() {
    shellExecute('https://wiki.k10plus.de/x/agDUAw#Excel-Tabelleerstellen-Trennzeichen', 'open', '');
}

var excelVars = {
    strSystem: '',
    csvLevel2: false,
    csvDefinitions: '',
    strSST: '',
    feldSST: '',
    strTrennzeichen: '',
    sbfDescriptor: String.fromCharCode(402),
    separator: ','
};

/**
 * Generates a CSV file from the current selection of titles or records.
 * 
 * This function reads CSV definitions, processes each record, and writes the results to a CSV file
 * in a special directory. It updates the UI with the result and the file path.
 * 
 * @throws {Error} If the script is not called from a valid context (Kurztitelliste or Präsentation eines Titels).
 * @returns {void|boolean} Returns false if CSV definitions cannot be read; otherwise, writes the CSV file and updates the UI.
 */
function __excelWriteCSV(o) {
    //var scr = runScript('excelGetScr()');
    var scr = application.activeWindow.getVariable('scr')
    if ((scr != '8A') && (scr != '7A')) {
        throw new Error(200, 'Das Skript kann nur aus einer Kurztitelliste oder der Präsentation eines Titels aufgerufen werden.');
    }
    excelVars.strSST = o.idTextboxSST;
    excelVars.feldSST = o.idTextboxFeldSST;
    excelVars.strTrennzeichen = activeWindow.getProfileString('Exceltool', 'Trennzeichen', ',');
    excelVars.separator = (getProfileString('Exceltool', 'Separator', ',') === '\\t') ? '\t' : getProfileString('Exceltool', 'Separator', ',')
    var content,
        ctrl,
        cnt,
        header,
        ergebnis = '',
        idx,
        listenPfad,
        satz,
        outval,
        ext;

    excelVars.strSystem = application.activeWindow.getVariable('P3GCN');
    cnt = parseInt(application.activeWindow.getVariable('P3GSZ'));
    var useTabelle = (getProfileInt('Exceltool', 'UseUserConfig', 0)) ? 'Benutzertabelle' : getProfileString('Exceltool', 'Typ_Tabelle', 'Standardtabelle');
    try {
        if ('Benutzertabelle' === useTabelle) {
            excelVars.csvDefinitions = __readControl(utility.restoreStringData(o.idAuswahlZeilen), false);
        } else if ('Standardtabelle' === useTabelle) {
            excelVars.csvDefinitions = __readControl(__excelGetDefinitions('ProfD', 'excelTool\\csvDefinition.txt', true, true), true);
        } else {
            excelVars.csvDefinitions = __readControl(__excelGetDefinitions('ProfD', useTabelle, true, true), true);
        }
    } catch (e) {
        alert('Fehler in Definition: ' + e.message);
        return utility.sentDataToDialog(false);
    }
    content = __replaceDefinitionsWithLookup(excelVars.csvDefinitions);
    if (content === null) {
        utility.sentDataToDialog(false);
        return;
    }
    ctrl = __createCtrlArray(content);
    header = __createHeader(ctrl);

    // Verzeichnis listen unter ProfD anlegen + Datei schreiben
    var out = utility.newFileOutput();
    if (excelVars.separator === ',') {
        ext = '.csv';
    } else if (excelVars.separator === '\t') {
        ext = '.tsv';
    } else {
        ext = '.txt';
    }
    var rel = 'listen\\liste_' + __exceldatumHeute() + ext;
    out.createSpecial('ProfD', rel);
    out.setTruncate(true);
    out.writeLine(header);
    var outcnt = 0;
    ctrl.cnt = 0;
    for (idx = 1; idx <= cnt; idx++) {
        activeWindow.command('show ' + idx + ' p', false);
        if (activeWindow.status != 'OK') {
            continue;
        }
        satz = '\n' + __et_getExpansionFromP3VTX();
        satz = satz.replace(/\r/g, '\n');
        satz = satz.replace(/\u001b./g, '');
        outval = __handleRecord(satz, ctrl);
        if (outval !== '') {
            out.writeLine(outval);
            outcnt++;
        }
    }
    listenPfad = getSpecialPath("ProfD", rel);
    out.close();
    application.activeWindow.command('s d', false);
    application.activeWindow.command('s k', false);

    //activeWindow.clipboard = listenPfad;

    ergebnis = ctrl.cnt + ' Zeilen für ' + outcnt + ' Titel ausgegeben.';
    if (outcnt != cnt) {
        ergebnis += 'Leider konnten in ' + (cnt - outcnt) +
            " Titeln die gesuchten Felder nicht gefunden werden.\n";
    }
    shellExecute(listenPfad, 'edit', '');
    return utility.sentDataToDialog(ergebnis + '\nDie Datei wurde gespeichert unter: ' + listenPfad);
}


// ===== Kernlogik (unverändert zum Original, nur UI‑Bindungen) =====
function __readControl(inp, must) {
    //alert('readControl called with inp:\n' + inp + '\nmust: ' + must);
    var out = [],
        line,
        tmp,
        cnt = 0,
        idx,
        inArray = [];

    inArray = inp.split("\n");

    for (var i = 0; i < inArray.length; i += 1) {
        line = inArray[i];
        if (line === null) {
            if (must) {
                line = 'interne Definitionsdatei';
            } else {
                line = 'ausgewählte Kommandodatei';
            }
            throw new Error(200, 'Die ' + line + 'kann nicht verarbeitet werden!');
        }
        // skip comments
        if (line.substring(0, 2) == '//') {
            continue;
        }
        // normalize whitespace and tabs in one regex pass
        tmp = line.replace(/\t+|\s+/g, ' ').replace(/\s+$/, '').replace(/^\s+/, '');
        if (tmp === '') {
            continue;
        }
        idx = tmp.indexOf(':');
        if (idx < 0) {
            if (must) {
                throw new Error(200, 'Die interne Definitionsdatei ist fehlerhaft!\nZeile:\n' + line);
            }
            out.push(tmp);
            out.push(tmp);
        } else {
            // Trim whitespace around header and definition; allow spaces inside header
            var hdr = tmp.substr(0, idx).replace(/\s+$/, '').replace(/^\s+/, '');
            var def = tmp.substr(idx + 1).replace(/\s+$/, '').replace(/^\s+/, '');
            out.push(hdr);
            out.push(def);
        }
        cnt++;
    }
    if (cnt === 0) {
        throw new Error(200, 'Die Definitionsdatei ist leer');
    }
    return out;
}

function __et_getExpansionFromP3VTX() {
    return application.activeWindow.getVariable('P3VTX')
        .replace(/<ISBD><TABLE>|<\/TABLE>/g, '')
        .replace(/\u001b[IN]/g, '')
        .replace(/<BR>/g, '\n')
        .replace(/<\/?a[^>]*>/gm, '')
        .replace(/^Eingabe:.*$|^$/gm, '');
}


/**
 * Replaces definition values in the given content array using excelVars.csvDefinitions.
 * For each pair of elements in the array, the first is kept as-is, and the second is replaced
 * with its definition if available. If the definition is not found and the value is not a tag,
 * prompts the user with an informational dialog and may open a help URL.
 * 
 * @param {Array<string>} content - An array of strings, expected to be in key-value pairs.
 * @returns {Array<string>|null} A new array with definitions replaced, or null if the user chooses to read more information.
 */
function __replaceDefinitionsWithLookup(content) {
    var newc = [];
    // ES3-compatible plain object map using a prefix to avoid prototype collisions
    if (!excelVars.csvDefinitionsMap) {
        excelVars.csvDefinitionsMap = {};
        excelVars.__csvDefPrefix = excelVars.__csvDefPrefix || 'K:'; // stable prefix
        for (var k = 0; k < excelVars.csvDefinitions.length; k += 2) {
            var mapKey = excelVars.__csvDefPrefix + excelVars.csvDefinitions[k];
            excelVars.csvDefinitionsMap[mapKey] = excelVars.csvDefinitions[k + 1];
        }
    }
    
    for (var i = 0; i < content.length; i += 2) {
        var key = content[i];
        var mask = content[i + 1];
        // ES3-safe lookup using the same prefix
        var lookupKey = (excelVars.__csvDefPrefix || 'K:') + mask;
        var defval = (excelVars.csvDefinitionsMap[lookupKey] !== undefined) ? excelVars.csvDefinitionsMap[lookupKey] : null;

        newc.push(key);
        if (defval === null) {
            // Accept simple tag-only masks like '011', '011@', '209A' or '209Ax00' as valid tags
            // Pattern: optional K/S, three digits, optional uppercase letter or '@', optional suffix 'x00'..'x09'
            if (/^[KS]?\d{3}(?:[A-Z@])?(?:x0[0-9])?$/.test(mask)) {
                newc.push(mask);
                continue;
            }
            if (!__checkIfTag(mask)) {
                var p = utility.newPrompter();
                var antwort = p.confirmEx(
                    'Hinweis zur Konfigurationstabelle',
                    'Diese Zeile ist fehlerhaft:\n' + key + ': ' + mask + "\nInformationen zur Konfigurationstabelle finden Sie im WinIBW‑Wiki.\nWollen Sie die Informationen jetzt lesen?",
                    'YES',
                    'NO',
                    '',
                    '',
                    ''
                );
                if (antwort === 0) {
                    application.shellExecute('https://wiki.k10plus.de/x/agDUAw#Excel-Tabelleerstellen-KonfigurationdesExcel-Werkzeugs', 'open', '');
                }
                return null;
            }
            newc.push(mask);
        } else {
            newc.push(defval);
        }
    }
    return newc;
}


// Valid prefix characters for tag checking
var VALID_PREFIX_CHARS = 'KS';

/**
 * Checks if the given text matches a specific tag pattern.
 *
 * The function validates the structure of the input string according to a set of rules:
 * - Optionally starts with a character from VALID_PREFIX_CHARS (case-insensitive).
 * - Follows with a digit, possibly '2' (sets lev2 flag).
 * - Next three characters must be digits, with the last being an uppercase letter (A-Z).
 * - Optionally, a '/' or 'x' may follow, with further digit checks depending on lev2.
 * - The tag must end with a space character at the expected position.
 *
 * @param {string} text - The string to check for tag validity.
 * @returns {boolean} True if the text matches the tag pattern, false otherwise.
 */
function __checkIfTag(text) {
    var idx = 0,
        lev2;

    if (VALID_PREFIX_CHARS.indexOf(text.charAt(0).toUpperCase()) >= 0) {
        idx = 1;
    }
    lev2 = (text.charAt(idx) == '2');
    // Ensure text is long enough for the next 4 indices
    if (text.length < idx + 4) return false;
    if ((text.charAt(idx) < '0') || ('2' < text.charAt(idx++))) return false;
    if ((text.charAt(idx) < '0') || ('9' < text.charAt(idx++))) return false;
    if ((text.charAt(idx) < '0') || ('9' < text.charAt(idx++))) return false;
    if ((text.charAt(idx) < '@') || ('Z' < text.charAt(idx++))) return false;

    // Check for '/' or 'x' and ensure sufficient length for further checks
    if (text.charAt(idx) == '/') {
        if (lev2) return false;
        if (text.length < idx + 3) return false;
        idx++;
        if ((text.charAt(idx) < '0') || ('9' < text.charAt(idx++))) return false;
        if ((text.charAt(idx) < '0') || ('9' < text.charAt(idx++))) return false;
        if (text.charAt(idx) != ' ') {
            if (text.length < idx + 1) return false;
            if ((text.charAt(idx) < '0') || ('9' < text.charAt(idx++))) return false;
        }
    } else if (text.charAt(idx) == 'x') {
        if (!lev2) return false;
        if (text.length < idx + 3) return false;
        idx++;
        if ((text.charAt(idx) < '0') || ('9' < text.charAt(idx++))) return false;
        if ((text.charAt(idx) < '0') || ('9' < text.charAt(idx++))) return false;
    }

    // Accept end-of-string or space after parsed tag/suffix
    if (text.length <= idx) return true;
    return (text.charAt(idx) == ' ');
}

function __createCtrlArray(content) {
    var tmpline,
        obj,
        out = [];

    for (var idx = 0; idx < content.length; idx += 2) {
        obj = {};
        obj.col = content[idx];
        obj.def = content[idx + 1];
        obj.val = '';
        obj.adr = 0;
        tmpline = __getSpecial(obj, content[idx + 1]);
        if (tmpline === null) return null;

        tmpline = __getTagInfos(obj, tmpline);
        if (tmpline === null) return null;

        tmpline = __orPartitions(obj, tmpline);
        if (tmpline === null) return null;

        out[idx / 2] = obj;
    }

    out.cnt = 0;
    return out;
}

/**
 * Extracts and sets a "special" character from the start of a line.
 *
 * If the provided tmpline begins with a digit, the function sets ctrl.spec
 * to a single space (' ') and returns tmpline unchanged. Otherwise it takes
 * the first character of tmpline, converts it to uppercase, assigns that
 * value to ctrl.spec, removes the first character from tmpline and returns
 * the remainder.
 *
 * This function mutates the ctrl object by assigning to its `spec` property.
 *
 * @param {{spec: string}} ctrl - Object whose `spec` property will be set.
 * @param {string} tmpline - Input string to inspect and modify.
 * @returns {string} The possibly-modified tmpline (with the first character removed unless it began with a digit).
 */
function __getSpecial(ctrl, tmpline) {
    //alert('getSpecial called with tmpline:\n' + tmpline);
    if (/^[0-9]/.test(tmpline)) {
        ctrl.spec = ' ';
    } else {
        ctrl.spec = tmpline.charAt(0).toUpperCase();
        tmpline = tmpline.substr(1);
    }
    return tmpline;
}

function __getTagInfos(ctrl, tmpline) {
    var idx;
    if (tmpline.charAt(0) == '2') {
        excelVars.csvLevel2 = true;
    }
    if (tmpline.charAt(4) == 'x') {
        //alert(excelVars.sbfDescriptor + ' == ? == ' + String.fromCharCode(402));
        ctrl.xsbf = excelVars.sbfDescriptor + tmpline.substr(4, 3);
        tmpline = tmpline.substr(0, 4) + tmpline.substr(7);
    } else {
        ctrl.xsbf = '';
    }
    // find first space separating tag and the rest; if absent, the whole tmpline is the tag
    idx = tmpline.indexOf(' ');
    if (idx < 0) {
        ctrl.tag = tmpline;
        return '';
    }
    ctrl.tag = tmpline.substr(0, idx);
    return tmpline.substr(idx + 1);
}


function __orPartitions(ctrl, tmpline) {
    var termOr = [],
        tmpObj = {},
        idx = 0;
    tmpline = ' ' + tmpline;
    while (tmpline.charAt(0) == ' ') {
        tmpline = __andPartitions(tmpObj, tmpline.substr(1));
        if (tmpline === null) return null;
        termOr[idx++] = tmpObj.termAnd;
    }
    ctrl.data = termOr;
    return tmpline;
}

function __andPartitions(termOr, tmpline) {
    var termAnd = [],
        tmpObj = {},
        idx = 0;
    tmpline = '+' + tmpline;
    while (tmpline.charAt(0) == '+') {
        tmpline = __sbfPart(tmpObj, tmpline.substr(1));
        if (tmpline === null) return null;
        termAnd[idx] = new Object();
        termAnd[idx++] = tmpObj.field;
    }

    termOr.termAnd = termAnd;
    // ensure tmpline is a non-empty string and starts with a space; otherwise signal a parse error
    if (tmpline.length > 0 && tmpline.charAt(0) !== ' ') {
        return null;
    }

    return tmpline;
}

/**
 * Parses a subfield part from the beginning of a token line and stores the result in the provided object.
 *
 * Handles two cases:
 *   1. The line starts with a $ (e.g. "$a"): parses as a simple subfield.
 *   2. The line starts with a quoted string containing a $ (e.g. "\"foo$a\""): parses as a subfield with prefix/suffix.
 * On success, sets obj.field = {pre, sbf, post} and returns the remaining tmpline.
 * On error, returns null.
 *
 * @param {Object} obj - The object to receive the parsed field structure.
 * @param {string} tmpline - The input string to parse.
 * @returns {string|null} The remaining unparsed string, or null on error.
 */
function __sbfPart(obj, tmpline) {
    // Defensive: return null if input is not a string
    if (typeof tmpline !== "string") return null;

    // If no subfield specification is provided (empty string), treat as whole-field
    // i.e. return the raw field content: no prefix/suffix/subfield marker
    if (tmpline.length === 0) {
        var fieldWhole = {};
        fieldWhole.pre = '';
        fieldWhole.sbf = '';
        fieldWhole.post = '';
        obj.field = fieldWhole;
        return tmpline;
    }

    var field = {}; // Will hold the parsed field structure

    // --- Case 1: Simple subfield, e.g. "$a"
    if (tmpline.charAt(0) === '$') {
        // No prefix or postfix, just the subfield code after '$'
        field.pre = '';
        // sbfDescriptor is a special character (e.g. ƒ) used as a subfield marker
        field.sbf = excelVars.sbfDescriptor + tmpline.charAt(1);
        field.post = '';
        // Remove the parsed part ("$a" = 2 chars)
        tmpline = tmpline.substr(2);
        // Store the result in the provided object
        obj.field = field;
        return tmpline;
    }

    // --- Case 2: Quoted string with a subfield, e.g. "\"foo$a\""
    if (tmpline.charAt(0) === '"') {
        // Remove the opening quote
        tmpline = tmpline.substr(1);
        // Find the closing quote
        var quoteIdx = tmpline.indexOf('"');
        // There must be at least one char before $ and $ not at end
        if (quoteIdx < 2) return null;
        // Extract the quoted part (e.g. "foo$a")
        var quoted = tmpline.substr(0, quoteIdx);
        // Remove the quoted part and closing quote from tmpline
        tmpline = tmpline.substr(quoteIdx + 1);

        // Find the $ in the quoted string
        var dollarIdx = quoted.indexOf('$');
        // $ must exist and not be the last character
        if (dollarIdx < 0 || dollarIdx === quoted.length - 1) return null;

        // Prefix is any text before the $
        field.pre = dollarIdx === 0 ? '' : quoted.substr(0, dollarIdx);
        // Subfield marker: sbfDescriptor + the char after $
        var afterDollar = quoted.substr(dollarIdx);
        field.sbf = excelVars.sbfDescriptor + afterDollar.charAt(1);
        // Postfix is any text after the subfield code
        field.post = afterDollar.substr(2);

        // Store the result in the provided object
        obj.field = field;
        return tmpline;
    }

    // --- If neither case matches, input is invalid
    return null;
}

function __createHeader(ctrl) {
    var idx = -1,
        header = '"PPN"' + excelVars.separator + '"EPN"' + excelVars.separator;
    while (++idx < ctrl.length) {
        header += '"' + ctrl[idx].col.replace(/\u0022/g, "'") + '"' + excelVars.separator;
    }
    header = header.replace(/;$/, '');
    return header;
}

function __handleRecord(satz, ctrl) {
    var lineblock = '';
    var loopcnt = __getMaxOccurrence(satz);
    // If no occurrences, handle fallback for empty SST
    if (loopcnt === 0 && excelVars.strSST === '') {
        var tmp_satz = __filterCopy(satz, '/00');
        return __handleRecordPart(tmp_satz, ctrl);
    }

    // Loop over all occurrences
    for (var idx = 1; idx <= loopcnt; idx++) {
        var occ;
        if (excelVars.strSystem === 'K10plus') {
            occ = idx > 99 ? '/' + idx : (idx < 10 ? '/00' + idx : '/0' + idx);
        } else {
            occ = idx < 10 ? '/0' + idx : '/' + idx;
        }
        var tmp_satz = __filterCopy(satz, occ);
        if (tmp_satz === '') continue;

        var tmp_line = __handleRecordPart(tmp_satz, ctrl);
        if (tmp_line !== '') {
            lineblock += tmp_line + '\n';
        }
    }

    // Remove trailing newline
    lineblock = lineblock.replace(/\n$/, '');

    return lineblock;
}

function __getMaxOccurrence(satz) {
    var idx = satz.lastIndexOf('\n203@/');
    if (idx < 0) return 0;
    if (excelVars.strSystem == 'K10plus') {
        return (parseInt(satz.substr(idx + 6, 3), 10));
    } else {
        return (parseInt(satz.substr(idx + 6, 2), 10));
    }
}

function __filterCopy(satz, occ) {
    var tmp_satz = '',
        arr,
        idx,
        found = false;
    if (occ == '/00') {
        found = true;
    }
    arr = satz.split('\n');
    for (idx = 0; idx < arr.length; idx++) {
        if (arr[idx].charAt(0) != '2') {
            tmp_satz += arr[idx] + '\n';
        } else {
            if ((excelVars.strSystem == 'K10plus' && arr[idx].substr(4, 4) == occ) || (excelVars.strSystem != 'K10plus' && arr[idx].substr(4, 3) == occ)) {
                tmp_satz += arr[idx] + '\n'; found = true;
            }
        }
    }
    if (!found) {
        tmp_satz = '';
    }
    // escape regex meta-chars so the variable contents are treated as plain strings
    var _escapeForRegExp = function (s) {
        return (s || '').toString().replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }
    // Pre-compile regex only if not already cached
    var cacheKey = excelVars.feldSST + '|' + excelVars.strSST;
    if (!excelVars.regex4800Cache || excelVars.regex4800CacheKey !== cacheKey) {
        excelVars.regex4800Cache = new RegExp(_escapeForRegExp(excelVars.feldSST) + ".+" + _escapeForRegExp(excelVars.strSST));
        excelVars.regex4800CacheKey = cacheKey;
    }
    return (excelVars.regex4800Cache.test(tmp_satz)) ? tmp_satz : '';
}

function __handleRecordPart(satz, ctrl) {
    var line, idx = -1; while (++idx < ctrl.length) { ctrl[idx].val = ''; ctrl[idx].adr = 0; }
    __createResult(satz, ctrl);
    var str7800 = '';
    line = '\"' + application.activeWindow.getVariable('P3GPP') + '\"' + excelVars.separator;
    idx = satz.indexOf('\n203@');
    if (idx < 0) { line += excelVars.separator; }
    else {
        if (excelVars.strSystem == 'K10plus') { str7800 = satz.substr(idx + 12, satz.length); }
        else { str7800 = satz.substr(idx + 11, satz.length); }
        str7800 = str7800.substring(0, str7800.indexOf('\n'));
        line += '\"' + str7800 + '\"' + excelVars.separator;
    }
    // Pre-compile entity replacement regex once if not cached
    if (!excelVars.entityRegex) {
        excelVars.entityRegex = /&amp;|&lt;|&gt;/g;
        excelVars.entityMap = { '&amp;': '&', '&lt;': '<', '&gt;': '>' };
    }
    idx = -1; while (++idx < ctrl.length) {
        // Replace all entities in one pass
        ctrl[idx].val = ctrl[idx].val.replace(excelVars.entityRegex, function(match) {
            return excelVars.entityMap[match];
        });
        line += '"' + ctrl[idx].val.replace(/\u0022/g, "'") + '"' + excelVars.separator;
    }
    line = line.replace(/;$/, ''); ctrl.cnt++; return line;
}
function __createResult(satz, ctrl) {
    var tag, suche, regex, group, text, idx = -1, w;
    while (++idx < ctrl.length) {
        tag = ctrl[idx].tag;
        suche = tag + '.+' + ctrl[idx].xsbf;
        regex = new RegExp(suche, 'g');
        group = satz.match(regex);
        if (group) {
            var tempArray = [], p;
            if (ctrl[idx].tag == '031N' || ctrl[idx].tag == '231@') {
                if (satz.indexOf(excelVars.sbfDescriptor + '0') != -1) {
                    // split on subfield-0 marker itself (no trailing space)
                    // this handles cases like 'ƒ0;' as well as 'ƒ0 '
                    text = group[0].split(excelVars.sbfDescriptor + '0');
                    for (p = 0; p < text.length; p++) {
                        tempArray[p] = __convertOrText(text[p], ctrl[idx].spec, ctrl[idx].data);
                    }
                    ctrl[idx].val = tempArray.join(excelVars.strTrennzeichen);
                } else {
                    for (w = 0; w < group.length; w++) {
                        tempArray[w] = __convertOrText(group[w], ctrl[idx].spec, ctrl[idx].data);
                    }
                }
            } else {
                for (w = 0; w < group.length; w++) {
                    tempArray[w] = __convertOrText(group[w], ctrl[idx].spec, ctrl[idx].data);
                }
                if (tempArray.length > 1) {
                    ctrl[idx].val = tempArray.join(excelVars.strTrennzeichen);
                } else {
                    ctrl[idx].val = tempArray[0];
                }
            }
        }
    }
    return;
}
function __convertOrText(text, spec, data) {
    // defensive: if data is missing, return the raw field content (strip leading tag)
    if (!data || !data.length) {
        var p = text.indexOf(' ');
        var raw = (p >= 0) ? text.substr(p + 1) : text;
        return String(raw).replace(/^\s+|\s+$/g, '');
    }
    var idx = -1, tmp;
    while (++idx < data.length) { tmp = __convertText(text, spec, data[idx]); if (tmp !== '') return tmp; }
    return '';
}
function __convertText(text, spec, andArr) {
    // If any element in andArr has no subfield marker (whole-field spec), return raw field content.
    for (var _w = 0; _w < andArr.length; _w++) {
        if (!andArr[_w].sbf) {
            var p = text.indexOf(' ');
            var raw = (p >= 0) ? text.substr(p + 1) : text;
            return String(raw).replace(/^\s+|\s+$/g, '');
        }
    }
    var tmp = '', idx = -1, idxe, jdxa, jdxe, test = false, tmpArray, tmpSf, jdxl; while (++idx < andArr.length) { jdxa = text.indexOf(andArr[idx].sbf); jdxl = text.lastIndexOf(andArr[idx].sbf); if (jdxa >= 0) { if (jdxa != jdxl) { tmpArray = []; while (test === false) { jdxe = text.indexOf(excelVars.sbfDescriptor, jdxa + 1); if (jdxe < 0) { jdxe = text.length; } tmpSf = andArr[idx].pre + text.substr(jdxa + 2, jdxe - jdxa - 2) + andArr[idx].post; tmpArray.push(tmpSf); if (jdxa == jdxl) test = true; jdxa = text.indexOf(andArr[idx].sbf, jdxa + 1); } tmp += tmpArray.join(excelVars.strTrennzeichen); } else { jdxe = text.indexOf(excelVars.sbfDescriptor, jdxa + 1); if (jdxe < 0) { jdxe = text.length; } tmp += andArr[idx].pre + text.substr(jdxa + 2, jdxe - jdxa - 2) + andArr[idx].post; } } }
    if (spec == 'S') { idx = tmp.indexOf('@'); if (idx < 0) { tmp = '@' + tmp; } else { tmp = tmp.substr(idx); } idx = tmp.indexOf('{'); while (idx >= 1) { idxe = tmp.indexOf(' ', idx); if (idxe < 0) { tmp = tmp.substr(0, idx - 1); } else { tmp = tmp.substr(0, idx - 1) + tmp.substr(idxe + 1); } idx = tmp.indexOf('{'); } tmp = tmp.substr(1); }
    else if (spec !== 'K') { tmp = tmp.replace('@', ''); tmp = tmp.replace('{', ''); }
    tmp = tmp.replace(String.fromCharCode(27) + 'N', ''); tmp = tmp.replace(/\s+/g, ' ').replace(/\s+$/, '').replace(/^\s+/, ''); return tmp;
}

function __exceldatumHeute() { var jetzt = new Date(); var jahr = jetzt.getFullYear(); var monat = jetzt.getMonth() + 1; if (monat < 10) { monat = '0' + monat; } var strTag = jetzt.getDate(); if (strTag < 10) { strTag = '0' + strTag; } var stunde = jetzt.getHours(); if (stunde < 10) { stunde = '0' + stunde; } var minute = jetzt.getMinutes(); if (minute < 10) { minute = '0' + minute; } var sekunde = jetzt.getSeconds(); if (sekunde < 10) { sekunde = '0' + sekunde; } return jahr + '_' + monat + '_' + strTag + '_' + stunde + '_' + minute + '_' + sekunde; }


function __objToString(obj) {
    var str = "\n{";
    if (typeof obj === 'object') {
        for (var p in obj) {
            if (obj.hasOwnProperty(p)) {
                str += "    " + p + ':' + __objToString(obj[p]) + ",\n";
            }
        }
    }
    else {
        if (typeof obj == 'string') {
            return '"' + obj + '"';
        }
        else {
            return obj + '';
        }
    }
    return str.substring(0, str.length - 1) + "\n}";
}

function __excelLoadFilesInDefinitions() {
    try {
        var arNames = [];
        var theDir = getSpecialDirectory("ProfD");
        // look into the Definitions subfolder under ProfD
        theDir.append("Definitions");

        if (!theDir.exists()) {
            // if the Definitions folder doesn't exist, return empty list
            return utility.sentDataToDialog("");
        }

        var theDirEnum = theDir.directoryEntries;
        var theItem;
        while (theDirEnum.hasMoreElements()) {
            theItem = theDirEnum.getNext();
            if (theItem.isFile() && -1 < theItem.leafName.indexOf("csvDefinition")) arNames.push(theItem.leafName);
        }
        var fileList = "";
        for (var i = 0; i < arNames.length; i++) {
            fileList += arNames[i] + "\n";
        }
        return utility.sentDataToDialog(fileList);
    } catch (e) { alert('excelLoadFilesInDefinitions: ' + e.name + ': ' + e.message); }
}

function __excelLoadFilesInUser() {
    try {
        var arNames = [];
        var theDir = getSpecialDirectory("ProfD");
        theDir.append("user");

        if (!theDir.exists()) {
            // no user dir yet
            return utility.sentDataToDialog("");
        }

        var theDirEnum = theDir.directoryEntries;
        var theItem;
        while (theDirEnum.hasMoreElements()) {
            theItem = theDirEnum.getNext();
            if (theItem.isFile()) arNames.push(theItem.leafName);
        }
        var fileList = "";
        for (var i = 0; i < arNames.length; i++) { fileList += arNames[i] + "\n"; }
        return utility.sentDataToDialog(fileList);
    } catch (e) { alert('excelLoadFilesInUser: ' + e.name + ': ' + e.message); }
}

function __excelReadUserFile(o) {
    try {
        var fname = String(o.idOpenFileName || '');
        if (!fname) return utility.sentDataToDialog('');
        var thePath = '\\user\\' + fname;
        var inp = utility.newFileInput();
        if (!inp.openSpecial('ProfD', thePath)) { alert('Datei ' + fname + ' nicht gefunden'); return utility.sentDataToDialog(''); }
        var lines = [];
        var l = '';
        for (l = ''; !inp.isEOF();) { l = inp.readLine(); lines.push(l); }
        inp.close();
        try { application.writeProfileString('Exceltool', 'LastUserFile', fname); } catch (e) { }
        return utility.sentDataToDialog(lines.join('\n'));
    } catch (e) { alert('__excelReadUserFile: ' + e.name + ': ' + e.message); }
}

var WinIBWPlugins = typeof WinIBWPlugins === 'undefined' ? [] : WinIBWPlugins;

WinIBWPlugins.push({
    id: 'excelTool',
    requires: [],
    isReady: function () {
        return typeof excelTabelle === 'function';
    }
});