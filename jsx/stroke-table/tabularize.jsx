#targetengine "TabularizeEngine"
#target illustrator
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.tabularize
Meta-Default-language=ja
Name=選択を表として解釈して罫線と塗りを生成
Name[en]=Read the selection as a table and generate fills and rules
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.3.12
Release-Date=2026-02-11
Tags=stroke,線,table,表
X-com.swwwitch-Script-Name=tabularize
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/tabularize.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/tabularize.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/stroke-table/tabularize.jsx
Description-BEGIN
[ja]
選択オブジェクトを「表」として解釈し、表組み用の塗りと線（横ケイ／縦ケイ）を生成します。
計算のためにテキストを複製・アウトライン化しますが、元のテキストは編集可能なまま残ります。
[en]
Interprets the selection as a table grid and generates fills and rules, both horizontal and vertical.
Text is duplicated and outlined for measurement only, so the original stays editable.
Description-END
SCRIPTMETA-END
*/

// =========================================
// 基本情報 / Basic info
// =========================================
// スクリプト情報（再利用パーツ） / Script info (reusable)
/* 基本情報は先頭の SCRIPTMETA が元。実行時に読み、getScriptMetaValue("Version") のように直接読む（値は SCRIPTMETA を書き換え、helpers/sync-scriptmeta.py で同期）。
   再配布で SCRIPTMETA が削られても動くように、コードで読む項目の写しを SCRIPT_META_COPY に持つ
   The basic info lives in the SCRIPTMETA block at the top; read its fields directly with getScriptMetaValue().
   SCRIPT_META_COPY keeps a copy of the fields the code reads, so the script still works when SCRIPTMETA is removed */

/**
 * このスクリプトの先頭にある SCRIPTMETA の項目（Description の手前まで）を読む
 * @returns {Object} 項目名 → 値（同じ項目は最初の値）。ファイルが読めなければ空のオブジェクト
 */
function readScriptMeta() {
    var metaFields = {};
    var scriptFile = new File($.fileName);
    scriptFile.encoding = "UTF-8";
    if (!scriptFile.exists || !scriptFile.open("r")) return metaFields;
    /* 境界の文字列は分けて書く（コードの中に境界があると SCRIPTMETA を読むアプリが誤読するため）
       Marker strings are split so apps that scan for SCRIPTMETA do not find them in the code */
    var blockBegin = "SCRIPTMETA" + "-BEGIN";
    var blockEnd = "SCRIPTMETA" + "-END";
    var descriptionBegin = "Description" + "-BEGIN";
    var isInBlock = false;
    for (var lineCount = 0; lineCount < 200 && !scriptFile.eof; lineCount++) {
        var metaLine = scriptFile.readln().replace(/\r$/, "");
        if (metaLine === blockBegin) {
            isInBlock = true;
        } else if (isInBlock) {
            if (metaLine === blockEnd || metaLine === descriptionBegin) break;
            var separatorIndex = metaLine.indexOf("=");
            var fieldKey = metaLine.substring(0, separatorIndex);
            if (separatorIndex > 0 && !metaFields.hasOwnProperty(fieldKey)) metaFields[fieldKey] = metaLine.substring(separatorIndex + 1);
        }
    }
    scriptFile.close();
    return metaFields;
}

var SCRIPT_META = readScriptMeta();

/* SCRIPTMETA の写し。helpers/sync-scriptmeta.py が SCRIPTMETA から書く（手で直さない）
   A copy of SCRIPTMETA written by helpers/sync-scriptmeta.py; do not edit by hand */
var SCRIPT_META_COPY = {
    "Version": "1.3.12",
    "Name": "選択を表として解釈して罫線と塗りを生成",
    "X-com.swwwitch-Script-Name": "tabularize",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/tabularize.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/tabularize.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/stroke-table/tabularize.jsx"
};

/**
 * SCRIPTMETA の項目の値を返す。SCRIPTMETA に無ければ（削られた・読めないとき）写しの値
 * @param {string} fieldKey - 項目名（"Version"、"X-com.swwwitch-Updated" など）
 * @returns {string} 値。どちらにも無ければ空文字
 */
function getScriptMetaValue(fieldKey) {
    if (SCRIPT_META.hasOwnProperty(fieldKey)) return SCRIPT_META[fieldKey];
    return SCRIPT_META_COPY.hasOwnProperty(fieldKey) ? SCRIPT_META_COPY[fieldKey] : "";
}

/* SCRIPTMETA にも写しにも無いときは、スクリプト名だけファイル名から補う / fall back to the file name */
var SCRIPT_NAME = getScriptMetaValue("X-com.swwwitch-Script-Name") || decodeURI(new File($.fileName).name).replace(/\.[^.]+$/, ""); /* スクリプト名（設定の保存名） / script name, the key for saved settings */
// スクリプト情報（再利用パーツ）ここまで / End of the reusable script info

// Released under the MIT license
// http://opensource.org/licenses/mit-license.php

(function () {
    if (!IS_TARGET_APP) return;

    // 設定の保存（再利用パーツ） / Settings store (reusable)

    var SETTINGS_STORE_FOLDER_NAME = "illustrator-scripts"; /* Folder.userData の下に作るフォルダー / folder created under Folder.userData */
    var SETTINGS_STORE_MAX_DEPTH = 32;                                /* 入れ子の上限（循環参照よけ）/ nesting limit (guards against cycles) */

    /**
     * 設定の保存先を作る。寿命は "session"（Illustrator の終了まで）か "persistent"（ファイルに保存）
     * @param {string} storeName - 保存名（ふつうは SCRIPT_NAME）。ファイル名と $.global のキーに使う
     * @param {string} lifetime - "session" または "persistent"
     * @param {Object} [storeOptions] - { legacy: function () → 旧形式の保存値のオブジェクト|null }
     * @returns {{load: Function, save: Function, clear: Function}} 読み込み・保存・消去の関数
     */
    function createSettingsStore(storeName, lifetime, storeOptions) {
        var isPersistent = (lifetime === "persistent");
        var legacyReader = (storeOptions && typeof storeOptions.legacy === "function") ? storeOptions.legacy : null;
        var safeStoreName = String(storeName).replace(/[\\\/:*?"<>|]/g, "_");
        var sessionKey = "__" + safeStoreName + "_Settings";
        var settingsFile = isPersistent
            ? new File(Folder.userData + "/" + SETTINGS_STORE_FOLDER_NAME + "/" + safeStoreName + ".json")
            : null;

        /**
         * 保存してある文字列を返す
         * @returns {string|null} 保存文字列。1度も保存していなければ null
         */
        function readStoredText() {
            if (!isPersistent) {
                return (typeof $.global[sessionKey] === "string") ? $.global[sessionKey] : null;
            }
            return settingsStoreReadTextFile(settingsFile);
        }

        /**
         * 文字列を保存する
         * @param {string} storedText - 保存する文字列
         * @returns {boolean} 保存できたら true
         */
        function writeStoredText(storedText) {
            if (!isPersistent) {
                $.global[sessionKey] = storedText;
                return true;
            }
            return settingsStoreWriteTextFile(settingsFile, storedText);
        }

        /**
         * 保存値を読み込み、既定値と突き合わせて返す（型の合わない値・知らない項目は捨てる）
         * @param {Object} defaultSettings - 既定値
         * @returns {Object} 設定（毎回新しいオブジェクト）
         */
        function load(defaultSettings) {
            var savedSettings = null;
            try {
                var storedText = readStoredText();
                if (storedText !== null) {
                    savedSettings = settingsStoreParse(storedText);
                } else if (legacyReader) {
                    savedSettings = legacyReader();
                }
            } catch (e) {
                $.writeln("SettingsStore.load(" + storeName + "): " + e);
                savedSettings = null;
            }
            return settingsStoreMerge(defaultSettings, savedSettings);
        }

        /**
         * 設定を保存する
         * @param {Object} settingValues - 保存する値
         * @returns {boolean} 保存できたら true
         */
        function save(settingValues) {
            try {
                return writeStoredText(settingsStoreSerialize(settingValues, "", 0));
            } catch (e) {
                $.writeln("SettingsStore.save(" + storeName + "): " + e);
                return false;
            }
        }

        /**
         * 保存を消す。旧形式を読み継ぐストアでは空の保存を書き、旧設定が戻らないようにする
         * @returns {boolean} 消せたら true
         */
        function clear() {
            if (legacyReader) return writeStoredText("{}");
            if (!isPersistent) {
                try { delete $.global[sessionKey]; } catch (e) { $.global[sessionKey] = undefined; }
                return true;
            }
            try {
                return settingsFile.exists ? settingsFile.remove() : true;
            } catch (e) {
                $.writeln("SettingsStore.clear(" + storeName + "): " + e);
                return false;
            }
        }

        return { load: load, save: save, clear: clear };
    }

    /**
     * 旧形式の設定ファイルを読む（key=value の行 / toSource / JSON を自動判別。eval は使わない）
     * @param {File|string} legacyFileOrPath - 旧ファイルかそのパス
     * @returns {Object|null} 読み込んだ値（key=value は値がすべて文字列）。無い・読めないときは null
     */
    function readSettingsLegacyFile(legacyFileOrPath) {
        try {
            var legacyFile = (legacyFileOrPath instanceof File) ? legacyFileOrPath : new File(legacyFileOrPath);
            var legacyText = settingsStoreReadTextFile(legacyFile);
            return (legacyText === null) ? null : settingsStoreParseLegacyText(legacyText);
        } catch (e) {
            $.writeln("readSettingsLegacyFile: " + e);
            return null;
        }
    }

    /**
     * app.preferences に文字列で保存していた旧設定を読む（形式は readSettingsLegacyFile と同じく自動判別）
     * @param {string} preferenceKey - 環境設定のキー
     * @returns {Object|null} 読み込んだ値。無い・読めないときは null
     */
    function readSettingsLegacyPreference(preferenceKey) {
        try {
            var legacyText = app.preferences.getStringPreference(preferenceKey);
            if (!legacyText) return null;
            return settingsStoreParseLegacyText(String(legacyText));
        } catch (e) {
            $.writeln("readSettingsLegacyPreference: " + e);
            return null;
        }
    }

    /**
     * テキストファイルを UTF-8 で読む
     * @param {File} textFile - 読むファイル
     * @returns {string|null} 中身。ファイルが無ければ null
     */
    function settingsStoreReadTextFile(textFile) {
        if (!textFile.exists) return null;
        textFile.encoding = "UTF-8";
        if (!textFile.open("r")) throw new Error("cannot open " + textFile.fsName);
        try {
            return textFile.read().replace(/^\uFEFF/, "");
        } finally {
            textFile.close();
        }
    }

    /**
     * テキストファイルを UTF-8 で書く（フォルダーが無ければ作る）
     * @param {File} textFile - 書くファイル
     * @param {string} fileText - 中身
     * @returns {boolean} 書けたら true
     */
    function settingsStoreWriteTextFile(textFile, fileText) {
        try {
            var parentFolder = textFile.parent;
            if (!parentFolder.exists && !parentFolder.create()) throw new Error("cannot create " + parentFolder.fsName);
            textFile.encoding = "UTF-8";
            textFile.lineFeed = "Unix";
            if (!textFile.open("w")) throw new Error("cannot open " + textFile.fsName);
            try {
                textFile.write(fileText);
            } finally {
                textFile.close();
            }
            return true;
        } catch (e) {
            $.writeln("SettingsStore write: " + e);
            return false;
        }
    }

    /**
     * 値が配列か
     * @param {*} checkedValue - 調べる値
     * @returns {boolean} 配列なら true
     */
    function settingsStoreIsArray(checkedValue) {
        return Object.prototype.toString.call(checkedValue) === "[object Array]";
    }

    /**
     * 値が素のオブジェクト（{ } で作ったもの）か
     * @param {*} checkedValue - 調べる値
     * @returns {boolean} 素のオブジェクトなら true
     */
    function settingsStoreIsPlainObject(checkedValue) {
        return checkedValue !== null && typeof checkedValue === "object"
            && Object.prototype.toString.call(checkedValue) === "[object Object]"
            && checkedValue.constructor === Object;
    }

    /**
     * 文字列を JSON の文字列リテラルにする（ASCII 以外は \uXXXX にして、文字コードの取り違えに強くする）
     * @param {string} sourceText - 文字列
     * @returns {string} 引用符つきの文字列
     */
    function settingsStoreQuote(sourceText) {
        var quotedText = "\"";
        for (var i = 0; i < sourceText.length; i++) {
            var charCode = sourceText.charCodeAt(i);
            var oneChar = sourceText.charAt(i);
            if (oneChar === "\"" || oneChar === "\\") quotedText += "\\" + oneChar;
            else if (oneChar === "\n") quotedText += "\\n";
            else if (oneChar === "\r") quotedText += "\\r";
            else if (oneChar === "\t") quotedText += "\\t";
            else if (charCode < 0x20 || charCode > 0x7E) quotedText += "\\u" + ("0000" + charCode.toString(16)).slice(-4);
            else quotedText += oneChar;
        }
        return quotedText + "\"";
    }

    /**
     * 値を JSON の文字列にする（オブジェクトは1項目1行、中身が値だけの配列は1行）。
     * undefined・関数・DOM オブジェクトは項目ごと省き、配列の中では null にする。有限でない数値は null
     * @param {*} sourceValue - 値
     * @param {string} indentText - 今の字下げ
     * @param {number} depth - 入れ子の深さ
     * @returns {string|undefined} JSON の文字列。書けない値は undefined
     */
    function settingsStoreSerialize(sourceValue, indentText, depth) {
        if (depth > SETTINGS_STORE_MAX_DEPTH) throw new Error("settings are nested too deeply");
        if (sourceValue === null) return "null";
        var valueType = typeof sourceValue;
        if (valueType === "boolean") return sourceValue ? "true" : "false";
        if (valueType === "number") return isFinite(sourceValue) ? String(sourceValue) : "null";
        if (valueType === "string") return settingsStoreQuote(sourceValue);
        var innerIndent = indentText + "  ";
        var itemTexts = [];
        var i;
        if (settingsStoreIsArray(sourceValue)) {
            var hasNested = false;
            for (i = 0; i < sourceValue.length; i++) {
                var itemText = settingsStoreSerialize(sourceValue[i], innerIndent, depth + 1);
                itemTexts.push(itemText === undefined ? "null" : itemText);
                if (sourceValue[i] !== null && typeof sourceValue[i] === "object") hasNested = true;
            }
            if (!itemTexts.length) return "[]";
            if (!hasNested) return "[" + itemTexts.join(", ") + "]";
            return "[\n" + innerIndent + itemTexts.join(",\n" + innerIndent) + "\n" + indentText + "]";
        }
        if (settingsStoreIsPlainObject(sourceValue)) {
            for (var key in sourceValue) {
                if (!sourceValue.hasOwnProperty(key)) continue;
                var memberText = settingsStoreSerialize(sourceValue[key], innerIndent, depth + 1);
                if (memberText !== undefined) itemTexts.push(settingsStoreQuote(key) + ": " + memberText);
            }
            if (!itemTexts.length) return "{}";
            return "{\n" + innerIndent + itemTexts.join(",\n" + innerIndent) + "\n" + indentText + "}";
        }
        return undefined; /* 関数・DOM オブジェクトなど / functions, DOM objects, etc. */
    }

    /**
     * JSON（と toSource の出力）を読む。eval は使わない。
     * キーの引用符なし・'…' の文字列・全体の ( ) ・末尾のカンマ・(void 0) も受け付ける
     * @param {string} sourceText - 読む文字列
     * @returns {*} 読み込んだ値
     */
    function settingsStoreParse(sourceText) {
        var readPos = 0;
        var textLength = sourceText.length;

        /**
         * 読み取り位置で失敗を知らせる
         * @param {string} reasonText - 理由
         * @returns {void}
         */
        function fail(reasonText) {
            throw new Error("settings parse error at " + readPos + ": " + reasonText);
        }

        /**
         * 空白を読み飛ばす
         * @returns {void}
         */
        function skipSpaces() {
            while (readPos < textLength && /\s/.test(sourceText.charAt(readPos))) readPos++;
        }

        /**
         * 識別子（英数字・_・$）を読む
         * @returns {string} 識別子。無ければ空文字
         */
        function readWord() {
            var startPos = readPos;
            while (readPos < textLength && /[\w$]/.test(sourceText.charAt(readPos))) readPos++;
            return sourceText.substring(startPos, readPos);
        }

        /**
         * 引用符で囲んだ文字列を読む（" と ' のどちらでも）
         * @returns {string} 文字列
         */
        function readString() {
            var quoteChar = sourceText.charAt(readPos++);
            var resultText = "";
            while (readPos < textLength) {
                var oneChar = sourceText.charAt(readPos++);
                if (oneChar === quoteChar) return resultText;
                if (oneChar !== "\\") { resultText += oneChar; continue; }
                var escapeChar = sourceText.charAt(readPos++);
                if (escapeChar === "n") resultText += "\n";
                else if (escapeChar === "r") resultText += "\r";
                else if (escapeChar === "t") resultText += "\t";
                else if (escapeChar === "b") resultText += "\b";
                else if (escapeChar === "f") resultText += "\f";
                else if (escapeChar === "v") resultText += "\v";
                else if (escapeChar === "0") resultText += "\0";
                else if (escapeChar === "u" || escapeChar === "x") {
                    var hexLength = (escapeChar === "u") ? 4 : 2;
                    var hexText = sourceText.substr(readPos, hexLength);
                    if (!new RegExp("^[0-9A-Fa-f]{" + hexLength + "}$").test(hexText)) fail("bad escape");
                    resultText += String.fromCharCode(parseInt(hexText, 16));
                    readPos += hexLength;
                } else resultText += escapeChar;
            }
            fail("unterminated string");
        }

        /**
         * 値を1つ読む
         * @param {number} depth - 入れ子の深さ
         * @returns {*} 値
         */
        function readValue(depth) {
            if (depth > SETTINGS_STORE_MAX_DEPTH) fail("nested too deeply");
            skipSpaces();
            var oneChar = sourceText.charAt(readPos);
            if (oneChar === "{") return readObject(depth);
            if (oneChar === "[") return readArray(depth);
            if (oneChar === "\"" || oneChar === "'") return readString();
            if (oneChar === "(") {
                readPos++;
                var innerValue = readValue(depth + 1);
                skipSpaces();
                if (sourceText.charAt(readPos) !== ")") fail("expected )");
                readPos++;
                return innerValue;
            }
            var numberMatch = /^-?(\d+\.?\d*|\.\d+)([eE][+\-]?\d+)?/.exec(sourceText.substring(readPos, readPos + 64));
            if (numberMatch) {
                readPos += numberMatch[0].length;
                return Number(numberMatch[0]);
            }
            var wordText = readWord();
            if (wordText === "true") return true;
            if (wordText === "false") return false;
            if (wordText === "null") return null;
            if (wordText === "NaN") return NaN;
            if (wordText === "Infinity") return Infinity;
            if (wordText === "void") { readValue(depth + 1); return undefined; } /* toSource の (void 0) */
            fail("unexpected " + (wordText || oneChar || "end of text"));
        }

        /**
         * 配列を読む
         * @param {number} depth - 入れ子の深さ
         * @returns {Array} 配列
         */
        function readArray(depth) {
            var resultArray = [];
            readPos++;
            skipSpaces();
            while (sourceText.charAt(readPos) !== "]") {
                resultArray.push(readValue(depth + 1));
                skipSpaces();
                if (sourceText.charAt(readPos) === ",") { readPos++; skipSpaces(); continue; }
                if (sourceText.charAt(readPos) !== "]") fail("expected , or ]");
            }
            readPos++;
            return resultArray;
        }

        /**
         * オブジェクトを読む（__proto__ のキーは捨てる）
         * @param {number} depth - 入れ子の深さ
         * @returns {Object} オブジェクト
         */
        function readObject(depth) {
            var resultObject = {};
            readPos++;
            skipSpaces();
            while (sourceText.charAt(readPos) !== "}") {
                var keyChar = sourceText.charAt(readPos);
                var memberKey = (keyChar === "\"" || keyChar === "'") ? readString() : readWord();
                if (memberKey === "") fail("expected a key");
                skipSpaces();
                if (sourceText.charAt(readPos) !== ":") fail("expected :");
                readPos++;
                var memberValue = readValue(depth + 1);
                if (memberKey !== "__proto__") resultObject[memberKey] = memberValue;
                skipSpaces();
                if (sourceText.charAt(readPos) === ",") { readPos++; skipSpaces(); continue; }
                if (sourceText.charAt(readPos) !== "}") fail("expected , or }");
            }
            readPos++;
            return resultObject;
        }

        var parsedValue = readValue(0);
        skipSpaces();
        if (readPos < textLength) fail("unexpected text after the value");
        return parsedValue;
    }

    /**
     * 旧形式の文字列を読む。{ [ ( で始まれば JSON / toSource、それ以外は key=value の行とみなす
     * @param {string} legacyText - 旧形式の文字列
     * @returns {Object|null} 読み込んだ値
     */
    function settingsStoreParseLegacyText(legacyText) {
        var trimmedText = legacyText.replace(/^\uFEFF/, "").replace(/^\s+|\s+$/g, "");
        if (trimmedText === "") return null;
        if (/^[\{\[\(]/.test(trimmedText)) return settingsStoreParse(trimmedText);
        var keyValues = {};
        var textLines = trimmedText.split(/\r\n|\r|\n/);
        for (var i = 0; i < textLines.length; i++) {
            var separatorIndex = textLines[i].indexOf("=");
            if (separatorIndex < 1) continue;
            var lineKey = textLines[i].substring(0, separatorIndex).replace(/^\s+|\s+$/g, "");
            if (lineKey !== "" && lineKey !== "__proto__") keyValues[lineKey] = textLines[i].substring(separatorIndex + 1);
        }
        return keyValues;
    }

    /**
     * 値を深くコピーする（素のデータだけ。関数・DOM オブジェクトは null）
     * @param {*} sourceValue - コピー元
     * @returns {*} コピー
     */
    function settingsStoreClone(sourceValue) {
        if (sourceValue === null || typeof sourceValue !== "object") {
            return (typeof sourceValue === "function" || sourceValue === undefined) ? null : sourceValue;
        }
        var i;
        if (settingsStoreIsArray(sourceValue)) {
            var arrayCopy = [];
            for (i = 0; i < sourceValue.length; i++) arrayCopy.push(settingsStoreClone(sourceValue[i]));
            return arrayCopy;
        }
        if (!settingsStoreIsPlainObject(sourceValue)) return null;
        var objectCopy = {};
        for (var key in sourceValue) {
            if (sourceValue.hasOwnProperty(key)) objectCopy[key] = settingsStoreClone(sourceValue[key]);
        }
        return objectCopy;
    }

    /**
     * 保存値を既定値と突き合わせる。型は既定値に合わせ、合わなければ既定値を使う。
     * 既定値が {} か null なら中身を問わず受け取り、配列は配列なら受け取る。既定値に無い項目は捨てる
     * @param {*} defaultValue - 既定値
     * @param {*} savedValue - 保存値
     * @returns {*} 突き合わせた値（新しいオブジェクト）
     */
    function settingsStoreMerge(defaultValue, savedValue) {
        if (defaultValue === null || defaultValue === undefined) {
            return (savedValue === undefined) ? null : settingsStoreClone(savedValue);
        }
        var defaultType = typeof defaultValue;
        var savedType = typeof savedValue;
        if (defaultType === "boolean") {
            if (savedType === "boolean") return savedValue;
            if (savedValue === 1 || savedValue === "1" || savedValue === "true") return true;
            if (savedValue === 0 || savedValue === "0" || savedValue === "false") return false;
            return defaultValue;
        }
        if (defaultType === "number") {
            if (savedType === "number" && isFinite(savedValue)) return savedValue;
            if (savedType === "string" && /\S/.test(savedValue)) {
                var parsedNumber = Number(savedValue);
                if (isFinite(parsedNumber)) return parsedNumber;
            }
            return defaultValue;
        }
        if (defaultType === "string") {
            if (savedType === "string") return savedValue;
            if (savedType === "number" && isFinite(savedValue)) return String(savedValue);
            if (savedType === "boolean") return String(savedValue);
            return defaultValue;
        }
        if (settingsStoreIsArray(defaultValue)) {
            return settingsStoreClone(settingsStoreIsArray(savedValue) ? savedValue : defaultValue);
        }
        if (defaultType === "object") {
            var savedIsObject = settingsStoreIsPlainObject(savedValue);
            var hasDefaultKeys = false;
            var mergedObject = {};
            for (var key in defaultValue) {
                if (!defaultValue.hasOwnProperty(key)) continue;
                hasDefaultKeys = true;
                mergedObject[key] = settingsStoreMerge(defaultValue[key], savedIsObject ? savedValue[key] : undefined);
            }
            /* 既定値が {} なら自由な入れ物として中身ごと受け取る / an empty default {} is a free-form map */
            if (!hasDefaultKeys && savedIsObject) return settingsStoreClone(savedValue);
            return mergedObject;
        }
        return defaultValue;
    }

    // 設定の保存（再利用パーツ）ここまで / End of the reusable settings store

    // =========================================
    // セッション記憶 / Session memory
    // =========================================

    /* Illustrator を終了するまでダイアログの値を覚える / Remember dialog values until Illustrator quits */
    var settingsStore = createSettingsStore(SCRIPT_NAME, "session");

    /* 保存する値の既定値 / Default values of the saved settings */
    var DEFAULT_SETTINGS = {
        presetIndex: 0,
        presetKey: "",
        // Options
        useGutter: true,
        gutterText: "",
        headerRow: true,
        // Fill
        doFill: false,
        zebra: false,
        fillJoinRow: false,
        fillHeaderOnly: false,
        // Lines
        doRule: true,
        vRuleMode: "gapsOnly" /* 'none' | 'gapsOnly' | 'all' */
    };

    (function () {
        // UI の明暗（再利用パーツ） / UI theme (reusable)

        /**
         * UI がダークテーマかどうかを判定する（Illustrator は uiBrightness、InDesign は uiBrightnessPreference）
         * @returns {boolean} ダークなら true。取得できない環境では false（明るいUI扱い）
         */
        function isDarkUI() {
            try {
                if (app.preferences && app.preferences.getRealPreference) {
                    return app.preferences.getRealPreference("uiBrightness") <= 0.5; /* Illustrator */
                }
                return app.generalPreferences.uiBrightnessPreference <= 0.5; /* InDesign */
            } catch (e) {
                return false;
            }
        }

        // UI の明暗（再利用パーツ）ここまで / End of the reusable UI theme

        // ステップボタン（再利用パーツ） / Stepper buttons (reusable)

        // -----------------------------------------
        // ステップボタンの寸法・増減量 / Stepper metrics and steps
        // -----------------------------------------
        var STEPPER_BUTTON_WIDTH   = 20;  /* ∧∨ボタンの幅 / button width */
        var STEPPER_BUTTON_HEIGHT  = 11;  /* ∧∨ボタン1つの高さ（2つ重ねた全体の高さは22） / button height (22 for the pair) */
        var STEPPER_CORNER_RADIUS  = 2;   /* 枠の角丸の半径（ScriptUIは円弧を描けないため短い線分で近似） / corner radius, approximated with segments */
        var STEPPER_FIELD_SPACING  = 3;   /* 項目名と∧∨の間隔 / spacing between the label and the stepper */
        var STEPPER_SIDE_MARGIN    = 3;   /* ∧∨の左に足す余白（右は入力欄に突き合わせる） / extra space left of the stepper */
        var STEPPER_SHIFT_MULTIPLE = 10;  /* shift＋クリックでそろえる倍数 / Shift-click snaps to multiples of this */
        var STEPPER_OPTION_STEP    = 0.1; /* option＋クリックの増減量 / Option-click step */

        /* 単位の換算は UnitValue に任せる（in / ft / yd / mm / cm / m / pt / pc / px ほか、単数形・複数形も可）。
           UnitValue に無い単位だけ、ここで UnitValue の単位に読み替える（値は「1単位＝何 unit か」）。
           「p」は「1p6」（1パイカ6ポイント）の形にも使う
           Units UnitValue lacks, mapped onto UnitValue units (how many of `unit` make one) */
        var STEPPER_UNIT_ALIASES = {
            "q": { unit: "mm", amount: 0.25 }, /* 級 / Q */
            "h": { unit: "mm", amount: 0.25 }, /* 歯 / H */
            "p": { unit: "pc", amount: 1 }     /* パイカ / pica */
        };

        // -----------------------------------------
        // ステップボタンの配色 / Stepper colors
        // -----------------------------------------
        var STEPPER_UI_DARK           = isDarkUI();
        /* UIの明るさは4段階あり、段階ごとに背景色が違う。どの段階でも背景に対する差で見せるよう、黒・白の半透明を重ねる。
           ダーク側は Illustrator 標準のスピナー（［グリッドに分割］）で実測、明るい側は最も明るい段階（背景 約0.94）から逆算
           UI brightness has four levels with different backgrounds, so colors are translucent overlays that follow the
           dialog background. Dark values are measured from Illustrator's own spinner; light values derived for the lightest level */
        var STEPPER_FILL_COLOR        = STEPPER_UI_DARK ? [0, 0, 0, 0.10]  : [1, 1, 1, 0.50];  /* 地 / background */
        var STEPPER_FRAME_COLOR       = STEPPER_UI_DARK ? [1, 1, 1, 0.07]  : [0, 0, 0, 0.10];  /* 枠線 / frame */
        var STEPPER_PRESSED_COLOR     = STEPPER_UI_DARK ? [1, 1, 1, 0.12]  : [0, 0, 0, 0.13];  /* 押下中 / pressed */
        var STEPPER_CHEVRON_COLOR     = STEPPER_UI_DARK ? [1, 1, 1, 1]     : [0, 0, 0, 0.70];  /* 山形の線 / chevron */
        var STEPPER_DIM_FILL_COLOR    = STEPPER_UI_DARK ? [1, 1, 1, 0.035] : [1, 1, 1, 0.30];  /* 無効時の地 / background when disabled */
        var STEPPER_DIM_FRAME_COLOR   = STEPPER_UI_DARK ? [1, 1, 1, 0.035] : [0, 0, 0, 0.05];  /* 無効時の枠線（ダークは地と同じで見せない） / frame when disabled */
        var STEPPER_DIM_CHEVRON_COLOR = STEPPER_UI_DARK ? [1, 1, 1, 0.20]  : [0, 0, 0, 0.25];  /* 無効時の山形 / chevron when disabled */

        // -----------------------------------------
        // 数値欄を作る（外から呼ぶ関数） / Public API
        // -----------------------------------------
        /**
         * 「項目名・∧∨・入力欄」をひと組にした数値欄を追加する。
         * ↑↓キーでも∧∨と同じように増減する。直接入力した値も、フォーカスが外れたときに
         * 整数化・下限・上限・単位（「20 mm」の形）へそろえ、数値でなければ直前の値に戻す。
         * 四則演算（+ - * / と括弧）を入れると、確定時に計算した値にする。欄と違う単位で入れた値は欄の単位へ換算する（mm の欄に「1 in」→「25.4 mm」）
         * @param {Group|Panel} parent - 追加先
         * @param {Object} fieldOptions - label（コロン込みの項目名）/ labelWidth / text / characters /
         *     step / min / max / integer（true で整数のみ）/ unit / onStep
         * @returns {EditText} 入力欄（項目名は .fieldLabel、∧∨は .stepperGroup で参照できる）
         */
        function addSteppedField(parent, fieldOptions) {
            var fieldRowGroup = parent.add("group");
            fieldRowGroup.orientation = "row";
            fieldRowGroup.alignChildren = ["left", "center"];
            fieldRowGroup.spacing = STEPPER_FIELD_SPACING;

            var fieldLabel = fieldRowGroup.add("statictext", undefined, fieldOptions.label || "");
            if (fieldOptions.labelWidth) {
                fieldLabel.preferredSize.width = fieldOptions.labelWidth;
                fieldLabel.justify = "right";
            }

            /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
            var stepperInputGroup = fieldRowGroup.add("group");
            stepperInputGroup.orientation = "row";
            stepperInputGroup.alignChildren = ["left", "center"];
            stepperInputGroup.spacing = 0;
            stepperInputGroup.margins = 0;

            var numberInput;
            var stepperGroup = addStepper(stepperInputGroup, function () { return numberInput; }, fieldOptions);
            numberInput = stepperInputGroup.add("edittext", undefined, fieldOptions.text || "");
            numberInput.characters = fieldOptions.characters || 6;
            numberInput.fieldLabel = fieldLabel;
            numberInput.stepperGroup = stepperGroup;

            /* ↑↓キーも∧∨と同じ処理で増減する（増減量・下限・上限・単位・修飾キーをそろえる） / arrow keys share the stepper's logic */
            bindSteppedArrowKeys(numberInput, stepperGroup);

            /* 項目名のクリックで入力欄にフォーカスを移す / clicking the label focuses the field */
            fieldLabel.addEventListener("click", function () { focusNumberInput(numberInput); });

            /* 直接入力をそろえる。計算式は計算し、数値でなければ直前の値に戻す / normalize typed values; evaluate arithmetic, revert non-numbers */
            numberInput.lastValidText = numberInput.text;
            numberInput.onChange = function () {
                var value = evaluateArithmetic(numberInput.text, fieldOptions.unit);
                if (isNaN(value)) {
                    numberInput.text = numberInput.lastValidText;
                    return;
                }
                writeSteppedValue(numberInput, value, fieldOptions);
            };
            return numberInput;
        }

        /**
         * 数値欄の有効／無効を、項目名・∧∨ごとまとめて切り替える
         * @param {EditText} numberInput - addSteppedField() で作った入力欄
         * @param {boolean} isEnabled - 有効にするなら true
         * @returns {void}
         */
        function setSteppedFieldEnabled(numberInput, isEnabled) {
            numberInput.enabled = isEnabled;
            numberInput.fieldLabel.enabled = isEnabled;
            numberInput.stepperGroup.enabled = isEnabled;
            /* ∧∨は自作描画なので、描き直してディム表示を切り替える / redraw the custom-drawn buttons to update the dimming */
            for (var i = 0; i < numberInput.stepperGroup.children.length; i++) {
                redrawStepperGroup(numberInput.stepperGroup.children[i]);
            }
        }

        /**
         * 入力欄の値を増減する∧∨ボタンを、隙間なく縦に積んで追加する
         * @param {Group|Panel} parent - 追加先
         * @param {Function} getNumberInput - 対象の入力欄を返す関数（入力欄を∧∨より後に作れるよう、クリック時に引く）
         * @param {Object} stepOptions - step（増減量）/ min / max / integer / unit（例 " mm"）/ onStep(numberInput)
         * @returns {Group} ∧∨をまとめた group（.stepBy(direction) で同じ増減を呼べる）
         */
        function addStepper(parent, getNumberInput, stepOptions) {
            var stepperGroup = parent.add("group");
            stepperGroup.orientation = "column";
            stepperGroup.spacing = 0; /* 2つのボタンをつなげて1つの枠に見せる / join the buttons into one frame */
            stepperGroup.margins = [STEPPER_SIDE_MARGIN, 0, 0, 0]; /* 右は入力欄に突き合わせる / butt against the field on the right */
            stepperGroup.alignment = ["left", "center"];

            /**
             * 入力欄の値を増減する（shift を押しながらなら STEPPER_SHIFT_MULTIPLE の倍数へ、option なら STEPPER_OPTION_STEP ずつ。下限・上限で止める）
             * @param {number} direction - 増やすなら 1、減らすなら -1
             * @returns {void}
             */
            function stepBy(direction) {
                var numberInput = getNumberInput();
                if (!isStepperEnabledInTree(numberInput)) return; /* 入力欄か親が無効の間は動かさない */
                var value = evaluateArithmetic(numberInput.text, stepOptions.unit); /* 確定前の計算式も計算してから増減 / evaluate an uncommitted expression first */
                if (isNaN(value)) value = parseFloat(numberInput.text); /* 計算できなければ従来どおり先頭の数値 / fall back to the leading number */
                if (isNaN(value)) value = 0;
                writeSteppedValue(numberInput, computeSteppedValue(value, direction, stepOptions), stepOptions);
                if (stepOptions.onStep) stepOptions.onStep(numberInput);
            }

            /**
             * ∧∨を離したときに入力欄へフォーカスを移す（mousedown で移しても、離したときに外れる）
             * @param {Group} chevronButton - makeStepperChevronButton() で作ったボタン
             * @returns {Group} 渡したボタン
             */
            function focusInputOnRelease(chevronButton) {
                chevronButton.addEventListener("mouseup", function () {
                    var numberInput = getNumberInput();
                    if (isStepperEnabledInTree(numberInput)) focusNumberInput(numberInput);
                });
                return chevronButton;
            }

            /* 整数の欄では option＋クリックの0.1刻みが効かないので、説明から外す / integer fields have no 0.1 step */
            var upTooltip = stepOptions.integer ? LABELS.tooltip.stepUpInteger : LABELS.tooltip.stepUp;
            var downTooltip = stepOptions.integer ? LABELS.tooltip.stepDownInteger : LABELS.tooltip.stepDown;
            focusInputOnRelease(makeStepperChevronButton(stepperGroup, "up", function () { stepBy(1); })).helpTip = getLabel(upTooltip);
            focusInputOnRelease(makeStepperChevronButton(stepperGroup, "down", function () { stepBy(-1); })).helpTip = getLabel(downTooltip);
            stepperGroup.stepBy = stepBy; /* ↑↓キーからも同じ処理で増減できるよう公開 / shared with the arrow keys */
            stepperGroup.stepOptions = stepOptions; /* 確定時の計算で欄の単位を引けるよう公開 / lets the commit-time evaluation find the unit */
            return stepperGroup;
        }

        /**
         * 入力欄の↑↓キーを、∧∨と同じ処理で増減させる。ほかのキーは素通し。
         * あわせて、確定時に計算式・単位付きの値を計算して書き戻す（各スクリプトの onChange より先に呼ばれるので、onChange は計算後の値を読む）
         * @param {EditText} numberInput - 対象の入力欄
         * @param {Group} stepperGroup - addStepper() で作った∧∨
         * @returns {void}
         */
        function bindSteppedArrowKeys(numberInput, stepperGroup) {
            numberInput.addEventListener("keydown", function (event) {
                if (event.keyName !== "Up" && event.keyName !== "Down") return;
                stepperGroup.stepBy(event.keyName === "Up" ? 1 : -1);
                event.preventDefault(); /* カーソル移動を止める / keep the caret from moving */
            });
            numberInput.addEventListener("change", function () {
                var fieldUnit = stepperGroup.stepOptions ? stepperGroup.stepOptions.unit : undefined;
                var value = evaluateArithmetic(numberInput.text, fieldUnit);
                if (isNaN(value)) return; /* 計算できなければ各スクリプトの処理に任せる / leave it to the script's own handler */
                /* 式か、換算で値が変わったときだけ書き戻す（ただの数値は書式を崩さない） / rewrite only expressions and converted values */
                var hasOperator = /[*\/()\u00D7\u00F7\uFF0A\uFF0F\uFF08\uFF09]|[\d.\uFF10-\uFF19][^\d.\uFF10-\uFF19]*[+\-\u2212\uFF0B\uFF0D]/.test(numberInput.text);
                if (!hasOperator && value === parseFloat(numberInput.text)) return;
                numberInput.text = formatStepperNumber(value) + (fieldUnit || "");
            });
        }

        // -----------------------------------------
        // 値の計算 / Value helpers
        // -----------------------------------------
        /**
         * 押された修飾キーに応じて、1回分増減した値を返す
         * （shift なら STEPPER_SHIFT_MULTIPLE の倍数へ、option なら STEPPER_OPTION_STEP ずつ、それ以外は step の倍数へ（1.5→2、1.5→1）。
         * 整数の欄では option を無視して step の倍数へ）
         * @param {number} value - 元の値
         * @param {number} direction - 増やすなら 1、減らすなら -1
         * @param {Object} stepOptions - step（通常の増減量。省略時は 1）/ integer
         * @returns {number} 増減した値（下限・上限は未適用）
         */
        function computeSteppedValue(value, direction, stepOptions) {
            var keyState = ScriptUI.environment.keyboardState;
            if (keyState.shiftKey) return snapStepperToNextMultiple(value, STEPPER_SHIFT_MULTIPLE, direction);
            if (keyState.altKey && !stepOptions.integer) return value + direction * STEPPER_OPTION_STEP;
            return snapStepperToNextMultiple(value, stepOptions.step || 1, direction);
        }

        /**
         * 値を、指定した方向にある次の倍数へ移す（230→240、232→240、下げるときは 232→230、230→220）
         * @param {number} value - 元の値
         * @param {number} multiple - 倍数の単位（例 10）
         * @param {number} direction - 上げるなら 1、下げるなら -1
         * @returns {number} 移した値
         */
        function snapStepperToNextMultiple(value, multiple, direction) {
            /* 0.29 / 0.01 = 28.999… のような浮動小数の誤差で同じ値に戻らないよう、商を丸めてから切り捨て・切り上げる
               round the quotient first so float error (0.29 / 0.01 = 28.999…) does not step back to the same value */
            var quotient = Math.round(value / multiple * 1e6) / 1e6;
            if (direction > 0) return Math.round((Math.floor(quotient) + 1) * multiple * 1e6) / 1e6;
            return Math.round((Math.ceil(quotient) - 1) * multiple * 1e6) / 1e6;
        }

        /**
         * 値を下限・上限の範囲に収める
         * @param {number} value - 数値
         * @param {Object} rangeOptions - min / max（どちらも省略可）
         * @returns {number} 範囲に収めた値
         */
        function clampSteppedValue(value, rangeOptions) {
            if (rangeOptions.min !== undefined && value < rangeOptions.min) return rangeOptions.min;
            if (rangeOptions.max !== undefined && value > rangeOptions.max) return rangeOptions.max;
            return value;
        }

        /**
         * 入力欄の文字列を四則演算（+ - * / と括弧）として計算する。eval は使わない。
         * 数値の後ろの単位は UnitValue で欄の単位へ換算する（mm の欄に「1in」→ 25.4、「1p6」は1パイカ6ポイント）。単位のない数値は欄の単位とみなす。
         * 全角の数字・記号と × ÷ は半角に直す
         * @param {string} text - 入力欄の文字列
         * @param {string} [fieldUnit] - 欄の単位（例 " mm"。前後の空白は無視）
         * @returns {number} 欄の単位での計算結果（式として読めない・換算できない単位・0で割ったときは NaN）
         */
        function evaluateArithmetic(text, fieldUnit) {
            var source = String(text)
                .replace(/[！-～]/g, function (ch) { return String.fromCharCode(ch.charCodeAt(0) - 0xFEE0); })
                .replace(/×/g, "*")
                .replace(/÷/g, "/")
                .replace(/[−–—]/g, "-")
                .replace(/\s/g, "");
            if (source === "") return NaN;
            var fieldUnitKey = String(fieldUnit || "").replace(/^\s+|\s+$/g, "").toLowerCase();
            var fieldUnitValue = createStepperUnitValue(1, fieldUnitKey); /* 欄の単位の1単位（換算できない欄は null） / one field unit */
            var position = 0;

            /**
             * 加減算の並び（項 ± 項 …）を読む
             * @returns {number} 値（読めなければ NaN）
             */
            function readSum() {
                var total = readProduct();
                while (position < source.length && (source.charAt(position) === "+" || source.charAt(position) === "-")) {
                    var operator = source.charAt(position++);
                    var operand = readProduct();
                    total = (operator === "+") ? total + operand : total - operand;
                }
                return total;
            }

            /**
             * 乗除算の並び（因子 × 因子 …）を読む
             * @returns {number} 値（読めなければ NaN）
             */
            function readProduct() {
                var total = readFactor();
                while (position < source.length && (source.charAt(position) === "*" || source.charAt(position) === "/")) {
                    var operator = source.charAt(position++);
                    var operand = readFactor();
                    if (operator === "/" && operand === 0) return NaN;
                    total = (operator === "*") ? total * operand : total / operand;
                }
                return total;
            }

            /**
             * 符号付きの数値（単位付きなら欄の単位へ換算）か、括弧で囲んだ式を読む
             * @returns {number} 値（読めなければ NaN）
             */
            function readFactor() {
                var ch = source.charAt(position);
                if (ch === "+" || ch === "-") {
                    position++;
                    var signedValue = readFactor();
                    return (ch === "-") ? -signedValue : signedValue;
                }
                if (ch === "(") {
                    position++;
                    var innerValue = readSum();
                    if (source.charAt(position) !== ")") return NaN;
                    position++;
                    return innerValue;
                }
                var numberMatch = /^(\d+\.?\d*|\.\d+)/.exec(source.substring(position));
                if (!numberMatch) return NaN;
                position += numberMatch[0].length;
                return readUnitSuffix(parseFloat(numberMatch[0]));
            }

            /**
             * 数値の直後の単位を読み、欄の単位へ換算する
             * @param {number} value - 単位の前の数値
             * @returns {number} 欄の単位での値（換算できない単位なら NaN）
             */
            function readUnitSuffix(value) {
                var unitMatch = /^([A-Za-z]+|%|°)/.exec(source.substring(position));
                if (!unitMatch) return value; /* 単位なしは欄の単位 / no unit means the field's unit */
                position += unitMatch[0].length;
                var unitKey = unitMatch[0].toLowerCase();
                if (unitKey === fieldUnitKey) return value;
                var typedValue = createStepperUnitValue(value, unitKey);
                if (!typedValue || !fieldUnitValue) return NaN; /* 知らない単位・単位のない欄 / unknown unit or unitless field */
                var points = typedValue.as("pt");
                /* 「1p6」＝1パイカ6ポイント / pica-point notation */
                if (unitKey === "p") {
                    var pointMatch = /^(\d+\.?\d*|\.\d+)/.exec(source.substring(position));
                    if (pointMatch) {
                        position += pointMatch[0].length;
                        points += parseFloat(pointMatch[0]);
                    }
                }
                return points / fieldUnitValue.as("pt");
            }

            var result = readSum();
            if (position !== source.length || !isFinite(result)) return NaN; /* 読み残しがあれば式として不正 / leftovers mean a malformed expression */
            return result;
        }

        /**
         * 数値と単位から UnitValue を作る。Q・H・p は STEPPER_UNIT_ALIASES で UnitValue の単位に読み替える。
         * %（percent）は基準の長さが無いと換算できないので扱わない
         * @param {number} value - 数値
         * @param {string} unitKey - 単位（小文字。例 "mm"、"inches"、"q"）
         * @returns {UnitValue|null} UnitValue（UnitValue が知らない単位・空・% なら null）
         */
        function createStepperUnitValue(value, unitKey) {
            if (unitKey === "" || unitKey === "%") return null;
            var alias = STEPPER_UNIT_ALIASES[unitKey];
            var unitValue = alias ? new UnitValue(value * alias.amount, alias.unit) : new UnitValue(value, unitKey);
            if (unitValue.type === "?" || unitValue.type === "%") return null; /* 知らない単位は例外にならず "?" になる。"percent" も除く / unknown units become "?" */
            return unitValue;
        }

        /**
         * 値を整数化・下限・上限でそろえ、単位を付けて入力欄に書き込む（直前の正しい値としても控える）
         * @param {EditText} numberInput - 書き込む入力欄
         * @param {number} value - 数値
         * @param {Object} valueOptions - integer / min / max / unit（どれも省略可）
         * @returns {void}
         */
        function writeSteppedValue(numberInput, value, valueOptions) {
            numberInput.text = formatSteppedValue(value, valueOptions);
            numberInput.lastValidText = numberInput.text;
        }

        /**
         * 値を整数化・下限・上限でそろえ、丸めて単位を付けた表示用の文字列にする。
         * 整数化してから下限で止めるので、「整数・下限1」の欄に 0.4 が入っても 1 になる
         * @param {number} value - 数値
         * @param {Object} valueOptions - integer / min / max / unit（どれも省略可）
         * @returns {string} 入力欄に入れる文字列（例 "20 mm"）
         */
        function formatSteppedValue(value, valueOptions) {
            if (valueOptions.integer) value = Math.round(value);
            return formatStepperNumber(clampSteppedValue(value, valueOptions)) + (valueOptions.unit || "");
        }

        /**
         * 小数第2位で丸めた数値を文字列で返す
         * @param {number} value - 数値
         * @returns {string} 表示用の数値文字列
         */
        function formatStepperNumber(value) {
            return String(Math.round(value * 100) / 100);
        }

        // -----------------------------------------
        // ∧∨ボタンの描画 / Drawing
        // -----------------------------------------
        /**
         * 山形（∧／∨）の極小ボタンを作成する。
         * 上下2つを隙間なく積んで1つの枠に見えるよう、枠線は外側の辺だけ描き（上ボタンは上側、下ボタンは下側）、
         * 継ぎ目に線は引かない
         * @param {Group|Panel} parent - 追加先
         * @param {string} direction - "up" または "down"
         * @param {Function} onClickFn - クリック時の処理
         * @returns {Group} ボタンとして使う group
         */
        function makeStepperChevronButton(parent, direction, onClickFn) {
            var buttonWidth = STEPPER_BUTTON_WIDTH;
            var buttonHeight = STEPPER_BUTTON_HEIGHT;
            var isUp = (direction === "up");
            var chevronBox = parent.add("group");
            chevronBox.margins = 0;
            chevronBox.spacing = 0;
            chevronBox.preferredSize = [buttonWidth, buttonHeight];
            chevronBox.minimumSize = [buttonWidth, buttonHeight];
            chevronBox.maximumSize = [buttonWidth, buttonHeight];
            chevronBox.isPressed = false;
            chevronBox.isStepperButton = true; /* redrawSteppersIn() の目印 / marker for redrawSteppersIn() */

            chevronBox.onDraw = function () {
                var boxGraphics = chevronBox.graphics;
                /* 自作描画は自動でディムにならないため、無効なら薄い色で描く。親の無効化は子の enabled に出ないので親も見る
                   Custom drawing is not dimmed automatically; the parent's state does not reach the child's enabled */
                var isDimmed = !isStepperEnabledInTree(chevronBox);

                /* 枠線の内側の地（押下中は押下色） / background inside the frame, pressed color while pressed */
                var fillColor = isDimmed ? STEPPER_DIM_FILL_COLOR : (chevronBox.isPressed ? STEPPER_PRESSED_COLOR : STEPPER_FILL_COLOR);
                boxGraphics.newPath();
                boxGraphics.rectPath(1, isUp ? 1 : 0, buttonWidth - 2, buttonHeight - 1);
                boxGraphics.fillPath(boxGraphics.newBrush(boxGraphics.BrushType.SOLID_COLOR, fillColor));

                drawStepperFrame(boxGraphics, buttonWidth, buttonHeight, isUp, isDimmed ? STEPPER_DIM_FRAME_COLOR : STEPPER_FRAME_COLOR);
                drawStepperChevron(boxGraphics, buttonWidth, buttonHeight, isUp, isDimmed ? STEPPER_DIM_CHEVRON_COLOR : STEPPER_CHEVRON_COLOR);
            };

            /**
             * 押下状態を変えて描き直す
             * @param {boolean} isPressed - 押下中なら true
             * @returns {void}
             */
            function repaint(isPressed) {
                if (chevronBox.isPressed === isPressed) return;
                chevronBox.isPressed = isPressed;
                redrawStepperGroup(chevronBox);
            }
            chevronBox.addEventListener("mousedown", function () {
                if (!isStepperEnabledInTree(chevronBox)) return;
                repaint(true);
                if (onClickFn) onClickFn();
            });
            chevronBox.addEventListener("mouseup", function () { repaint(false); });
            /* 押したまま外へ出たときも押下色を残さない / reset when the pointer leaves while pressed */
            chevronBox.addEventListener("mouseout", function () { repaint(false); });
            return chevronBox;
        }

        /**
         * 外側の辺だけの枠を描く（角は丸める）。継ぎ目側は開けておき、上下2つで1つの枠に見せる。
         * ScriptUI は円弧を描けないため、角丸は短い線分で近似する
         * @param {ScriptUIGraphics} boxGraphics - 描画先
         * @param {number} boxWidth - ボタンの幅
         * @param {number} boxHeight - ボタンの高さ
         * @param {boolean} isUp - 上のボタンなら true（上側に枠を描く）
         * @param {number[]} frameColor - [r, g, b, a]
         * @returns {void}
         */
        function drawStepperFrame(boxGraphics, boxWidth, boxHeight, isUp, frameColor) {
            var frameLeft = 0.5;
            var frameRight = boxWidth - 0.5;
            var outerY = isUp ? 0.5 : boxHeight - 0.5;
            var seamY = isUp ? boxHeight : 0;
            var towardSeam = isUp ? 1 : -1; /* 外側の辺から継ぎ目へ向かう向き / direction from the outer edge to the seam */
            var radius = STEPPER_CORNER_RADIUS;
            var arcSteps = 4; /* 角丸1つを何本の線分で近似するか / segments per corner */
            var angle, k;

            boxGraphics.newPath();
            boxGraphics.moveTo(frameLeft, seamY);
            /* 左の角丸 / left corner */
            for (k = 0; k <= arcSteps; k++) {
                angle = (Math.PI / 2) * k / arcSteps;
                boxGraphics.lineTo(frameLeft + radius - radius * Math.cos(angle), outerY + towardSeam * (radius - radius * Math.sin(angle)));
            }
            /* 右の角丸 / right corner */
            for (k = 0; k <= arcSteps; k++) {
                angle = (Math.PI / 2) * k / arcSteps;
                boxGraphics.lineTo(frameRight - radius + radius * Math.sin(angle), outerY + towardSeam * (radius - radius * Math.cos(angle)));
            }
            boxGraphics.lineTo(frameRight, seamY);
            boxGraphics.strokePath(boxGraphics.newPen(boxGraphics.PenType.SOLID_COLOR, frameColor, 1));
        }

        /**
         * 山形（∧／∨）を描く。文字グリフの▲▼は上下で大きさやベースラインが揃わないため、線で描く
         * @param {ScriptUIGraphics} boxGraphics - 描画先
         * @param {number} boxWidth - ボタンの幅
         * @param {number} boxHeight - ボタンの高さ
         * @param {boolean} isUp - ∧なら true、∨なら false
         * @param {number[]} chevronColor - [r, g, b, a]
         * @returns {void}
         */
        function drawStepperChevron(boxGraphics, boxWidth, boxHeight, isUp, chevronColor) {
            var centerX = boxWidth / 2;
            var centerY = isUp ? boxHeight / 2 + 0.5 : boxHeight / 2 - 0.5; /* 継ぎ目から少し離す / nudged away from the seam */
            var halfWidth = 3.6; /* 山形の半幅（高さ1.8に対して開き約127°） / half width of the chevron */
            var tipOffsetY = isUp ? -1.8 : 1.8; /* 頂点の中心からのずれ（上向きは上、下向きは下） */
            boxGraphics.newPath();
            boxGraphics.moveTo(centerX - halfWidth, centerY - tipOffsetY);
            boxGraphics.lineTo(centerX, centerY + tipOffsetY);
            boxGraphics.lineTo(centerX + halfWidth, centerY - tipOffsetY);
            boxGraphics.strokePath(boxGraphics.newPen(boxGraphics.PenType.SOLID_COLOR, chevronColor, 1.2));
        }

        /**
         * 入力欄にフォーカスを移す
         * @param {EditText} numberInput - 対象の入力欄
         * @returns {void}
         */
        function focusNumberInput(numberInput) {
            numberInput.active = false; /* 一度外さないとフォーカスが移らないことがある / reset first or focus may not move */
            numberInput.active = true;
        }

        /**
         * コントロールと、その親をたどってすべて有効かを返す（親の無効化は子の enabled に出ない）
         * @param {Object} control - 対象のコントロール
         * @returns {boolean} すべて有効なら true
         */
        function isStepperEnabledInTree(control) {
            for (var node = control; node; node = node.parent) {
                if (!node.enabled) return false;
            }
            return true;
        }

        /**
         * コンテナ以下にある∧∨ボタンをすべて描き直す。行やパネルの enabled を切り替えたあとに呼ぶ
         * @param {Object} container - 行・グループ・パネルなど
         * @returns {void}
         */
        function redrawSteppersIn(container) {
            if (!container.children) return;
            /* 表示前は show() のときに描かれるので、木をたどらない / before the window is shown, show() draws them anyway */
            if (!isStepperWindowVisible(container)) return;
            for (var i = 0; i < container.children.length; i++) {
                var child = container.children[i];
                if (child.isStepperButton) redrawStepperGroup(child);
                else redrawSteppersIn(child);
            }
        }

        /**
         * group の onDraw を呼び直す。group には notify() が無いため、隠して再表示して描き直させる
         * @param {Group} targetGroup - 描き直す group
         * @returns {void}
         */
        function redrawStepperGroup(targetGroup) {
            /* 表示前の hide/show は1回ごとにレイアウトし直して遅い / before show, each hide/show relayouts the window and is slow */
            if (!isStepperWindowVisible(targetGroup)) return;
            targetGroup.hide();
            targetGroup.show();
        }

        /**
         * コントロールのあるウィンドウが表示中かを返す（表示前の描き直しを省くため）
         * @param {Object} control - コントロール・グループ・ウィンドウ
         * @returns {boolean} 表示中なら true（判定できなければ true）
         */
        function isStepperWindowVisible(control) {
            var ownerWindow = control.window || control;
            return ownerWindow.visible !== false;
        }

        // ステップボタン（再利用パーツ）ここまで / End of the reusable stepper

        // ローカライズ（再利用パーツ） / Localization (reusable)

        /**
         * UI の言語を返す（"ja" で始まるロケールは日本語、それ以外は英語）
         * @returns {string} "ja" または "en"
         */
        function getCurrentLang() {
            return (String($.locale || "").indexOf("ja") === 0) ? "ja" : "en";
        }

        var uiLang = getCurrentLang();

        /**
         * LABELS から今の UI 言語の文言を取り出す。
         * @param {string|Object} labelRef - "dialog.title" のようなパス、または { ja, en }
         * @param {Object|Array} [placeholderValues] - { name: 値 } なら {name} を、[値, …] なら %1, %2 … を差し込む
         * @returns {string} 文言。パスが見つからなければパスの文字列、{ ja, en } が無ければ空文字
         */
        function getLabel(labelRef, placeholderValues) {
            var labelEntry = labelRef;
            if (typeof labelRef === "string") {
                var labelPathKeys = labelRef.split(".");
                labelEntry = LABELS;
                for (var i = 0; i < labelPathKeys.length && labelEntry != null; i++) {
                    labelEntry = labelEntry[labelPathKeys[i]];
                }
            }
            var labelString;
            if (typeof labelEntry === "string") labelString = labelEntry;
            else if (labelEntry != null && labelEntry[uiLang] != null) labelString = labelEntry[uiLang];
            else if (labelEntry != null && labelEntry.en != null) labelString = labelEntry.en;
            else return (typeof labelRef === "string") ? labelRef : "";
            return fillLabelPlaceholders(String(labelString), placeholderValues);
        }

        /**
         * 項目名の文言の末尾にコロンを付ける（日本語は半角スペース＋半角コロン「 :」、英語は「:」。Illustrator の線パネルなどの項目名に合わせる）
         * @param {string|Object} labelRef - getLabel と同じ
         * @param {Object|Array} [placeholderValues] - getLabel と同じ
         * @returns {string} コロン付きの文言
         */
        function labelText(labelRef, placeholderValues) {
            return getLabel(labelRef, placeholderValues) + (uiLang === "ja" ? " :" : ":");
        }

        /**
         * 「項目名 : 値」の1行を返す（日本語は「件数 : 5」、英語は「Count: 5」。どちらもコロンのあとに空白を入れる）
         * @param {string|Object} labelRef - getLabel と同じ
         * @param {string|number} value - コロンのあとに続ける値
         * @returns {string} 項目名と値をつないだ文字列
         */
        function labelValueText(labelRef, value) {
            return labelText(labelRef) + " " + value;
        }

        /**
         * 文言の {name} や %1 に値を差し込む
         * @param {string} labelString - 文言
         * @param {Object|Array} [placeholderValues] - { name: 値 } または [値, …]
         * @returns {string} 差し込んだ文言
         */
        function fillLabelPlaceholders(labelString, placeholderValues) {
            if (placeholderValues == null) return labelString;
            if (placeholderValues instanceof Array) {
                /* 大きい番号から置き換え、%1 が %10 の一部を置き換えないようにする / Replace from the highest index so %1 does not eat into %10 */
                for (var i = placeholderValues.length; i >= 1; i--) {
                    labelString = labelString.split("%" + i).join(String(placeholderValues[i - 1]));
                }
                return labelString;
            }
            for (var placeholderKey in placeholderValues) {
                if (!placeholderValues.hasOwnProperty(placeholderKey)) continue;
                labelString = labelString.split("{" + placeholderKey + "}").join(String(placeholderValues[placeholderKey]));
            }
            return labelString;
        }

        // ローカライズ（再利用パーツ）ここまで / End of the reusable localization

        /* 日英ラベル定義 / Japanese-English label definitions */
        var LABELS = {
            tipPreset: { ja: "保存した組み方を読み込みます。", en: "Loads a saved table style." },
            tipUseGutter: { ja: "列のあいだにアキを入れます。幅は右の欄で指定します。", en: "Adds a gutter between columns. The field on the right sets its width." },
            tipGutter: { ja: "列のあいだのアキの幅です。", en: "Width of the gutter between columns." },
            tipHeaderRow: { ja: "1行目を見出し行として扱います。", en: "Treats the first row as a header." },
            tipFill: { ja: "セルに背景色を敷きます。", en: "Fills the cells with a background color." },
            tipFillJoinRow: { ja: "行内のセルをつなげて、1本の帯として塗ります。", en: "Merges the cells in a row and fills them as one band." },
            tipZebra: { ja: "1行おきに色を変えて縞模様にします。", en: "Alternates the fill row by row." },
            tipFillHeaderOnly: { ja: "見出し行だけを塗ります。", en: "Fills the header row only." },
            tipRule: { ja: "セルの境にケイ線を引きます。", en: "Draws rules between the cells." },
            tipVruleNone: { ja: "縦のケイ線は引きません。", en: "Draws no vertical rules." },
            tipVruleGapsOnly: { ja: "アキのある位置だけに縦のケイ線を引きます。", en: "Draws vertical rules only where there is a gutter." },
            tipVruleAll: { ja: "すべての列の境に縦のケイ線を引きます。", en: "Draws a vertical rule between every column." },
            tipPreview: { ja: "結果を画面で確認します。キャンセルすると元に戻ります。", en: "Shows the result on the canvas. Cancel restores the original state." },
            previewLabel: { ja: "プレビュー", en: "Preview" },
            dialogTitle: {
                ja: "表組み化",
                en: "Tabularize"
            },
            vRulePanel: {
                ja: "線",
                en: "Strokes"
            },
            fillPanel: {
                ja: "塗り",
                en: "Fill"
            },
            fillCheck: {
                ja: "塗り",
                en: "Fill"
            },
            fillOptionPanel: {
                ja: "オプション",
                en: "Options"
            },
            zebra: {
                ja: "ゼブラ",
                en: "Zebra"
            },
            fillJoinRow: {
                ja: "行方向に連結",
                en: "Join by row"
            },
            fillHeaderOnly: {
                ja: "ヘッダー行のみ",
                en: "Header only"
            },
            ruleCheck: {
                ja: "線",
                en: "Rules"
            },
            fillNone: {
                ja: "塗りなし",
                en: "No fill"
            },
            fillOnly: {
                ja: "塗りのみ",
                en: "Fill only"
            },
            fillAndRule: {
                ja: "塗りとケイ",
                en: "Fill + rules"
            },
            gutter: {
                ja: "ガター",
                en: "Gutter"
            },
            useGutter: {
                ja: "ガター",
                en: "Gutter"
            },
            headerRow: {
                ja: "1行目をヘッダー行にする",
                en: "Treat first row as header"
            },
            gapsOnly: {
                ja: "列間のみ",
                en: "Gaps only"
            },
            all: {
                ja: "すべて",
                en: "All"
            },
            none: {
                ja: "なし",
                en: "None"
            },
            vRuleLabel: {
                ja: "縦ケイ",
                en: "Vertical"
            },
            cancel: {
                ja: "キャンセル",
                en: "Cancel"
            },
            ok: {
                ja: "OK",
                en: "OK"
            },
            preset: {
                ja: "プリセット",
                en: "Preset"
            },
            alertOpenDoc: {
                ja: "ドキュメントを開いてください。",
                en: "Please open a document."
            },
            alertSelectObj: {
                ja: "オブジェクトを選択してください。",
                en: "Please select objects."
            },
            optionPanel: {
                ja: "オプション",
                en: "Options"
            },
            /* ステップボタン / Stepper buttons */
            tooltip: {
                stepUp: {
                    ja: "値を増やす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
                    en: "Increase (Shift-click to snap to 10s, Option-click by 0.1)"
                },
                stepDown: {
                    ja: "値を減らす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
                    en: "Decrease (Shift-click to snap to 10s, Option-click by 0.1)"
                },
                stepUpInteger: { ja: "値を増やす（shift＋クリックで10の倍数へ）", en: "Increase (Shift-click to snap to 10s)" },
                stepDownInteger: { ja: "値を減らす（shift＋クリックで10の倍数へ）", en: "Decrease (Shift-click to snap to 10s)" }
            }
        };

        /* 単位ユーティリティ / Unit utilities */

        /* 単位コードに対応する表示ラベルと、1単位あたりのポイント数
           Unit code -> display label and points per unit */
        var UNITS = [
            { label: "in",    pointsPerUnit: 72 },                /* 0 */
            { label: "mm",    pointsPerUnit: 72 / 25.4 },         /* 1 */
            { label: "pt",    pointsPerUnit: 1 },                 /* 2 */
            { label: "pica",  pointsPerUnit: 12 },                /* 3 */
            { label: "cm",    pointsPerUnit: 72 / 2.54 },         /* 4 */
            { label: "Q",     pointsPerUnit: 72 / 25.4 * 0.25 },  /* 5 */
            { label: "px",    pointsPerUnit: 1 },                 /* 6 */
            { label: "ft/in", pointsPerUnit: 72 * 12 },           /* 7 */
            { label: "m",     pointsPerUnit: 72 / 25.4 * 1000 },  /* 8 */
            { label: "yd",    pointsPerUnit: 72 * 36 },           /* 9 */
            { label: "ft",    pointsPerUnit: 72 * 12 }            /* 10 */
        ];

        /* 単位コード5を「歯（H）」と表示する環境設定キー。文字サイズ（text/units）だけ「級（Q）」
           Preference keys that show unit code 5 as H; only the type size (text/units) shows Q */
        var HA_UNIT_PREF_KEYS = { "rulerType": true, "strokeUnits": true, "text/asianunits": true };

        /**
         * 環境設定キーの単位を返す
         * @param {string} [prefKey] - "rulerType"（既定）/ "strokeUnits" / "text/units" / "text/asianunits"
         * @returns {{code: number, label: string, pointsPerUnit: number}} 単位の情報
         */
        function getUnitInfo(prefKey) {
            var unitKey = prefKey || "rulerType";
            var unitCode = app.preferences.getIntegerPreference(unitKey);
            /* 未知のコードは pt に寄せる / unknown codes fall back to points */
            var unit = UNITS[unitCode] || UNITS[2];
            /* 級（Q）と歯（H）は同じ長さだが、文字サイズは「Q」、距離は「H」と呼び分ける */
            var label = (unitCode === 5 && HA_UNIT_PREF_KEYS[unitKey]) ? "H" : unit.label;
            return { code: unitCode, label: label, pointsPerUnit: unit.pointsPerUnit };
        }

        /**
         * 単位の値を pt に換算する
         * @param {number} value - 単位の値
         * @param {{pointsPerUnit: number}} unit - getUnitInfo() の戻り値か UNITS[i]
         * @returns {number} pt の値
         */
        function unitToPt(value, unit) {
            return value * unit.pointsPerUnit;
        }

        /**
         * pt の値を単位の値に換算する
         * @param {number} ptValue - pt の値
         * @param {{pointsPerUnit: number}} unit - getUnitInfo() の戻り値か UNITS[i]
         * @returns {number} 単位の値
         */
        function ptToUnit(ptValue, unit) {
            return ptValue / unit.pointsPerUnit;
        }

        /* 設定項目 / Settings */
        var lineWeightMM = 0.1; // 線の太さ (mm) ※細めが良い場合は0.1など
        var paddingMM = 0.0;    // テキストの左右に少し余白を持たせるか (mm)
        // ----------------

        var lineWeightPt = unitToPt(lineWeightMM, UNITS[1]);
        var paddingPt = unitToPt(paddingMM, UNITS[1]);
        var HEADER_LINE_WEIGHT_MM = 0.3; // チェックON時、上から1本目と2本目だけ太くする(mm)
        var headerLineWeightPt = unitToPt(HEADER_LINE_WEIGHT_MM, UNITS[1]);

        // --- Shared document/layer/color references (must be declared to avoid ReferenceError in ExtendScript) ---
        var doc = null;
        var currentSelection = null;
        var baseLayer = null;
        var lineLayer = null;
        var fillLayer = null;

        var blackColor = null;
        var fillGray = null;
        var fillGrayHeader = null;
        var fillGrayHeaderZebra = null;
        var fillGrayZebra = null;

        // ドキュメントチェックと選択チェックをダイアログより前に移動
        // 横罫ガターなど単位周辺の初期値計算はこのまま

        // =========================================
        // レイアウト / Layout
        // =========================================

        // UIレイアウト（再利用パーツ） / UI layout (reusable)

        /* ウィンドウ・パネルの余白と間隔 / Window & panel margins and spacing */
        var WINDOW_MARGINS = 16;                 /* ウィンドウ外周の余白 / window margin */
        var WINDOW_SPACING = 12;                 /* ウィンドウ内の要素間隔 / window spacing */
        var PANEL_MARGINS  = [16, 20, 16, 12];   /* パネル余白 [左,上,右,下] / panel margins */
        var PANEL_SPACING  = 12;                 /* パネル内の要素間隔 / panel spacing */
        var COLUMN_SPACING = 12;                 /* 2カラムの間隔 / gap between columns */
        var TAB_MARGINS    = [15, 20, 5, 10];    /* タブ余白 [左,上,右,下] / tab margins */

        /**
         * ウィンドウの共通設定
         * @param {Window} targetWindow - 対象のウィンドウ
         * @param {number} [spacing] - 要素間隔（省略時は WINDOW_SPACING）
         * @returns {void}
         */
        function setupWindow(targetWindow, spacing) {
            targetWindow.orientation = "column";
            targetWindow.alignChildren = "fill";
            targetWindow.margins = WINDOW_MARGINS;
            targetWindow.spacing = (typeof spacing === "number") ? spacing : WINDOW_SPACING;
        }

        /**
         * パネルの共通設定（子は幅いっぱい。ボタンは alignment = "left" で広げない）
         * @param {Panel} targetPanel - 対象のパネル
         * @param {number} [spacing] - 要素間隔（省略時は PANEL_SPACING）
         * @returns {void}
         */
        function setupPanel(targetPanel, spacing) {
            targetPanel.orientation = "column";
            targetPanel.alignChildren = ["fill", "top"];
            targetPanel.alignment = "fill";
            targetPanel.margins = PANEL_MARGINS;
            targetPanel.spacing = (typeof spacing === "number") ? spacing : PANEL_SPACING;
        }

        /**
         * タブの共通設定
         * @param {Tab} targetTab - 対象のタブ
         * @param {number} [spacing] - 要素間隔（省略時は変えない）
         * @returns {void}
         */
        function setupTab(targetTab, spacing) {
            targetTab.orientation = "column";
            targetTab.alignChildren = "fill";
            targetTab.margins = TAB_MARGINS;
            if (typeof spacing === "number") targetTab.spacing = spacing;
        }

        /**
         * 横並びの行グループの共通設定（ボタン列など）。
         * alignment と alignChildren を対で指定し、中のボタンが横に伸びたり天地がずれたりしないようにする
         * @param {Group} rowGroup - 対象のグループ
         * @param {string|string[]} [rowAlignment] - 横方向の alignment（省略時は "left"）。配列ならそのまま使う
         * @param {number} [spacing] - 要素間隔（省略時は PANEL_SPACING）
         * @returns {void}
         */
        function setupRow(rowGroup, rowAlignment, spacing) {
            rowGroup.orientation = "row";
            rowGroup.alignment = (rowAlignment instanceof Array) ? rowAlignment : [rowAlignment || "left", "center"];
            rowGroup.alignChildren = ["left", "center"];
            rowGroup.spacing = (typeof spacing === "number") ? spacing : PANEL_SPACING;
        }

        /**
         * ボタンの高さを指定した px だけ詰める（レイアウトが決まったあとに呼ぶ）
         * @param {Button} targetButton - 対象のボタン
         * @param {number} trimPixels - 詰める量（px）
         * @returns {void}
         */
        function trimButtonHeight(targetButton, trimPixels) {
            /* レイアウト前は size が無い / size is not set until the layout runs */
            if (!targetButton.size) return;
            targetButton.size = [targetButton.size.width, targetButton.size.height - trimPixels];
        }

        // UIレイアウト（再利用パーツ）ここまで / End of the reusable UI layout

        // ダイアログの位置と不透明度（再利用パーツ） / Dialog position and opacity (reusable)

        var DIALOG_OPACITY = 0.98;       /* ダイアログの不透明度 / dialog opacity */
        var DIALOG_AVOID_MARGIN = 60;    /* 選択範囲の推定位置の両側に取る余裕（px）/ margin on each side of the estimated selection (px) */
        var DIALOG_AVOID_MAX_ITEMS = 100; /* 選択範囲を測るオブジェクトの上限 / max items measured for the selection bounds */

        /**
         * ダイアログの不透明度を設定し、前回閉じた位置で開いて、動かした位置を記録するようにする。
         * 開く位置が選択中のオブジェクトに重なりそうなときは、左右の反対側へずらす（Illustrator のみ）。
         * 既存の onShow / onMove / onClose は先に呼んでから、位置の復元・記録を行う。
         * @param {Window} dialog - 対象のダイアログ
         * @param {string} storageKey - 位置を覚えるキー（ふつうは SCRIPT_NAME）
         * @returns {void}
         */
        function prepareDialogWindow(dialog, storageKey) {
            /* 同じダイアログを開き直すときは、選択範囲を測り直すだけにする（ハンドラーを重ねない）
               When the same dialog is shown again, only re-measure the selection (don't stack handlers) */
            if (dialog.dialogWindowState) {
                dialog.dialogWindowState.selectionSpan = getSelectionViewSpan();
                dialog.dialogWindowState.avoidedLocation = null;
                return;
            }
            var locationKey = "__" + storageKey + "_DialogLocation";
            var previousOnShow = dialog.onShow;
            var previousOnMove = dialog.onMove;
            var previousOnClose = dialog.onClose;
            var windowState = {
                selectionSpan: getSelectionViewSpan(), /* 選択範囲は show() の前に測る / measured before show() */
                screenWidth: null,                     /* 最初に開いたときに推定する / estimated on the first show */
                avoidedLocation: null                  /* 避けるためにずらした位置（記録しない）/ location set to avoid the selection (not remembered) */
            };
            dialog.dialogWindowState = windowState;

            dialog.opacity = DIALOG_OPACITY;

            /* 今の位置を記録する / Remember the current location */
            function rememberDialogLocation() {
                var currentLocation = [dialog.location[0], dialog.location[1]];
                var avoidedLocation = windowState.avoidedLocation;
                if (avoidedLocation && currentLocation[0] === avoidedLocation[0] && currentLocation[1] === avoidedLocation[1]) return;
                $.global[locationKey] = currentLocation;
            }

            dialog.onShow = function () {
                /* 最初に開くときの既定の位置は画面の横中央なので、画面の幅を逆算できる。2回目からは前回の位置なので使い回す
                   On the first show the default location is centered horizontally, which gives the screen width; reuse it afterwards */
                if (windowState.screenWidth === null) windowState.screenWidth = dialog.location[0] * 2 + dialog.bounds.width;
                if (previousOnShow) previousOnShow.apply(this, arguments);
                /* $.screens は実際の画面の大きさと合わない（Mac で 1280×524 など）ので、画面内かは判定しない
                   $.screens does not match the real display (e.g. 1280x524 on a Mac), so no on-screen check */
                var savedLocation = $.global[locationKey];
                if (savedLocation) dialog.location = [savedLocation[0], savedLocation[1]];
                if (windowState.selectionSpan) {
                    var avoidLeft = findDialogLeftAvoidingSelection(dialog.location[0], dialog.bounds.width, windowState.screenWidth, windowState.selectionSpan);
                    if (avoidLeft !== null) {
                        dialog.location = [avoidLeft, dialog.location[1]];
                        /* 代入後の値で比べる（丸められることがある）/ Compare with the value after assignment, which may be rounded */
                        windowState.avoidedLocation = [dialog.location[0], dialog.location[1]];
                    }
                }
            };
            dialog.onMove = function () {
                if (previousOnMove) previousOnMove.apply(this, arguments);
                rememberDialogLocation();
            };
            dialog.onClose = function () {
                rememberDialogLocation();
                /* false を返すと閉じるのを取りやめるので、戻り値は元の onClose のものを返す
                   Returning false cancels the close, so pass the original onClose result through */
                if (previousOnClose) return previousOnClose.apply(this, arguments);
            };
        }

        /**
         * 選択中のオブジェクトが、ドキュメントの表示域の左端から画面上で何 px の範囲にあるかを返す。
         * @returns {{left: number, right: number, viewWidth: number}|null} 選択が無い・測れないときは null
         */
        function getSelectionViewSpan() {
            try {
                if (app.name !== "Adobe Illustrator" || !app.documents.length) return null;
                var targetDoc = app.activeDocument;
                var selectedItems = targetDoc.selection;
                /* 文字ツールで文字を選択しているときは TextRange が返り、[0] が無い / Selecting characters with the Type tool returns a TextRange, which has no [0] */
                if (!selectedItems || selectedItems.typename === "TextRange" || !selectedItems.length || !selectedItems[0].visibleBounds) return null;
                var itemCount = Math.min(selectedItems.length, DIALOG_AVOID_MAX_ITEMS);
                var spanLeft = Infinity;
                var spanRight = -Infinity;
                for (var i = 0; i < itemCount; i++) {
                    var itemBounds = selectedItems[i].visibleBounds;
                    if (itemBounds[0] < spanLeft) spanLeft = itemBounds[0];
                    if (itemBounds[2] > spanRight) spanRight = itemBounds[2];
                }
                var activeView = targetDoc.activeView; /* 複数ウィンドウで開いていても今のウィンドウ / the current window even with multiple windows */
                var viewBounds = activeView.bounds;
                var zoom = activeView.zoom;
                var viewWidth = (viewBounds[2] - viewBounds[0]) * zoom;
                /* 表示域の外にはみ出した部分は数えない / Ignore the part outside the view */
                var left = Math.max(0, (spanLeft - viewBounds[0]) * zoom);
                var right = Math.min(viewWidth, (spanRight - viewBounds[0]) * zoom);
                if (right <= left) return null;
                return { left: left, right: right, viewWidth: viewWidth };
            } catch (e) {
                /* テキスト編集中など測れないときは避けない / Do not avoid when it cannot be measured, e.g. while editing text */
                return null;
            }
        }

        /**
         * ダイアログが選択範囲に重なるなら、重ならない左端の位置を返す。
         * 表示域は画面の横中央にあるとみなし、ずれは DIALOG_AVOID_MARGIN で吸収する。
         * @param {number} dialogLeft - 今のダイアログの左端
         * @param {number} dialogWidth - ダイアログの幅
         * @param {number} screenWidth - 画面の幅
         * @param {{left: number, right: number, viewWidth: number}} selectionSpan - getSelectionViewSpan() の結果
         * @returns {number|null} ずらした左端。重ならない・どちらにも収まらないときは null
         */
        function findDialogLeftAvoidingSelection(dialogLeft, dialogWidth, screenWidth, selectionSpan) {
            var viewLeft = (screenWidth - selectionSpan.viewWidth) / 2;
            var avoidLeft = viewLeft + selectionSpan.left - DIALOG_AVOID_MARGIN;
            var avoidRight = viewLeft + selectionSpan.right + DIALOG_AVOID_MARGIN;
            if (dialogLeft + dialogWidth <= avoidLeft || dialogLeft >= avoidRight) return null;

            var leftSideLeft = avoidLeft - dialogWidth;   /* 選択範囲の左に置くとき / placed left of the selection */
            var rightSideLeft = avoidRight;               /* 選択範囲の右に置くとき / placed right of the selection */
            var fitsLeft = leftSideLeft >= 0;
            var fitsRight = rightSideLeft + dialogWidth <= screenWidth;
            /* 選択範囲が画面の右寄りなら左へ、左寄りなら右へ逃がす / Move away from the side the selection leans to */
            var preferLeft = (avoidLeft + avoidRight) / 2 > screenWidth / 2;
            if (preferLeft && fitsLeft) return leftSideLeft;
            if (fitsRight) return rightSideLeft;
            if (fitsLeft) return leftSideLeft;
            return null;
        }

        // ダイアログの位置と不透明度（再利用パーツ）ここまで / End of the reusable dialog position and opacity

        // ボタン行（再利用パーツ） / Button row (reusable)

        var BUTTON_ROW_TOP_MARGIN = 5; /* ボタン行の上の余白 / top margin of the button row */
        var BUTTON_ROW_BOTTOM_MARGIN = 14; /* ボタン行の下の余白。ダイアログの下余白と合わせて約30px（Illustrator 標準のダイアログに合わせる） / bottom margin; with the dialog margin about 30px, like Illustrator's own dialogs */
        var BUTTON_ROW_SPACING = 10;   /* ボタンどうしの間隔 / spacing between buttons */
        var BUTTON_ROW_CENTER_MAX_WIDTH = 240; /* 右のボタンだけの行を中央に置く、ダイアログの内側の最大幅（px、左右の余白を除く）。広いダイアログは右揃え / max inner dialog width (px, margins excluded) that centers a right-only row; wider dialogs keep it right-aligned */

        /**
         * ダイアログ下部のボタン行を作る。
         * 通常は「左のグループ・伸びるスペーサー・右のグループ」、centered なら行そのものを左右中央に置く
         * @param {Window|Group|Panel} parent - 行を足す先（ふつうはダイアログ）
         * @param {Object} [rowOptions] - { centered: true } で左右中央に並べる
         * @returns {{rowGroup: Group, leftGroup: Group|null, rightGroup: Group|null}} 行と左右のグループ（centered のときは左右が null）
         */
        function addButtonRow(parent, rowOptions) {
            var isCentered = !!(rowOptions && rowOptions.centered);
            var btnRowGroup = parent.add("group");
            btnRowGroup.orientation = "row";
            btnRowGroup.margins = [0, BUTTON_ROW_TOP_MARGIN, 0, BUTTON_ROW_BOTTOM_MARGIN];
            btnRowGroup.spacing = BUTTON_ROW_SPACING;

            if (isCentered) {
                btnRowGroup.alignment = ["center", "bottom"];
                btnRowGroup.alignChildren = ["center", "center"];
                return { rowGroup: btnRowGroup, leftGroup: null, rightGroup: null };
            }

            btnRowGroup.alignment = ["fill", "bottom"];

            var btnLeftGroup = btnRowGroup.add("group");
            btnLeftGroup.alignChildren = ["left", "center"];
            btnLeftGroup.spacing = BUTTON_ROW_SPACING;

            /* 余りの幅を吸って、右のグループを右端に寄せる / Absorbs the extra width so the right group sits at the right edge */
            var spacer = btnRowGroup.add("group");
            spacer.alignment = ["fill", "fill"];
            spacer.minimumSize.width = 0;

            var btnRightGroup = btnRowGroup.add("group");
            btnRightGroup.alignChildren = ["right", "center"];
            btnRightGroup.spacing = BUTTON_ROW_SPACING;

            return { rowGroup: btnRowGroup, leftGroup: btnLeftGroup, rightGroup: btnRightGroup };
        }

        /**
         * 左のグループにボタンが無い（右のボタンだけの）行を、ダイアログの幅に合わせて揃える。
         * 内側の幅（左右の余白を除く）が BUTTON_ROW_CENTER_MAX_WIDTH 以下なら左右中央、それより広ければ右揃えのまま。
         * 幅はレイアウトが決まるまで分からないので、ダイアログを表示した時点（show イベント）で判定する。
         * ボタンをすべて足したあと、show() の前に呼ぶ。centered で作った行や、左にボタンがある行はそのまま
         * @param {{rowGroup: Group, leftGroup: Group|null, rightGroup: Group|null}} buttonRow - addButtonRow() の戻り値
         * @returns {void}
         */
        function alignRightOnlyButtonRow(buttonRow) {
            if (!buttonRow.leftGroup || buttonRow.leftGroup.children.length > 0) return;
            var dialogWindow = buttonRow.rowGroup.window;
            dialogWindow.addEventListener("show", function () {
                if (!buttonRow.leftGroup) return;
                var btnRowGroup = buttonRow.rowGroup;
                /* 行の幅＝ダイアログの内側の幅（左右の余白を除く）/ The row spans the dialog's inner width (margins excluded) */
                if (!btnRowGroup.size || btnRowGroup.size.width > BUTTON_ROW_CENTER_MAX_WIDTH) return;
                /* 左のグループとスペーサーを外し、右のグループだけを中央に置く / Drop the left group and the spacer so only the right group remains, centered */
                btnRowGroup.remove(buttonRow.leftGroup);
                btnRowGroup.remove(btnRowGroup.children[0]); /* 左のグループを外すと先頭はスペーサー / the spacer is first once the left group is gone */
                btnRowGroup.alignment = ["center", "bottom"];
                btnRowGroup.alignChildren = ["center", "center"];
                buttonRow.leftGroup = null;
                dialogWindow.layout.layout(true);
            });
        }

        // ボタン行（再利用パーツ）ここまで / End of the reusable button row

        // バージョン表示（再利用パーツ） / Version footer (reusable)

        var VERSION_FOOTER_TOP_MARGIN = 4;    /* バージョンの行の上に足す余白（px。ウィンドウの間隔に足す）/ extra space above the version row, added to the window spacing */
        var VERSION_FOOTER_BOTTOM_MARGIN = 8; /* バージョンの行の下の余白（px。ウィンドウの下余白をこの値にする）/ space below the version row (replaces the window's bottom margin) */
        var VERSION_FOOTER_PIXEL_SIZE = 1;    /* ドット1つの大きさ（px）/ size of one dot (px) */
        var VERSION_FOOTER_LETTER_GAP = 1;    /* 字の間（ドット）/ gap between glyphs (dots) */
        var VERSION_FOOTER_BRAND = "DTP Transit"; /* 右下に出す名前（字形にある文字だけ）/ name shown at the bottom right (glyph characters only) */
        var VERSION_FOOTER_COLOR = isDarkUI() ? [0.45, 0.45, 0.45, 1] : [0.62, 0.62, 0.62, 1]; /* 文字の色（ディム表示に近い灰色）/ text color, a gray close to the dimmed look */

        /* 字形：Sigi 7px Regular（Rasmus Andersson、CC0。https://github.com/rsms/sigi-pixel-font）の大文字・数字・「. - _ +」・空白を
           9 行のドット（# が点。上7行が大文字の高さ、下2行は小文字の下に出る部分）に写したもの。Sigi に小文字が無いので、a〜z は同じ大きさで描き足した。I は l と見分けるよう上下に横棒を足した
           / Glyphs: uppercase, digits, ". - _ +" and space from Sigi 7px Regular by Rasmus Andersson (CC0, https://github.com/rsms/sigi-pixel-font),
             nine rows each ("#" is a dot; seven rows of cap height plus two for descenders). Sigi has no lowercase, so a-z were drawn to match. I has top and bottom bars to tell it from l */
        var VERSION_FOOTER_GLYPH_HEIGHT = 9;  /* 字の高さ（ドット。下2行は g・j・p・q・y の下に出る部分）/ glyph height (dots), including two descender rows */
        var VERSION_FOOTER_GLYPHS = {
            "A": [".###.", "#...#", "#...#", "#####", "#...#", "#...#", "#...#", ".....", "....."],
            "B": ["####.", "#...#", "#...#", "####.", "#...#", "#...#", "####.", ".....", "....."],
            "C": [".###.", "#...#", "#....", "#....", "#....", "#...#", ".###.", ".....", "....."],
            "D": ["####.", "#...#", "#...#", "#...#", "#...#", "#...#", "####.", ".....", "....."],
            "E": ["#####", "#....", "#....", "####.", "#....", "#....", "#####", ".....", "....."],
            "F": ["#####", "#....", "#....", "####.", "#....", "#....", "#....", ".....", "....."],
            "G": [".###.", "#...#", "#....", "#..##", "#...#", "#...#", ".###.", ".....", "....."],
            "H": ["#...#", "#...#", "#...#", "#####", "#...#", "#...#", "#...#", ".....", "....."],
            "I": ["###", ".#.", ".#.", ".#.", ".#.", ".#.", "###", "...", "..."],
            "J": ["....#", "....#", "....#", "....#", "....#", "#...#", ".###.", ".....", "....."],
            "K": ["#...#", "#..#.", "#.#..", "##...", "#.#..", "#..#.", "#...#", ".....", "....."],
            "L": ["#...", "#...", "#...", "#...", "#...", "#...", "####", "....", "...."],
            "M": ["#...#", "##.##", "#.#.#", "#...#", "#...#", "#...#", "#...#", ".....", "....."],
            "N": ["#...#", "#...#", "##..#", "#.#.#", "#..##", "#...#", "#...#", ".....", "....."],
            "O": [".###.", "#...#", "#...#", "#...#", "#...#", "#...#", ".###.", ".....", "....."],
            "P": ["####.", "#...#", "#...#", "####.", "#....", "#....", "#....", ".....", "....."],
            "Q": [".###.", "#...#", "#...#", "#...#", "#...#", "#..##", ".####", ".....", "....."],
            "R": ["####.", "#...#", "#...#", "####.", "#.#..", "#..#.", "#...#", ".....", "....."],
            "S": [".###.", "#...#", "#....", ".###.", "....#", "#...#", ".###.", ".....", "....."],
            "T": ["#####", "..#..", "..#..", "..#..", "..#..", "..#..", "..#..", ".....", "....."],
            "U": ["#...#", "#...#", "#...#", "#...#", "#...#", "#...#", ".###.", ".....", "....."],
            "V": ["#...#", "#...#", "#...#", ".#.#.", ".#.#.", "..#..", "..#..", ".....", "....."],
            "W": ["#..#..#", "#..#..#", "#..#..#", "#..#..#", "#..#..#", "#..#..#", ".##.##.", ".......", "......."],
            "X": ["#...#", "#...#", ".#.#.", "..#..", ".#.#.", "#...#", "#...#", ".....", "....."],
            "Y": ["#...#", "#...#", ".#.#.", "..#..", "..#..", "..#..", "..#..", ".....", "....."],
            "Z": ["#####", "....#", "...#.", "..#..", ".#...", "#....", "#####", ".....", "....."],
            "a": ["....", "....", ".##.", "...#", ".###", "#..#", ".###", "....", "...."],
            "b": ["#...", "#...", "###.", "#..#", "#..#", "#..#", "###.", "....", "...."],
            "c": ["....", "....", ".###", "#...", "#...", "#...", ".###", "....", "...."],
            "d": ["...#", "...#", ".###", "#..#", "#..#", "#..#", ".###", "....", "...."],
            "e": ["....", "....", ".##.", "#..#", "####", "#...", ".###", "....", "...."],
            "f": ["..#", ".#.", "###", ".#.", ".#.", ".#.", ".#.", "...", "..."],
            "g": ["....", "....", ".###", "#..#", "#..#", "#..#", ".###", "...#", "###."],
            "h": ["#...", "#...", "###.", "#..#", "#..#", "#..#", "#..#", "....", "...."],
            "i": ["#", ".", "#", "#", "#", "#", "#", ".", "."],
            "j": [".#", "..", ".#", ".#", ".#", ".#", ".#", ".#", "#."],
            "k": ["#...", "#...", "#..#", "#.#.", "##..", "#.#.", "#..#", "....", "...."],
            "l": ["#.", "#.", "#.", "#.", "#.", "#.", ".#", "..", ".."],
            "m": [".....", ".....", "####.", "#.#.#", "#.#.#", "#.#.#", "#.#.#", ".....", "....."],
            "n": ["....", "....", "###.", "#..#", "#..#", "#..#", "#..#", "....", "...."],
            "o": ["....", "....", ".##.", "#..#", "#..#", "#..#", ".##.", "....", "...."],
            "p": ["....", "....", "###.", "#..#", "#..#", "#..#", "###.", "#...", "#..."],
            "q": ["....", "....", ".###", "#..#", "#..#", "#..#", ".###", "...#", "...#"],
            "r": ["...", "...", "#.#", "##.", "#..", "#..", "#..", "...", "..."],
            "s": ["....", "....", ".###", "#...", ".##.", "...#", "###.", "....", "...."],
            "t": ["...", ".#.", "###", ".#.", ".#.", ".#.", ".##", "...", "..."],
            "u": ["....", "....", "#..#", "#..#", "#..#", "#..#", ".###", "....", "...."],
            "v": [".....", ".....", "#...#", "#...#", ".#.#.", ".#.#.", "..#..", ".....", "....."],
            "w": [".....", ".....", "#...#", "#...#", "#.#.#", "#.#.#", ".#.#.", ".....", "....."],
            "x": ["....", "....", "#..#", "#..#", ".##.", "#..#", "#..#", "....", "...."],
            "y": ["....", "....", "#..#", "#..#", "#..#", "#..#", ".###", "...#", "###."],
            "z": ["....", "....", "####", "...#", ".##.", "#...", "####", "....", "...."],
            "0": [".###.", "#...#", "#...#", "#...#", "#...#", "#...#", ".###.", ".....", "....."],
            "1": [".#.", "##.", ".#.", ".#.", ".#.", ".#.", "###", "...", "..."],
            "2": [".###.", "#...#", "....#", "...#.", "..#..", ".#...", "#####", ".....", "....."],
            "3": [".###.", "#...#", "....#", "..##.", "....#", "#...#", ".###.", ".....", "....."],
            "4": ["...#.", "..##.", ".#.#.", "#..#.", "#####", "...#.", "...#.", ".....", "....."],
            "5": ["#####", "#....", "####.", "....#", "....#", "#...#", ".###.", ".....", "....."],
            "6": [".###.", "#...#", "#....", "####.", "#...#", "#...#", ".###.", ".....", "....."],
            "7": ["#####", "....#", "....#", "...#.", "...#.", "..#..", "..#..", ".....", "....."],
            "8": [".###.", "#...#", "#...#", ".###.", "#...#", "#...#", ".###.", ".....", "....."],
            "9": [".###.", "#...#", "#...#", ".####", "....#", "#...#", ".###.", ".....", "....."],
            ".": [".", ".", ".", ".", ".", ".", "#", ".", "."],
            "-": ["...", "...", "...", "###", "...", "...", "...", "...", "..."],
            "_": ["....", "....", "....", "....", "....", "....", "####", "....", "...."],
            "+": [".....", "..#..", "..#..", "#####", "..#..", "..#..", ".....", ".....", "....."],
            " ": ["...", "...", "...", "...", "...", "...", "...", "...", "..."]
        };

        /**
         * ウィンドウの下端の左にスクリプト名とバージョン（SCRIPT_NAME・SCRIPTMETA の Version）、右に VERSION_FOOTER_BRAND を小さく薄く入れる。部品をすべて足したあと、show() の直前に呼ぶ。
         * 直前の行（ボタン行など）の下余白を 0 にし、ウィンドウの下余白を VERSION_FOOTER_BOTTOM_MARGIN にする。
         * InDesign の ScriptUI は文字サイズの指定を無視するので、onDraw でドットを並べて描く（UITheme の isDarkUI() を使う）
         * @param {Window} targetWindow - ダイアログまたはパレット（縦並び）
         * @returns {Group|null} バージョンを描くグループ。すでに足してあれば null
         */
        function addVersionFooter(targetWindow) {
            if (targetWindow.versionFooter) return null;

            /* ボタン行の下余白（BUTTON_ROW_BOTTOM_MARGIN）は、この行が引き受ける / this row takes over the button row's bottom margin */
            var lastChild = targetWindow.children[targetWindow.children.length - 1];
            if (lastChild && lastChild.type === "group") {
                var rowMargins = lastChild.margins;
                lastChild.margins = [rowMargins[0], rowMargins[1], rowMargins[2], 0];
            }
            var windowMargins = targetWindow.margins;
            targetWindow.margins = [windowMargins[0], windowMargins[1], windowMargins[2], VERSION_FOOTER_BOTTOM_MARGIN];

            var footerGroup = targetWindow.add("group");
            footerGroup.orientation = "row";
            footerGroup.alignment = ["fill", "bottom"];
            footerGroup.alignChildren = ["left", "center"];
            footerGroup.margins = [0, VERSION_FOOTER_TOP_MARGIN, 0, 0];

            /* 左は「スクリプト名 バージョン」。字形に無い文字（日本語など）を含む名前や、幅が足りないときはバージョンだけ。
               左の欄は余りの幅まで伸ばし、ダイアログの幅はバージョンの分しか求めない（名前でダイアログを広げない）
               / Left: "script name version", or just the version when the name has characters without glyphs (e.g. Japanese)
                 or does not fit. The left area takes the extra width and only asks for the version's width, so the name never widens the dialog */
            var versionText = getVersionInfoValue("version");
            var leftCandidates = [versionText];
            if (typeof SCRIPT_NAME === "string" && hasVersionFooterGlyphs(SCRIPT_NAME)) leftCandidates.unshift(SCRIPT_NAME + " " + versionText);
            var versionCanvas = addVersionFooterCanvas(footerGroup, leftCandidates);
            versionCanvas.alignment = ["fill", "center"];
            bindVersionInfoClick(versionCanvas); /* クリックで「このスクリプトについて」を開く / click opens About This Script */
            var brandCanvas = addVersionFooterCanvas(footerGroup, [VERSION_FOOTER_BRAND]);
            brandCanvas.alignment = ["right", "center"];
            brandCanvas.maximumSize = brandCanvas.preferredSize;
            targetWindow.versionFooter = footerGroup;
            return versionCanvas;
        }

        /**
         * 文字列のすべての文字に字形があるかを返す
         * @param {string} dotText - 文字列
         * @returns {boolean} すべてあれば true
         */
        function hasVersionFooterGlyphs(dotText) {
            for (var i = 0; i < dotText.length; i++) {
                if (!VERSION_FOOTER_GLYPHS.hasOwnProperty(dotText.charAt(i))) return false;
            }
            return dotText.length > 0;
        }

        /**
         * ドットで文字列を描くグループを足す。候補のうち、欄の幅に収まる最初のものを描く
         * @param {Group} parentGroup - 足す先
         * @param {string[]} dotTexts - 描く文字列の候補（長い順。いちばん短いものの幅を欄の幅として求める）
         * @returns {Group} 描くグループ
         */
        function addVersionFooterCanvas(parentGroup, dotTexts) {
            var dotCanvas = parentGroup.add("group");
            var shortestText = dotTexts[dotTexts.length - 1];
            dotCanvas.preferredSize = [measureVersionFooterDots(shortestText) * VERSION_FOOTER_PIXEL_SIZE, VERSION_FOOTER_GLYPH_HEIGHT * VERSION_FOOTER_PIXEL_SIZE];
            dotCanvas.helpTip = dotTexts[0];
            dotCanvas.onDraw = function () {
                var availableWidth = this.size ? this.size.width : 0;
                var drawText = shortestText;
                for (var i = 0; i < dotTexts.length; i++) {
                    if (measureVersionFooterDots(dotTexts[i]) * VERSION_FOOTER_PIXEL_SIZE <= availableWidth) {
                        drawText = dotTexts[i];
                        break;
                    }
                }
                drawVersionFooterDots(this.graphics, drawText);
            };
            return dotCanvas;
        }

        /**
         * 文字列の幅をドットの数で返す（字形に無い文字は数えない）
         * @param {string} versionText - 文字列
         * @returns {number} 幅（ドット）
         */
        function measureVersionFooterDots(versionText) {
            var dotCount = 0;
            for (var i = 0; i < versionText.length; i++) {
                var glyphRows = VERSION_FOOTER_GLYPHS[versionText.charAt(i)];
                if (!glyphRows) continue;
                if (dotCount > 0) dotCount += VERSION_FOOTER_LETTER_GAP;
                dotCount += glyphRows[0].length;
            }
            return dotCount;
        }

        /**
         * 文字列をドットで描く。横に続くドットは1つの四角にまとめて塗る
         * @param {ScriptUIGraphics} canvasGraphics - 描く先の graphics
         * @param {string} versionText - 文字列
         * @returns {void}
         */
        function drawVersionFooterDots(canvasGraphics, versionText) {
            var footerBrush = canvasGraphics.newBrush(canvasGraphics.BrushType.SOLID_COLOR, VERSION_FOOTER_COLOR);
            var dotSize = VERSION_FOOTER_PIXEL_SIZE;
            var cursorDots = 0;
            canvasGraphics.newPath();
            for (var i = 0; i < versionText.length; i++) {
                var glyphRows = VERSION_FOOTER_GLYPHS[versionText.charAt(i)];
                if (!glyphRows) continue;
                if (cursorDots > 0) cursorDots += VERSION_FOOTER_LETTER_GAP;
                for (var row = 0; row < glyphRows.length; row++) {
                    var rowText = glyphRows[row];
                    var runStart = -1;
                    for (var col = 0; col <= rowText.length; col++) {
                        var isDot = col < rowText.length && rowText.charAt(col) === "#";
                        if (isDot && runStart < 0) runStart = col;
                        if (!isDot && runStart >= 0) {
                            canvasGraphics.rectPath((cursorDots + runStart) * dotSize, row * dotSize, (col - runStart) * dotSize, dotSize);
                            runStart = -1;
                        }
                    }
                }
                cursorDots += glyphRows[0].length;
            }
            canvasGraphics.fillPath(footerBrush);
        }

        // -----------------------------------------
        // このスクリプトについて / About this script
        // -----------------------------------------
        /* 左下のスクリプト名・バージョンをクリックすると開く。SCRIPTMETA の項目を getScriptMetaValue() で直接読み（スクリプト情報の部品）、
           この部品だけで動くよう、文言（VERSION_INFO_LABELS）とレイアウトの値も部品の中に持つ
           Opened by clicking the name and version at the bottom left. Reads the SCRIPTMETA fields directly with getScriptMetaValue(),
           and keeps its own labels and layout values so the part works on its own */

        var VERSION_INFO_LANG = (String($.locale || "").indexOf("ja") === 0) ? "ja" : "en"; /* 文言の言語 / label language */
        var VERSION_INFO_IS_INDESIGN = (String(app.name).indexOf("InDesign") >= 0);         /* InDesign で動いているか / running in InDesign */
        /* 実行中のスクリプトのファイル。ボタンを押すころには $.fileName が別のものを指すことがあるので、読み込んだ時点で控える
           The running script file, captured at load time; $.fileName may point elsewhere by the time the button is clicked */
        var VERSION_INFO_SCRIPT_FILE = new File($.fileName);
        var VERSION_INFO_REVEAL_APP_PATH = "/Applications/RevealInFinder.app";   /* Finder で選択表示する補助アプリ / helper app that reveals a file in the Finder */
        var VERSION_INFO_REVEAL_PATH_FILE = "/tmp/illustrator_reveal_path.txt";  /* 補助アプリが読むパス（アプリの旧名のまま。変えると読めない）/ path the helper reads (keeps the app's old name) */
        var VERSION_INFO_FILE_VIEWER_APP_PATH = "/Applications/OpenInFileViewer.app";   /* Path Finder が起動中なら Path Finder、そうでなければ Finder で選択表示する補助アプリ / helper app that reveals a file in Path Finder when it is running, otherwise in the Finder */
        var VERSION_INFO_FILE_VIEWER_PATH_FILE = "/tmp/open_in_file_viewer_path.txt"; /* OpenInFileViewer.app が読むパス / path the helper reads */

        var VERSION_INFO_WINDOW_MARGINS = 16;               /* ウィンドウの余白 / window margin */
        var VERSION_INFO_WINDOW_SPACING = 12;               /* ウィンドウ内の間隔 / window spacing */
        var VERSION_INFO_PANEL_MARGINS = [16, 20, 16, 12];  /* パネルの余白 [左,上,右,下] / panel margins */
        var VERSION_INFO_ROW_SPACING = 6;                   /* 項目名と値の間隔 / gap between a label and its value */
        var VERSION_INFO_BUTTON_SPACING = 10;               /* ボタンどうしの間隔 / gap between buttons */
        var VERSION_INFO_BUTTON_ROW_MARGINS = [0, 5, 0, 14]; /* ボタン行の余白（Illustrator 標準のダイアログに合わせる）/ button row margins */
        var VERSION_INFO_COPY_BUTTON_SIZE = 22;             /* コピーボタンの一辺 / copy button size */
        /* コピーボタンの配色。∧∨（ステップボタン）と同じく、背景に重ねる半透明 / Copy button colors, translucent overlays like the stepper */
        var VERSION_INFO_COPY_FILL_COLOR    = isDarkUI() ? [0, 0, 0, 0.10] : [1, 1, 1, 0.50]; /* 地 / background */
        var VERSION_INFO_COPY_FRAME_COLOR   = isDarkUI() ? [1, 1, 1, 0.12] : [0, 0, 0, 0.15]; /* 枠線 / frame */
        var VERSION_INFO_COPY_PRESSED_COLOR = isDarkUI() ? [1, 1, 1, 0.12] : [0, 0, 0, 0.13]; /* 押下中 / pressed */
        var VERSION_INFO_COPY_ICON_COLOR    = isDarkUI() ? [1, 1, 1, 0.85] : [0, 0, 0, 0.70]; /* アイコン / icon */

        var VERSION_INFO_LABELS = {
            dialog: {
                title: { ja: "このスクリプトについて", en: "About This Script" }
            },
            panel: {
                generalInfo: { ja: "基本情報", en: "General" },
                links: { ja: "リンク", en: "Links" }
            },
            fieldLabel: {
                scriptName: { ja: "スクリプト名", en: "Script Name" },
                scriptFeature: { ja: "機能", en: "Feature" },
                scriptVersion: { ja: "バージョン", en: "Version" }
            },
            button: {
                openReadme: { ja: "README", en: "README" },
                openSourceCode: { ja: "ソースコード", en: "Source Code" },
                openArticle: { ja: "記事（note）", en: "Article (note)" },
                revealInFinder: { ja: "Finder に表示", en: "Show in Finder" },
                revealInExplorer: { ja: "エクスプローラーに表示", en: "Show in Explorer" },
                close: { ja: "閉じる", en: "Close" }
            },
            tooltip: {
                versionInfo: { ja: "クリックで、このスクリプトについての情報を表示", en: "Click for info about this script" },
                copyScriptName: { ja: "スクリプト名をコピー", en: "Copy Script Name" }
            },
            alert: {
                copyFailed: { ja: "スクリプト名をコピーできませんでした。", en: "Could not copy the script name." }
            }
        };

        /**
         * VERSION_INFO_LABELS の文言を今の言語で返す
         * @param {Object} labelEntry - { ja, en }
         * @returns {string} 文言
         */
        function getVersionInfoLabel(labelEntry) {
            return labelEntry[VERSION_INFO_LANG] || labelEntry.en;
        }

        /**
         * 「このスクリプトについて」とフッターに出す値を返す。SCRIPTMETA の項目を getScriptMetaValue() で直接読み、名前は SCRIPT_NAME。
         * getScriptMetaValue() が無いスクリプトは従来の SCRIPT_* を typeof で読む（未定義でも例外にならない）
         * @param {string} variableKey - "name" / "version" / "feature" / "readme" / "source" / "article"
         * @returns {string} 値（バージョンは「v1.2.0」の形）。無ければ空文字
         */
        function getVersionInfoValue(variableKey) {
            var infoValue = "";
            if (variableKey === "name") {
                infoValue = (typeof SCRIPT_NAME !== "undefined") ? SCRIPT_NAME : "";
            } else if (typeof getScriptMetaValue === "function") {
                var isJapanese = (VERSION_INFO_LANG === "ja");
                if (variableKey === "version") infoValue = getScriptMetaValue("Version") ? "v" + getScriptMetaValue("Version") : "";
                else if (variableKey === "feature") infoValue = getScriptMetaValue("Name");
                else if (variableKey === "readme") infoValue = getScriptMetaValue(isJapanese ? "X-com.swwwitch-README-JA" : "X-com.swwwitch-README-EN");
                else if (variableKey === "source") infoValue = getScriptMetaValue("X-com.swwwitch-Source-URL");
                else if (variableKey === "article") infoValue = getScriptMetaValue("X-com.swwwitch-Article-URL");
            } else {
                if (variableKey === "version") infoValue = (typeof SCRIPT_VERSION !== "undefined") ? SCRIPT_VERSION : "";
                else if (variableKey === "feature") infoValue = (typeof SCRIPT_DESCRIPTION_JA !== "undefined") ? SCRIPT_DESCRIPTION_JA : "";
                else if (variableKey === "readme") {
                    if (VERSION_INFO_LANG === "ja") infoValue = (typeof SCRIPT_README_JA !== "undefined") ? SCRIPT_README_JA : "";
                    else infoValue = (typeof SCRIPT_README_EN !== "undefined") ? SCRIPT_README_EN : "";
                }
                else if (variableKey === "source") infoValue = (typeof SCRIPT_SOURCE_URL !== "undefined") ? SCRIPT_SOURCE_URL : "";
                else if (variableKey === "article") infoValue = (typeof SCRIPT_ARTICLE_URL !== "undefined") ? SCRIPT_ARTICLE_URL : "";
            }
            return (infoValue === undefined || infoValue === null) ? "" : String(infoValue);
        }

        /**
         * 左下のスクリプト名・バージョンをクリックしたら、「このスクリプトについて」のダイアログを開くようにする
         * @param {Group} versionCanvas - addVersionFooterCanvas() で作った左の欄
         * @returns {void}
         */
        function bindVersionInfoClick(versionCanvas) {
            versionCanvas.helpTip = getVersionInfoLabel(VERSION_INFO_LABELS.tooltip.versionInfo);
            /* mousedown で開くと、離したときのイベントが閉じたあとの欄に届くので mouseup で開く
               Open on mouseup so the release does not land on the footer after the dialog closes */
            versionCanvas.addEventListener("mouseup", function () {
                showVersionInfoDialog(versionCanvas.window.type === "palette");
            });
        }

        /**
         * 「このスクリプトについて」のダイアログを開く。スクリプト名（コピーボタン付き）・機能・バージョンの［基本情報］パネル、
         * README・ソースコード・記事を開く［リンク］パネル、［Finder に表示］［閉じる］を並べる
         * @param {boolean} isFromPalette - 常駐パレットから開いたなら true（Illustrator のコピーを BridgeTalk 経由にする）
         * @returns {void}
         */
        function showVersionInfoDialog(isFromPalette) {
            var infoDialog = new Window("dialog", getVersionInfoLabel(VERSION_INFO_LABELS.dialog.title));
            infoDialog.orientation = "column";
            infoDialog.alignChildren = "fill";
            infoDialog.margins = VERSION_INFO_WINDOW_MARGINS;
            infoDialog.spacing = VERSION_INFO_WINDOW_SPACING;

            var infoPanel = addVersionInfoPanel(infoDialog, VERSION_INFO_LABELS.panel.generalInfo);
            /* コピーボタンはスクリプト名だけ / Only the script name gets a copy button */
            addVersionInfoRow(infoPanel, VERSION_INFO_LABELS.fieldLabel.scriptName, getVersionInfoValue("name"), isFromPalette);
            /* 機能は README の見出しで日本語だけなので、日本語の画面だけに出す / The feature is the Japanese README title, shown only in the Japanese UI */
            if (VERSION_INFO_LANG === "ja" && getVersionInfoValue("feature") !== "") {
                addVersionInfoRow(infoPanel, VERSION_INFO_LABELS.fieldLabel.scriptFeature, getVersionInfoValue("feature"), null);
            }
            addVersionInfoRow(infoPanel, VERSION_INFO_LABELS.fieldLabel.scriptVersion, getVersionInfoValue("version"), null);
            alignVersionInfoLabels(infoPanel);

            /* URL が無いボタンはディム表示にして、並びはスクリプトごとに変えない / Dim buttons without a URL; keep the same buttons everywhere */
            var linksPanel = addVersionInfoPanel(infoDialog, VERSION_INFO_LABELS.panel.links);
            var linkButtonRow = linksPanel.add("group");
            linkButtonRow.orientation = "row";
            linkButtonRow.alignment = ["left", "center"];
            linkButtonRow.alignChildren = ["left", "center"];
            linkButtonRow.spacing = VERSION_INFO_BUTTON_SPACING;
            addVersionInfoLinkButton(infoDialog, linkButtonRow, VERSION_INFO_LABELS.button.openReadme, getVersionInfoValue("readme"));
            addVersionInfoLinkButton(infoDialog, linkButtonRow, VERSION_INFO_LABELS.button.openSourceCode, getVersionInfoValue("source"));
            addVersionInfoLinkButton(infoDialog, linkButtonRow, VERSION_INFO_LABELS.button.openArticle, getVersionInfoValue("article"));

            /* ボタン行：左に［Finder に表示］、右に［閉じる］ / Button row: Show in Finder at the left, Close at the right */
            var buttonRow = infoDialog.add("group");
            buttonRow.orientation = "row";
            buttonRow.alignment = ["fill", "bottom"];
            buttonRow.alignChildren = ["left", "center"];
            buttonRow.margins = VERSION_INFO_BUTTON_ROW_MARGINS;
            buttonRow.spacing = VERSION_INFO_BUTTON_SPACING;
            var revealLabel = (File.fs === "Windows") ? VERSION_INFO_LABELS.button.revealInExplorer : VERSION_INFO_LABELS.button.revealInFinder;
            var revealButton = buttonRow.add("button", undefined, getVersionInfoLabel(revealLabel));
            if (VERSION_INFO_SCRIPT_FILE.exists) {
                revealButton.helpTip = VERSION_INFO_SCRIPT_FILE.fsName;
                revealButton.onClick = function () {
                    revealVersionInfoScriptFile(VERSION_INFO_SCRIPT_FILE);
                    infoDialog.close();
                };
            } else {
                revealButton.enabled = false;
            }
            /* 余りの幅を吸って、［閉じる］を右端に寄せる / Absorbs the extra width so Close sits at the right edge */
            var buttonSpacer = buttonRow.add("group");
            buttonSpacer.alignment = ["fill", "fill"];
            buttonSpacer.minimumSize.width = 0;
            var closeButton = buttonRow.add("button", undefined, getVersionInfoLabel(VERSION_INFO_LABELS.button.close), { name: "ok" });
            closeButton.alignment = ["right", "center"];
            /* return でも esc でも閉じる / Close with both Return and Esc */
            infoDialog.defaultElement = closeButton;
            infoDialog.cancelElement = closeButton;
            infoDialog.onShow = function () {
                pinVersionInfoCopyButton(infoPanel);
            };
            infoDialog.show();
        }

        /**
         * 「このスクリプトについて」のダイアログにパネルを足す
         * @param {Window} infoDialog - 足す先のダイアログ
         * @param {Object} titleEntry - パネル名の文言 { ja, en }
         * @returns {Panel} パネル
         */
        function addVersionInfoPanel(infoDialog, titleEntry) {
            var infoPanel = infoDialog.add("panel", undefined, getVersionInfoLabel(titleEntry));
            infoPanel.orientation = "column";
            infoPanel.alignChildren = ["fill", "top"];
            infoPanel.alignment = "fill";
            infoPanel.margins = VERSION_INFO_PANEL_MARGINS;
            infoPanel.spacing = VERSION_INFO_WINDOW_SPACING;
            return infoPanel;
        }

        /**
         * ［基本情報］パネルに「項目名 : 値」の1行を足す（値は見せるだけなので statictext）
         * @param {Panel} infoPanel - 足す先のパネル
         * @param {Object} labelEntry - 項目名の文言 { ja, en }
         * @param {string} valueText - 表示する値
         * @param {boolean|null} copyFromPalette - 値の右にコピーボタンを置くなら true / false（常駐パレットから開いたか）、置かないなら null
         * @returns {StaticText} 値の statictext
         */
        function addVersionInfoRow(infoPanel, labelEntry, valueText, copyFromPalette) {
            var infoRow = infoPanel.add("group");
            infoRow.orientation = "row";
            infoRow.alignment = ["fill", "center"];
            infoRow.alignChildren = ["left", "center"];
            infoRow.spacing = VERSION_INFO_ROW_SPACING;
            /* 項目名のコロンは日本語が「 :」、英語が「:」 / Colon: " :" in Japanese, ":" in English */
            var rowLabel = infoRow.add("statictext", undefined, getVersionInfoLabel(labelEntry) + (VERSION_INFO_LANG === "ja" ? " :" : ":"));
            rowLabel.justify = "right";
            var valueLabel = infoRow.add("statictext", undefined, valueText);
            if (copyFromPalette === null) return valueLabel;
            /* statictext の fill では伸びないことがあるので、伸びるスペーサーでコピーボタンをパネルの右端に寄せる
               A stretching spacer (statictext fill is unreliable) pushes the copy button to the panel's right edge */
            var copySpacer = infoRow.add("group");
            copySpacer.alignment = ["fill", "fill"];
            copySpacer.minimumSize.width = 0;
            infoRow.copyButton = addVersionInfoCopyButton(infoRow, valueLabel, copyFromPalette);
            return valueLabel;
        }

        /**
         * コピーボタンを［基本情報］パネルの右端に置き直す（表示時、レイアウトが決まったあとに呼ぶ）。
         * 行の fill・スペーサーだけでは、項目の値が短い行がパネルの幅まで伸びないことがあるので、行の幅とボタンの位置を直接入れる
         * @param {Panel} infoPanel - ［基本情報］パネル
         * @returns {void}
         */
        function pinVersionInfoCopyButton(infoPanel) {
            var innerWidth = infoPanel.size.width - VERSION_INFO_PANEL_MARGINS[0] - VERSION_INFO_PANEL_MARGINS[2];
            for (var i = 0; i < infoPanel.children.length; i++) {
                var infoRow = infoPanel.children[i];
                if (!infoRow.copyButton || !infoRow.size || infoRow.size.width >= innerWidth) continue;
                infoRow.size = [innerWidth, infoRow.size.height];
                infoRow.copyButton.location = [innerWidth - infoRow.copyButton.size.width, infoRow.copyButton.location[1]];
            }
        }

        /**
         * ［基本情報］パネルの項目名を、いちばん長いものの幅にそろえる
         * @param {Panel} infoPanel - 対象のパネル
         * @returns {void}
         */
        function alignVersionInfoLabels(infoPanel) {
            var rowLabels = [];
            var labelWidth = 0;
            for (var i = 0; i < infoPanel.children.length; i++) {
                var rowLabel = infoPanel.children[i].children[0]; /* 行の先頭は項目名 / each row starts with its label */
                rowLabels.push(rowLabel);
                labelWidth = Math.max(labelWidth, rowLabel.graphics.measureString(rowLabel.text)[0]);
            }
            for (var j = 0; j < rowLabels.length; j++) {
                rowLabels[j].preferredSize.width = Math.ceil(labelWidth) + 2;
            }
        }

        /**
         * URL を開くボタンを足す。URL が無ければディム表示にする。開いたらダイアログは閉じる
         * @param {Window} infoDialog - ボタンを置くダイアログ
         * @param {Group} buttonGroup - 足す先のグループ
         * @param {Object} labelEntry - ボタンの文言 { ja, en }
         * @param {string} targetUrl - 開く URL（空ならディム表示）
         * @returns {void}
         */
        function addVersionInfoLinkButton(infoDialog, buttonGroup, labelEntry, targetUrl) {
            var linkButton = buttonGroup.add("button", undefined, getVersionInfoLabel(labelEntry));
            if (!targetUrl) {
                linkButton.enabled = false;
                return;
            }
            linkButton.helpTip = targetUrl;
            linkButton.onClick = function () {
                openVersionInfoUrl(targetUrl);
                infoDialog.close();
            };
        }

        /**
         * 値をクリップボードへコピーするアイコンのボタンを足す。コピーしたらアイコンをチェックマークに変え、ポインタが外れたら戻す
         * @param {Group} infoRow - 足す先の行
         * @param {StaticText} valueLabel - コピーする値の statictext
         * @param {boolean} isFromPalette - 常駐パレットから開いたなら true
         * @returns {Group} ボタンとして使う group
         */
        function addVersionInfoCopyButton(infoRow, valueLabel, isFromPalette) {
            var buttonSize = VERSION_INFO_COPY_BUTTON_SIZE;
            var copyButton = infoRow.add("group");
            copyButton.preferredSize = [buttonSize, buttonSize];
            copyButton.minimumSize = [buttonSize, buttonSize];
            copyButton.maximumSize = [buttonSize, buttonSize];
            copyButton.helpTip = getVersionInfoLabel(VERSION_INFO_LABELS.tooltip.copyScriptName);
            copyButton.isPressed = false;
            copyButton.isCopied = false;

            copyButton.onDraw = function () {
                var buttonGraphics = copyButton.graphics;
                var fillColor = copyButton.isPressed ? VERSION_INFO_COPY_PRESSED_COLOR : VERSION_INFO_COPY_FILL_COLOR;
                buttonGraphics.newPath();
                buttonGraphics.rectPath(0, 0, buttonSize, buttonSize);
                buttonGraphics.fillPath(buttonGraphics.newBrush(buttonGraphics.BrushType.SOLID_COLOR, fillColor));
                buttonGraphics.newPath();
                buttonGraphics.rectPath(0.5, 0.5, buttonSize - 1, buttonSize - 1);
                buttonGraphics.strokePath(buttonGraphics.newPen(buttonGraphics.PenType.SOLID_COLOR, VERSION_INFO_COPY_FRAME_COLOR, 1));
                if (copyButton.isCopied) drawVersionInfoCheckIcon(buttonGraphics, buttonSize);
                else drawVersionInfoCopyIcon(buttonGraphics, buttonSize);
            };

            /**
             * 状態を変えて描き直す（group には notify() が無いので隠して再表示する）
             * @param {boolean} isPressed - 押下中なら true
             * @param {boolean} isCopied - コピー済みなら true
             * @returns {void}
             */
            function repaint(isPressed, isCopied) {
                if (copyButton.isPressed === isPressed && copyButton.isCopied === isCopied) return;
                copyButton.isPressed = isPressed;
                copyButton.isCopied = isCopied;
                copyButton.hide();
                copyButton.show();
            }
            copyButton.addEventListener("mousedown", function () { repaint(true, false); });
            copyButton.addEventListener("mouseup", function () {
                if (!copyButton.isPressed) return;
                var hasCopied = copyVersionInfoText(valueLabel.text, isFromPalette);
                repaint(false, hasCopied);
                if (!hasCopied) alert(getVersionInfoLabel(VERSION_INFO_LABELS.alert.copyFailed));
            });
            /* 押したまま外へ出たとき・コピーのあと離れたときは元の見た目に戻す / Reset when the pointer leaves */
            copyButton.addEventListener("mouseout", function () { repaint(false, false); });
            return copyButton;
        }

        /**
         * コピーのアイコン（後ろの四角に前の四角を重ねた形）を描く
         * @param {ScriptUIGraphics} buttonGraphics - 描画先
         * @param {number} buttonSize - ボタンの一辺
         * @returns {void}
         */
        function drawVersionInfoCopyIcon(buttonGraphics, buttonSize) {
            var iconPen = buttonGraphics.newPen(buttonGraphics.PenType.SOLID_COLOR, VERSION_INFO_COPY_ICON_COLOR, 1);
            var sheetSize = 9;
            var offset = 3;
            var frontLeft = Math.round((buttonSize - sheetSize - offset) / 2) + offset + 0.5;
            var frontTop = Math.round((buttonSize - sheetSize - offset) / 2) + offset + 0.5;
            var backLeft = frontLeft - offset;
            var backTop = frontTop - offset;
            /* 後ろの四角は、前の四角に隠れる部分を描かない（上と左の辺だけ）/ Draw only the visible top and left of the back sheet */
            buttonGraphics.newPath();
            buttonGraphics.moveTo(frontLeft, backTop + sheetSize);
            buttonGraphics.lineTo(backLeft, backTop + sheetSize);
            buttonGraphics.lineTo(backLeft, backTop);
            buttonGraphics.lineTo(backLeft + sheetSize, backTop);
            buttonGraphics.lineTo(backLeft + sheetSize, frontTop);
            buttonGraphics.strokePath(iconPen);
            buttonGraphics.newPath();
            buttonGraphics.rectPath(frontLeft, frontTop, sheetSize, sheetSize);
            buttonGraphics.strokePath(iconPen);
        }

        /**
         * コピーしたあとのチェックマークを描く
         * @param {ScriptUIGraphics} buttonGraphics - 描画先
         * @param {number} buttonSize - ボタンの一辺
         * @returns {void}
         */
        function drawVersionInfoCheckIcon(buttonGraphics, buttonSize) {
            var center = buttonSize / 2;
            buttonGraphics.newPath();
            buttonGraphics.moveTo(center - 4.5, center);
            buttonGraphics.lineTo(center - 1.5, center + 3);
            buttonGraphics.lineTo(center + 4.5, center - 3.5);
            buttonGraphics.strokePath(buttonGraphics.newPen(buttonGraphics.PenType.SOLID_COLOR, VERSION_INFO_COPY_ICON_COLOR, 1.5));
        }

        /**
         * 文字列をクリップボードにコピーする。
         * InDesign は AppleScript（Windows は VBScript）の doScript で書き込む。
         * Illustrator は文字列を直接送る API が無いので、一時レイヤーのテキストフレームを選んでコピーする（プレーンテキストも入る）。
         * Illustrator の常駐パレットからは DOM に触れないので、同じ処理を BridgeTalk でメインエンジンに渡す
         * @param {string} copyText - コピーする文字列
         * @param {boolean} isFromPalette - 常駐パレットから開いたなら true
         * @returns {boolean} コピーの操作まで進めたら true
         */
        function copyVersionInfoText(copyText, isFromPalette) {
            try {
                if (VERSION_INFO_IS_INDESIGN) {
                    if (File.fs === "Windows") {
                        app.doScript('CreateObject("htmlfile").parentWindow.clipboardData.setData "text", "' + copyText.replace(/"/g, '""') + '"', ScriptLanguage.VISUAL_BASIC);
                    } else {
                        app.doScript('set the clipboard to "' + copyText.replace(/\\/g, "\\\\").replace(/"/g, '\\"') + '"', ScriptLanguage.APPLESCRIPT_LANGUAGE);
                    }
                    return true;
                }
                var copyScript = buildVersionInfoCopyScript(copyText);
                if (!isFromPalette) return eval(copyScript) === true;
                var copyMessage = new BridgeTalk();
                copyMessage.target = BridgeTalk.appSpecifier; /* 複数バージョンを起動していても、今のバージョンに送る / the running version, even with several installed */
                copyMessage.body = copyScript;
                copyMessage.send();
                return true;
            } catch (e) {
                return false;
            }
        }

        /**
         * Illustrator でコピーする処理を文字列で組み立てる（BridgeTalk でも送れるよう、関数の toString() は使わない）。
         * 一時レイヤーにテキストフレームを作り、フレームを選んでメニューコマンドでコピーして、レイヤーごと消す。
         * 文字として選択（textRange.select()）してコピーすると「オブジェクトをコピーできません」の警告が出るので使わない。
         * 選択と作業レイヤーは元に戻す。ドキュメントが無ければ一時ドキュメントを作って閉じる
         * @param {string} copyText - コピーする文字列
         * @returns {string} 実行すると true / false を返すスクリプト
         */
        function buildVersionInfoCopyScript(copyText) {
            return [
                "(function (copyText) {",
                "    var usingTempDoc = (app.documents.length === 0);",
                "    var targetDoc = usingTempDoc ? app.documents.add() : app.activeDocument;",
                "    var savedSelection = (!usingTempDoc && targetDoc.selection instanceof Array) ? targetDoc.selection : [];",
                "    var savedActiveLayer = usingTempDoc ? null : targetDoc.activeLayer;",
                "    var tempLayer = null;",
                "    var hasCopied = false;",
                "    try {",
                "        tempLayer = targetDoc.layers.add();",
                "        var tempFrame = tempLayer.textFrames.add();",
                "        tempFrame.contents = copyText;",
                "        app.redraw();",
                "        app.executeMenuCommand('deselectall');",
                "        tempFrame.selected = true;",
                "        app.redraw();",
                "        app.executeMenuCommand('copy');",
                "        app.redraw();",
                "        hasCopied = true;",
                "    } catch (e) { }",
                "    if (tempLayer) { try { tempLayer.remove(); } catch (e) { } }",
                "    if (usingTempDoc) { targetDoc.close(SaveOptions.DONOTSAVECHANGES); return hasCopied; }",
                "    try { targetDoc.activeLayer = savedActiveLayer; } catch (e) { }",
                "    targetDoc.selection = null;",
                "    for (var i = 0; i < savedSelection.length; i++) { try { savedSelection[i].selected = true; } catch (e) { } }",
                "    app.redraw();",
                "    return hasCopied;",
                "})(" + quoteVersionInfoString(copyText) + ");"
            ].join(" "); /* 行コメントを含まないので1行につなぐ（BridgeTalk の転送で改行が化けない）/ joined on one line; there are no line comments */
        }

        /**
         * 文字列を、スクリプトに埋め込める二重引用符のリテラルにする
         * @param {string} sourceText - 文字列
         * @returns {string} "…" の形のリテラル
         */
        function quoteVersionInfoString(sourceText) {
            return '"' + String(sourceText).replace(/\\/g, "\\\\").replace(/"/g, '\\"').replace(/\r/g, "\\r").replace(/\n/g, "\\n") + '"';
        }

        /**
         * ファイルを選択した状態で表示する。OpenInFileViewer.app があれば Path Finder が起動中なら Path Finder、そうでなければ Finder で表示し、
         * 無ければ RevealInFinder.app で Finder に表示する。どちらも無いときは入っているフォルダーを開く
         * @param {File} scriptFile - 表示するファイル
         * @returns {void}
         */
        function revealVersionInfoScriptFile(scriptFile) {
            if (launchVersionInfoHelperApp(VERSION_INFO_FILE_VIEWER_APP_PATH, VERSION_INFO_FILE_VIEWER_PATH_FILE, scriptFile.fsName)) return;
            if (launchVersionInfoHelperApp(VERSION_INFO_REVEAL_APP_PATH, VERSION_INFO_REVEAL_PATH_FILE, scriptFile.fsName)) return;
            /* アプリが無い・起動できないときは、何も起きないままにせずフォルダーを開く / Otherwise open the enclosing folder */
            scriptFile.parent.execute();
        }

        /**
         * 補助アプリが読む一時ファイルにパスを書き出してから、アプリを起動する
         * @param {string} appPath - 補助アプリ（.app）のパス
         * @param {string} pathFilePath - アプリが読む一時ファイルのパス
         * @param {string} targetPath - 表示するファイルの絶対パス
         * @returns {boolean} 起動できたら true。Mac 以外・アプリが無い・起動できないときは false
         */
        function launchVersionInfoHelperApp(appPath, pathFilePath, targetPath) {
            /* .app は実体がフォルダーなので File.exists が false になる環境がある。Folder でも確かめる / An .app is a folder, so check with Folder too */
            if (File.fs !== "Macintosh" || !(new Folder(appPath).exists || new File(appPath).exists)) return false;
            return writeVersionInfoRevealPath(pathFilePath, targetPath) && new File(appPath).execute();
        }

        /**
         * 補助アプリに渡すパスを一時ファイルへ書き出す（UTF-8、改行なし）
         * @param {string} pathFilePath - 一時ファイルのパス
         * @param {string} targetPath - 絶対パス
         * @returns {boolean} 書き出せたら true
         */
        function writeVersionInfoRevealPath(pathFilePath, targetPath) {
            var pathFile = new File(pathFilePath);
            pathFile.encoding = "UTF-8";
            pathFile.lineFeed = "Unix";
            if (!pathFile.open("w")) return false;
            var hasWritten = pathFile.write(targetPath);
            pathFile.close();
            return hasWritten;
        }

        /**
         * URL を既定のブラウザーで開く（一時的なショートカットファイルを作って開く）
         * @param {string} targetUrl - 開く URL
         * @returns {void}
         */
        function openVersionInfoUrl(targetUrl) {
            var isMac = (File.fs === "Macintosh");
            var shortcutFile = new File(Folder.temp.fsName + "/VersionInfoLink" + (isMac ? ".webloc" : ".url"));
            shortcutFile.encoding = "UTF-8";
            shortcutFile.open("w");
            if (isMac) {
                var escapedUrl = targetUrl.replace(/&/g, "&amp;").replace(/</g, "&lt;");
                shortcutFile.write('<?xml version="1.0" encoding="UTF-8"?>\n'
                    + '<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">\n'
                    + '<plist version="1.0"><dict><key>URL</key><string>' + escapedUrl + '</string></dict></plist>\n');
            } else {
                shortcutFile.write("[InternetShortcut]\r\nURL=" + targetUrl + "\r\n");
            }
            shortcutFile.close();
            shortcutFile.execute();
        }

        // バージョン表示（再利用パーツ）ここまで / End of the reusable version footer

        // --- Preview state ---
        var cbPreview = null;
        var isPreviewing = false;
        var previewItems = []; // created items for preview (lines + fills)
        var previewIsCurrent = false;

        function clearPreview() {
            try {
                for (var i = 0; i < previewItems.length; i++) {
                    try { previewItems[i].remove(); } catch (e) { }
                }
            } catch (e) { }
            previewItems = [];
            previewIsCurrent = false;
            app.redraw();
        }

        /* ダイアログ / Dialog */
        var dlg = new Window('dialog', getLabel('dialogTitle'));
        setupWindow(dlg);

        /* 開いたらプレビューを描く / Draw the preview once the dialog opens */
        dlg.onShow = function () {
            try { requestPreviewUpdate(); } catch (e) { }
        };

        /* ダイアログ状態の復元/保存 / Restore & save dialog state */
        function restoreDialogState(controls) {
            var st = settingsStore.load(DEFAULT_SETTINGS);
            // ガード：プリセット変更で手動へ戻す処理を抑制
            isApplyingPreset = true;
            try {
                // プリセット復元：まず安定ID（presetKey）で復元、次に旧方式（表示テキスト）で復元
                var restored = false;
                try {
                    if (st.presetKey && controls.ddPreset.items && controls.ddPreset.items.length) {
                        // 1) presetKey is a stable ID
                        if (PRESET_IDS && PRESET_IDS.length) {
                            for (var pi = 0; pi < controls.ddPreset.items.length; pi++) {
                                if (String(PRESET_IDS[pi]) === String(st.presetKey)) {
                                    controls.ddPreset.selection = pi;
                                    restored = true;
                                    break;
                                }
                            }
                        }
                        // 2) Backward compatibility: presetKey might be the old display text
                        if (!restored) {
                            for (var pj = 0; pj < controls.ddPreset.items.length; pj++) {
                                if (String(controls.ddPreset.items[pj].text) === String(st.presetKey)) {
                                    controls.ddPreset.selection = pj;
                                    restored = true;
                                    break;
                                }
                            }
                        }
                    }
                } catch (e) { restored = false; }
                if (!restored) {
                    if (typeof st.presetIndex === 'number' && controls.ddPreset.items && controls.ddPreset.items.length > st.presetIndex) {
                        controls.ddPreset.selection = st.presetIndex;
                    }
                }

                // Options
                if (typeof st.useGutter === 'boolean') controls.cbUseGutter.value = st.useGutter;
                if (typeof st.gutterText === 'string' && st.gutterText !== "") controls.etHGutter.text = st.gutterText;
                if (typeof st.headerRow === 'boolean') controls.cbHeader.value = st.headerRow;

                // Fill
                if (typeof st.doFill === 'boolean') controls.cbFill.value = st.doFill;
                if (typeof st.zebra === 'boolean') controls.cbZebra.value = st.zebra;
                if (typeof st.fillJoinRow === 'boolean') controls.cbFillJoinRow.value = st.fillJoinRow;
                if (typeof st.fillHeaderOnly === 'boolean') controls.cbFillHeaderOnly.value = st.fillHeaderOnly;

                // Lines
                if (typeof st.doRule === 'boolean') controls.cbRule.value = st.doRule;
                if (st.vRuleMode === 'none') {
                    controls.rbVruleNone.value = true;
                } else if (st.vRuleMode === 'all') {
                    controls.rbVruleAll.value = true;
                } else {
                    controls.rbVruleGapsOnly.value = true;
                }

            } catch (e) {
            } finally {
                isApplyingPreset = false;
            }

            // 依存UIの反映
            try { controls.applyGutterEnabled(); } catch (e) { }
            try { controls.applyFillEnabled(); } catch (e) { }
            try { controls.applyRuleEnabled(); } catch (e) { }
            try { controls.applyFillJoinRow(); } catch (e) { }
            try { controls.applyFillHeaderOnly(); } catch (e) { }
        }

        function saveDialogState(controls) {
            var st = {};

            // プリセット
            st.presetIndex = (controls.ddPreset.selection) ? controls.ddPreset.selection.index : 0;
            // Store stable preset ID instead of display text (safer across renames)
            try {
                var _pi = (controls.ddPreset.selection) ? controls.ddPreset.selection.index : 0;
                st.presetKey = (PRESET_IDS && PRESET_IDS[_pi]) ? String(PRESET_IDS[_pi]) : '';
            } catch (e) {
                st.presetKey = '';
            }
            // Options
            st.useGutter = !!controls.cbUseGutter.value;
            st.gutterText = String(controls.etHGutter.text || "");
            st.headerRow = !!controls.cbHeader.value;

            // Fill
            st.doFill = !!controls.cbFill.value;
            st.zebra = !!controls.cbZebra.value;
            st.fillJoinRow = !!controls.cbFillJoinRow.value;
            st.fillHeaderOnly = !!controls.cbFillHeaderOnly.value;

            // Lines
            st.doRule = !!controls.cbRule.value;
            st.vRuleMode = controls.rbVruleNone.value ? 'none' : (controls.rbVruleAll.value ? 'all' : 'gapsOnly');
            settingsStore.save(st);
        }
        var gPreset = dlg.add('group');
        gPreset.orientation = 'row';
        gPreset.alignChildren = ['left', 'center'];

        // Preset label
        var stPreset = gPreset.add('statictext', undefined, (uiLang === 'ja') ? 'プリセット：' : 'Preset:');

        var ddPreset = gPreset.add('dropdownlist', undefined, [
            (uiLang === 'ja') ? '（手動）' : '(Manual)',
            (uiLang === 'ja') ? '塗りA' : 'Fill A',
            (uiLang === 'ja') ? '塗りB' : 'Fill B',
            (uiLang === 'ja') ? '塗りC' : 'Fill C',
            (uiLang === 'ja') ? '塗り＋線A' : 'Fill+Stroke A',
            (uiLang === 'ja') ? '塗り＋線B' : 'Fill+Stroke B',
            (uiLang === 'ja') ? '線A-1' : 'Stroke A-1',
            (uiLang === 'ja') ? '線A-2' : 'Stroke A-2',
            (uiLang === 'ja') ? '線B-1' : 'Stroke B-1',
            (uiLang === 'ja') ? '線B-2' : 'Stroke B-2',
            (uiLang === 'ja') ? '線C-1' : 'Stroke C-1',
            (uiLang === 'ja') ? '線C-2' : 'Stroke C-2'
        ]);
        ddPreset.helpTip = getLabel('tipPreset');
        ddPreset.selection = 0;
        // 初期状態は手動（＝何もしない）

        // Stable preset IDs aligned with ddPreset items order
        var PRESET_IDS = [
            "manual",
            "fillA",
            "fillB",
            "fillC",
            "fillStrokeA",
            "fillStrokeB",
            "strokeA1",
            "strokeA2",
            "strokeB1",
            "strokeB2",
            "strokeC1",
            "strokeC2"
        ];

        function getSelectedPresetId() {
            try {
                var i = (ddPreset && ddPreset.selection) ? ddPreset.selection.index : 0;
                if (i < 0 || i >= PRESET_IDS.length) return "manual";
                return PRESET_IDS[i] || "manual";
            } catch (e) {
                return "manual";
            }
        }

        // 手動操作が入ったらプリセットを「手動」に戻す / Switch preset to Manual on any manual change
        var isApplyingPreset = false;
        function setPresetManual() {
            if (isApplyingPreset) return;
            if (ddPreset.selection && ddPreset.selection.index !== 0) {
                ddPreset.selection = 0;
            }
        }

        /* オプション / Options */
        var pOpt = dlg.add('panel', undefined, getLabel('optionPanel'));
        setupPanel(pOpt);
        pOpt.alignChildren = ['left', 'top'];

        /* ガター設定 / Gutter */
        var gGutter = pOpt.add('group');
        gGutter.orientation = 'row';
        gGutter.alignChildren = ['left', 'center'];

        // チェックOFF時はガター=0＆ディム表示 / When OFF, set gutter=0 and dim
        var cbUseGutter = gGutter.add('checkbox', undefined, getLabel('useGutter'));
        cbUseGutter.helpTip = getLabel('tipUseGutter');
        cbUseGutter.value = true;

        var rulerUnit = getUnitInfo('rulerType');
        var rulerUnitLabel = rulerUnit.label;
        // デフォルトガター：1mm 相当を rulerType に変換 / Default gutter ≈ 1mm in rulerType
        var defaultGutterMm = 1;
        var defaultGutterPt = unitToPt(defaultGutterMm, UNITS[1]);
        var defaultGutterVal = ptToUnit(defaultGutterPt, rulerUnit);

        // 表示用に丸め（pt/pxは整数、その他は小数1桁）
        if (rulerUnitLabel === 'pt' || rulerUnitLabel === 'px') {
            defaultGutterVal = Math.round(defaultGutterVal);
        } else {
            defaultGutterVal = Math.round(defaultGutterVal * 10) / 10;
        }

        /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
        var gGutterField = gGutter.add('group');
        gGutterField.orientation = 'row';
        gGutterField.alignChildren = ['left', 'center'];
        gGutterField.spacing = 0;
        gGutterField.margins = 0;
        var etHGutter;
        var gutterStepper = addStepper(gGutterField, function () { return etHGutter; }, {
            min: 0,
            /* text の代入ではイベントが出ないので、プレビューが追従するよう呼び出す / fire the handlers so the preview follows */
            onStep: function (numberInput) {
                try {
                    if (typeof numberInput.onChanging === 'function') numberInput.onChanging();
                } catch (e) { }
                try {
                    if (typeof numberInput.onChange === 'function') numberInput.onChange();
                } catch (e) { }
            }
        });
        etHGutter = gGutterField.add('edittext', undefined, String(defaultGutterVal)); // rulerType
        etHGutter.characters = 3;
        etHGutter.helpTip = getLabel('tipGutter');
        bindSteppedArrowKeys(etHGutter, gutterStepper); /* ↑↓キーも∧∨と同じ処理で増減 / arrow keys share the stepper's logic */

        var stGutterUnit = gGutter.add('statictext', undefined, rulerUnitLabel);

        // OFF→0固定 & ディム / ON→復帰
        var lastGutterText = etHGutter.text;
        function applyGutterEnabled() {
            if (!cbUseGutter.value) {
                lastGutterText = etHGutter.text;
                etHGutter.text = '0';
                etHGutter.enabled = false;
                gutterStepper.enabled = false;
                stGutterUnit.enabled = false;
                redrawSteppersIn(gutterStepper);
            } else {
                etHGutter.enabled = true;
                gutterStepper.enabled = true;
                stGutterUnit.enabled = true;
                redrawSteppersIn(gutterStepper);
                // 0のまま戻したくない場合は直前値に戻す
                if (etHGutter.text === '0' && lastGutterText && lastGutterText !== '0') {
                    etHGutter.text = lastGutterText;
                }
            }
        }
        cbUseGutter.onClick = applyGutterEnabled;
        applyGutterEnabled();

        // ガター値をmm指定でセット（rulerTypeに変換して入力欄へ）
        function setGutterByMm(mmVal) {
            var val = ptToUnit(unitToPt(mmVal, UNITS[1]), rulerUnit);
            // 表示用に丸め（pt/pxは整数、その他は小数1桁）
            if (rulerUnitLabel === 'pt' || rulerUnitLabel === 'px') {
                val = Math.round(val);
            } else {
                val = Math.round(val * 10) / 10;
            }
            etHGutter.text = String(val);
        }

        /* 1行目をヘッダー行にする / Treat first row as header */
        var cbHeader = pOpt.add('checkbox', undefined, getLabel('headerRow'));
        cbHeader.helpTip = getLabel('tipHeaderRow');
        cbHeader.value = true;

        /* 2カラムレイアウト / Two-column layout */
        var gCols = dlg.add('group');
        gCols.orientation = 'row';
        gCols.alignChildren = ['fill', 'top'];

        var gLeft = gCols.add('group');
        gLeft.orientation = 'column';
        gLeft.alignChildren = 'fill';

        var gRight = gCols.add('group');
        gRight.orientation = 'column';
        gRight.alignChildren = 'fill';

        /* 塗り / Fill */
        var pFill = gLeft.add('panel', undefined, getLabel('fillPanel'));
        setupPanel(pFill);
        pFill.alignChildren = ['left', 'top'];

        var gFill = pFill.add('group');
        gFill.orientation = 'row';
        gFill.alignChildren = ['left', 'center'];

        var cbFill = gFill.add('checkbox', undefined, getLabel('fillCheck'));
        cbFill.helpTip = getLabel('tipFill');

        // デフォルト：塗りOFF
        cbFill.value = false;

        /* 塗りオプション / Fill options */
        var pFillOpt = pFill.add('panel', undefined, getLabel('fillOptionPanel'));
        setupPanel(pFillOpt, 6);
        pFillOpt.alignChildren = ['left', 'top'];

        // 行方向に連結（UI）
        var cbFillJoinRow = pFillOpt.add('checkbox', undefined, getLabel('fillJoinRow'));
        cbFillJoinRow.helpTip = getLabel('tipFillJoinRow');
        cbFillJoinRow.value = false;

        // ゼブラ（UI）
        var cbZebra = pFillOpt.add('checkbox', undefined, getLabel('zebra'));
        cbZebra.helpTip = getLabel('tipZebra');
        cbZebra.value = false;

        // ヘッダー行のみ（UI）
        var cbFillHeaderOnly = pFillOpt.add('checkbox', undefined, getLabel('fillHeaderOnly'));
        cbFillHeaderOnly.helpTip = getLabel('tipFillHeaderOnly');
        cbFillHeaderOnly.value = false;

        // 塗りOFFならゼブラ/行方向に連結/ヘッダー行のみ はディム表示
        function applyFillEnabled() {
            var on = !!cbFill.value;

            pFillOpt.enabled = on;
            cbZebra.enabled = on;
            cbFillJoinRow.enabled = on;
            cbFillHeaderOnly.enabled = on;

            if (!on) {
                cbZebra.value = false;
                cbFillJoinRow.value = false;
                cbFillHeaderOnly.value = false;
            }
        }

        // ON時：ガターを0にして横方向に連結 / When ON: force gutter=0 and join horizontally
        function applyFillJoinRow() {
            if (cbFillJoinRow.value) {
                cbUseGutter.value = false;
                applyGutterEnabled();
            }
        }
        cbFillJoinRow.onClick = applyFillJoinRow;

        // ON時：ガター0 + ヘッダーON + 塗りは1行目のみ
        function applyFillHeaderOnly() {
            if (cbFillHeaderOnly.value) {
                // ガターを0に
                cbUseGutter.value = false;
                applyGutterEnabled();

                // 1行目をヘッダーに
                cbHeader.value = true;

                // 競合回避：ゼブラはOFF（排他）
                cbZebra.value = false;

                // 競合回避：行方向に連結はOFF
                cbFillJoinRow.value = false;
            }
        }
        cbFillHeaderOnly.onClick = applyFillHeaderOnly;

        // 排他制御：ゼブラON時は「ヘッダー行のみ」をOFF
        cbZebra.onClick = function () {
            if (cbZebra.value) {
                cbFillHeaderOnly.value = false;
            }
        };

        cbFill.onClick = function () {
            applyFillEnabled();
            // 塗りOFFになったら状態をリセット
            if (!cbFill.value) {
                cbZebra.value = false;
                cbFillJoinRow.value = false;
                cbFillHeaderOnly.value = false;
            }
        };

        // 初期反映
        applyFillEnabled();

        /* 縦罫 / Vertical rules */
        var pVrule = gRight.add('panel', undefined, getLabel('vRulePanel'));
        setupPanel(pVrule);
        pVrule.alignChildren = ['left', 'top'];

        // 線（横ケイ＋縦ケイの有効/無効）
        var cbRule = pVrule.add('checkbox', undefined, getLabel('ruleCheck'));
        cbRule.helpTip = getLabel('tipRule');
        cbRule.value = true;

        // 縦ケイ
        var pVkei = pVrule.add('panel', undefined, getLabel('vRuleLabel'));
        setupPanel(pVkei, 6);
        pVkei.alignChildren = ['left', 'top'];

        var gVrule = pVkei.add('group');
        gVrule.orientation = 'column';
        gVrule.alignChildren = ['left', 'top'];

        var rbVruleNone = gVrule.add('radiobutton', undefined, getLabel('none'));
        rbVruleNone.helpTip = getLabel('tipVruleNone');
        var rbVruleGapsOnly = gVrule.add('radiobutton', undefined, getLabel('gapsOnly'));
        rbVruleGapsOnly.helpTip = getLabel('tipVruleGapsOnly');
        var rbVruleAll = gVrule.add('radiobutton', undefined, getLabel('all'));
        rbVruleAll.helpTip = getLabel('tipVruleAll');

        // デフォルト：列間のみ
        rbVruleGapsOnly.value = true;

        // 「線」OFF時は縦ケイを「なし」にしてディム表示 / If Rules OFF, force vertical rules to None and dim
        function applyRuleEnabled() {
            if (!cbRule.value) {
                rbVruleNone.value = true;
                pVkei.enabled = false;
            } else {
                pVkei.enabled = true;
            }
        }
        cbRule.onClick = applyRuleEnabled;
        applyRuleEnabled();

        // プリセット適用（UIのみ。設定ロジックは後で追加可能）
        function applyPreset() {
            isApplyingPreset = true;
            try {
                var presetId = getSelectedPresetId();
                if (presetId === "manual") return; // 手動

                // 共通：1行目ON
                cbHeader.value = true;
                cbFillJoinRow.value = false;

                // プリセット用：ヘッダー行のみ（現状のプリセットはすべてOFF）
                var presetHeaderOnly = false;
                cbFillHeaderOnly.value = presetHeaderOnly;

                // 1) 塗りA：アイテムをセルとして扱い、各セルに塗りを設定
                if (presetId === "fillA") {
                    cbFill.value = true;
                    applyFillEnabled();

                    // 塗りオプション（明示）
                    cbFillJoinRow.value = false;
                    cbFillHeaderOnly.value = false;
                    cbZebra.value = false; // ←重要：ゼブラは必ずOFF

                    cbRule.value = false;
                    applyRuleEnabled();

                    cbUseGutter.value = true;
                    applyGutterEnabled();
                    setGutterByMm(1);

                    // 線OFFのため縦ケイは「なし」
                    rbVruleNone.value = true;
                    applyRuleEnabled();
                    return;
                }

                // 2) 塗りB (idx==2): 塗り＋線（ガターOFF）＋見出し行のみ塗り（縦ケイ：列間のみ）
                if (presetId === "fillB") {
                    cbFill.value = true;
                    applyFillEnabled();

                    // 塗りオプション（明示）
                    cbFillJoinRow.value = false;
                    cbFillHeaderOnly.value = false;
                    cbZebra.value = true;

                    cbRule.value = false;
                    applyRuleEnabled();

                    cbUseGutter.value = true;
                    applyGutterEnabled();
                    setGutterByMm(1);

                    // 線OFFのため縦ケイは「なし」
                    rbVruleNone.value = true;
                    applyRuleEnabled();
                    return;
                }

                // 3) 塗りC (idx==3): 塗りBの複製（ガターOFF）
                if (presetId === "fillC") {
                    cbFill.value = true;
                    applyFillEnabled();

                    // 塗りオプション（明示）
                    cbFillJoinRow.value = true;
                    cbFillHeaderOnly.value = false;
                    cbZebra.value = true;

                    cbRule.value = false;
                    applyRuleEnabled();

                    cbUseGutter.value = false; // 0扱い（連結）
                    applyGutterEnabled();
                    setGutterByMm(1);

                    // 線OFFのため縦ケイは「なし」
                    rbVruleNone.value = true;
                    applyRuleEnabled();
                    return;
                }

                // 4) 塗り＋線A (idx==4): 塗り＋線（ガターOFF）＋見出し行のみ塗り（縦ケイ：すべて）
                if (presetId === "fillStrokeA") {
                    cbFill.value = true;
                    applyFillEnabled();

                    // 塗りオプション（明示）
                    cbFillJoinRow.value = false;
                    cbZebra.value = false;

                    cbRule.value = true;
                    applyRuleEnabled();

                    cbUseGutter.value = false; // 0扱い
                    applyGutterEnabled();

                    cbHeader.value = true;

                    // 縦ケイ：すべて
                    rbVruleAll.value = true;
                    applyRuleEnabled();

                    // 見出し行のみ
                    cbFillHeaderOnly.value = true;
                    applyFillHeaderOnly();
                    return;
                }

                // 5) 塗り＋線B (idx==5): 塗り＋線（ガターOFF）＋見出し行のみ塗り（縦ケイ：列間のみ）
                if (presetId === "fillStrokeB") {
                    cbFill.value = true;
                    applyFillEnabled();

                    // 塗りオプション（明示）
                    cbFillJoinRow.value = false;
                    cbZebra.value = false;

                    cbRule.value = true;
                    applyRuleEnabled();

                    cbUseGutter.value = false; // 0扱い
                    applyGutterEnabled();

                    cbHeader.value = true;

                    // 縦ケイ：列間のみ
                    rbVruleGapsOnly.value = true;
                    applyRuleEnabled();

                    // 見出し行のみ
                    cbFillHeaderOnly.value = true;
                    applyFillHeaderOnly();
                    return;
                }

                // 6) 線A-1 (idx==6): セルごとにすべての罫線（ガターあり）
                if (presetId === "strokeA1") {
                    cbFill.value = false;
                    applyFillEnabled();
                    cbFillHeaderOnly.value = presetHeaderOnly;
                    cbRule.value = true;

                    cbUseGutter.value = true;
                    applyGutterEnabled();
                    setGutterByMm(2);

                    rbVruleAll.value = true;
                    applyRuleEnabled();
                    return;
                }

                // 7) 線A-2 (idx==7): セルごとにすべての罫線（ガターあり）左右の縦ケイなし
                if (presetId === "strokeA2") {
                    cbFill.value = false;
                    applyFillEnabled();
                    cbFillHeaderOnly.value = presetHeaderOnly;
                    cbRule.value = true;

                    cbUseGutter.value = true;
                    applyGutterEnabled();
                    setGutterByMm(1);

                    rbVruleGapsOnly.value = true;
                    applyRuleEnabled();
                    return;
                }

                // 8) 線B-1 (idx==8): 罫線（ガターあり）左右の縦ケイなし
                if (presetId === "strokeB1") {
                    cbFill.value = false;
                    applyFillEnabled();
                    cbFillHeaderOnly.value = presetHeaderOnly;
                    cbRule.value = true;

                    cbUseGutter.value = false; // 0扱い（連結）
                    applyGutterEnabled();

                    rbVruleGapsOnly.value = true;
                    applyRuleEnabled();
                    return;
                }

                // 9) 線B-2 (idx==9): 罫線（ガターあり）ケイなし
                if (presetId === "strokeB2") {
                    cbFill.value = false;
                    applyFillEnabled();
                    cbFillHeaderOnly.value = presetHeaderOnly;
                    cbRule.value = true;

                    cbUseGutter.value = false; // 0扱い（連結）
                    applyGutterEnabled();

                    rbVruleNone.value = true;
                    applyRuleEnabled();
                    return;
                }

                // 10) 線C-1 (idx==10): すべてのセルに罫線（ガターなし）
                if (presetId === "strokeC1") {
                    cbFill.value = false;
                    applyFillEnabled();
                    cbFillHeaderOnly.value = presetHeaderOnly;

                    cbRule.value = true;

                    cbUseGutter.value = false; // 0扱い（連結）
                    applyGutterEnabled();

                    // ヘッダーOFF
                    cbHeader.value = false;

                    rbVruleAll.value = true;
                    applyRuleEnabled();
                    return;
                }

                // 11) 線C-2 (idx==11): すべてのセルに罫線（ガターなし）＋見出し行
                if (presetId === "strokeC2") {
                    cbFill.value = false;
                    applyFillEnabled();
                    cbFillHeaderOnly.value = presetHeaderOnly;

                    cbRule.value = true;

                    cbUseGutter.value = false; // 0扱い（連結）
                    applyGutterEnabled();

                    // ヘッダーON
                    cbHeader.value = true;

                    rbVruleAll.value = true;
                    applyRuleEnabled();
                    return;
                }
                // NOTE: 今後プリセットでヘッダー行のみをONにする場合は presetHeaderOnly=true にしてから
                // cbFillHeaderOnly.value を反映し、必要なら applyFillHeaderOnly() を呼ぶ。
            } finally {
                isApplyingPreset = false;
                // プリセット適用後にプレビュー更新（return で抜けても finally は必ず通る）
                try { requestPreviewUpdate(); } catch (e) { }
            }
        }

        ddPreset.onChange = function () {
            applyPreset();
        };

        // --- 手動変更検知 / Manual change detection ---
        function hookManual(control) {
            var prev = control.onClick;
            control.onClick = function () {
                if (prev) prev();
                setPresetManual();
                try { requestPreviewUpdate(); } catch (e) { }
            };
        }

        // チェックボックス類
        hookManual(cbFill);
        hookManual(cbZebra);
        hookManual(cbFillJoinRow);
        hookManual(cbFillHeaderOnly);
        hookManual(cbUseGutter);
        hookManual(cbHeader);
        hookManual(cbRule);

        // ラジオボタン
        hookManual(rbVruleNone);
        hookManual(rbVruleGapsOnly);
        hookManual(rbVruleAll);

        // ガター数値の手動変更
        etHGutter.onChanging = function () {
            setPresetManual();
            try { requestPreviewUpdate(); } catch (e) { }
        };

        // セッション状態を復元
        restoreDialogState({
            ddPreset: ddPreset,
            cbUseGutter: cbUseGutter,
            etHGutter: etHGutter,
            cbHeader: cbHeader,
            cbFill: cbFill,
            cbZebra: cbZebra,
            cbFillJoinRow: cbFillJoinRow,
            cbFillHeaderOnly: cbFillHeaderOnly,
            cbRule: cbRule,
            rbVruleNone: rbVruleNone,
            rbVruleGapsOnly: rbVruleGapsOnly,
            rbVruleAll: rbVruleAll,
            applyGutterEnabled: applyGutterEnabled,
            applyFillEnabled: applyFillEnabled,
            applyRuleEnabled: applyRuleEnabled,
            applyFillJoinRow: applyFillJoinRow,
            applyFillHeaderOnly: applyFillHeaderOnly
        });

        /* ボタン行（左：プレビュー、右：キャンセル・OK） / Button row (left: Preview, right: Cancel and OK) */
        var buttonRow = addButtonRow(dlg);

        cbPreview = buttonRow.leftGroup.add('checkbox', undefined, getLabel('previewLabel'));
        cbPreview.helpTip = getLabel('tipPreview');
        cbPreview.value = true;

        var btnCancel = buttonRow.rightGroup.add('button', undefined, getLabel('cancel'), { name: 'cancel' });
        var btnOK = buttonRow.rightGroup.add('button', undefined, getLabel('ok'), { name: 'ok' });
        alignRightOnlyButtonRow(buttonRow);

        btnCancel.onClick = function () {
            saveDialogState({
                ddPreset: ddPreset,
                cbUseGutter: cbUseGutter,
                etHGutter: etHGutter,
                cbHeader: cbHeader,
                cbFill: cbFill,
                cbZebra: cbZebra,
                cbFillJoinRow: cbFillJoinRow,
                cbFillHeaderOnly: cbFillHeaderOnly,
                cbRule: cbRule,
                rbVruleNone: rbVruleNone,
                rbVruleGapsOnly: rbVruleGapsOnly,
                rbVruleAll: rbVruleAll
            });
            try { clearPreview(); } catch (e) { }
            dlg.close(0);
        };
        btnOK.onClick = function () {
            saveDialogState({
                ddPreset: ddPreset,
                cbUseGutter: cbUseGutter,
                etHGutter: etHGutter,
                cbHeader: cbHeader,
                cbFill: cbFill,
                cbZebra: cbZebra,
                cbFillJoinRow: cbFillJoinRow,
                cbFillHeaderOnly: cbFillHeaderOnly,
                cbRule: cbRule,
                rbVruleNone: rbVruleNone,
                rbVruleGapsOnly: rbVruleGapsOnly,
                rbVruleAll: rbVruleAll
            });
            dlg.close(1);
        };
        dlg.onClose = function () {
            try { clearPreview(); } catch (e) { }
            try {
                saveDialogState({
                    ddPreset: ddPreset,
                    cbUseGutter: cbUseGutter,
                    etHGutter: etHGutter,
                    cbHeader: cbHeader,
                    cbFill: cbFill,
                    cbZebra: cbZebra,
                    cbFillJoinRow: cbFillJoinRow,
                    cbFillHeaderOnly: cbFillHeaderOnly,
                    cbRule: cbRule,
                    rbVruleNone: rbVruleNone,
                    rbVruleGapsOnly: rbVruleGapsOnly,
                    rbVruleAll: rbVruleAll
                });
            } catch (e) { }
        };

        function requestPreviewUpdate() {
            try {
                if (cbPreview && cbPreview.value) {
                    applyPreviewNow();
                } else {
                    clearPreview();
                }
            } catch (e) { }
        }

        // Helper to ensure doc/currentSelection/layers/colors for both preview and final
        function ensureDocSelAndLayers() {
            try {
                if (app.documents.length === 0) return false;
                doc = app.activeDocument;
                currentSelection = doc.selection;
                baseLayer = doc.activeLayer;
                if (!currentSelection || currentSelection.length === 0) return false;

                // Layers
                try {
                    if (!lineLayer) lineLayer = doc.layers.getByName('罫線レイヤー');
                } catch (e1) {
                    try {
                        lineLayer = doc.layers.add();
                        lineLayer.name = '罫線レイヤー';
                    } catch (e) { }
                }
                try {
                    if (!fillLayer) fillLayer = doc.layers.getByName('塗りレイヤー');
                } catch (e2) {
                    try {
                        fillLayer = doc.layers.add();
                        fillLayer.name = '塗りレイヤー';
                    } catch (e) { }
                }
                try { if (lineLayer && baseLayer && lineLayer !== baseLayer) lineLayer.move(baseLayer, ElementPlacement.PLACEAFTER); } catch (e) { }
                try { if (fillLayer && lineLayer && fillLayer !== lineLayer) fillLayer.move(lineLayer, ElementPlacement.PLACEAFTER); } catch (e) { }

                // Colors
                try {
                    if (!blackColor) {
                        blackColor = new CMYKColor();
                        blackColor.cyan = 0; blackColor.magenta = 0; blackColor.yellow = 0; blackColor.black = 100;
                    }
                    if (!fillGray) {
                        fillGray = new CMYKColor();
                        fillGray.cyan = 0; fillGray.magenta = 0; fillGray.yellow = 0; fillGray.black = 15;
                    }
                    if (!fillGrayHeader) {
                        fillGrayHeader = new CMYKColor();
                        fillGrayHeader.cyan = 0; fillGrayHeader.magenta = 0; fillGrayHeader.yellow = 0; fillGrayHeader.black = 40;
                    }
                    if (!fillGrayHeaderZebra) {
                        fillGrayHeaderZebra = new CMYKColor();
                        fillGrayHeaderZebra.cyan = 0; fillGrayHeaderZebra.magenta = 0; fillGrayHeaderZebra.yellow = 0; fillGrayHeaderZebra.black = 50;
                    }
                    if (!fillGrayZebra) {
                        fillGrayZebra = new CMYKColor();
                        fillGrayZebra.cyan = 0; fillGrayZebra.magenta = 0; fillGrayZebra.yellow = 0; fillGrayZebra.black = 30;
                    }
                } catch (e) { }

                return true;
            } catch (e) {
                return false;
            }
        }

        function applyPreviewNow() {
            if (!cbPreview || !cbPreview.value) {
                clearPreview();
                return;
            }

            // Rebuild preview from current dialog state
            clearPreview();

            if (!ensureDocSelAndLayers()) return;

            try {
                isPreviewing = true;
                previewIsCurrent = false;

                // Columns + params from UI
                buildCalcColumnsAndParams();

                // Draw preview
                generateMain();
                app.redraw();

                // Cleanup calc proxies only (outlined duplicates)
                try {
                    var _pc = 0;
                    try { _pc = (calcCleanups && typeof calcCleanups.length === 'number') ? calcCleanups.length : 0; } catch (eLen2) { _pc = 0; }
                    for (var ii = 0; ii < _pc; ii++) {
                        try {
                            var fn2 = null;
                            try { fn2 = calcCleanups[ii]; } catch (eGet2) { fn2 = null; }
                            if (fn2) { try { fn2(); } catch (eRun2) { } }
                        } catch (e) { }
                    }
                } catch (e) { }

                previewIsCurrent = true;
                app.redraw();
            } catch (e) {
                try { clearPreview(); } catch (__) { }
                previewIsCurrent = false;
            } finally {
                isPreviewing = false;
            }
        }

        // ドキュメントチェック（ダイアログより前に移動）
        // Ensure doc/currentSelection/layers/colors
        // Declare variables as globals (remove var to avoid shadowing)
        if (!ensureDocSelAndLayers()) {
            if (app.documents.length === 0) { alert(getLabel('alertOpenDoc')); } else { alert(getLabel('alertSelectObj')); }
            return;
        }
        // --- Calculation proxy layer and outline proxies for geometricBounds ---
        // Build calculation proxies for selection after dialog confirmation
        // After dlg.show() confirmed:
        // 1. Create temp layer
        // 2. For each selection, duplicate & outline as needed
        // 3. Build srcItems, calcItems, columns based on outlined proxies
        // 4. Clean up all proxies/layer at the end

        // Proxy/calc data
        var srcItems = [];
        var calcProxyList = [];
        var calcCleanups = [];
        var calcLayer = null;
        var columns = [];
        var calcItems = [];

        /* ダイアログの値（buildCalcColumnsAndParams() が入れ、generateMain() が読む）/ dialog values, set by buildCalcColumnsAndParams() and read by generateMain() */
        var isZebra, isFillJoinRow, isFillHeaderOnly, isHeaderRow;
        var hGutterVal, hGutterPt, vRuleMode, doFill, doRule, fillMode, KEEP_GAP_PT;

        addVersionFooter(dlg); /* 左下にスクリプト名とバージョン / script name and version at the bottom left */
        prepareDialogWindow(dlg, SCRIPT_NAME);
        if (dlg.show() !== 1) return;

        // OK: if preview is on and current, keep it as final (no regeneration)
        if (cbPreview && cbPreview.value && previewIsCurrent) {
            previewItems = [];      // keep objects (do not remove on exit)
            previewIsCurrent = false;
            return;
        }

        function buildCalcColumnsAndParams() {
            // Reset containers
            srcItems = [];
            calcProxyList = [];
            calcCleanups = [];
            calcLayer = null;
            columns = [];
            calcItems = [];

            // 1) temp layer
            var calcLayerName = "__TabularizeCalc__";
            try { calcLayer = doc.layers.getByName(calcLayerName); }
            catch (e) { calcLayer = doc.layers.add(); calcLayer.name = calcLayerName; }
            try { calcLayer.zOrder(ZOrderMethod.BRINGTOFRONT); } catch (e) { }
            try {
                calcLayer.visible = true;
            } catch (e) {}
            try { calcLayer.locked = false; } catch (e) { }

            // 2) proxies
            var seenSrc = [];
            for (var i = 0; i < currentSelection.length; i++) {
                var it = currentSelection[i];
                var g = getSelectedAncestorGroup(it);
                if (g) it = g;
                if (arrayHasRef(seenSrc, it)) continue;
                seenSrc.push(it);
                srcItems.push(it);

                var proxy = { src: it, calc: it, cleanup: null };

                if (it.typename === "TextFrame") {
                    var dup = it.duplicate(calcLayer, ElementPlacement.PLACEATBEGINNING);
                    var outlined = null;
                    try { outlined = dup.createOutline(); } catch (eO) { outlined = null; }
                    try { if (dup && dup.parent) dup.remove(); } catch (e) { }
                    if (outlined) {
                        try { outlined.opacity = 0; } catch (e) { }
                        proxy.calc = outlined;
                        proxy.cleanup = (function (gg) { return function () { try { gg.remove(); } catch (e) { } }; })(outlined);
                    }
                } else if (it.typename === "GroupItem" && hasAnyTextFrame(it)) {
                    var dupg = it.duplicate(calcLayer, ElementPlacement.PLACEATBEGINNING);
                    try { while (dupg.textFrames.length > 0) { dupg.textFrames[0].createOutline(); } } catch (e) { }
                    try { dupg.opacity = 0; } catch (e) { }
                    proxy.calc = dupg;
                    proxy.cleanup = (function (gg2) { return function () { try { gg2.remove(); } catch (e) { } }; })(dupg);
                }

                calcProxyList.push(proxy);
                if (proxy.cleanup) calcCleanups.push(proxy.cleanup);
            }

            // 3) columns
            calcItems = [];
            for (var ci = 0; ci < calcProxyList.length; ci++) calcItems.push(calcProxyList[ci].calc);
            calcItems.sort(function (a, b) { return a.geometricBounds[0] - b.geometricBounds[0]; });

            columns = [];
            if (calcItems.length > 0) {
                var currentColumn = [calcItems[0]];
                columns.push(currentColumn);
                for (var j = 1; j < calcItems.length; j++) {
                    var item = calcItems[j];
                    var itemLeft = item.geometricBounds[0];
                    var prevColMaxRight = getMaxRightInColumn(currentColumn);
                    if (itemLeft < prevColMaxRight) currentColumn.push(item);
                    else { currentColumn = [item]; columns.push(currentColumn); }
                }
            }

            // 4) params from UI
            isZebra = cbZebra.value;
            isFillJoinRow = cbFillJoinRow.value;
            isFillHeaderOnly = cbFillHeaderOnly.value;
            isHeaderRow = cbHeader.value;

            hGutterVal = cbUseGutter.value ? parseFloat(etHGutter.text) : 0;
            if (isNaN(hGutterVal) || hGutterVal < 0) hGutterVal = 0;
            hGutterPt = unitToPt(hGutterVal, rulerUnit);

            vRuleMode = rbVruleNone.value ? 'none' : (rbVruleAll.value ? 'all' : 'gapsOnly');

            doFill = cbFill.value;
            doRule = cbRule.value;

            fillMode = (doFill && doRule) ? 'fillAndRule' : (doFill ? 'fillOnly' : 'none');
            KEEP_GAP_PT = hGutterPt;
        }

        try {
            buildCalcColumnsAndParams();
            generateMain();
        } finally {
            // --- Cleanup calc proxies (outlined duplicates only) ---
            try {
                var _cleanupCount = 0;
                try { _cleanupCount = (calcCleanups && typeof calcCleanups.length === 'number') ? calcCleanups.length : 0; } catch (e) { _cleanupCount = 0; }
                for (var cl = 0; cl < _cleanupCount; cl++) {
                    try {
                        var fn = null;
                        try { fn = calcCleanups[cl]; } catch (e) { fn = null; }
                        if (fn) { try { fn(); } catch (e) { } }
                    } catch (e) { }
                }
            } catch (e) { }
        }

        // 生成処理本体 / Main generation
        function generateMain() {

            // 列ごとの左右端を先に計算しておく（列間Aを求めるため）
            var colBounds = []; // {minX, maxX}
            for (var c0 = 0; c0 < columns.length; c0++) {
                var colItems0 = columns[c0];
                var minX0 = 999999;
                var maxX0 = -999999;
                for (var k0 = 0; k0 < colItems0.length; k0++) {
                    var bb0 = colItems0[k0].geometricBounds; // [left, top, right, bottom]
                    if (bb0[0] < minX0) minX0 = bb0[0];
                    if (bb0[2] > maxX0) maxX0 = bb0[2];
                }
                colBounds.push({ minX: minX0, maxX: maxX0 });
            }

            // --- 行（ロウ）を全体で共通化 ---
            // 高さが異なるテキストが混在しても、同じ行として扱い、全列で同じYに横罫を引く
            var rowTol = 2.0; // 同一行とみなす中心Yの許容値(pt) ※必要に応じて調整

            // 行（ロウ）定義は「最も行数が多い列」を基準にする
            // 例：別列に複数行をまたぐグループ（背の高い要素）があっても、行グリッドが歪まない
            var baseColIdx = 0;
            var maxCount = -1;
            for (var bc = 0; bc < columns.length; bc++) {
                if (columns[bc].length > maxCount) {
                    maxCount = columns[bc].length;
                    baseColIdx = bc;
                }
            }

            // 基準列のアイテムだけで行をクラスタリング
            // 行の高さは「その行で一番高さのあるアイテム」を基準にする（基準列内で）
            var allRows = []; // {centerY, maxH}
            var baseItemsSorted = columns[baseColIdx].slice(0);
            baseItemsSorted.sort(function (a, b) { return b.geometricBounds[1] - a.geometricBounds[1]; });

            for (var ai = 0; ai < baseItemsSorted.length; ai++) {
                var it = baseItemsSorted[ai];
                var bb = it.geometricBounds; // [left, top, right, bottom]
                var top = bb[1];
                var bottom = bb[3];
                var h = top - bottom;
                var center = (top + bottom) / 2;

                var ridx = findRowIndex(allRows, center, rowTol);
                if (ridx === -1) {
                    allRows.push({ centerY: center, maxH: h });
                } else {
                    if (h > allRows[ridx].maxH) allRows[ridx].maxH = h;
                    // centerは軽く追従（安定化）
                    allRows[ridx].centerY = (allRows[ridx].centerY + center) / 2;
                }
            }

            // 上→下に並び替え（centerYで）
            allRows.sort(function (a, b) { return b.centerY - a.centerY; });

            // 罫線Yを確定：各行間の中間（全列共通）
            // 行ボックスは centerY ± (maxH/2) で定義（行内で一番高い要素に合わせる）
            var yListGlobal = [];

            function rowTop(i) {
                return allRows[i].centerY + (allRows[i].maxH / 2);
            }
            function rowBottom(i) {
                return allRows[i].centerY - (allRows[i].maxH / 2);
            }

            if (allRows.length >= 2) {
                // 行間の中間（行区切り）
                for (var r = 0; r < allRows.length - 1; r++) {
                    var upperBottom = rowBottom(r);
                    var lowerTop = rowTop(r + 1);
                    var gap = upperBottom - lowerTop;
                    var mid = upperBottom - (gap / 2);
                    yListGlobal.push(mid);
                }

                // 最上段：次の行間から算出
                var firstGap = rowBottom(0) - rowTop(1);
                yListGlobal.push(rowTop(0) + (firstGap / 2));

                // 最下段：直前の行間から算出
                var last = allRows.length - 1;
                var lastGap = rowBottom(last - 1) - rowTop(last);
                yListGlobal.push(rowBottom(last) - (lastGap / 2));

            } else if (allRows.length === 1) {
                var t0 = rowTop(0);
                var b0 = rowBottom(0);
                var rowH = t0 - b0;
                yListGlobal.push(t0 + (rowH / 2));
                yListGlobal.push(b0 - (rowH / 2));
            }

            // 近いYを統合してから描画（最後の保険）
            var yTol = 0.4;
            var yUniqGlobal = [];
            for (var yiG = 0; yiG < yListGlobal.length; yiG++) {
                addUniqueY(yUniqGlobal, yListGlobal[yiG], yTol);
            }
            yUniqGlobal.sort(function (a, b) { return b - a; });

            var yTopBorder = (yUniqGlobal.length > 0) ? yUniqGlobal[0] : 0;
            var yBottomBorder = (yUniqGlobal.length > 0) ? yUniqGlobal[yUniqGlobal.length - 1] : 0;

            // 列ごとのセル領域（塗り）の左右境界を作る / Build fill boundaries per column
            // 列境界は中央（xMid）を共有し、塗り側のinsetでガター見かけを作る
            var colFillLeft = [];
            var colFillRight = [];
            var halfGap = 0;

            for (var cc2 = 0; cc2 < columns.length; cc2++) {
                // 左境界
                if (cc2 === 0) {
                    // 外側は現行の延長ロジックと整合（padding + 端の伸ばし）
                    var minX_0 = colBounds[cc2].minX;
                    var maxX_0 = colBounds[cc2].maxX;
                    var extL0 = 0;
                    if (columns.length >= 2) {
                        var A0_ = colBounds[1].minX - maxX_0;
                        extL0 = (A0_ - KEEP_GAP_PT) / 2;
                        if (extL0 < 0) extL0 = 0;
                    }
                    colFillLeft[cc2] = minX_0 - paddingPt - extL0;
                } else {
                    var xMidL = (colBounds[cc2 - 1].maxX + colBounds[cc2].minX) / 2;
                    colFillLeft[cc2] = xMidL;
                }

                // 右境界
                if (cc2 === columns.length - 1) {
                    var minX_n = colBounds[cc2].minX;
                    var maxX_n = colBounds[cc2].maxX;
                    var extRn = 0;
                    if (columns.length >= 2) {
                        var An_ = minX_n - colBounds[cc2 - 1].maxX;
                        extRn = (An_ - KEEP_GAP_PT) / 2;
                        if (extRn < 0) extRn = 0;
                    }
                    colFillRight[cc2] = maxX_n + paddingPt + extRn;
                } else {
                    var xMidR = (colBounds[cc2].maxX + colBounds[cc2 + 1].minX) / 2;
                    colFillRight[cc2] = xMidR;
                }
            }

            // --- 塗り / Fill ---
            if (doFill && yUniqGlobal.length >= 2) {
                if (isFillHeaderOnly) {
                    // ヘッダー行のみ：1行目だけ塗る（横方向に連結）
                    var xL0 = colFillLeft[0];
                    var xR0 = colFillRight[columns.length - 1];

                    var yTopH = yUniqGlobal[0];
                    var yBotH = yUniqGlobal[1];

                    var wH = xR0 - xL0;
                    var hH = yTopH - yBotH;
                    if (wH > 0 && hH > 0) {
                        var rectH = fillLayer.pathItems.rectangle(yTopH, xL0, wH, hH);
                        rectH.stroked = false;
                        rectH.filled = true;
                        // 塗り色：ヘッダーを優先し、ゼブラONならK50
                        rectH.fillColor = isZebra ? fillGrayHeaderZebra : fillGrayHeader;
                        if (isPreviewing) { try { previewItems.push(rectH); } catch (e) { } }
                    }

                } else if (isFillJoinRow) {
                    // 行方向に連結：各行1つの矩形（横方向に連結）
                    var xL0 = colFillLeft[0];
                    var xR0 = colFillRight[columns.length - 1];

                    for (var fr = 0; fr < yUniqGlobal.length - 1; fr++) {
                        var yTop = yUniqGlobal[fr];
                        var yBot = yUniqGlobal[fr + 1];

                        var left = xL0;
                        var right = xR0;
                        var top = yTop;
                        var bottom = yBot;

                        var w = right - left;
                        var h = top - bottom;
                        if (w <= 0 || h <= 0) continue;

                        var rect = fillLayer.pathItems.rectangle(top, left, w, h);
                        rect.stroked = false;
                        rect.filled = true;

                        // 塗り色：ヘッダーを優先し、ゼブラONなら奇数行をK30
                        if (isHeaderRow && fr === 0) {
                            rect.fillColor = isZebra ? fillGrayHeaderZebra : fillGrayHeader;
                        } else if (isZebra && ((fr + 1) % 2 === 1)) {
                            rect.fillColor = fillGrayZebra;
                        } else {
                            rect.fillColor = fillGray;
                        }
                        if (isPreviewing) { try { previewItems.push(rect); } catch (e) { } }
                    }

                } else {
                    // 通常：セルごと
                    // 見かけのガターを統一：列間・段間ともに KEEP_GAP_PT/2 にする
                    // 各方向をinsetずつ詰めるので、間隔は 2*inset になる
                    var insetX = KEEP_GAP_PT / 2;
                    var insetY = KEEP_GAP_PT / 2;

                    for (var fc = 0; fc < columns.length; fc++) {
                        var xL = colFillLeft[fc];
                        var xR = colFillRight[fc];

                        for (var fr2 = 0; fr2 < yUniqGlobal.length - 1; fr2++) {
                            var yTop2 = yUniqGlobal[fr2];
                            var yBot2 = yUniqGlobal[fr2 + 1];

                            // 内側へ詰める（負のオフセット相当）
                            var left2 = xL + insetX;
                            var right2 = xR - insetX;
                            var top2 = yTop2 - insetY;
                            var bottom2 = yBot2 + insetY;

                            var w2 = right2 - left2;
                            var h2 = top2 - bottom2;
                            if (w2 <= 0 || h2 <= 0) continue;

                            var rect2 = fillLayer.pathItems.rectangle(top2, left2, w2, h2);
                            rect2.stroked = false;
                            rect2.filled = true;

                            // 塗り色：ヘッダーを優先し、ゼブラONなら奇数行をK30
                            if (isHeaderRow && fr2 === 0) {
                                rect2.fillColor = isZebra ? fillGrayHeaderZebra : fillGrayHeader;
                            } else if (isZebra && ((fr2 + 1) % 2 === 1)) {
                                rect2.fillColor = fillGrayZebra;
                            } else {
                                rect2.fillColor = fillGray;
                            }
                            if (isPreviewing) { try { previewItems.push(rect2); } catch (e) { } }
                        }
                    }
                }
            }

            // --- 横罫（行ごと） ---
            if (doRule) {
                // ガターOFF（=0）なら、横ケイも表全体で連結して1本にする
                if (!cbUseGutter.value || KEEP_GAP_PT === 0) {
                    // 表全体の左右端（外側の伸ばしも考慮）
                    var minXLeft = colBounds[0].minX;
                    var maxXLeft = colBounds[0].maxX;
                    var minXRight = colBounds[columns.length - 1].minX;
                    var maxXRight = colBounds[columns.length - 1].maxX;

                    var extLeft = 0;
                    var extRight = 0;

                    if (columns.length >= 2) {
                        // 左端：1列目と2列目の間隔Aから B=(A-KEEP)/2
                        var A0 = colBounds[1].minX - maxXLeft;
                        extLeft = (A0 - KEEP_GAP_PT) / 2;
                        if (extLeft < 0) extLeft = 0;

                        // 右端：最終-1列目と最終列目の間隔Aから B=(A-KEEP)/2
                        var lastIdx = columns.length - 1;
                        var An = minXRight - colBounds[lastIdx - 1].maxX;
                        extRight = (An - KEEP_GAP_PT) / 2;
                        if (extRight < 0) extRight = 0;
                    }

                    var globalStartX = minXLeft - paddingPt - extLeft;
                    var globalEndX = maxXRight + paddingPt + extRight;

                    // When gutter is 0 and vertical rules are "all",
                    // draw the outer frame as a single rectangle (avoid 4 separate border lines)
                    var useRectBorder = (vRuleMode === 'all');
                    if (useRectBorder) {
                        try {
                            var bw = globalEndX - globalStartX;
                            var bh = yTopBorder - yBottomBorder;
                            if (bw > 0 && bh > 0) {
                                var borderRect = lineLayer.pathItems.rectangle(yTopBorder, globalStartX, bw, bh);
                                borderRect.filled = false;
                                borderRect.stroked = true;
                                borderRect.strokeColor = blackColor;
                                // If header row is ON, use the header line weight for the outer frame
                                borderRect.strokeWidth = isHeaderRow ? headerLineWeightPt : lineWeightPt;
                                try { borderRect.strokeJoin = StrokeJoin.MITERENDJOIN; } catch (e) { }
                                if (isPreviewing) { try { previewItems.push(borderRect); } catch (e) { } }
                            }
                        } catch (e) { }
                    }

                    var hStart = useRectBorder ? 1 : 0;
                    var hEnd = useRectBorder ? (yUniqGlobal.length - 1) : yUniqGlobal.length;
                    for (var iLine = hStart; iLine < hEnd; iLine++) {
                        // ヘッダーON時は「上から1本目と2本目」だけ 0.25mm、それ以外は基本 0.1mm
                        var strokeW = lineWeightPt;
                        if (isHeaderRow && iLine < 2) strokeW = headerLineWeightPt;
                        drawLine(globalStartX, yUniqGlobal[iLine], globalEndX, yUniqGlobal[iLine], strokeW);
                    }

                } else {
                    // ガターON：従来どおり、列ごとに線長を計算して描画
                    for (var c = 0; c < columns.length; c++) {
                        var colItems = columns[c];

                        var minX = colBounds[c].minX;
                        var maxX = colBounds[c].maxX;

                        // A：列間を計算（左/右）
                        // B = (A - 1mm) / 2 （マイナスなら0）
                        var extendLeft = 0;
                        var extendRight = 0;

                        // 内側（隣接列に向かう側）の伸ばし：列間Aから B=(A-1mm)/2 を算出
                        if (c > 0) {
                            var prevMaxX = colBounds[c - 1].maxX;
                            var A_left = minX - prevMaxX;
                            extendLeft = (A_left - KEEP_GAP_PT) / 2;
                            if (extendLeft < 0) extendLeft = 0;
                        }
                        if (c < columns.length - 1) {
                            var nextMinX = colBounds[c + 1].minX;
                            var A_right = nextMinX - maxX;
                            extendRight = (A_right - KEEP_GAP_PT) / 2;
                            if (extendRight < 0) extendRight = 0;
                        }

                        // 外側（端）の伸ばし：
                        // 1列目の左は「1列目と2列目の間隔A」から B=(A-1mm)/2
                        if (c === 0 && columns.length >= 2) {
                            var nextMinX0 = colBounds[1].minX;
                            var A0a = nextMinX0 - maxX;
                            var ext0 = (A0a - KEEP_GAP_PT) / 2;
                            if (ext0 < 0) ext0 = 0;
                            extendLeft = ext0;
                        }

                        // 最終列の右は「最終-1列目と最終列目の間隔A」から B=(A-1mm)/2
                        if (c === columns.length - 1 && columns.length >= 2) {
                            var prevMaxXn = colBounds[columns.length - 2].maxX;
                            var An2 = minX - prevMaxXn;
                            var extn = (An2 - KEEP_GAP_PT) / 2;
                            if (extn < 0) extn = 0;
                            extendRight = extn;
                        }

                        // パディング＋延長を適用
                        var lineStartX = minX - paddingPt - extendLeft;
                        var lineEndX = maxX + paddingPt + extendRight;

                        // 横罫線は全列共通のY（yUniqGlobal）で描画する
                        for (var iLine2 = 0; iLine2 < yUniqGlobal.length; iLine2++) {
                            var strokeW2 = lineWeightPt;
                            if (isHeaderRow && iLine2 < 2) strokeW2 = headerLineWeightPt;
                            drawLine(lineStartX, yUniqGlobal[iLine2], lineEndX, yUniqGlobal[iLine2], strokeW2);
                        }
                    }
                }
            }

            // --- 縦罫（列間のみ / すべて） ---
            if (doRule && vRuleMode !== 'none' && yUniqGlobal && yUniqGlobal.length > 0 && columns.length >= 2) {
                // 縦罫のX位置（列境界）を作る
                var vXs = [];

                // 列間のみ：列間（ガターの中央）
                for (var cc = 0; cc < columns.length - 1; cc++) {
                    var xMid = (colBounds[cc].maxX + colBounds[cc + 1].minX) / 2;
                    vXs.push(xMid);
                }

                // すべて：外枠（左/右）も追加
                if (vRuleMode === 'all') {
                    // 左端は「1列目と2列目の間隔A」から B=(A-KEEP)/2 を算出して外側に広げる
                    var leftMinX = colBounds[0].minX;
                    var leftExtend = 0;
                    {
                        var A0 = colBounds[1].minX - colBounds[0].maxX;
                        leftExtend = (A0 - KEEP_GAP_PT) / 2;
                        if (leftExtend < 0) leftExtend = 0;
                    }
                    var xLeftBorder = leftMinX - paddingPt - leftExtend;

                    // 右端は「最終-1列目と最終列目の間隔A」から B=(A-KEEP)/2
                    var lastIdx = columns.length - 1;
                    var rightMaxX = colBounds[lastIdx].maxX;
                    var rightExtend = 0;
                    {
                        var An = colBounds[lastIdx].minX - colBounds[lastIdx - 1].maxX;
                        rightExtend = (An - KEEP_GAP_PT) / 2;
                        if (rightExtend < 0) rightExtend = 0;
                    }
                    var xRightBorder = rightMaxX + paddingPt + rightExtend;

                    // 先頭/末尾に追加（重複しない順番で）
                    vXs.unshift(xLeftBorder);
                    vXs.push(xRightBorder);
                }

                // If outer border is drawn as a rectangle, remove the left/right border lines from vXs
                if ((!cbUseGutter.value || KEEP_GAP_PT === 0) && vRuleMode === 'all' && vXs.length >= 2) {
                    try { vXs = vXs.slice(1, vXs.length - 1); } catch (e) { }
                }

                // 縦罫を描画
                if (!cbUseGutter.value) {
                    // ガターOFF：縦罫は連結して1本で描画
                    for (var vx = 0; vx < vXs.length; vx++) {
                        drawLine(vXs[vx], yTopBorder, vXs[vx], yBottomBorder, lineWeightPt);
                    }
                } else {
                    // ガターON：セルごとに分割して描画（既存挙動）
                    // 端をvTrimずつ詰める（段間=2*vTrim）
                    var vTrim = KEEP_GAP_PT / 2;
                    for (var vx = 0; vx < vXs.length; vx++) {
                        for (var ry = 0; ry < yUniqGlobal.length - 1; ry++) {
                            var y1 = yUniqGlobal[ry];
                            var y2 = yUniqGlobal[ry + 1];

                            // y1 は上、y2 は下（y1 > y2）の想定
                            var segH = y1 - y2;
                            if (segH <= vTrim * 2) {
                                // 短すぎる場合は無理に詰めない（0長さや逆転防止）
                                drawLine(vXs[vx], y1, vXs[vx], y2, lineWeightPt);
                                continue;
                            }

                            var ys = y1 - vTrim;
                            var ye = y2 + vTrim;
                            drawLine(vXs[vx], ys, vXs[vx], ye, lineWeightPt);
                        }
                    }
                }
            }

        } // end generateMain

        /* ユーティリティ関数 / Utilities */

        /* 選択の正規化 / Normalize selection */

        /* グループを1アイテム扱い / Treat group as a single item */

        // 選択オブジェクトがグループ内にある場合、最上位の親グループを返す（グループ選択の有無は問わない）
        // If the item is inside a group, return the topmost parent group (regardless of group selection state).
        function getSelectedAncestorGroup(item) {
            var p = item;
            var found = null;
            while (p && p.parent && p.parent.typename === 'GroupItem') {
                found = p.parent;
                p = p.parent;
            }
            return found;
        }

        // ExtendScript互換：参照配列にobjが含まれるか（indexOfが無い環境向け）
        function arrayHasRef(arr, obj) {
            for (var i = 0; i < arr.length; i++) {
                if (arr[i] === obj) return true;
            }
            return false;
        }

        // 近いYを同一とみなしてユニークに追加する
        function addUniqueY(list, y, tol) {
            for (var i = 0; i < list.length; i++) {
                if (Math.abs(list[i] - y) <= tol) return;
            }
            list.push(y);
        }

        // rows配列から、centerYが近い行のインデックスを返す（見つからなければ-1）
        function findRowIndex(rows, centerY, tol) {
            for (var i = 0; i < rows.length; i++) {
                if (Math.abs(rows[i].centerY - centerY) <= tol) return i;
            }
            return -1;
        }

        // 列内の最大右端座標を取得する関数
        function getMaxRightInColumn(colAry) {
            var maxR = -999999;
            for (var i = 0; i < colAry.length; i++) {
                var r = colAry[i].geometricBounds[2];
                if (r > maxR) maxR = r;
            }
            return maxR;
        }

        // グループまたは子孫にTextFrameが含まれるか
        function hasAnyTextFrame(item) {
            if (!item) return false;
            if (item.typename === "TextFrame") return true;
            if (item.typename === "GroupItem") {
                if (item.textFrames && item.textFrames.length > 0) return true;
                // Recursively check subgroups
                for (var i = 0; i < item.groupItems.length; i++) {
                    if (hasAnyTextFrame(item.groupItems[i])) return true;
                }
            }
            return false;
        }

        // 線描画関数
        function drawLine(x1, y1, x2, y2, strokeW) {
            var pathItem = lineLayer.pathItems.add();
            pathItem.setEntirePath([[x1, y1], [x2, y2]]);
            pathItem.stroked = true;

            // 端部が重なってガターが黒く見えるのを防ぐ（端部をバットに固定）
            try { pathItem.strokeCap = StrokeCap.BUTTENDCAP; } catch (e) { }
            try { pathItem.strokeJoin = StrokeJoin.MITERENDJOIN; } catch (e) { }

            pathItem.strokeWidth = (typeof strokeW === 'number') ? strokeW : lineWeightPt;
            pathItem.strokeColor = blackColor;
            pathItem.filled = false;
            if (isPreviewing) {
                try { previewItems.push(pathItem); } catch (e) { }
            }
        }

    })();

})();
