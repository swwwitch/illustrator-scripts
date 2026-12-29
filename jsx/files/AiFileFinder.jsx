#target illustrator
#targetengine "AiFileFinderEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.AiFileFinder
Meta-Default-language=ja
Name=複数のフォルダーを横断して .ai/.svg ファイルを探す
Name[en]=Find .ai/.svg files across several folders
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.2.5
Release-Date=2026-08-27
Tags=file,ファイル
X-com.swwwitch-Script-Name=AiFileFinder
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiFileFinder.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AiFileFinder.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n91b2fcf1e2d8
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/files/AiFileFinder.jsx
Description-BEGIN
[ja]
あらかじめ登録した複数のフォルダーから .ai/.svg ファイルをキーワードで絞り込み、選んだファイルをその場で開くファインダーです。ファイルは複数選んでまとめて開けます。
フォルダーとファイル名を左右のリストに分けて表示し、一度作った索引をキャッシュして次回以降の起動を早くします。
[en]
A finder that filters .ai/.svg files across several registered folders by keyword and opens the selected files on the spot, several at a time.
Folders and file names are shown in two side-by-side lists, and the index is cached so later launches start quickly.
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
    "Version": "1.2.5",
    "Name": "複数のフォルダーを横断して .ai/.svg ファイルを探す",
    "X-com.swwwitch-Script-Name": "AiFileFinder",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiFileFinder.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AiFileFinder.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n91b2fcf1e2d8",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/files/AiFileFinder.jsx"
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

/**
 * @discussion 参考 / Reference
 * 「Finderで表示」の仕組み（Automatorアプリとの連携）
 * 自分用メモ (@mute_racoon3631)「真の「Finderで表示」をイラレでも」
 * https://note.com/mute_racoon3631/n/n9e0e08f5d5f7
 */

(function () {
    if (!IS_TARGET_APP) return;

    // =========================================
    // ユーザー設定 / User Settings
    // =========================================

    /* 一覧に載せる拡張子と、絞り込みチェックボックスの初期状態。チェックボックスもこの順に並ぶ
       / Extensions to list and whether each checkbox starts checked; the checkboxes follow this order */
    var FILE_EXTENSIONS = [
        { ext: "ai",  isChecked: true },
        { ext: "svg", isChecked: false }
    ];

    /* 走査に使う拡張子の判定。FILE_EXTENSIONS から組み立てる / The scan test, built from FILE_EXTENSIONS */
    var FILE_EXT_RE = makeFileExtRegExp(FILE_EXTENSIONS);

    /* 検索フォルダーの初期値。環境設定で追加・削除できる / Default search folders, editable in the preferences */
    /* 空のまま実行すると、最初に環境設定を開いて登録を促す / An empty list opens the preferences on first run */
    var SEARCH_FOLDER_DEFAULTS = [];

    /* キーワードボタンに並べる語。環境設定で編集できる / Keyword buttons, editable in the preferences */
    var KEYWORD_PRESET_DEFAULTS = ["icon", "logo", "font", "keyboard", "アイコン", "ロゴ", "カラー", "フォント", "アップデート", "ツール", "パネル", "線"];

    /* 一覧から外す語。ファイル名かフォルダー名に含むものを落とす / Files whose name or folder contains one of these are hidden */
    var EXCLUDE_KEYWORD_DEFAULTS = ["note-cover-", "backup", "_old", "_outlined", "test", "copy", "名称未設定"];

    /* 索引キャッシュを作り直すまでの時間。0 にすると毎回スキャンする / Hours before the cached index is rebuilt */
    var CACHE_MAX_AGE_HOURS = 24;

    /* キーワードの判定の初期状態。true でAND（すべて含む）、false でOR（どれか含む）
       / Initial keyword match, AND when true */
    var MATCH_ALL_DEFAULT = true;

    /* 並び順の初期状態。true で更新日、false で名前 / Initial sort key, by modified date when true */
    var SORT_BY_MODIFIED_DEFAULT = true;

    /* 並び順の向きの初期状態。true で降順（更新日なら新しい順） / Initial direction, descending when true */
    var SORT_DESCENDING_DEFAULT = true;

    /* 一覧のファイル名に拡張子を付けるか。種類は拡張子のチェックボックスで絞れるので既定では省く
       / Whether the file list shows the extension; the checkboxes already filter by type */
    var SHOW_FILE_EXTENSION = false;

    /* ファイル名リストに一度に並べる上限。これを超えた分はキーワードで絞り込む / Maximum rows in the file list */
    var FILE_LIST_MAX_ITEMS = 300;

    /* Finder表示に使うAutomatorアプリと、パスを受け渡す一時ファイル / Automator app used to reveal a file */
    /* 一時ファイル名はアプリ内のAppleScriptが読む固定名。アプリを旧名 IllustratorRevealLink.app から
       改名した名残で綴りが揃っていないが、アプリ側を直すまでここは変えない
       / The temp file name is hard-coded in the app; leave it until the app itself is updated */
    var REVEAL_APP_PATH  = "/Applications/RevealInFinder.app";
    var REVEAL_PATH_FILE = "/tmp/illustrator_reveal_path.txt";

    // =========================================
    // 設定の保存 / Stored settings
    // =========================================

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

    /* 再起動しても残す（Folder.userData/illustrator-scripts/AiFileFinder.json）。一覧はどれも配列で保存する。
       null は「未設定」（初期値を使う）。全部消した一覧は空の配列として残る
       Kept across restarts; each list is stored as an array. null means "never stored" (use the defaults),
       while a cleared list stays an empty array */
    var SETTING_KEY_KEYWORDS = "keywordPresets";
    var SETTING_KEY_EXCLUDES = "excludeKeywords";
    var DEFAULT_SETTINGS = { searchFolders: null, keywordPresets: null, excludeKeywords: null };

    /* 検索フォルダーの一覧を書き出すときのファイル名。中身は1行に1つのパス / Default name of the exported folder list, one path per line */
    var FOLDER_LIST_FILE_NAME = SCRIPT_NAME + "-folders.txt";

    /* 以前は Illustrator の環境設定にタブ区切りの文字列で保存していた。新しい保存が無いときだけ読み継ぐ
       / Formerly stored in Illustrator's preferences as tab-joined strings; read only until the first save */
    var LEGACY_PREF_KEY_FOLDERS  = "AiFileFinder.searchFolders";
    var LEGACY_PREF_KEY_KEYWORDS = "AiFileFinder.keywordPresets";
    var LEGACY_PREF_KEY_EXCLUDES = "AiFileFinder.excludeKeywords";

    /* 旧形式で一覧をつないでいた区切り / Separator of the former joined lists */
    var LEGACY_LIST_SEPARATOR = "\t";

    /* 旧形式の語の一覧の目印。これが無ければ未設定 / Tag of a former word list; without it the list was never stored */
    var LEGACY_LIST_TAG = "v1\t";

    var settingsStore = createSettingsStore(SCRIPT_NAME, "persistent", { legacy: readLegacyPreferences });

    /**
     * 旧形式（Illustrator の環境設定）の一覧を読む
     * @returns {Object|null} 保存値。どれも未設定なら null
     */
    function readLegacyPreferences() {
        var legacyValues = {};
        var hasLegacyValue = false;
        var legacyFolders = trimWhitespace(String(app.preferences.getStringPreference(LEGACY_PREF_KEY_FOLDERS) || ""));
        if (legacyFolders !== "") {
            legacyValues.searchFolders = legacyFolders.split(LEGACY_LIST_SEPARATOR);
            hasLegacyValue = true;
        }
        var legacyWordKeys = [
            [LEGACY_PREF_KEY_KEYWORDS, SETTING_KEY_KEYWORDS],
            [LEGACY_PREF_KEY_EXCLUDES, SETTING_KEY_EXCLUDES]
        ];
        for (var i = 0; i < legacyWordKeys.length; i++) {
            var legacyText = String(app.preferences.getStringPreference(legacyWordKeys[i][0]) || "");
            if (legacyText.indexOf(LEGACY_LIST_TAG) !== 0) continue;
            legacyValues[legacyWordKeys[i][1]] = toWordList(legacyText.substring(LEGACY_LIST_TAG.length));
            hasLegacyValue = true;
        }
        return hasLegacyValue ? legacyValues : null;
    }

    /**
     * 保存値の1項目を書き換えて保存する（ほかの項目はそのまま）
     * @param {string} settingKey - 項目のキー
     * @param {Array<string>} settingValue - 保存する一覧
     * @returns {void}
     */
    function saveStoredSetting(settingKey, settingValue) {
        var storedSettings = settingsStore.load(DEFAULT_SETTINGS);
        storedSettings[settingKey] = settingValue;
        settingsStore.save(storedSettings);
    }

    /**
     * 保存値から文字列だけを取り出す
     * @param {*} storedList - 保存値
     * @returns {Array<string>|null} 文字列の配列。配列でなければ null
     */
    function toStoredStringList(storedList) {
        if (Object.prototype.toString.call(storedList) !== "[object Array]") return null;
        var strings = [];
        for (var i = 0; i < storedList.length; i++) {
            if (typeof storedList[i] === "string") strings.push(storedList[i]);
        }
        return strings;
    }

    /**
     * 文字列を検索フォルダーの配列に変換する
     * 実在するかは確かめない。未マウントのフォルダーを落とすと、次に保存したときに登録が消えてしまう
     * @param {Array<string>} pathList - フォルダーのパス
     * @returns {Array<Folder>} 並び順のまま返したフォルダー
     */
    function toFolderList(pathList) {
        var folders = [];
        for (var i = 0; i < pathList.length; i++) {
            var path = trimWhitespace(pathList[i]);
            if (path === "") continue;

            folders.push(new Folder(path));
        }
        return folders;
    }

    /**
     * 検索フォルダーを読み出す
     * @returns {Array<Folder>} 記録がなければ初期値のフォルダー
     */
    function readSearchFolders() {
        var savedPaths = toStoredStringList(settingsStore.load(DEFAULT_SETTINGS).searchFolders);
        /* 空の一覧も未設定と同じく初期値に戻す（以前と同じ）/ an empty list falls back to the defaults, as before */
        var folders = savedPaths ? toFolderList(savedPaths) : [];
        return folders.length ? folders : toFolderList(SEARCH_FOLDER_DEFAULTS);
    }

    /**
     * 検索フォルダーを次回起動用に記録する
     * @param {Array<Folder>} folders - 記録するフォルダー
     * @returns {void}
     */
    function saveSearchFolders(folders) {
        var paths = [];
        for (var i = 0; i < folders.length; i++) paths.push(folders[i].fsName);
        saveStoredSetting("searchFolders", paths);
    }

    /**
     * 改行またはタブ区切りの文字列を語の配列に変換する
     * 前後の空白を落とし、空行と重複は取り除く
     * @param {string} storedText - 入力欄の文字列、または保存してある文字列
     * @returns {Array<string>} 語の並び
     */
    function toWordList(storedText) {
        var wordLines = String(storedText).split(/[\t\r\n]+/);
        var words = [];
        var seenWords = {};

        for (var i = 0; i < wordLines.length; i++) {
            var word = trimWhitespace(wordLines[i]);
            if (word === "") continue;

            /* ハッシュのキー衝突を避けるため接頭辞を付けて既出判定する / Prefix the key to avoid collisions */
            var wordKey = "#" + word;
            if (seenWords[wordKey]) continue;
            seenWords[wordKey] = true;
            words.push(word);
        }
        return words;
    }

    /**
     * 記録済みの語の一覧を読み出す
     * @param {string} settingKey - 保存値のキー（SETTING_KEY_KEYWORDS / SETTING_KEY_EXCLUDES）
     * @param {Array<string>} defaultWords - 未設定のときに返す初期値
     * @returns {Array<string>} 記録がなければ初期値
     */
    function readWordList(settingKey, defaultWords) {
        var savedWords = toStoredStringList(settingsStore.load(DEFAULT_SETTINGS)[settingKey]);

        /* null は未設定。全部消した一覧（空の配列）を初期値で上書きしないための判定 / null means "never stored" */
        if (savedWords === null) return defaultWords.slice(0);
        return toWordList(savedWords.join("\n"));
    }

    /**
     * 語の一覧を記録する
     * @param {string} settingKey - 保存値のキー
     * @param {Array<string>} words - 記録する語
     * @returns {void}
     */
    function saveWordList(settingKey, words) {
        saveStoredSetting(settingKey, words.slice(0));
    }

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

    /* 密な行・ウィンドウの間隔 / Spacing for dense rows and windows */
    var DENSE_SPACING = 8;                   /* 行やウィンドウを詰めるときの間隔 / dense row and window spacing */

    /* リストの寸法 / List sizes */
    var FOLDER_LIST_SIZE = [170, 360];       /* フォルダーリストの寸法 [幅,高さ] / folder list size */
    var FILE_LIST_HEIGHT = 360;              /* ファイル名リストの高さ。幅は列幅から決まる / file list height; the width comes from the columns */

    /* 列幅の合計はリスト幅からスクロールバーぶんを引いた値に合わせる。余ると空の列に見える
       / Columns fill the list minus the scrollbar; leftover space reads as an empty column */
    var LIST_SCROLLBAR_WIDTH = 20;           /* 列幅から差し引くスクロールバーの幅 / scrollbar width */
    var FOLDER_COLUMN_WIDTH = FOLDER_LIST_SIZE[0] - LIST_SCROLLBAR_WIDTH;  /* フォルダー列の幅 / folder column width */
    var NAME_COLUMN_WIDTH   = 230;           /* ファイル名列の幅 / file name column width */
    var DATE_COLUMN_WIDTH   = 230;           /* 更新日列の幅 / modified date column width */

    /* ファイル名リストの寸法 [幅,高さ]。左右のリスト幅がダイアログ幅を決める / file list size */
    var FILE_LIST_SIZE = [NAME_COLUMN_WIDTH + DATE_COLUMN_WIDTH + LIST_SCROLLBAR_WIDTH, FILE_LIST_HEIGHT];

    /* ボタンの寸法と余白 / Button sizes and margins */
    var BUTTON_HEIGHT        = 28;           /* ボタンの高さ / button height */
    var DIALOG_BUTTON_WIDTH  = 92;           /* 開く・キャンセルの幅 / dialog button width */
    var WIDE_BUTTON_WIDTH    = 110;          /* 文言の長いボタンの幅（Finderで表示・初期値に戻す）/ wide button width */
    var SETTINGS_BUTTON_WIDTH = 92;          /* 環境設定内のボタンの幅 / preferences button width */
    var ROW_TOP_MARGIN        = 8;           /* リスト下の行の上余白 / top margin above a row under the lists */
    var PRESET_TOP_MARGIN     = 5;           /* キーワードボタンの上余白 / top margin above the preset buttons */

    /* ダイアログの中身の幅。左右のリストから決まる / Content width, driven by the two lists */
    var CONTENT_WIDTH    = FOLDER_LIST_SIZE[0] + COLUMN_SPACING + FILE_LIST_SIZE[0];
    var PRESET_ROW_WIDTH = CONTENT_WIDTH - PANEL_MARGINS[0] - PANEL_MARGINS[2];

    /* キーワードボタンは小ぶりにする / Keyword preset buttons are smaller */
    var PRESET_BUTTON_HEIGHT  = 22;          /* キーワードボタンの高さ / preset button height */
    var PRESET_BUTTON_PADDING = 16;          /* 文字幅に足す左右の余白 / horizontal padding */
    var PRESET_CHAR_WIDTH     = 7;           /* 実測できない環境用の半角1文字の概算幅 / fallback char width */

    /* 環境設定ダイアログ / Preferences dialog */
    var SETTINGS_LIST_SIZE    = [500, 180];  /* 検索フォルダーリストの寸法 [幅,高さ]。環境設定ダイアログの幅はここで決まる / search folder list size, drives the preferences dialog width */
    /* キーワードボタンと除外条件は左右で半分ずつにする。フォルダーパネルの外寸から間隔を引いて割る
       / The two word panels split the row evenly, derived from the folder panel so they stay 50/50 */
    var SETTINGS_CONTENT_WIDTH = SETTINGS_LIST_SIZE[0] + PANEL_MARGINS[0] + PANEL_MARGINS[2];
    var SETTINGS_COLUMN_WIDTH  = Math.floor((SETTINGS_CONTENT_WIDTH - COLUMN_SPACING) / 2);  /* 2カラムに割ったパネルの幅 / width of one of the two columns */

    var SETTINGS_KEYWORD_ROWS = 9;           /* キーワード入力欄の行数 / rows in the keyword field */
    var SETTINGS_KEYWORD_ROW_HEIGHT = 18;    /* 1行の高さ / height of one row */

    /* 入力欄はパネルの余白を除いた残り全部 / The field takes the panel width minus its margins */
    var SETTINGS_KEYWORD_SIZE = [SETTINGS_COLUMN_WIDTH - PANEL_MARGINS[0] - PANEL_MARGINS[2],
                                 SETTINGS_KEYWORD_ROWS * SETTINGS_KEYWORD_ROW_HEIGHT];

    /* 年別・並び順・期間 / Year, sort order and period */
    var YEAR_DROPDOWN_WIDTH = 74;            /* 年別ドロップダウンの幅 / year dropdown width */
    var PERIOD_YEAR_WIDTH   = 62;            /* 期間の年ポップアップの幅。5文字ぶん / period year dropdown width */
    var PERIOD_MONTH_WIDTH  = 62;            /* 期間の月ポップアップの幅 / period month dropdown width */
    var PERIOD_LEFT_SPACE   = 28;            /* 年別と期間の間の余白。全角2文字ぶん / gap before the period filter */
    var PERIOD_PAIR_SPACING = 4;             /* 年と月の間隔 / gap between year and month */

    /* 昇順・降順ボタン / Sort order buttons */
    var SORT_ORDER_BUTTON_SIZE = [32, 22];   /* ボタンの寸法 [幅,高さ] / button size */
    var SORT_ORDER_BUTTON_SPACING = 2;       /* ▲と▼の間隔 / gap between the two buttons */

    /* キーワード欄のクリアボタン（自前描画） / Clear button next to the keyword field (custom drawn) */
    var CLEAR_BUTTON_SIZE  = 20;             /* クリアボタンの一辺 / clear button size */
    var CLEAR_CIRCLE_INSET = 2;              /* 円と外周の間隔 / inset of the circle */
    var CLEAR_GLYPH_INSET  = 6;              /* ×と外周の間隔 / inset of the × glyph */
    var CLEAR_STROKE_WIDTH = 1.5;            /* 円と×の線幅 / stroke width */

    /* 進行状況ウィンドウ / Progress window */
    var PROGRESS_BAR_SIZE  = [320, 12];      /* プログレスバーの寸法 [幅,高さ] / progress bar size */
    var PROGRESS_TEXT_WIDTH = 320;           /* 走査中のフォルダー名の幅 / progress caption width */

    /**
     * ボタンの寸法をそろえる
     * @param {Button} button - 対象ボタン
     * @param {number} width - ボタンの幅
     * @returns {void}
     */
    function applyButtonSize(button, width) {
        button.preferredSize = [width, BUTTON_HEIGHT];
        button.minimumSize = [width, BUTTON_HEIGHT];
    }

    /**
     * 伸縮するスペーサーを足す
     * @param {Group} parent - 追加先のグループ
     * @returns {Group} スペーサー
     */
    function addSpacer(parent) {
        /* スペーサー（伸縮）/ Spacer (stretchable) */
        var spacer = parent.add("group");
        spacer.alignment = ["fill", "fill"];
        spacer.minimumSize.width = 0;
        return spacer;
    }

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

    /**
     * ボタンに並べた文字の幅を概算する
     * @param {string} text - 対象の文字列
     * @returns {number} 概算の幅（px）
     */
    function estimateTextWidth(text) {
        var width = 0;
        for (var i = 0; i < text.length; i++) {
            /* 日本語は半角のおよそ2倍の幅で見積もる / Assume double width for non-ASCII */
            width += (text.charCodeAt(i) > 0xFF) ? PRESET_CHAR_WIDTH * 2 : PRESET_CHAR_WIDTH;
        }
        return width;
    }

    /**
     * 部品に並べた文字の幅を測る
     * @param {Object} control - 文字を持つ部品
     * @param {string} text - 測る文字列
     * @returns {number} 文字の幅（px）。実測できない環境では文字数からの概算
     */
    function measureTextWidth(control, text) {
        var textWidth = estimateTextWidth(text);
        try {
            var measured = control.graphics.measureString(text);
            var measuredWidth = (measured.width !== undefined) ? measured.width : measured[0];
            /* 環境によっては値が取れずNaNになる。その場合は概算のままにする / Keep the estimate if unusable */
            if (!isNaN(measuredWidth) && measuredWidth > 0) textWidth = measuredWidth;
        } catch (e) {}
        return textWidth;
    }

    /**
     * キーワードボタンの幅を文字幅から求める
     * 折り返しの判定にも同じ値を使う。概算と実測が混ざると行から溢れる
     * @param {Object} control - 文字幅を測るのに使う部品
     * @param {string} text - ボタンに並べる文字
     * @returns {number} ボタンの幅（px）
     */
    function measurePresetButtonWidth(control, text) {
        return Math.ceil(measureTextWidth(control, text)) + PRESET_BUTTON_PADDING;
    }

    /**
     * キーワードボタンの寸法を、求めた幅に合わせて詰める
     * @param {Button} button - 対象ボタン
     * @param {number} buttonWidth - ボタンの幅（px）
     * @returns {void}
     */
    function applyPresetButtonSize(button, buttonWidth) {
        button.preferredSize = [buttonWidth, PRESET_BUTTON_HEIGHT];
        button.minimumSize = [buttonWidth, PRESET_BUTTON_HEIGHT];
    }

    /**
     * IllustratorのUIが明るい設定かどうかを返す
     * @returns {boolean} 明るいUIなら true
     */
    function isLightUI() {
        try {
            return app.preferences.getRealPreference("uiBrightness") > 0.5;
        } catch (e) {
            return false;
        }
    }

    /**
     * クリアボタンの線の色を決める
     * @param {Button} clearButton - 対象ボタン
     * @returns {Array<number>} RGBAの並び
     */
    function pickClearGlyphColor(clearButton) {
        var useLightUI = isLightUI();

        /* キーワードが空のときは無効にしてあるので、いちばん淡くする / Dimmest while disabled */
        if (clearButton.enabled === false) return useLightUI ? [0.78, 0.78, 0.78, 1] : [0.42, 0.42, 0.42, 1];

        /* 押している間は濃くして手応えを出す / Darker while pressed */
        if (clearButton.pressed) return useLightUI ? [0.20, 0.20, 0.20, 1] : [0.95, 0.95, 0.95, 1];

        /* 主役ではないので、通常時は少し薄めに描く / Slightly muted at rest */
        return useLightUI ? [0.45, 0.45, 0.45, 1] : [0.72, 0.72, 0.72, 1];
    }

    /**
     * クリアボタンの丸と×を描く
     * @param {Button} clearButton - 対象ボタン
     * @returns {void}
     */
    function drawClearButton(clearButton) {
        var graphics = clearButton.graphics;
        var glyphColor = pickClearGlyphColor(clearButton);

        /* 最初の onDraw では size が取れないことがある。0 のまま描くと何も出ない
           / size can be unavailable on the first onDraw; drawing at zero would paint nothing */
        var buttonSize = (clearButton.size && clearButton.size[0]) ? clearButton.size[0] : CLEAR_BUTTON_SIZE;

        /* 前回の描画を消すため、まず親と同じ色で塗りつぶす
           backgroundColor が取れない環境では塗りを飛ばす。ここで投げると円も×も描かれない
           / Repaint the background first; skip it where backgroundColor is unavailable,
             since throwing here would leave the whole button blank */
        try {
            graphics.newPath();
            graphics.rectPath(0, 0, buttonSize, buttonSize);
            graphics.fillPath(graphics.backgroundColor);
        } catch (e) {}

        var glyphPen = graphics.newPen(graphics.PenType.SOLID_COLOR, glyphColor, CLEAR_STROKE_WIDTH);
        var circleSize = buttonSize - CLEAR_CIRCLE_INSET * 2;
        graphics.newPath();
        graphics.ellipsePath(CLEAR_CIRCLE_INSET, CLEAR_CIRCLE_INSET, circleSize, circleSize);
        graphics.strokePath(glyphPen);

        var glyphStart = CLEAR_GLYPH_INSET;
        var glyphEnd = buttonSize - CLEAR_GLYPH_INSET;
        graphics.newPath();
        graphics.moveTo(glyphStart, glyphStart);
        graphics.lineTo(glyphEnd, glyphEnd);
        graphics.strokePath(glyphPen);
        graphics.newPath();
        graphics.moveTo(glyphEnd, glyphStart);
        graphics.lineTo(glyphStart, glyphEnd);
        graphics.strokePath(glyphPen);
    }

    /**
     * 昇順・降順ボタンに出す三角を返す
     * 選んでいる側は塗りつぶし、選んでいない側は白抜きにする
     * @param {boolean} isDescending - 降順なら true
     * @param {boolean} isSelected - 選んでいるなら true
     * @returns {string} ▲▽などの三角1文字
     */
    function getSortOrderGlyph(isDescending, isSelected) {
        if (isDescending) return isSelected ? "▼" : "▽";
        return isSelected ? "▲" : "△";
    }

    /**
     * 昇順・降順のボタンを1つ作る
     * 自前描画にするとリストを組み直したときに絵が消えるので、文字で三角を出す
     * @param {Group} parent - 追加先のグループ
     * @param {boolean} isDescending - 降順（▼）なら true
     * @param {boolean} isSelected - 選んだ状態で始めるなら true
     * @returns {Button} 三角を1文字だけ載せたボタン
     */
    function addSortOrderButton(parent, isDescending, isSelected) {
        var orderButton = parent.add("button", undefined, getSortOrderGlyph(isDescending, isSelected));
        orderButton.helpTip = getLabel(isDescending ? LABELS.button.descending : LABELS.button.ascending);
        orderButton.preferredSize = SORT_ORDER_BUTTON_SIZE;
        orderButton.minimumSize = SORT_ORDER_BUTTON_SIZE;
        orderButton.isDescending = isDescending;
        orderButton.selected = isSelected;
        return orderButton;
    }

    /**
     * キーワードを消すクリアボタンを作る
     * @param {Group} parent - 追加先のグループ
     * @returns {Button} 丸に×を自前描画したボタン
     */
    function addClearButton(parent) {
        var clearButton = parent.add("button", undefined, "");
        clearButton.helpTip = getLabel(LABELS.button.clearKeyword);

        /* 余った幅は入力欄が取るが、端数が残ることがある。右端に貼り付けて隙間を作らない
           / The field takes the slack, but a remainder can linger; pin the button to the right edge */
        clearButton.alignment = ["right", "center"];
        clearButton.preferredSize = [CLEAR_BUTTON_SIZE, CLEAR_BUTTON_SIZE];
        clearButton.minimumSize = [CLEAR_BUTTON_SIZE, CLEAR_BUTTON_SIZE];
        clearButton.maximumSize = [CLEAR_BUTTON_SIZE, CLEAR_BUTTON_SIZE];
        clearButton.pressed = false;

        /* キーワード欄は空の状態で開くので、ディム表示から始める / Start dimmed for the empty field */
        clearButton.enabled = false;

        clearButton.onDraw = function () {
            drawClearButton(this);
        };
        clearButton.addEventListener("mousedown", function () {
            this.pressed = true;
            this.notify("onDraw");
        });
        clearButton.addEventListener("mouseup", function () {
            this.pressed = false;
            this.notify("onDraw");
        });
        /* ボタンの外でマウスを離したときも押下表示を戻す / Reset the pressed look on mouseout */
        clearButton.addEventListener("mouseout", function () {
            if (!this.pressed) return;
            this.pressed = false;
            this.notify("onDraw");
        });

        return clearButton;
    }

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

    // =========================================
    // ラベル定義 / Labels
    // =========================================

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

    // ファイルビューアで表示（再利用パーツ） / Show in file viewer (reusable)

    /**
     * Path Finder（起動中のとき）か Finder で、フォルダーを開くかファイルを選択して表示する。
     * 補助アプリ /Applications/OpenInFileViewer.app に一時ファイルでパスを渡して起動する。
     * 補助アプリは illustrator-scripts の helpers/OpenInFileViewer.applescript から作る
     * @param {File|Folder} targetItem - 開くフォルダーか、選択して表示するファイル
     * @returns {boolean} 補助アプリを起動できたら true。無い・起動できない・macOS 以外のときは false
     */
    function openInFileViewer(targetItem) {
        /* 定数は巻き上げで未定義にならないよう関数内に置く / Kept local so hoisting never leaves them undefined */
        var viewerAppPath = "/Applications/OpenInFileViewer.app";
        var pathFilePath = "/tmp/open_in_file_viewer_path.txt";

        if ($.os.indexOf("Mac") === -1) return false;
        /* .app は実体がディレクトリなので Folder でも確かめる / An .app is a directory, so check it as a Folder too */
        if (!new Folder(viewerAppPath).exists && !new File(viewerAppPath).exists) return false;

        var pathFile = new File(pathFilePath);
        var written = false;
        try {
            pathFile.encoding = "UTF-8";
            pathFile.lineFeed = "Unix";
            if (pathFile.open("w")) {
                /* fsName で ~ ではなく絶対パスを渡す / fsName gives the absolute POSIX path */
                written = pathFile.write(targetItem.fsName);
            }
        } catch (e) {
        } finally {
            try { pathFile.close(); } catch (closeError) {}
        }
        return written && new File(viewerAppPath).execute();
    }

    // ファイルビューアで表示（再利用パーツ）ここまで / End of the reusable file viewer

    var LABELS = {
        dialog: {
            title:        { ja: "ファイルファインダー", en: "File Finder" },
            preferences:  { ja: "環境設定", en: "Preferences" },
            selectFolder: { ja: "検索対象に加えるフォルダーを選択してください", en: "Select a folder to add to the search" },
            exportFolders: { ja: "検索フォルダーの一覧を書き出す", en: "Export the search folder list" },
            importFolders: { ja: "検索フォルダーの一覧を読み込む", en: "Import a search folder list" },
            scanning:     { ja: "検索中", en: "Scanning" }
        },
        panel: {
            filter:        { ja: "絞り込み（%1件）", en: "Filter (%1)" },
            filterLimited: { ja: "絞り込み（%1件中 %2 件を表示）", en: "Filter (showing %2 of %1)" },
            searchFolders:  { ja: "検索フォルダー", en: "Search Folders" },
            keywordButtons: { ja: "キーワードボタン", en: "Keyword Buttons" },
            excludeRules:   { ja: "除外条件", en: "Exclusions" }
        },
        listCaption: {
            folder:   { ja: "フォルダー", en: "Folder" },
            fileName: { ja: "ファイル名", en: "File Name" },
            modified: { ja: "更新日", en: "Modified" }
        },
        folderRow: {
            allFolders: { ja: "（すべて）", en: "(All)" },
            missing:    { ja: "（見つかりません）", en: "(missing)" }
        },
        fieldLabel: {
            keyword:   { ja: "キーワード", en: "Keyword" },
            year:      { ja: "年別", en: "Year" },
            period:    { ja: "期間", en: "Period" },
            periodTo:  { ja: "〜", en: "–" },
            sortBy:    { ja: "並び順", en: "Sort by" }
        },
        hint: {
            onePerLine: { ja: "1行に1語", en: "One per line" },
            keywordButtons: {
                ja: "絞り込みパネルにボタンとして並びます。option＋クリックで語を足せます。",
                en: "Shown as buttons in the filter panel. Option-click adds the word to the keyword."
            },
            excludeRules: {
                ja: "ファイル名かフォルダー名にこの語を含むファイルを、一覧から外します。",
                en: "Files whose name or folder contains one of these words are hidden."
            },
            periodYear: {
                ja: "年を選ぶと期間で絞り込みます。「なし」でその側の制限を外します",
                en: "Pick a year to filter by period. \"None\" turns that end off"
            },
            resetSettings: {
                ja: "検索フォルダー・キーワードボタン・除外条件を、すべて初期値に戻します",
                en: "Reset the search folders, the keyword buttons, and the exclusions to their defaults"
            },
            folderListFile: {
                ja: "1行に1つのフォルダーパスを書いたテキストファイル。読み込むと今の一覧を置き換えます",
                en: "A text file with one folder path per line. Importing replaces the current list"
            },
            periodMonth: {
                ja: "月。開始側はその月の1日から、終了側はその月の末日までを含みます",
                en: "Month. The start begins on day 1, the end runs through the last day"
            }
        },
        dropdown: {
            allYears: { ja: "すべて", en: "All" },
            noLimit:  { ja: "なし", en: "None" }
        },
        radio: {
            matchAll:       { ja: "AND", en: "AND" },
            matchAny:       { ja: "OR", en: "OR" },
            sortByModified: { ja: "更新日", en: "Modified" },
            sortByName:     { ja: "名前", en: "Name" }
        },
        button: {
            preferences:   { ja: "環境設定", en: "Preferences" },
            rescan:        { ja: "再スキャン", en: "Rescan" },
            ascending:     { ja: "昇順", en: "Ascending" },
            descending:    { ja: "降順", en: "Descending" },
            clearKeyword:  { ja: "キーワードをクリア", en: "Clear keyword" },
            appendKeyword: { ja: "option＋クリックで語を足す", en: "Option-click to add the word" },
            addFolder:     { ja: "追加", en: "Add" },
            removeFolder:  { ja: "削除", en: "Remove" },
            exportFolders: { ja: "書き出し...", en: "Export..." },
            importFolders: { ja: "読み込み...", en: "Import..." },
            resetSettings: { ja: "初期値に戻す", en: "Reset" },
            cancel:        { ja: "キャンセル", en: "Cancel" },
            open:          { ja: "開く", en: "Open" },
            ok:            { ja: "OK", en: "OK" }
        },
        progress: {
            scanning: { ja: "%1 / %2 フォルダー", en: "%1 / %2 folders" }
        },
        alert: {
            noFiles: {
                ja: "検索フォルダーに対象のファイルが見つかりませんでした。",
                en: "No matching files were found in the search folders."
            },
            exportFailed: {
                ja: "検索フォルダーの一覧を書き出せませんでした。\n\n%1",
                en: "The search folder list could not be exported.\n\n%1"
            },
            importFailed: {
                ja: "検索フォルダーの一覧を読み込めませんでした。\n\n%1",
                en: "The search folder list could not be imported.\n\n%1"
            },
            importEmpty: {
                ja: "ファイルにフォルダーのパスがありませんでした。1行に1つずつ書いてください。\n\n%1",
                en: "No folder paths were found in the file. Write one path per line.\n\n%1"
            },
            missingFile: {
                ja: "選択したファイルが見つかりません。索引が古い可能性があるので、再スキャンしてください。\n\n%1",
                en: "The selected file could not be found. The index may be out of date, so try rescanning.\n\n%1"
            },
            openFailed: {
                ja: "ファイルを開けませんでした。\n\n%1\n\nエラー: %2",
                en: "The file could not be opened.\n\n%1\n\nError: %2"
            }
        }
    };

    // =========================================
    // 検索キー / Search keys
    // =========================================

    /**
     * ファイル1件分の情報
     * @typedef {object} FileEntry
     * @property {File} file - 対象ファイル
     * @property {string} fileName - ファイル名
     * @property {string} folderPath - 検索フォルダー名から始まる表示用のフォルダーパス
     * @property {number} rootIndex - 何番目の検索フォルダーに属するか
     * @property {number} modifiedTime - 更新日時（ミリ秒）
     * @property {number} modifiedYear - 更新年。更新日時が取れなかったものは 0
     * @property {string} sortKey - 名前順に並べるためのキー
     * @property {string} normalizedSearchText - 正規化済みの検索キー
     * @property {boolean} isExcluded - 除外条件に当たるなら true
     */

    /**
     * 前後の空白を取り除く
     * @param {string} value - 対象の文字列
     * @returns {string} 前後の空白を除いた文字列
     */
    function trimWhitespace(value) {
        return String(value).replace(/^\s+|\s+$/g, "");
    }

    /* 半角カナを全角カタカナへ置き換える並び。U+FF61 から順に対応する / Half-width kana in code point order */
    var KANA_HALFWIDTH_START = 0xFF61;
    var KANA_HALFWIDTH_TABLE = "。「」、・ヲァィゥェォャュョッーアイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワン";
    var KANA_HALFWIDTH_END   = KANA_HALFWIDTH_START + KANA_HALFWIDTH_TABLE.length - 1;

    /**
     * カタカナを濁点・半濁点・小書きのない基音へ寄せる
     * 変換表は持たず、Unicodeの並び方から計算する
     * @param {number} code - カタカナのコードポイント
     * @returns {number} 基音のコードポイント。カタカナ以外はそのまま返す
     */
    function foldKatakana(code) {
        /* ヴ と ヷヸヹヺ は並びから外れるので個別に扱う / These sit outside the regular rows */
        if (code === 0x30F4) return 0x30A6;
        if (code >= 0x30F7 && code <= 0x30FA) return code - 8;

        /* カ〜ヂ、ツ〜ド は「清音・濁音」の2つ並び。ッ を挟んで並びが一度切れる / Pairs, broken by ッ */
        if (code >= 0x30AB && code <= 0x30C2 && (code - 0x30AB) % 2 === 1) code -= 1;
        else if (code >= 0x30C4 && code <= 0x30C9 && (code - 0x30C4) % 2 === 1) code -= 1;

        /* ハ〜ポ は「清音・濁音・半濁音」の3つ並び / The ha row runs in threes */
        else if (code >= 0x30CF && code <= 0x30DD) code -= (code - 0x30CF) % 3;

        /* 小書きは対応する大書きの1つ手前にある / Each small kana sits right before its large form */
        if (code === 0x30A1 || code === 0x30A3 || code === 0x30A5 || code === 0x30A7 || code === 0x30A9 ||
            code === 0x30C3 || code === 0x30E3 || code === 0x30E5 || code === 0x30E7 || code === 0x30EE) {
            code += 1;
        }
        return code;
    }

    /**
     * 比較用の検索キーへ変換する
     * 大文字小文字・全角半角・かなの種類・濁点や小書きの違いを無視して一致させる
     * @param {string} value - 変換前の文字列
     * @returns {string} 正規化した文字列
     */
    function normalizeSearchKey(value) {
        var source = String(value).toLowerCase();
        var normalized = "";

        for (var i = 0; i < source.length; i++) {
            var currentChar = source.charAt(i);
            if (/\s/.test(currentChar)) continue;

            var code = source.charCodeAt(i);

            /* 単独の濁点・半濁点は落とす。濁りは基音へ寄せるので不要 / Standalone voiced marks are dropped */
            if (code === 0x3099 || code === 0x309A || code === 0x309B || code === 0x309C ||
                code === 0xFF9E || code === 0xFF9F) continue;

            /* 全角の英数記号は半角へ / Full-width ASCII to half-width */
            if (code >= 0xFF01 && code <= 0xFF5E) {
                normalized += String.fromCharCode(code - 0xFEE0).toLowerCase();
                continue;
            }

            /* 半角カナは全角カタカナへ / Half-width kana to full-width katakana */
            if (code >= KANA_HALFWIDTH_START && code <= KANA_HALFWIDTH_END) {
                code = KANA_HALFWIDTH_TABLE.charCodeAt(code - KANA_HALFWIDTH_START);
            }

            /* ひらがなはカタカナへ寄せる / Hiragana to katakana */
            if (code >= 0x3041 && code <= 0x3096) code += 0x60;

            normalized += String.fromCharCode(foldKatakana(code));
        }
        return normalized;
    }

    /**
     * 検索語のどれかを含むかどうかを判定する（OR検索）
     * @param {string} searchTarget - 正規化済みの検索対象
     * @param {Array<string>} searchTerms - 正規化済みの検索語
     * @returns {boolean} どれかを含むなら true
     */
    function matchesAnyTerm(searchTarget, searchTerms) {
        for (var i = 0; i < searchTerms.length; i++) {
            if (searchTarget.indexOf(searchTerms[i]) !== -1) return true;
        }
        return false;
    }

    /**
     * キーワードに一致するかどうかを判定する
     * @param {string} searchTarget - 正規化済みの検索対象
     * @param {Array<string>} searchTerms - 正規化済みの検索語
     * @param {boolean} isMatchAll - true ですべて含む（AND）、false でどれか含む（OR）
     * @returns {boolean} 一致するなら true
     */
    function matchesKeyword(searchTarget, searchTerms, isMatchAll) {
        /* 語が無いときは絞り込まない。ORのままだと1件も残らなくなる / No terms means no filtering */
        if (searchTerms.length === 0) return true;
        if (!isMatchAll) return matchesAnyTerm(searchTarget, searchTerms);

        for (var i = 0; i < searchTerms.length; i++) {
            if (searchTarget.indexOf(searchTerms[i]) === -1) return false;
        }
        return true;
    }

    /**
     * 語の並びを比較用の検索語に変換する
     * @param {Array<string>} keywords - 変換する語
     * @returns {Array<string>} 正規化した検索語。空の語は含まない
     */
    function toNormalizedTerms(keywords) {
        var searchTerms = [];
        for (var i = 0; i < keywords.length; i++) {
            var term = normalizeSearchKey(keywords[i]);
            if (term !== "") searchTerms.push(term);
        }
        return searchTerms;
    }

    /**
     * 入力文字列を空白区切りの検索語に分解する
     * @param {string} value - キーワード欄の文字列
     * @returns {Array<string>} 正規化した検索語。空の語は含まない
     */
    function splitSearchTerms(value) {
        return toNormalizedTerms(String(value).split(/\s+/));
    }

    /**
     * 1桁の数値を2桁にそろえる
     * @param {number} value - 対象の数値
     * @returns {string} 2桁の文字列
     */
    function padZero(value) {
        return (value < 10 ? "0" : "") + value;
    }

    /**
     * その月の日数を求める
     * @param {number} year - 年
     * @param {number} month - 月（1〜12）
     * @returns {number} 末日の日付
     */
    function getDaysInMonth(year, month) {
        /* 翌月の0日はその月の末日になる / Day zero of the next month is the last day of this one */
        return new Date(year, month, 0).getDate();
    }

    /**
     * 期間の片側のポップアップを読み取って、境目の時刻にする
     * 年が「（指定なし）」のときは、その側の制限なしとして null を返す
     * @param {{yearDropdown: DropDownList, monthDropdown: DropDownList}} periodPair - 年と月のポップアップ
     * @param {boolean} isEndOfPeriod - 終了側なら true
     * @returns {number|null} 時刻（ミリ秒）。制限なしのときは null
     */
    function readPeriodBoundary(periodPair, isEndOfPeriod) {
        var year = periodPair.yearDropdown.selection ? periodPair.yearDropdown.selection.year : undefined;

        /* 年を選ばないうちは月だけ動かしても意味がないので、月は触れないようにしておく
           / The month is meaningless until a year is picked */
        periodPair.monthDropdown.enabled = (year !== undefined);
        if (year === undefined) return null;

        var month = periodPair.monthDropdown.selection ? periodPair.monthDropdown.selection.month : 1;

        /* 開始はその月の頭から、終了はその月の末日の終わりまでを含める / Whole months on both ends */
        return isEndOfPeriod
            ? new Date(year, month - 1, getDaysInMonth(year, month), 23, 59, 59, 999).getTime()
            : new Date(year, month - 1, 1, 0, 0, 0, 0).getTime();
    }

    /**
     * 一覧に出すファイル名を作る
     * @param {string} fileName - 拡張子付きのファイル名
     * @returns {string} 設定に応じて拡張子を落としたファイル名
     */
    function toDisplayName(fileName) {
        return SHOW_FILE_EXTENSION ? fileName : fileName.replace(/\.[^.]+$/, "");
    }

    /**
     * ファイル名から拡張子を取り出す
     * @param {string} fileName - 拡張子付きのファイル名
     * @returns {string} 小文字にした拡張子。拡張子が無いときは空文字
     */
    function toFileExtension(fileName) {
        var extensionMatch = /\.([^.]+)$/.exec(fileName);
        return extensionMatch ? extensionMatch[1].toLowerCase() : "";
    }

    /**
     * 対象の拡張子に当たるかを見る正規表現を組み立てる
     * チェックが外れていても索引には残すので、走査はすべての拡張子を通す
     * @param {Array<{ext: string, isChecked: boolean}>} fileExtensions - 対象の拡張子
     * @returns {RegExp} 拡張子の判定
     */
    function makeFileExtRegExp(fileExtensions) {
        var extensions = [];
        for (var i = 0; i < fileExtensions.length; i++) {
            extensions.push(fileExtensions[i].ext);
        }
        return new RegExp("\\.(" + extensions.join("|") + ")$", "i");
    }

    /**
     * 更新日時を表示用の文字列にする
     * @param {number} modifiedTime - 更新日時（ミリ秒）
     * @returns {string} "YYYY-MM-DD HH:MM" 形式の文字列。日時が無いときは空文字
     */
    function formatModifiedTime(modifiedTime) {
        if (!modifiedTime) return "";

        var date = new Date(modifiedTime);
        return date.getFullYear() + "-" + padZero(date.getMonth() + 1) + "-" + padZero(date.getDate()) +
            " " + padZero(date.getHours()) + ":" + padZero(date.getMinutes());
    }

    // =========================================
    // ファイルの収集 / File collection
    // =========================================

    /**
     * 検索フォルダーの情報
     * @typedef {object} RootFolderInfo
     * @property {Folder} folder - 検索フォルダー
     * @property {string} label - リストに出すフォルダー名
     * @property {string} path - フォルダーの絶対パス
     * @property {number} index - 何番目の検索フォルダーか
     */

    /**
     * 検索フォルダーの情報をまとめる
     * @param {Array<Folder>} folders - 検索フォルダー
     * @returns {Array<RootFolderInfo>} 収集とパス判定に使う情報
     */
    function makeRootFolderInfoList(folders) {
        var rootInfoList = [];
        for (var i = 0; i < folders.length; i++) {
            var folderPath = folders[i].fsName;
            rootInfoList.push({
                folder: folders[i],
                label: folderPath.replace(/^.*[\/\\]/, ""),
                path: folderPath,
                index: i
            });
        }
        return rootInfoList;
    }

    /**
     * パスが検索フォルダーの中にあるかどうかを判定する
     * 先頭一致だけでは DTPTransit_neta が DTPTransit_neta2024 にも一致してしまうため、区切りまで確かめる
     * @param {string} targetPath - 判定するパス
     * @param {string} folderPath - 検索フォルダーの絶対パス
     * @returns {boolean} フォルダー自身か、その中にあれば true
     */
    function isInsideFolder(targetPath, folderPath) {
        if (targetPath.indexOf(folderPath) !== 0) return false;

        var rest = targetPath.substring(folderPath.length);
        return rest === "" || rest.charAt(0) === "/" || rest.charAt(0) === "\\";
    }

    /* ホームフォルダーの絶対パス。表示を ~ に縮めるのに使う / Home path, used to shorten what is shown */
    var HOME_PATH = new Folder("~").fsName;

    /**
     * 表示用にホームフォルダー以下のパスを ~ で縮める
     * 記録するのは fsName のままで、縮めるのは見せるときだけ
     * @param {string} targetPath - 絶対パス
     * @returns {string} ホームフォルダー以下なら ~ から始まるパス。外なら元のまま
     */
    function toDisplayPath(targetPath) {
        if (!isInsideFolder(targetPath, HOME_PATH)) return targetPath;
        return "~" + targetPath.substring(HOME_PATH.length);
    }

    /**
     * ファイル1件分の情報を作る
     * @param {File} file - 対象ファイル
     * @param {number} modifiedTime - 更新日時（ミリ秒）
     * @param {RootFolderInfo} rootInfo - 属している検索フォルダー
     * @param {string} [cachedSearchKey] - 索引キャッシュに残しておいた検索キー。省略時は作り直す
     * @returns {FileEntry} 検索キーまで用意した1件分の情報
     */
    function makeFileEntry(file, modifiedTime, rootInfo, cachedSearchKey) {
        /* fsName は復号済みの絶対パスなので、そこから名前とフォルダーを切り出す / fsName is the decoded absolute path */
        var fullPath = file.fsName;
        var fileName = fullPath.replace(/^.*[\/\\]/, "");
        var parentPath = fullPath.replace(/[\/\\][^\/\\]*$/, "");

        var relativeFolder = "";
        if (isInsideFolder(parentPath, rootInfo.path)) {
            relativeFolder = parentPath.substring(rootInfo.path.length).replace(/^[\/\\]+/, "").split("\\").join("/");
        }

        var folderPath = (relativeFolder === "") ? rootInfo.label : rootInfo.label + "/" + relativeFolder;

        return {
            file: file,
            fileName: fileName,
            folderPath: folderPath,
            rootIndex: rootInfo.index,
            modifiedTime: modifiedTime,
            modifiedYear: modifiedTime ? new Date(modifiedTime).getFullYear() : 0,
            sortKey: (folderPath + "/" + fileName).toLowerCase(),
            extension: toFileExtension(fileName),
            normalizedSearchText: cachedSearchKey || normalizeSearchKey(folderPath + " " + fileName),
            isExcluded: false
        };
    }

    /**
     * フォルダーを再帰的にたどって対象ファイルを集める
     * @param {Folder} targetFolder - 走査するフォルダー
     * @param {RootFolderInfo} rootInfo - 相対パスの基準になる検索フォルダー
     * @param {Array<FileEntry>} collectedEntries - 収集結果の追加先
     * @param {{failedCount: number}} scanState - 読めなかったフォルダーの数（破壊的に変更する）
     * @returns {void}
     */
    function collectFilesInFolder(targetFolder, rootInfo, collectedEntries, scanState) {
        var childItems = null;
        try {
            childItems = targetFolder.getFiles();
        } catch (e) {}

        /* 読めないフォルダーは null が返る。ここで止めないと length を読んだ時点で落ちる / getFiles() can return null */
        /* 未マウントや権限エラーで中身が丸ごと抜けるので、数えておいて索引を残さない判断に使う
           / A skipped subtree means an incomplete index; count it so the cache is not written */
        if (!childItems) {
            scanState.failedCount++;
            return;
        }

        for (var i = 0; i < childItems.length; i++) {
            var childItem = childItems[i];

            if (childItem instanceof Folder) {
                /* エイリアスは循環の元になるのでたどらない / Aliases can loop back into an ancestor */
                if (!childItem.alias && !/^\./.test(childItem.name)) collectFilesInFolder(childItem, rootInfo, collectedEntries, scanState);
                continue;
            }

            if (!(childItem instanceof File) || !FILE_EXT_RE.test(childItem.name)) continue;

            /* 更新日時が取れないファイルもあるので、その場合は0として扱う / Fall back to 0 when unavailable */
            var modifiedDate = childItem.modified;
            collectedEntries.push(makeFileEntry(childItem, modifiedDate ? modifiedDate.getTime() : 0, rootInfo));
        }
    }

    /**
     * 除外条件に当たるファイルへ印を付ける
     * 打鍵のたびに全件を照合し直さないよう、除外条件が変わったときだけ数える
     * @param {Array<FileEntry>} fileEntries - 対象のファイル（破壊的に変更する）
     * @param {Array<string>} excludeTerms - 正規化済みの除外語
     * @returns {void}
     */
    function applyExcludeFlags(fileEntries, excludeTerms) {
        for (var i = 0; i < fileEntries.length; i++) {
            fileEntries[i].isExcluded = matchesAnyTerm(fileEntries[i].normalizedSearchText, excludeTerms);
        }
    }

    /**
     * 検索語に打ち消されずに残る除外語を返す
     * 除外語をキーワードに入れたときは、その語での除外をやめて対象に含める
     * @param {Array<string>} excludeTerms - 正規化済みの除外語
     * @param {Array<string>} searchTerms - 正規化済みの検索語
     * @returns {Array<string>} まだ効いている除外語
     */
    function collectActiveExcludeTerms(excludeTerms, searchTerms) {
        if (searchTerms.length === 0) return excludeTerms;

        var activeTerms = [];
        for (var i = 0; i < excludeTerms.length; i++) {
            var excludeTerm = excludeTerms[i];
            var isLifted = false;

            for (var j = 0; j < searchTerms.length; j++) {
                /* どちらかがどちらかを含めば、その除外語を狙って打たれたものとみなす
                   / Either containing the other means the term was typed to reach the excluded files */
                if (excludeTerm.indexOf(searchTerms[j]) !== -1 || searchTerms[j].indexOf(excludeTerm) !== -1) {
                    isLifted = true;
                    break;
                }
            }
            if (!isLifted) activeTerms.push(excludeTerm);
        }
        return activeTerms;
    }

    /**
     * 年別ドロップダウンに並べる年を求める
     * @param {Array<FileEntry>} fileEntries - 集計対象のファイル
     * @returns {Array<number>} 新しい年から順に並べた更新年
     */
    function collectModifiedYears(fileEntries) {
        var seenYears = {};
        var years = [];

        for (var i = 0; i < fileEntries.length; i++) {
            /* 除外条件で落としたファイルの年は選べても0件にしかならない / Excluded files would only give an empty year */
            if (fileEntries[i].isExcluded) continue;

            /* 更新日時が取れなかったものは年で絞り込めないので数えない / Skip entries without a date */
            var year = fileEntries[i].modifiedYear;
            if (!year) continue;

            /* ハッシュのキー衝突を避けるため接頭辞を付けて既出判定する / Prefix the key to avoid collisions */
            var yearKey = "#" + year;
            if (seenYears[yearKey]) continue;
            seenYears[yearKey] = true;
            years.push(year);
        }

        years.sort(function (yearA, yearB) { return yearB - yearA; });
        return years;
    }

    /**
     * ファイルを昇順に並べ替える
     * 降順は並びを逆からたどって表すので、ここでは向きを扱わない
     * @param {Array<FileEntry>} fileEntries - 並べ替える配列（破壊的に変更する）
     * @param {boolean} sortByModified - true で更新日順、false で名前順
     * @returns {void}
     */
    function sortFileEntries(fileEntries, sortByModified) {
        /* 更新日が同じものは名前で決める / Ties on the date fall back to the name */
        fileEntries.sort(function (entryA, entryB) {
            if (sortByModified && entryA.modifiedTime !== entryB.modifiedTime) {
                return entryA.modifiedTime < entryB.modifiedTime ? -1 : 1;
            }
            if (entryA.sortKey === entryB.sortKey) return 0;
            return entryA.sortKey < entryB.sortKey ? -1 : 1;
        });
    }

    // =========================================
    // 索引キャッシュ / Index cache
    // =========================================

    /* キャッシュファイルと、書式が変わったときに古い内容を捨てるための目印 / Cache file and its format tag */
    var CACHE_FILE_PATH  = Folder.userData + "/AiFileFinder-index.txt";
    var CACHE_FORMAT_TAG = "AiFileFinder-index/2";

    /**
     * ファイルやウィンドウを閉じる。閉じられなくても処理は続ける
     * @param {File|Window} target - 対象
     * @returns {void}
     */
    function closeQuietly(target) {
        try { target.close(); } catch (e) {}
    }

    /**
     * キャッシュの2行目に書く、検索フォルダーの並びを表す文字列を作る
     * @param {Array<Folder>} folders - 検索フォルダー
     * @returns {string} タブ区切りのパス
     */
    function makeFolderSignature(folders) {
        var paths = [];
        for (var i = 0; i < folders.length; i++) paths.push(folders[i].fsName);
        return paths.join("\t");
    }

    /**
     * 索引キャッシュのファイルを1行ずつ読み出す
     * 古すぎるものと読めないものは、無かったものとして扱う
     * @returns {Array<string>|null} 読めなければ null
     */
    function readCacheLines() {
        if (CACHE_MAX_AGE_HOURS <= 0) return null;

        var cacheFile = new File(CACHE_FILE_PATH);
        if (!cacheFile.exists) return null;

        /* 作ってから時間が経ったものは信用しない / Ignore an index that has gone stale */
        var cacheModified = cacheFile.modified;
        if (!cacheModified) return null;
        if (((new Date()).getTime() - cacheModified.getTime()) / 3600000 > CACHE_MAX_AGE_HOURS) return null;

        try {
            cacheFile.encoding = "UTF-8";
            if (!cacheFile.open("r")) return null;
            return cacheFile.read().split(/\r\n|\r|\n/);
        } catch (e) {
            return null;
        } finally {
            closeQuietly(cacheFile);
        }
    }

    /**
     * 索引キャッシュを読み出す
     * @param {Array<Folder>} folders - 現在の検索フォルダー
     * @param {Array<RootFolderInfo>} rootInfoList - 検索フォルダーの情報
     * @returns {Array<FileEntry>|null} 使えるキャッシュがなければ null
     */
    function readIndexCache(folders, rootInfoList) {
        var cacheLines = readCacheLines();

        /* 書式と検索フォルダーの並びが一致しないキャッシュは作り直す / Rebuild when the tag or folder list differs */
        if (!cacheLines || cacheLines.length < 2) return null;
        if (trimWhitespace(cacheLines[0]) !== CACHE_FORMAT_TAG) return null;
        if (cacheLines[1] !== makeFolderSignature(folders)) return null;

        var fileEntries = [];
        for (var i = 2; i < cacheLines.length; i++) {
            if (cacheLines[i] === "") continue;

            var cacheColumns = cacheLines[i].split("\t");
            if (cacheColumns.length < 2) continue;

            /* パスはURI表記で持つ。%や記号を含む名前でも File に戻したときに崩れない / URI notation round-trips safely */
            var cachedFile = new File(cacheColumns[0]);
            var cachedFilePath = cachedFile.fsName;

            for (var j = 0; j < rootInfoList.length; j++) {
                if (!isInsideFolder(cachedFilePath, rootInfoList[j].path)) continue;
                fileEntries.push(makeFileEntry(cachedFile, Number(cacheColumns[1]) || 0, rootInfoList[j], cacheColumns[2]));
                break;
            }
        }
        return fileEntries;
    }

    /**
     * 索引キャッシュを書き出す
     * @param {Array<Folder>} folders - 現在の検索フォルダー
     * @param {Array<FileEntry>} fileEntries - 書き出すファイル
     * @returns {boolean} 書き出せたら true
     */
    function writeIndexCache(folders, fileEntries) {
        var cacheFile = new File(CACHE_FILE_PATH);
        try {
            cacheFile.encoding = "UTF-8";
            cacheFile.lineFeed = "Unix";
            if (!cacheFile.open("w")) return false;

            cacheFile.writeln(CACHE_FORMAT_TAG);
            cacheFile.writeln(makeFolderSignature(folders));
            for (var i = 0; i < fileEntries.length; i++) {
                /* 検索キーも一緒に残す。全件を正規化し直すと、キャッシュから開いても待たされる
                   / Keep the search key too, so a cached start does not re-normalize every name */
                cacheFile.writeln(fileEntries[i].file.fullName + "\t" + fileEntries[i].modifiedTime +
                    "\t" + fileEntries[i].normalizedSearchText);
            }
            return true;
        } catch (e) {
            return false;
        } finally {
            closeQuietly(cacheFile);
        }
    }

    /**
     * 走査中の進行状況を出すパレットを作る
     * @param {number} totalCount - 走査するフォルダーの数
     * @returns {{update: function(number, string): void, close: function(): void}} 更新と後始末の関数
     */
    function createScanProgress(totalCount) {
        /* 0 のままだとプログレスバーの値域が作れない / A zero range would be invalid */
        if (totalCount < 1) totalCount = 1;

        var progressWindow = null;
        var progressBar = null;
        var progressText = null;

        try {
            progressWindow = new Window("palette", getLabel(LABELS.dialog.scanning));
            setupWindow(progressWindow, DENSE_SPACING);

            progressText = progressWindow.add("statictext", undefined, "", { truncate: "middle" });
            progressText.preferredSize.width = PROGRESS_TEXT_WIDTH;

            /* 生成時の引数だけでは値域の解釈が環境で揺れるので、作ってから明示する / Set the range explicitly */
            progressBar = progressWindow.add("progressbar", undefined, 0, totalCount);
            progressBar.minvalue = 0;
            progressBar.maxvalue = totalCount;
            progressBar.value = 0;
            progressBar.preferredSize = PROGRESS_BAR_SIZE;

            progressWindow.center();
            progressWindow.show();
        } catch (e) {
            progressWindow = null;
        }

        return {
            /**
             * 進行状況を書き換える
             * @param {number} doneCount - 走査し終えたフォルダー数
             * @param {string} folderLabel - いま走査しているフォルダー名
             * @returns {void}
             */
            update: function (doneCount, folderLabel) {
                if (!progressWindow) return;

                progressText.text = folderLabel + "  " +
                    getLabel(LABELS.progress.scanning, [doneCount, totalCount]);
                progressBar.value = doneCount;
                progressWindow.update();
            },
            /**
             * パレットを閉じる
             * @returns {void}
             */
            close: function () {
                if (!progressWindow) return;

                closeQuietly(progressWindow);
                progressWindow = null;
            }
        };
    }

    /**
     * 検索フォルダーのファイルを集める。使えるキャッシュがあればそれを使う
     * @param {Array<Folder>} folders - 検索フォルダー
     * @param {boolean} forceScan - true でキャッシュを無視して走査する
     * @returns {Array<FileEntry>} 更新日の古い順に並べたファイル
     */
    function loadFileEntries(folders, forceScan) {
        var rootInfoList = makeRootFolderInfoList(folders);

        if (!forceScan) {
            var cachedEntries = readIndexCache(folders, rootInfoList);
            if (cachedEntries && cachedEntries.length > 0) {
                sortFileEntries(cachedEntries, true);
                return cachedEntries;
            }
        }

        var fileEntries = [];
        var scanState = { failedCount: 0 };
        var progress = createScanProgress(rootInfoList.length);
        try {
            for (var i = 0; i < rootInfoList.length; i++) {
                progress.update(i, rootInfoList[i].label);
                collectFilesInFolder(rootInfoList[i].folder, rootInfoList[i], fileEntries, scanState);
            }
            progress.update(rootInfoList.length, "");
        } finally {
            progress.close();
        }

        /* 1つでも読めないフォルダーがあれば索引は欠けている。書き残すと、直ったあとも
           キャッシュの有効期間いっぱい欠けたまま出てしまう
           / An unreadable folder leaves the index short; caching it would hide those files for hours */
        if (scanState.failedCount === 0) writeIndexCache(folders, fileEntries);
        sortFileEntries(fileEntries, true);
        return fileEntries;
    }

    // =========================================
    // 環境設定ダイアログ / Preferences dialog
    // =========================================

    /**
     * 検索フォルダーのパネルを組み立てる
     * 一覧の中身はこのパネルの中で持ち、外へは読み出しと初期化の窓口だけを返す
     * @param {Window} parent - 追加先のウィンドウ
     * @param {Array<Folder>} initialFolders - 最初に表示するフォルダー
     * @param {function(number): void} onFolderCountChanged - 件数が変わったときに呼ぶ関数
     * @returns {{getFolders: function(): Array<Folder>, reset: function(): void}} 編集結果の窓口
     */
    function buildSearchFolderPanel(parent, initialFolders, onFolderCountChanged) {
        var editedFolders = initialFolders.slice(0);

        var folderPanel = parent.add("panel", undefined, getLabel(LABELS.panel.searchFolders));
        setupPanel(folderPanel, 6);

        var folderListBox = folderPanel.add("listbox", undefined, [], { multiselect: true });
        folderListBox.preferredSize = SETTINGS_LIST_SIZE;

        /* 左に編集、右にファイルの出し入れ。間のスペーサーが余りを吸う / Edit buttons left, file buttons right, the spacer absorbs the rest */
        var folderButtonRow = folderPanel.add("group");
        setupRow(folderButtonRow, "fill", DENSE_SPACING);

        var folderEditGroup = folderButtonRow.add("group");
        setupRow(folderEditGroup, "left", DENSE_SPACING);
        var btnAddFolder = folderEditGroup.add("button", undefined, getLabel(LABELS.button.addFolder));
        var btnRemoveFolder = folderEditGroup.add("button", undefined, getLabel(LABELS.button.removeFolder));

        addSpacer(folderButtonRow);

        var folderFileGroup = folderButtonRow.add("group");
        setupRow(folderFileGroup, "right", DENSE_SPACING);
        folderFileGroup.alignChildren = ["right", "center"];
        var btnExportFolders = folderFileGroup.add("button", undefined, getLabel(LABELS.button.exportFolders));
        var btnImportFolders = folderFileGroup.add("button", undefined, getLabel(LABELS.button.importFolders));
        applyButtonSize(btnAddFolder, SETTINGS_BUTTON_WIDTH);
        applyButtonSize(btnRemoveFolder, SETTINGS_BUTTON_WIDTH);
        applyButtonSize(btnExportFolders, SETTINGS_BUTTON_WIDTH);
        applyButtonSize(btnImportFolders, SETTINGS_BUTTON_WIDTH);
        btnExportFolders.helpTip = getLabel(LABELS.hint.folderListFile);
        btnImportFolders.helpTip = getLabel(LABELS.hint.folderListFile);

        /**
         * フォルダーリストを今の内容に合わせて組み直す
         * @returns {void}
         */
        function refreshFolderListBox() {
            folderListBox.removeAll();
            for (var i = 0; i < editedFolders.length; i++) {
                /* 未マウントのフォルダーも消さずに残す。見つからないことが分かるよう印を添える
                   / Unmounted folders stay on the list, marked so the state is visible */
                var missingMark = editedFolders[i].exists ? "" : "  " + getLabel(LABELS.folderRow.missing);
                folderListBox.add("item", toDisplayPath(editedFolders[i].fsName) + missingMark);
            }
            btnRemoveFolder.enabled = editedFolders.length > 0;
            btnExportFolders.enabled = editedFolders.length > 0;
            onFolderCountChanged(editedFolders.length);
        }

        /**
         * すでに登録済みのフォルダーかどうかを判定する
         * @param {Folder} folder - 判定するフォルダー
         * @returns {boolean} 登録済みなら true
         */
        function isRegisteredFolder(folder) {
            for (var i = 0; i < editedFolders.length; i++) {
                if (editedFolders[i].fsName === folder.fsName) return true;
            }
            return false;
        }

        btnAddFolder.onClick = function () {
            var startFolder = (editedFolders.length > 0) ? editedFolders[editedFolders.length - 1] : Folder.myDocuments;
            var pickedFolder = startFolder.selectDlg(getLabel(LABELS.dialog.selectFolder));
            if (!pickedFolder || isRegisteredFolder(pickedFolder)) return;

            editedFolders.push(pickedFolder);
            refreshFolderListBox();
        };

        btnRemoveFolder.onClick = function () {
            var selectedItems = folderListBox.selection;
            if (!selectedItems) return;

            /* 後ろから消さないと、消したぶんだけ以降の添字がずれる / Remove from the end so the indexes stay valid */
            var selectedIndexes = [];
            for (var i = 0; i < selectedItems.length; i++) selectedIndexes.push(selectedItems[i].index);
            selectedIndexes.sort(function (indexA, indexB) { return indexB - indexA; });
            for (var j = 0; j < selectedIndexes.length; j++) editedFolders.splice(selectedIndexes[j], 1);

            refreshFolderListBox();
        };

        /* 1行に1つのパスを並べただけのテキストで書き出す。手で編集してもそのまま読める
           / Plain text, one path per line, so it can be edited by hand and read back as is */
        btnExportFolders.onClick = function () {
            var exportFile = new File(Folder.desktop.fsName + "/" + FOLDER_LIST_FILE_NAME).saveDlg(getLabel(LABELS.dialog.exportFolders));
            if (!exportFile) return;

            var paths = [];
            for (var i = 0; i < editedFolders.length; i++) paths.push(editedFolders[i].fsName);
            if (!settingsStoreWriteTextFile(exportFile, paths.join("\n") + "\n")) {
                alert(getLabel(LABELS.alert.exportFailed, [exportFile.fsName]), getLabel(LABELS.dialog.title));
            }
        };

        /* 読み込んだ一覧で置き換える。保存はOKを押したとき / Replaces the list; nothing is stored until OK */
        btnImportFolders.onClick = function () {
            var importFile = File.openDialog(getLabel(LABELS.dialog.importFolders));
            if (!importFile) return;

            var fileText;
            try {
                fileText = settingsStoreReadTextFile(importFile);
            } catch (e) {
                fileText = null;
            }
            if (fileText === null) {
                alert(getLabel(LABELS.alert.importFailed, [importFile.fsName]), getLabel(LABELS.dialog.title));
                return;
            }

            var importedFolders = toFolderList(toWordList(fileText));
            if (importedFolders.length === 0) {
                alert(getLabel(LABELS.alert.importEmpty, [importFile.fsName]), getLabel(LABELS.dialog.title));
                return;
            }

            editedFolders = importedFolders;
            refreshFolderListBox();
        };

        refreshFolderListBox();

        return {
            /**
             * いま並んでいるフォルダーを返す
             * @returns {Array<Folder>} 編集後のフォルダー
             */
            getFolders: function () {
                return editedFolders;
            },
            /**
             * 初期値のフォルダーに戻す
             * @returns {void}
             */
            reset: function () {
                /* 初期値が空のときは、いま登録してあるフォルダーを消さない。戻す先が無い
                   / With no default to fall back on, leave the registered folders alone */
                if (SEARCH_FOLDER_DEFAULTS.length === 0) return;

                editedFolders = toFolderList(SEARCH_FOLDER_DEFAULTS);
                refreshFolderListBox();
            }
        };
    }

    /**
     * 「1行に1語」で入力するパネルを1つ作る
     * @param {Group} parent - 追加先のグループ
     * @param {{ja: string, en: string}} titleSet - パネルの見出し
     * @param {{ja: string, en: string}} helpSet - 入力欄のツールチップ
     * @param {Array<string>} words - 初期表示する語
     * @returns {EditText} 追加した複数行の入力欄
     */
    function addWordListPanel(parent, titleSet, helpSet, words) {
        var wordPanel = parent.add("panel", undefined, getLabel(titleSet));
        setupPanel(wordPanel, 6);

        /* 見出しの長さでカラム幅がずれないよう、左右とも同じ幅を決め打ちにする / Same fixed width on both, so the headings cannot skew the split */
        wordPanel.preferredSize.width = SETTINGS_COLUMN_WIDTH;
        wordPanel.add("statictext", undefined, getLabel(LABELS.hint.onePerLine));

        var wordInput = wordPanel.add("edittext", undefined, words.join("\n"), { multiline: true });
        wordInput.preferredSize = SETTINGS_KEYWORD_SIZE;
        wordInput.helpTip = getLabel(helpSet);
        return wordInput;
    }

    /**
     * 検索フォルダー・キーワードボタン・除外条件を編集するダイアログを表示する
     * @param {Array<Folder>} currentFolders - 現在の検索フォルダー
     * @param {Array<string>} currentKeywords - 現在のキーワード
     * @param {Array<string>} currentExcludes - 現在の除外条件
     * @returns {{folders: Array<Folder>, keywords: Array<string>, excludes: Array<string>, rescan: boolean}|null} 編集後の設定。取り消し時は null
     */
    function showPreferencesDialog(currentFolders, currentKeywords, currentExcludes) {
        var settingsDialog = new Window("dialog", getLabel(LABELS.dialog.preferences));
        setupWindow(settingsDialog, DENSE_SPACING);

        /**
         * フォルダーが1つも無いときは、索引を作れないボタンを止める
         * @param {number} folderCount - いま並んでいるフォルダーの数
         * @returns {void}
         */
        function updateFolderCountState(folderCount) {
            /* パネルの組み立て中はまだボタンが無い / The buttons do not exist while the panel is being built */
            if (!btnOK) return;

            btnOK.enabled = folderCount > 0;
            btnRescan.enabled = folderCount > 0;
        }

        var folderPanelUI = buildSearchFolderPanel(settingsDialog, currentFolders, updateFolderCountState);

        /* キーワードボタンと除外条件は、どちらも「1行に1語」の同じ形なので横に並べる
           / Both lists take one word per line, so they sit side by side */
        var wordPanelRow = settingsDialog.add("group");
        setupRow(wordPanelRow, "fill", COLUMN_SPACING);
        wordPanelRow.alignChildren = ["fill", "fill"];

        var keywordListInput = addWordListPanel(wordPanelRow, LABELS.panel.keywordButtons, LABELS.hint.keywordButtons, currentKeywords);
        var excludeListInput = addWordListPanel(wordPanelRow, LABELS.panel.excludeRules, LABELS.hint.excludeRules, currentExcludes);

        var buttonRow = addButtonRow(settingsDialog);
        var btnRescan = buttonRow.leftGroup.add("button", undefined, getLabel(LABELS.button.rescan));
        var btnReset = buttonRow.leftGroup.add("button", undefined, getLabel(LABELS.button.resetSettings));
        btnReset.helpTip = getLabel(LABELS.hint.resetSettings);

        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel(LABELS.button.cancel), { name: "cancel" });
        var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel(LABELS.button.ok), { name: "ok" });

        applyButtonSize(btnRescan, DIALOG_BUTTON_WIDTH);
        applyButtonSize(btnReset, WIDE_BUTTON_WIDTH);
        applyButtonSize(btnCancel, DIALOG_BUTTON_WIDTH);
        applyButtonSize(btnOK, DIALOG_BUTTON_WIDTH);

        /* パネルを組み立てたときの呼び出しはボタンより先なので、ここで一度そろえる
           / The panel called back before the buttons existed, so settle the state here */
        updateFolderCountState(folderPanelUI.getFolders().length);

        /* 3つの設定をまとめて初期値に戻す。ここで書き戻すだけで、保存はOKを押したとき
           / Puts the defaults back into the fields; nothing is stored until OK */
        btnReset.onClick = function () {
            folderPanelUI.reset();
            keywordListInput.text = KEYWORD_PRESET_DEFAULTS.join("\n");
            excludeListInput.text = EXCLUDE_KEYWORD_DEFAULTS.join("\n");
        };

        /* 再スキャンは、いま入力してある設定を活かしたまま索引を作り直す / Rescan applies the edits, then rebuilds */
        var requestedRescan = false;
        btnRescan.onClick = function () {
            requestedRescan = true;
            settingsDialog.close(1);
        };

        alignRightOnlyButtonRow(buttonRow);
        prepareDialogWindow(settingsDialog, SCRIPT_NAME + "_preferences");
        if (settingsDialog.show() !== 1) return null;

        return {
            folders: folderPanelUI.getFolders(),
            keywords: toWordList(keywordListInput.text),
            excludes: toWordList(excludeListInput.text),
            rescan: requestedRescan
        };
    }

    // =========================================
    // ダイアログ / Dialog
    // =========================================

    /**
     * 絞り込みパネルを組み立てる
     * @param {Window} parent - 追加先のウィンドウ
     * @param {Array<number>} years - 年別に並べる更新年
     * @returns {{filterPanel: Panel, keywordInput: EditText, clearButton: Button, matchAll: RadioButton, matchAny: RadioButton, extensionCheckboxes: Array<Checkbox>, yearDropdown: DropDownList, periodFrom: object, periodTo: object, presetContainer: Group}} パネルの部品
     */
    function buildFilterPanel(parent, years) {
        var filterPanel = parent.add("panel", undefined, getLabel(LABELS.panel.filter, [0]));
        setupPanel(filterPanel, 6);

        var keywordRow = filterPanel.add("group");
        setupRow(keywordRow, "fill", DENSE_SPACING);

        var keywordLabel = keywordRow.add("statictext", undefined, labelText(LABELS.fieldLabel.keyword));

        /* 項目名の幅を測って固定し、下の行を入力欄の左端にそろえる
           / Fix the label width, then line the row below up with the field */
        var keywordLabelWidth = Math.ceil(measureTextWidth(keywordLabel, keywordLabel.text));
        keywordLabel.preferredSize.width = keywordLabelWidth;

        var keywordInput = keywordRow.add("edittext", undefined, "");
        keywordInput.alignment = ["fill", "center"];

        var clearButton = addClearButton(keywordRow);

        /* 判定は左、拡張子は右。間はスペーサーで押し広げる / Match mode on the left, extensions on the right */
        var matchRow = filterPanel.add("group");
        setupRow(matchRow, "fill", DENSE_SPACING);
        matchRow.margins = [keywordLabelWidth + DENSE_SPACING, 0, 0, 0];

        /* 語を空白で区切ったときの扱い。ANDは全部含むもの、ORはどれか含むもの
           / How space-separated terms combine: AND needs them all, OR any one */
        var matchPair = addRadioPair(matchRow, LABELS.radio.matchAll, LABELS.radio.matchAny, MATCH_ALL_DEFAULT);

        addSpacer(matchRow);

        /* チェックの入っている拡張子だけを一覧に出す / Only the checked extensions are listed */
        var extensionCheckboxes = addExtensionCheckboxes(matchRow);

        var dateFilterUI = buildDateFilterRow(filterPanel, years);

        /* キーワードボタンはパネルの一番下に置く。数で行数が変わるので、置き場だけ先に用意する
           / The preset buttons sit at the bottom; only the area is reserved, since the rows are rebuilt */
        var presetContainer = filterPanel.add("group");
        presetContainer.orientation = "column";
        presetContainer.alignChildren = ["left", "top"];
        presetContainer.alignment = ["fill", "top"];
        presetContainer.spacing = DENSE_SPACING;
        presetContainer.margins = [0, PRESET_TOP_MARGIN, 0, 0];

        return {
            filterPanel: filterPanel,
            keywordInput: keywordInput,
            clearButton: clearButton,
            matchAll: matchPair.first,
            matchAny: matchPair.second,
            extensionCheckboxes: extensionCheckboxes,
            yearDropdown: dateFilterUI.yearDropdown,
            periodFrom: dateFilterUI.from,
            periodTo: dateFilterUI.to,
            presetContainer: presetContainer
        };
    }

    /**
     * 左右2本のリストを組み立てる
     * @param {Window} parent - 追加先のウィンドウ
     * @returns {{folderListBox: ListBox, fileListBox: ListBox}} リスト部品
     */
    function buildListColumns(parent) {
        /* 左でフォルダーを選び、右にそのフォルダー内のファイルだけを並べる / Folder on the left, files on the right */
        var listRow = parent.add("group");
        setupRow(listRow, "fill", COLUMN_SPACING);
        listRow.alignChildren = ["fill", "fill"];

        var folderListBox = listRow.add("listbox", undefined, [], {
            numberOfColumns: 1,
            showHeaders: true,
            columnTitles: [getLabel(LABELS.listCaption.folder)],
            columnWidths: [FOLDER_COLUMN_WIDTH]
        });
        folderListBox.preferredSize = FOLDER_LIST_SIZE;

        /* shift / command を添えたクリックで複数選べるようにする / Shift or command click picks several files */
        var fileListBox = listRow.add("listbox", undefined, [], {
            multiselect: true,
            numberOfColumns: 2,
            showHeaders: true,
            columnTitles: [getLabel(LABELS.listCaption.fileName), getLabel(LABELS.listCaption.modified)],
            columnWidths: [NAME_COLUMN_WIDTH, DATE_COLUMN_WIDTH]
        });
        fileListBox.preferredSize = FILE_LIST_SIZE;

        return { folderListBox: folderListBox, fileListBox: fileListBox };
    }

    /**
     * 更新年を並べたポップアップを作る
     * @param {Group} parent - 追加先のグループ
     * @param {Array<number>} years - 並べる更新年
     * @param {{ja: string, en: string}} placeholderSet - 先頭に置く「絞り込まない」項目の名前
     * @param {number} width - ポップアップの幅
     * @returns {DropDownList} 追加したポップアップ
     */
    function addYearDropdown(parent, years, placeholderSet, width) {
        var yearDropdown = parent.add("dropdownlist", undefined, []);
        yearDropdown.preferredSize.width = width;
        yearDropdown.add("item", getLabel(placeholderSet));

        for (var i = 0; i < years.length; i++) {
            var yearItem = yearDropdown.add("item", String(years[i]));
            yearItem.year = years[i];
        }
        yearDropdown.selection = 0;
        return yearDropdown;
    }

    /**
     * 期間の片側（年と月のポップアップ）を組み立てる
     * @param {Group} parent - 追加先のグループ
     * @param {Array<number>} years - 年に並べる更新年
     * @param {number} defaultMonth - 最初に選んでおく月
     * @returns {{yearDropdown: DropDownList, monthDropdown: DropDownList}} 年と月のポップアップ
     */
    function addYearMonthPair(parent, years, defaultMonth) {
        var pairGroup = parent.add("group");
        setupRow(pairGroup, "left", PERIOD_PAIR_SPACING);

        var yearDropdown = addYearDropdown(pairGroup, years, LABELS.dropdown.noLimit, PERIOD_YEAR_WIDTH);
        yearDropdown.helpTip = getLabel(LABELS.hint.periodYear);

        var monthDropdown = pairGroup.add("dropdownlist", undefined, []);
        monthDropdown.preferredSize.width = PERIOD_MONTH_WIDTH;
        monthDropdown.helpTip = getLabel(LABELS.hint.periodMonth);
        for (var month = 1; month <= 12; month++) {
            var monthItem = monthDropdown.add("item", padZero(month));
            monthItem.month = month;
        }
        monthDropdown.selection = defaultMonth - 1;

        /* 年が「なし」の間は月を触れないようにしておく / The month waits until a year is picked */
        monthDropdown.enabled = false;

        return { yearDropdown: yearDropdown, monthDropdown: monthDropdown };
    }

    /**
     * 年別と期間の行を組み立てる
     * @param {Panel} parent - 追加先のパネル
     * @param {Array<number>} years - 年に並べる更新年
     * @returns {{yearDropdown: DropDownList, from: object, to: object}} 年別と、期間の開始側・終了側
     */
    function buildDateFilterRow(parent, years) {
        var dateFilterRow = parent.add("group");
        setupRow(dateFilterRow, "left", DENSE_SPACING);

        dateFilterRow.add("statictext", undefined, labelText(LABELS.fieldLabel.year));
        var yearDropdown = addYearDropdown(dateFilterRow, years, LABELS.dropdown.allYears, YEAR_DROPDOWN_WIDTH);

        /* 年別と地続きに見えないよう、期間の前を空ける / Keep the period filter from reading as part of the year one */
        var periodSpacer = dateFilterRow.add("group");
        periodSpacer.preferredSize.width = PERIOD_LEFT_SPACE;
        periodSpacer.maximumSize.width = PERIOD_LEFT_SPACE;

        dateFilterRow.add("statictext", undefined, labelText(LABELS.fieldLabel.period));

        /* 月の初期値は、開始側が1月、終了側が12月。年を選ぶだけでその年の全体が指定できる
           / January on the left and December on the right, so picking a year covers it whole */
        var fromPair = addYearMonthPair(dateFilterRow, years, 1);
        dateFilterRow.add("statictext", undefined, getLabel(LABELS.fieldLabel.periodTo));
        var toPair = addYearMonthPair(dateFilterRow, years, 12);

        return { yearDropdown: yearDropdown, from: fromPair, to: toPair };
    }

    /**
     * ラジオボタンを2つ並べた組を作る
     * ラジオボタンは親のグループ単位で排他になるので、組ごとにグループで囲む
     * @param {Group} parent - 追加先のグループ
     * @param {{ja: string, en: string}} firstSet - 1つめの項目名
     * @param {{ja: string, en: string}} secondSet - 2つめの項目名
     * @param {boolean} isFirstSelected - 1つめを選んだ状態で始めるなら true
     * @returns {{first: RadioButton, second: RadioButton}} 2つのラジオボタン
     */
    function addRadioPair(parent, firstSet, secondSet, isFirstSelected) {
        var radioGroup = parent.add("group");
        setupRow(radioGroup, "left", DENSE_SPACING);

        var firstRadio = radioGroup.add("radiobutton", undefined, getLabel(firstSet));
        var secondRadio = radioGroup.add("radiobutton", undefined, getLabel(secondSet));
        firstRadio.value = isFirstSelected;
        secondRadio.value = !isFirstSelected;

        return { first: firstRadio, second: secondRadio };
    }

    /**
     * 拡張子で絞り込むチェックボックスを並べる
     * @param {Group} parent - 追加先のグループ
     * @returns {Array<Checkbox>} 拡張子を持たせたチェックボックス。FILE_EXTENSIONS の順に並ぶ
     */
    function addExtensionCheckboxes(parent) {
        var extensionGroup = parent.add("group");
        setupRow(extensionGroup, "left", DENSE_SPACING);

        var extensionCheckboxes = [];
        for (var i = 0; i < FILE_EXTENSIONS.length; i++) {
            var extensionCheckbox = extensionGroup.add("checkbox", undefined, FILE_EXTENSIONS[i].ext);
            extensionCheckbox.value = FILE_EXTENSIONS[i].isChecked;
            extensionCheckbox.extension = FILE_EXTENSIONS[i].ext;
            extensionCheckboxes.push(extensionCheckbox);
        }
        return extensionCheckboxes;
    }

    /**
     * リスト下の並び順の行を組み立てる
     * @param {Window} parent - 追加先のウィンドウ
     * @returns {{byModified: RadioButton, byName: RadioButton, ascending: RadioButton, descending: RadioButton}} 並び順のラジオボタン
     */
    function buildSortRow(parent) {
        /* 行そのものを右寄せにすると中身ぴったりの幅になり、右のリストの右端にそろう
           / A right-aligned row hugs its contents and lines up with the file list */
        var sortRow = parent.add("group");
        setupRow(sortRow, "right", DENSE_SPACING);
        sortRow.margins = [0, ROW_TOP_MARGIN, 0, 0];

        sortRow.add("statictext", undefined, labelText(LABELS.fieldLabel.sortBy));

        var sortKeyPair = addRadioPair(sortRow, LABELS.radio.sortByModified, LABELS.radio.sortByName, SORT_BY_MODIFIED_DEFAULT);

        /* ▲▼は見れば分かるので項目名は付けない / The arrows speak for themselves */
        var orderGroup = sortRow.add("group");
        setupRow(orderGroup, "left", SORT_ORDER_BUTTON_SPACING);
        var ascendingButton = addSortOrderButton(orderGroup, false, !SORT_DESCENDING_DEFAULT);
        var descendingButton = addSortOrderButton(orderGroup, true, SORT_DESCENDING_DEFAULT);

        return {
            byModified: sortKeyPair.first,
            byName: sortKeyPair.second,
            ascending: ascendingButton,
            descending: descendingButton
        };
    }

    /**
     * ファインダーのダイアログを表示する
     * @param {Array<FileEntry>} fileEntries - 検索対象のファイル
     * @param {Array<Folder>} searchFolders - 現在の検索フォルダー
     * @returns {{action: string, entries: Array<FileEntry>|null, folders: Array<Folder>|null}} 操作結果（"open" / "rescan" / "cancel"）
     */
    function showFinderDialog(fileEntries, searchFolders) {
        var finderDialog = new Window("dialog", getLabel(LABELS.dialog.title));
        setupWindow(finderDialog);

        /* 除外条件は年の顔ぶれにも効くので、UIを組む前に印を付けておく
           / Flag the excluded files first; the year list is built from what survives */
        var excludeKeywords = readWordList(SETTING_KEY_EXCLUDES, EXCLUDE_KEYWORD_DEFAULTS);
        var excludeTerms = toNormalizedTerms(excludeKeywords);
        applyExcludeFlags(fileEntries, excludeTerms);

        /* 年の顔ぶれは絞り込みで変えない。打つたびに選択肢が消えると選びにくい
           / The year list is built once so the choices do not shift while typing */
        var modifiedYears = collectModifiedYears(fileEntries);

        /* 検索欄を最初の操作部品にして、起動時のフォーカスを安定させる / Keep the keyword field first */
        var filterUI = buildFilterPanel(finderDialog, modifiedYears);
        var filterPanel = filterUI.filterPanel;
        var keywordInput = filterUI.keywordInput;
        var keywordClearButton = filterUI.clearButton;
        var keywordMatchAll = filterUI.matchAll;
        var keywordMatchAny = filterUI.matchAny;
        var extensionCheckboxes = filterUI.extensionCheckboxes;
        var yearDropdown = filterUI.yearDropdown;
        var periodFromPair = filterUI.periodFrom;
        var periodToPair = filterUI.periodTo;
        var keywordPresetContainer = filterUI.presetContainer;

        var listBoxUI = buildListColumns(finderDialog);
        var folderListBox = listBoxUI.folderListBox;
        var fileListBox = listBoxUI.fileListBox;

        var sortUI = buildSortRow(finderDialog);

        var buttonRow = addButtonRow(finderDialog);
        var btnPreferences = buttonRow.leftGroup.add("button", undefined, getLabel(LABELS.button.preferences));
        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel(LABELS.button.cancel), { name: "cancel" });
        var btnOpen = buttonRow.rightGroup.add("button", undefined, getLabel(LABELS.button.open), { name: "ok" });
        btnOpen.enabled = false;

        applyButtonSize(btnPreferences, DIALOG_BUTTON_WIDTH);
        applyButtonSize(btnCancel, DIALOG_BUTTON_WIDTH);
        applyButtonSize(btnOpen, DIALOG_BUTTON_WIDTH);

        /* 検索フォルダーは登録順のまま左のリストに並べる / The folder list follows the configured order */
        var rootInfoList = makeRootFolderInfoList(searchFolders);

        var keywordPresets = readWordList(SETTING_KEY_KEYWORDS, KEYWORD_PRESET_DEFAULTS);
        var keywordPresetRows = [];

        /* 並べ替え済みの並びを覚えておく。並び順を変えるたびに数千件を並べ替え直すと待たされる
           / Cached orders; re-sorting thousands of entries on every toggle would stall the dialog */
        var sortedByModified = fileEntries;
        var sortedByName = null;

        /* 期間の絞り込み。null は制限なし / Period filter, null means no limit */
        var periodFrom = null;
        var periodTo = null;

        var filteredEntries = [];
        var listedEntries = [];
        var dialogResult = { action: "cancel", entries: null, folders: null };

        /* 組み直し中の選択変更でファイルリストが何度も再構築されるのを防ぐ / Suppress cascaded rebuilds */
        var isRebuildingFolderList = false;

        /* いま左のリストに並んでいる検索フォルダーの顔ぶれ / The folders currently listed on the left */
        var listedRootSignature = null;

        /**
         * 年別で選択中の年を返す
         * @returns {number|null} 選択中の年。「すべて」選択時は null
         */
        function selectedFilterYear() {
            if (!yearDropdown.selection) return null;

            var year = yearDropdown.selection.year;
            return (year === undefined) ? null : year;
        }

        /**
         * いま選ばれている並び順の、昇順で並べた配列を返す
         * 一度作った並びは使い回し、名前順は最初に選ばれたときだけ作る
         * @returns {Array<FileEntry>} 昇順に並べたファイル
         */
        function getOrderedEntries() {
            if (sortUI.byModified.value) return sortedByModified;

            if (!sortedByName) {
                sortedByName = fileEntries.slice(0);
                sortFileEntries(sortedByName, false);
            }
            return sortedByName;
        }

        /**
         * 並び順の指定に合わせて一覧を組み直す
         * @returns {void}
         */
        function handleSortChanged() {
            refreshFolderList();
        }

        /**
         * 昇順・降順を切り替える
         * ラジオボタンと違って排他にならないので、選択の付け替えと三角の差し替えは自分で行う
         * @param {boolean} isDescending - 降順にするなら true
         * @returns {void}
         */
        function setSortOrder(isDescending) {
            if (sortUI.descending.selected === isDescending) return;

            sortUI.ascending.selected = !isDescending;
            sortUI.descending.selected = isDescending;
            sortUI.ascending.text = getSortOrderGlyph(false, !isDescending);
            sortUI.descending.text = getSortOrderGlyph(true, isDescending);
            handleSortChanged();
        }

        /**
         * 期間のポップアップを読み直して一覧を組み直す
         * @returns {void}
         */
        function handlePeriodChanged() {
            periodFrom = readPeriodBoundary(periodFromPair, false);
            periodTo = readPeriodBoundary(periodToPair, true);
            refreshFolderList();
        }

        /**
         * 選択中の検索フォルダーの番号を返す
         * @returns {number|null} 検索フォルダーの番号。「すべて」選択時と未選択時は null
         */
        function selectedRootIndex() {
            if (!folderListBox.selection) return null;

            var rootIndex = folderListBox.selection.rootIndex;
            return (rootIndex === undefined) ? null : rootIndex;
        }

        /**
         * キーワード・年別・期間・除外条件で絞り込み、左のフォルダーリストを組み直す
         * サブフォルダーの中身も含めて、検索フォルダー単位でまとめる
         * @returns {void}
         */
        function refreshFolderList() {
            var rootIndexes = collectFilteredEntries();

            /* 顔ぶれが変わっていなければ組み直さない。1打鍵ごとの removeAll はちらつきの元
               / Skip the rebuild when the folders are the same; removeAll on every keystroke flickers */
            var rootSignature = rootIndexes.join(",");
            if (rootSignature !== listedRootSignature) {
                listedRootSignature = rootSignature;

                var previousRootIndex = selectedRootIndex();
                isRebuildingFolderList = true;
                rebuildFolderListBox(rootIndexes, previousRootIndex);
                isRebuildingFolderList = false;
            }

            refreshFileList();
        }

        /**
         * チェックの入っている拡張子を引く
         * @returns {Object} 拡張子をキーにしたハッシュ。キー衝突を避けるため接頭辞を付ける
         */
        function collectAllowedExtensions() {
            var allowedExtensions = {};
            for (var i = 0; i < extensionCheckboxes.length; i++) {
                if (extensionCheckboxes[i].value) allowedExtensions["#" + extensionCheckboxes[i].extension] = true;
            }
            return allowedExtensions;
        }

        /**
         * 条件に合うファイルを filteredEntries に集める
         * @returns {Array<number>} 集まったファイルが属する検索フォルダーの番号
         */
        function collectFilteredEntries() {
            var searchTerms = splitSearchTerms(keywordInput.text);
            var isMatchAll = keywordMatchAll.value;
            var filterYear = selectedFilterYear();
            filteredEntries = [];

            var allowedExtensions = collectAllowedExtensions();

            /* キーワードに入れた除外語はここで抜ける。残った語だけを印の付いたファイルへ当て直す
               / Exclusion terms typed as keywords drop out; the rest are re-tested on the flagged files */
            var activeExcludeTerms = collectActiveExcludeTerms(excludeTerms, searchTerms);
            var isExcludeLifted = activeExcludeTerms.length !== excludeTerms.length;

            /* 昇順に並べた配列を、降順なら後ろからたどる。並べ替え直さずに向きを変えられる
               / Walk the ascending order backwards for descending; no re-sorting needed */
            var orderedEntries = getOrderedEntries();
            var isDescending = sortUI.descending.selected;
            var startIndex = isDescending ? orderedEntries.length - 1 : 0;
            var step = isDescending ? -1 : 1;

            var seenRootIndexes = {};
            var rootIndexes = [];
            for (var i = startIndex; i >= 0 && i < orderedEntries.length; i += step) {
                var entry = orderedEntries[i];
                if (!allowedExtensions["#" + entry.extension]) continue;
                if (entry.isExcluded &&
                    (!isExcludeLifted || matchesAnyTerm(entry.normalizedSearchText, activeExcludeTerms))) continue;
                if (filterYear !== null && entry.modifiedYear !== filterYear) continue;

                /* 更新日時が取れなかったファイルは期間に置けない。年別と揃えて対象から外す
                   / Without a date an entry cannot sit in a period; drop it like the year filter does */
                if ((periodFrom !== null || periodTo !== null) && !entry.modifiedTime) continue;
                if (periodFrom !== null && entry.modifiedTime < periodFrom) continue;
                if (periodTo !== null && entry.modifiedTime > periodTo) continue;
                if (!matchesKeyword(entry.normalizedSearchText, searchTerms, isMatchAll)) continue;

                filteredEntries.push(entry);

                /* ハッシュのキー衝突を避けるため接頭辞を付けて既出判定する / Prefix the key to avoid collisions */
                var rootKey = "#" + entry.rootIndex;
                if (!seenRootIndexes[rootKey]) {
                    seenRootIndexes[rootKey] = true;
                    rootIndexes.push(entry.rootIndex);
                }
            }

            /* 環境設定で並べた順のまま見せる / Keep the configured folder order */
            rootIndexes.sort(function (indexA, indexB) { return indexA - indexB; });
            return rootIndexes;
        }

        /**
         * 左のフォルダーリストを組み直す
         * @param {Array<number>} rootIndexes - 並べる検索フォルダーの番号
         * @param {number|null} previousRootIndex - 組み直す前に選んでいた検索フォルダーの番号
         * @returns {void}
         */
        function rebuildFolderListBox(rootIndexes, previousRootIndex) {
            folderListBox.removeAll();
            folderListBox.add("item", getLabel(LABELS.folderRow.allFolders));
            for (var i = 0; i < rootIndexes.length; i++) {
                var folderItem = folderListBox.add("item", rootInfoList[rootIndexes[i]].label);
                folderItem.rootIndex = rootIndexes[i];
            }

            /* 絞り込み前に選んでいたフォルダーが残っていれば選択を引き継ぐ / Keep the previous folder selection */
            folderListBox.selection = 0;
            if (previousRootIndex === null) return;

            for (var j = 1; j < folderListBox.items.length; j++) {
                if (folderListBox.items[j].rootIndex !== previousRootIndex) continue;
                folderListBox.selection = j;
                return;
            }
        }

        /**
         * 選択中フォルダーに合わせて右のファイルリストを組み直す
         * @returns {void}
         */
        function refreshFileList() {
            var rootIndex = selectedRootIndex();
            fileListBox.removeAll();
            listedEntries = [];

            var matchCount = 0;
            for (var i = 0; i < filteredEntries.length; i++) {
                if (rootIndex !== null && filteredEntries[i].rootIndex !== rootIndex) continue;
                matchCount++;

                /* 一度に並べる数を抑える。全件を並べるとリストの組み直しだけで待たされる / Cap the rows to keep typing responsive */
                if (listedEntries.length >= FILE_LIST_MAX_ITEMS) continue;

                listedEntries.push(filteredEntries[i]);
                var fileItem = fileListBox.add("item", toDisplayName(filteredEntries[i].fileName));
                fileItem.subItems[0].text = formatModifiedTime(filteredEntries[i].modifiedTime);
                fileItem.entryIndex = listedEntries.length - 1;
            }

            /* 件数はパネルのタイトルに出す。打ち切った場合は表示件数も添える / Show the match count in the panel title */
            filterPanel.text = (matchCount > listedEntries.length)
                ? getLabel(LABELS.panel.filterLimited, [matchCount, listedEntries.length])
                : getLabel(LABELS.panel.filter, [matchCount]);

            if (fileListBox.items.length > 0) fileListBox.selection = 0;
            updateSelectionState();
        }

        /**
         * 右のリストで選択中のファイルをすべて返す
         * @returns {Array<FileEntry>} 選択中のファイル。未選択なら空の配列
         */
        function selectedFileEntries() {
            var selectedItems = fileListBox.selection;
            if (!selectedItems) return [];

            /* 複数選択のリストでも1件のときは項目そのものが返る / A single hit comes back as the item itself */
            if (!(selectedItems instanceof Array)) selectedItems = [selectedItems];

            var selectedEntries = [];
            for (var i = 0; i < selectedItems.length; i++) {
                var selectedIndex = selectedItems[i].entryIndex;
                if (selectedIndex === undefined) continue;
                if (listedEntries[selectedIndex]) selectedEntries.push(listedEntries[selectedIndex]);
            }
            return selectedEntries;
        }

        /**
         * 選択に合わせて［開く］の有効・無効を切り替える
         * @returns {void}
         */
        function updateSelectionState() {
            btnOpen.enabled = selectedFileEntries().length > 0;
        }

        /**
         * 選択中のファイルを開く対象に確定してダイアログを閉じる
         * @returns {void}
         */
        function openSelectedFiles() {
            var selectedEntries = selectedFileEntries();
            if (selectedEntries.length === 0) return;

            dialogResult.action = "open";
            dialogResult.entries = selectedEntries;
            finderDialog.close(1);
        }

        /**
         * 選択中のファイルをFinderで表示する（ダイアログは開いたまま）
         * Finderへ渡せるのは1件ずつなので、複数選んでいるときは先頭だけを出す
         * @returns {void}
         */
        function revealSelectedFile() {
            var selectedEntries = selectedFileEntries();
            if (selectedEntries.length > 0) revealFile(selectedEntries[0].file);
        }

        /**
         * 左のリストで選択中のフォルダーをFinderで開く（ダイアログは開いたまま）
         * 「すべて」のときは何もしない
         * @returns {void}
         */
        function openSelectedFolder() {
            var rootIndex = selectedRootIndex();
            if (rootIndex === null) return;

            var rootFolder = rootInfoList[rootIndex].folder;
            if (!openInFileViewer(rootFolder)) rootFolder.execute();
        }

        /**
         * キーワードボタンを組み立て直す
         * @returns {void}
         */
        function refreshKeywordPresetButtons() {
            for (var i = 0; i < keywordPresetRows.length; i++) {
                keywordPresetContainer.remove(keywordPresetRows[i]);
            }
            keywordPresetRows = [];

            /* 行に収まらなくなったら次の行へ送る。ダイアログを広げないため幅で折り返す
               / Wrap by width so the dialog never has to grow sideways */
            var presetRow = null;
            var rowWidth = 0;
            for (var j = 0; j < keywordPresets.length; j++) {
                var buttonWidth = measurePresetButtonWidth(keywordPresetContainer, keywordPresets[j]);
                var filledWidth = (rowWidth === 0) ? buttonWidth : rowWidth + DENSE_SPACING + buttonWidth;

                if (presetRow === null || filledWidth > PRESET_ROW_WIDTH) {
                    presetRow = keywordPresetContainer.add("group");
                    setupRow(presetRow, "left", DENSE_SPACING);
                    keywordPresetRows.push(presetRow);
                    filledWidth = buttonWidth;
                }

                var presetButton = presetRow.add("button", undefined, keywordPresets[j]);
                presetButton.helpTip = getLabel(LABELS.button.appendKeyword);
                applyPresetButtonSize(presetButton, buttonWidth);
                presetButton.onClick = makeKeywordPresetHandler(keywordPresets[j]);
                rowWidth = filledWidth;
            }
        }

        /**
         * キーワードボタン用の onClick ハンドラーを作る
         * @param {string} presetKeyword - ボタンに割り当てるキーワード
         * @returns {function(): void} 通常クリックで置き換え、option+クリックで追加するハンドラー
         */
        function makeKeywordPresetHandler(presetKeyword) {
            return function () {
                /* option+クリックは空白を挟んで語を足し、AND検索で絞り込む / Option-click appends the word */
                var currentText = trimWhitespace(keywordInput.text);
                var isAppend = ScriptUI.environment.keyboardState.altKey && currentText !== "";
                keywordInput.text = isAppend ? currentText + " " + presetKeyword : presetKeyword;

                /* 続けて打ち足せるよう、フォーカスは入力欄へ移す / Put the focus in the field */
                keywordInput.active = true;
                handleKeywordChanged();
            };
        }

        /* 検索キーは作成済みなので入力時は比較だけを行う。onChangingで即時反映し、onChangeでIME確定も拾う */
        var lastNormalizedQuery = null;

        /**
         * キーワードが変わったときだけリストを組み直す
         * @returns {void}
         */
        function refreshListIfQueryChanged() {
            var normalizedQuery = splitSearchTerms(keywordInput.text).join(" ");
            if (normalizedQuery === lastNormalizedQuery) return;

            lastNormalizedQuery = normalizedQuery;
            refreshFolderList();
        }

        /**
         * キーワードの有無に合わせてクリアボタンのディム表示を切り替える
         * @returns {void}
         */
        function updateClearButtonState() {
            var hasKeyword = trimWhitespace(keywordInput.text) !== "";
            if (keywordClearButton.enabled === hasKeyword) return;

            keywordClearButton.enabled = hasKeyword;
            keywordClearButton.notify("onDraw");
        }

        /**
         * キーワードが変わったときの処理をまとめる
         * @returns {void}
         */
        function handleKeywordChanged() {
            updateClearButtonState();
            refreshListIfQueryChanged();
        }

        /**
         * 環境設定を開き、変わった設定を反映する
         * 検索フォルダーが変わったときだけ索引を作り直すため、ダイアログを閉じる
         * @returns {void}
         */
        function handlePreferences() {
            var changedSettings = showPreferencesDialog(searchFolders, keywordPresets, excludeKeywords);
            if (!changedSettings) return;

            var isFolderChanged = makeFolderSignature(changedSettings.folders) !== makeFolderSignature(searchFolders);
            var isKeywordChanged = changedSettings.keywords.join("\n") !== keywordPresets.join("\n");
            var isExcludeChanged = changedSettings.excludes.join("\n") !== excludeKeywords.join("\n");

            if (isKeywordChanged) {
                keywordPresets = changedSettings.keywords;
                saveWordList(SETTING_KEY_KEYWORDS, keywordPresets);
            }
            if (isExcludeChanged) {
                excludeKeywords = changedSettings.excludes;
                excludeTerms = toNormalizedTerms(excludeKeywords);
                applyExcludeFlags(fileEntries, excludeTerms);
                saveWordList(SETTING_KEY_EXCLUDES, excludeKeywords);
            }

            /* 検索フォルダーが変わったときと再スキャンを押されたときは、索引を作り直すため開き直す
               / A changed folder list or an explicit rescan reopens the dialog with a fresh index */
            if (isFolderChanged || changedSettings.rescan) {
                dialogResult.action = "rescan";
                dialogResult.folders = isFolderChanged ? changedSettings.folders : null;
                finderDialog.close(2);
                return;
            }

            /* 除外条件は索引を作り直さずに効く。一覧だけ組み直す / Exclusions apply without rebuilding the index */
            if (isExcludeChanged) refreshFolderList();
            if (!isKeywordChanged) return;

            /* ボタンの数で行数が変わるので、ダイアログ全体を組み直す / The row count changes, so re-layout */
            refreshKeywordPresetButtons();
            finderDialog.layout.layout(true);
        }

        /**
         * Enterならファイルを開き、イベントをそこで止める
         * @param {Object} keyEvent - keydown イベント
         * @returns {boolean} 開く操作として扱ったら true
         */
        function handleEnterToOpen(keyEvent) {
            if (keyEvent.keyName !== "Enter" && keyEvent.keyName !== "Return") return false;

            openSelectedFiles();
            keyEvent.preventDefault();
            if (keyEvent.stopPropagation) keyEvent.stopPropagation();
            return true;
        }

        /**
         * 画面の操作を、対応する処理に結び付ける
         * @returns {void}
         */
        function bindEventHandlers() {
            bindKeywordHandlers();
            bindDateAndSortHandlers();
            bindListHandlers();
            bindKeyHandlers();
        }

        /**
         * キーワード欄まわりの操作を結び付ける
         * @returns {void}
         */
        function bindKeywordHandlers() {
            keywordInput.onChanging = handleKeywordChanged;
            keywordInput.onChange = handleKeywordChanged;

            /* AND / OR の切り替えはキーワードが同じままなので、組み直しを直に呼ぶ
               / The keyword does not change here, so rebuild the list directly */
            keywordMatchAll.onClick = refreshFolderList;
            keywordMatchAny.onClick = refreshFolderList;

            /* 拡張子のチェックもキーワードは変わらないので、同じく直に組み直す
               / The extension checkboxes leave the keyword alone too */
            for (var i = 0; i < extensionCheckboxes.length; i++) {
                extensionCheckboxes[i].onClick = refreshFolderList;
            }

            keywordClearButton.onClick = function () {
                keywordInput.text = "";
                /* 続けて打ち直せるよう、フォーカスは入力欄へ戻す / Put the focus back in the field */
                keywordInput.active = true;
                handleKeywordChanged();
            };
        }

        /**
         * 更新日での絞り込みと並び順の操作を結び付ける
         * @returns {void}
         */
        function bindDateAndSortHandlers() {
            sortUI.byModified.onClick = handleSortChanged;
            sortUI.byName.onClick = handleSortChanged;
            sortUI.ascending.onClick = function () { setSortOrder(false); };
            sortUI.descending.onClick = function () { setSortOrder(true); };

            yearDropdown.onChange = refreshFolderList;
            periodFromPair.yearDropdown.onChange = handlePeriodChanged;
            periodFromPair.monthDropdown.onChange = handlePeriodChanged;
            periodToPair.yearDropdown.onChange = handlePeriodChanged;
            periodToPair.monthDropdown.onChange = handlePeriodChanged;
        }

        /**
         * 左右のリストと、下のボタンの操作を結び付ける
         * @returns {void}
         */
        function bindListHandlers() {
            folderListBox.onChange = function () {
                if (isRebuildingFolderList) return;
                refreshFileList();
            };
            folderListBox.onDoubleClick = openSelectedFolder;

            fileListBox.onChange = updateSelectionState;
            fileListBox.onDoubleClick = function () {
                /* option+ダブルクリックは開かずにFinderで場所を出す / Option-double-click reveals instead of opening */
                if (ScriptUI.environment.keyboardState.altKey) {
                    revealSelectedFile();
                    return;
                }
                openSelectedFiles();
            };

            btnPreferences.onClick = handlePreferences;
            btnOpen.onClick = openSelectedFiles;
            btnCancel.onClick = function () {
                dialogResult.action = "cancel";
                finderDialog.close();
            };
        }

        /**
         * キー操作を結び付ける
         * @returns {void}
         */
        function bindKeyHandlers() {
            keywordInput.addEventListener("keydown", function (event) {
                /* ↓でファイルリストへ移る。1件も無いときは入力欄に留まる / Down moves into the file list */
                if (event.keyName === "Down" && fileListBox.items.length > 0) {
                    fileListBox.active = true;
                    if (selectedFileEntries().length === 0) fileListBox.selection = 0;
                    event.preventDefault();
                    return;
                }

                /* 絞り込みは onChanging / onChange で済んでいる。ここで組み直すと選択が先頭へ戻る */
                handleEnterToOpen(event);
            });

            fileListBox.addEventListener("keydown", handleEnterToOpen);

            /* テンキーEnterを含め、ダイアログ内のどこにフォーカスがあっても開く / Enter opens from anywhere */
            finderDialog.addEventListener("keydown", function (event) {
                /* ボタンにフォーカスがあるときは、そのボタン自身の動作に任せる */
                if (event.target && event.target.type === "button") return;

                handleEnterToOpen(event);
            });
        }

        bindEventHandlers();
        refreshKeywordPresetButtons();
        refreshFolderList();
        lastNormalizedQuery = splitSearchTerms(keywordInput.text).join(" ");

        /* 検索欄を先頭の操作部品にしたうえで、表示時にも明示的にフォーカスする / Focus the keyword field on show */
        keywordInput.active = true;
        finderDialog.onShow = function () {
            keywordInput.active = true;
            keywordInput.selection = [0, 0];
        };

        addVersionFooter(finderDialog);
        prepareDialogWindow(finderDialog, SCRIPT_NAME);
        finderDialog.show();
        return dialogResult;
    }

    // =========================================
    // 実行 / Run
    // =========================================

    /**
     * Finder表示用のAutomatorアプリを探す
     * .app は実体がフォルダーなので File.exists が false を返す環境がある。Folder でも確認する
     * @returns {File|null} 実在するアプリ。無ければ null
     */
    function findRevealApp() {
        if ($.os.indexOf("Macintosh") === -1) return null;
        if (!new Folder(REVEAL_APP_PATH).exists && !new File(REVEAL_APP_PATH).exists) return null;
        return new File(REVEAL_APP_PATH);
    }

    /**
     * Finder表示用アプリに渡すパスを一時ファイルへ書き出す
     * @param {File} targetFile - 対象のファイル
     * @returns {boolean} 書き出せたら true
     */
    function writeRevealPath(targetFile) {
        var pathFile = new File(REVEAL_PATH_FILE);
        try {
            pathFile.encoding = "UTF-8";
            pathFile.lineFeed = "Unix";
            if (!pathFile.open("w")) return false;

            /* fsName で ~ ではなく絶対パスを渡す / fsName gives the absolute POSIX path */
            pathFile.write(targetFile.fsName);
            return true;
        } catch (e) {
            return false;
        } finally {
            closeQuietly(pathFile);
        }
    }

    /**
     * ファイルの場所をFinderで開く
     * @param {File} targetFile - 対象のファイル
     * @returns {void}
     */
    function revealFile(targetFile) {
        /* 補助アプリがあれば Path Finder（起動中のとき）か Finder で選択表示する / Prefer the file viewer helper */
        if (openInFileViewer(targetFile)) return;

        /* アプリが無い環境では囲みフォルダーを開くだけにとどめる / Fall back to the enclosing folder */
        var revealApp = findRevealApp();
        if (!revealApp) {
            targetFile.parent.execute();
            return;
        }

        /* アプリは一時ファイルからパスを読むので、書き出してから起動する / The app reads the path from a temp file */
        if (writeRevealPath(targetFile) && revealApp.execute()) return;

        /* 起動できなかった場合も何も起きないままにはしない / Never end up doing nothing */
        targetFile.parent.execute();
    }

    /**
     * すでに開いているドキュメントを探す
     * @param {File} targetFile - 対象のファイル
     * @returns {Document|null} 開いていればそのドキュメント。無ければ null
     */
    function findOpenDocument(targetFile) {
        var targetPath = targetFile.fsName;
        for (var i = 0; i < app.documents.length; i++) {
            var openDocument = app.documents[i];
            try {
                if (openDocument.fullName.fsName === targetPath) return openDocument;
            } catch (e) {}
        }
        return null;
    }

    /**
     * 選ばれたファイルを開く。すでに開いていればそのドキュメントを前面に出す
     * @param {FileEntry} fileEntry - 開くファイル
     * @returns {void}
     */
    function openFileEntry(fileEntry) {
        var targetFile = fileEntry.file;
        if (!targetFile.exists) {
            alert(getLabel(LABELS.alert.missingFile, [targetFile.fsName]), getLabel(LABELS.dialog.title));
            return;
        }

        var openDocument = findOpenDocument(targetFile);
        if (openDocument) {
            openDocument.activate();
            return;
        }

        try {
            app.open(targetFile);
        } catch (e) {
            alert(getLabel(LABELS.alert.openFailed, [targetFile.fsName, e.message]), getLabel(LABELS.dialog.title));
        }
    }

    /**
     * 選ばれたファイルを並び順のまま開く
     * @param {Array<FileEntry>} targetEntries - 開くファイル
     * @returns {void}
     */
    function openFileEntries(targetEntries) {
        for (var i = 0; i < targetEntries.length; i++) {
            openFileEntry(targetEntries[i]);
        }
    }

    /**
     * 環境設定で編集した設定をまとめて記録する
     * @param {{folders: Array<Folder>, keywords: Array<string>, excludes: Array<string>}} settings - 編集後の設定
     * @returns {void}
     */
    function saveSettings(settings) {
        saveSearchFolders(settings.folders);
        saveWordList(SETTING_KEY_KEYWORDS, settings.keywords);
        saveWordList(SETTING_KEY_EXCLUDES, settings.excludes);
    }

    /**
     * 検索フォルダーの確認からファイルを開くまでを進める
     * @returns {void}
     */
    function main() {
        var searchFolders = readSearchFolders();

        /* 検索フォルダーが未登録のうちは索引も作れない。0件のまま繰り返しへ入り、環境設定へ促す
           / With no folders registered there is nothing to index; the loop opens the preferences */
        var fileEntries = (searchFolders.length > 0) ? loadFileEntries(searchFolders, false) : [];

        while (true) {
            if (fileEntries.length === 0) {
                /* 走査した結果が0件のときだけ知らせる。未登録では出しても意味がない
                   / Only report an empty scan; there is nothing to report before the first folder */
                if (searchFolders.length > 0) alert(getLabel(LABELS.alert.noFiles), getLabel(LABELS.dialog.title));

                var changedSettings = showPreferencesDialog(searchFolders,
                    readWordList(SETTING_KEY_KEYWORDS, KEYWORD_PRESET_DEFAULTS),
                    readWordList(SETTING_KEY_EXCLUDES, EXCLUDE_KEYWORD_DEFAULTS));
                /* 選び直しを取り消したら終了する。対象が空のまま繰り返すと抜けられなくなる
                   / Cancelling ends the script; looping with no folders would never finish */
                if (!changedSettings || changedSettings.folders.length === 0) return;

                searchFolders = changedSettings.folders;
                saveSettings(changedSettings);
                fileEntries = loadFileEntries(searchFolders, true);
                continue;
            }

            var finderResult = showFinderDialog(fileEntries, searchFolders);

            if (finderResult.action === "rescan") {
                /* 空の配列も真なので、件数で確かめてから差し替える / An empty array is truthy, so check the length */
                if (finderResult.folders && finderResult.folders.length > 0) {
                    searchFolders = finderResult.folders;
                    saveSearchFolders(searchFolders);
                }
                fileEntries = loadFileEntries(searchFolders, true);
                continue;
            }

            if (finderResult.action === "open") openFileEntries(finderResult.entries);
            break;
        }
    }

    main();

})();
