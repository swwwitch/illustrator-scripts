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
Script-ID=com.swwwitch.illustrator.export200
Meta-Default-language=ja
Name=アクティブなアートボードをPNG24で書き出し
Name[en]=Export the active artboard as PNG24
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.1.3
Release-Date=2025-04-22
Tags=export,書き出し
X-com.swwwitch-Script-Name=export200
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/export200.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/export200.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/export/export200.jsx
Description-BEGIN
[ja]
アクティブなアートボードを、解像度200%・背景白のPNG24として、ドキュメントと同じフォルダーへ書き出します。
書き出し中は「Guides Preview for Trim View」レイヤーを一時的に非表示にします。
[en]
Exports the active artboard as a PNG24 at 200% scale on a white background, into the same folder as the document.
The "Guides Preview for Trim View" layer is hidden while the export runs.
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
    "Version": "1.1.3",
    "Name": "アクティブなアートボードをPNG24で書き出し",
    "X-com.swwwitch-Script-Name": "export200",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/export200.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/export200.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/export/export200.jsx"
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

    // =========================================
    // ユーザー設定 / User Settings
    // =========================================
    var EXPORT_SCALE      = 200;                            /* 書き出し倍率（%）/ Export scale (%) */
    var GUIDES_LAYER_NAME = "Guides Preview for Trim View"; /* 書き出し中に隠すレイヤー / Layer hidden during export */

    // =========================================
    // ローカライズ / Localization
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

    /* 日英ラベル定義 / Japanese-English label definitions */
    var LABELS = {
        alert: {
            saveFirst: { ja: "先にドキュメントを保存してください。", en: "Save the document first." },
            exportError: {
                ja: "書き出し中にエラーが発生しました：\n",
                en: "An error occurred during export:\n"
            }
        }
    };

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * アクティブなアートボードを背景白の PNG24 としてドキュメントと同じフォルダーへ書き出す
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) {
            return;
        }

        var doc = app.activeDocument;
        /* 一度も保存していないドキュメントは保存先が定まらないため中止（fullName が例外になることがある）/ Abort when the document has never been saved (fullName may throw) */
        var exportFolder = null;
        try {
            exportFolder = doc.fullName.parent;
        } catch (e) {}
        if (!exportFolder || !exportFolder.exists) {
            alert(getLabel("alert.saveFirst"));
            return;
        }
        var documentBaseName = doc.name.replace(/\.ai$/i, "");
        var exportFile = new File(exportFolder.fsName + "/" + documentBaseName + ".png");

        var hiddenGuidesLayer = hideVisibleLayerByName(doc, GUIDES_LAYER_NAME);
        app.userInteractionLevel = UserInteractionLevel.DONTDISPLAYALERTS;

        /* 書き出しの失敗は知らせ、隠したレイヤーと警告表示の設定は必ず戻す / Report export errors and always restore the layer and alert level */
        try {
            doc.exportFile(exportFile, ExportType.PNG24, createPngExportOptions());
            if (Folder.fs === "Macintosh") {
                /* Path Finder（起動中のとき）か Finder で保存先を開く / Open the destination in Path Finder or Finder */
                if (!openInFileViewer(exportFolder)) exportFolder.execute();
            }
        } catch (e) {
            alert(getLabel("alert.exportError") + e.message);
        } finally {
            if (hiddenGuidesLayer) {
                hiddenGuidesLayer.visible = true; /* 書き出し後に再表示 / Show it again after export */
            }
            app.userInteractionLevel = UserInteractionLevel.DISPLAYALERTS;
        }
    }

    /**
     * 背景白・指定倍率の PNG24 書き出し設定を作る
     * @returns {ExportOptionsPNG24} 書き出し設定
     */
    function createPngExportOptions() {
        var pngExportOptions = new ExportOptionsPNG24();
        pngExportOptions.artBoardClipping = true;
        pngExportOptions.antiAliasing = true;
        pngExportOptions.transparency = false; /* 背景：白 / White background */
        pngExportOptions.horizontalScale = EXPORT_SCALE;
        pngExportOptions.verticalScale = EXPORT_SCALE;
        return pngExportOptions;
    }

    /**
     * 指定名のレイヤーが表示中なら非表示にして返す
     * @param {Document} doc - 対象ドキュメント
     * @param {string} layerName - レイヤー名
     * @returns {Layer|null} 非表示にしたレイヤー（見つからない、または元から非表示なら null）
     */
    function hideVisibleLayerByName(doc, layerName) {
        for (var i = 0; i < doc.layers.length; i++) {
            var candidateLayer = doc.layers[i];
            if (candidateLayer.name === layerName) {
                /* 元から非表示なら書き出し後も非表示のまま / Leave an already hidden layer hidden */
                if (!candidateLayer.visible) return null;
                candidateLayer.visible = false;
                return candidateLayer;
            }
        }
        return null;
    }

    main();

})();
