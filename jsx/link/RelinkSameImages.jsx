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
Script-ID=com.swwwitch.illustrator.RelinkSameImages
Meta-Default-language=ja
Name=同じリンクを参照する配置画像をドキュメント全体で差し替え
Name[en]=Relink every placed image sharing the same link
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.2.6
Release-Date=2024-06-15
Tags=link,リンク
X-com.swwwitch-Script-Name=RelinkSameImages
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RelinkSameImages.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/RelinkSameImages.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/ne38eeee5abc8
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/link/RelinkSameImages.jsx
Description-BEGIN
[ja]
選択した配置画像と同じリンクファイルを参照している配置画像をドキュメント全体から探し、指定したファイルへ一括で差し替えます。
グループの中にある配置画像も自動で解決します。
[en]
Searches the whole document for placed images that reference the same linked file as the selection and relinks them all to a file you choose.
Placed images nested inside groups are resolved automatically.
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
    "Version": "1.2.6",
    "Name": "同じリンクを参照する配置画像をドキュメント全体で差し替え",
    "X-com.swwwitch-Script-Name": "RelinkSameImages",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RelinkSameImages.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/RelinkSameImages.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/ne38eeee5abc8",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/link/RelinkSameImages.jsx"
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

    /* 日英ラベル定義 / Japanese-English label definitions */
    var LABELS = {
        /* ダイアログ / Dialog */
        dialog: {
            selectReplaceFile: { ja: "置換するファイルを選択してください", en: "Select a file to replace with" }
        },
        /* メッセージ / Messages */
        alert: {
            canceled: { ja: "ファイルの選択がキャンセルされました。", en: "File selection was canceled." },
            notPlacedItem: { ja: "選択されたアイテムは配置画像ではありません。", en: "The selected item is not a placed image." },
            groupHasNoPlacedItem: { ja: "選択されたグループ内に配置画像が見つかりません。", en: "No placed image was found inside the selected group." },
            nothingSelected: { ja: "アイテムが選択されていません。", en: "No item is selected." },
            noDocument: { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            noLinkedFile: {
                ja: "選択した配置画像のリンク情報を取得できません。埋め込み画像またはリンク切れの可能性があります。",
                en: "Could not retrieve the link information for the selected placed image. It may be embedded or missing."
            },
            replaced: { ja: "差し替え完了: {count}件", en: "Replacement complete: {count} item(s)" }
        }
    };

    // =========================================
    // 配置画像の解決・収集 / Resolve & collect placed items
    // =========================================

    /**
     * 配置画像のリンクファイルを取得する
     * @param {PlacedItem} placedItem - 対象の配置画像
     * @returns {File|null} リンクファイル。埋め込み画像・リンク切れのときは null
     */
    function getLinkedFile(placedItem) {
        try {
            /* 埋め込み画像やリンク切れでは file の参照で例外になる / Throws for embedded images and missing links */
            /* return に直接書くと例外が catch に届かないことがある / a direct return can let the exception escape the catch */
            var linkedFile = placedItem.file;
            return linkedFile;
        } catch (e) {
            return null;
        }
    }

    /**
     * ページアイテムから配置画像を再帰的に解決する（グループ内も掘り下げる）
     * @param {PageItem} pageItem - 探索の起点となるページアイテム
     * @returns {PlacedItem|null} 最初に見つかった配置画像。無ければ null
     */
    function resolvePlacedItem(pageItem) {
        if (!pageItem) return null;

        if (pageItem.typename === "PlacedItem") return pageItem;

        if (pageItem.typename === "GroupItem") {
            for (var i = 0; i < pageItem.pageItems.length; i++) {
                var resolved = resolvePlacedItem(pageItem.pageItems[i]);
                if (resolved) return resolved;
            }
        }

        return null;
    }

    /**
     * 選択の先頭から基準となる配置画像を取得する
     * @param {Document} doc - 対象ドキュメント
     * @returns {PlacedItem|null} 基準の配置画像。取得できないときは警告して null
     */
    function getReferencePlacedItem(doc) {
        if (!doc.selection.length) {
            alert(getLabel("alert.nothingSelected"));
            return null;
        }

        var selectedItem = doc.selection[0];
        var placedItem = resolvePlacedItem(selectedItem);
        if (placedItem) return placedItem;

        /* グループを選んでいたのか、配置画像以外を選んでいたのかを分けて伝える / Tell the two failure cases apart */
        alert(selectedItem.typename === "GroupItem"
            ? getLabel("alert.groupHasNoPlacedItem")
            : getLabel("alert.notPlacedItem"));
        return null;
    }

    /**
     * 基準と同じリンクファイルを参照する配置画像をドキュメント全体から集める
     * @param {Document} doc - 対象ドキュメント
     * @param {PlacedItem} referenceItem - 基準となる配置画像
     * @returns {Array<PlacedItem>|null} 一致した配置画像。基準のリンクが取得できないときは null
     */
    function collectMatchedPlacedItems(doc, referenceItem) {
        var referenceFile = getLinkedFile(referenceItem);
        if (!referenceFile) {
            alert(getLabel("alert.noLinkedFile"));
            return null;
        }

        /* 判定はファイル名ではなく絶対パスで行う / Compare absolute paths, not file names */
        var referenceFsName = referenceFile.fsName;
        var matchedItems = [];
        var placedItems = doc.placedItems;
        for (var i = 0; i < placedItems.length; i++) {
            var linkedFile = getLinkedFile(placedItems[i]);
            if (linkedFile && linkedFile.fsName === referenceFsName) matchedItems.push(placedItems[i]);
        }
        return matchedItems;
    }

    // =========================================
    // ファイル選択・差し替え / Choose file & replace
    // =========================================

    /**
     * 差し替え先のファイルをダイアログで選択する
     * @returns {File|null} 選択したファイル。キャンセル時は警告して null
     */
    function chooseReplacementFile() {
        var replacementFile = File.openDialog(getLabel("dialog.selectReplaceFile"));
        if (!replacementFile) {
            alert(getLabel("alert.canceled"));
            return null;
        }
        return replacementFile;
    }

    /**
     * 対象の配置画像を指定したファイルへ差し替える
     * @param {Array<PlacedItem>} placedItems - 差し替える配置画像
     * @param {File} replacementFile - 差し替え先のファイル
     * @returns {number} 差し替えた件数
     */
    function replacePlacedItems(placedItems, replacementFile) {
        for (var i = 0; i < placedItems.length; i++) {
            placedItems[i].file = replacementFile;
        }
        return placedItems.length;
    }

    // =========================================
    // メイン / Main
    // =========================================

    /**
     * 基準画像と同じリンクを参照する配置画像を、選んだファイルへ一括で差し替える
     * @returns {void}
     */
    function main() {
        if (!app.documents.length) {
            alert(getLabel("alert.noDocument"));
            return;
        }

        var doc = app.activeDocument;

        var referenceItem = getReferencePlacedItem(doc);
        if (!referenceItem) return;

        var targetItems = collectMatchedPlacedItems(doc, referenceItem);
        if (!targetItems) return;

        var replacementFile = chooseReplacementFile();
        if (!replacementFile) return;

        var replacedCount = replacePlacedItems(targetItems, replacementFile);

        /* 差し替え済みの選択を残さない / Do not leave the replaced items selected */
        doc.selection = null;

        alert(getLabel("alert.replaced", { count: replacedCount }));
    }

    main();

})();
