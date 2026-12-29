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
Script-ID=com.swwwitch.illustrator.FindAllSymbolInstances
Meta-Default-language=ja
Name=同じシンボルのインスタンスをすべて選択
Name[en]=Select all instances of the same symbols
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.1.4
Release-Date=2026-05-09
Tags=symbol,シンボル
X-com.swwwitch-Script-Name=FindAllSymbolInstances
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/FindAllSymbolInstances.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/FindAllSymbolInstances.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n140952ad5011
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/symbol/FindAllSymbolInstances.jsx
Description-BEGIN
[ja]
選択中のシンボルインスタンスと同じシンボルのインスタンスを、ドキュメント全体から探してまとめて選択し直します。
グループ内のインスタンスや複数シンボルの混在にも対応し、シンボルを含まない選択では同じアピアランスのオブジェクトを選択します。
[en]
Finds every instance of the same symbols as the selected symbol instances across the document and reselects them all.
Instances inside groups and mixed symbols are handled; when no symbol instance is selected, objects with the same appearance are selected instead.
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
    "Version": "1.1.4",
    "Name": "同じシンボルのインスタンスをすべて選択",
    "X-com.swwwitch-Script-Name": "FindAllSymbolInstances",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/FindAllSymbolInstances.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/FindAllSymbolInstances.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n140952ad5011",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/symbol/FindAllSymbolInstances.jsx"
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
        alert: {
            selectFailed: { ja: '同じシンボルのインスタンスを選択できませんでした。', en: 'Could not select instances of the same symbol.' }
        }
    };

    // =========================================
    // メイン処理 / Main
    // =========================================

    if (app.documents.length === 0) return;

    var activeDoc = app.activeDocument;
    if (activeDoc.selection.length === 0) return;

    /* 選択から SymbolItem を再帰抽出 / Collect SymbolItems from selection (recursive) */
    var selectedSymbolItems = collectSymbolItems(activeDoc.selection, []);

    /* シンボルが含まれない場合は Find Appearance を実行 / Fall back to Find Appearance when no SymbolItem is selected */
    if (selectedSymbolItems.length === 0) {
        app.executeMenuCommand('Find Appearance menu item');
        return;
    }

    /* シンボル定義ごとの代表インスタンスを抽出 / Pick one representative per symbol definition */
    var representativeInstances = pickOneInstancePerSymbol(selectedSymbolItems);

    /* 代表ごとに Find Symbol Instance を実行して結果を集約 / Run Find Symbol Instance per representative and collect results */
    var allMatchedInstances = collectInstancesOfSameSymbols(representativeInstances);

    /* 集約した全インスタンスをまとめて選択 / Re-select all collected instances */
    reselectItems(allMatchedInstances);

    if (allMatchedInstances.length === 0) {
        alert(getLabel(LABELS.alert.selectFailed));
    }

    // =========================================
    // ヘルパー: シンボルインスタンスの収集 / Helpers: Collect symbol instances
    // =========================================

    /**
     * アイテムの配列を再帰的に走査し、グループ内も含めて SymbolItem を集める
     * @param {PageItem[]} pageItems - 走査するアイテム（選択範囲やグループの pageItems）
     * @param {SymbolItem[]} foundSymbolItems - 見つかった SymbolItem の追加先
     * @returns {SymbolItem[]} foundSymbolItems と同じ配列
     */
    function collectSymbolItems(pageItems, foundSymbolItems) {
        for (var i = 0; i < pageItems.length; i++) {
            var pageItem = pageItems[i];
            if (!pageItem) continue;
            if (pageItem.typename === "SymbolItem") {
                foundSymbolItems.push(pageItem);
            } else if (pageItem.typename === "GroupItem") {
                collectSymbolItems(pageItem.pageItems, foundSymbolItems);
            }
        }
        return foundSymbolItems;
    }

    /**
     * シンボル定義ごとに、最初に出現したインスタンスを1つだけ代表として返す
     * @param {SymbolItem[]} symbolItems - 選択から集めた SymbolItem
     * @returns {SymbolItem[]} シンボル定義が重複しない代表インスタンス
     */
    function pickOneInstancePerSymbol(symbolItems) {
        var seenSymbolNames = {};
        var pickedInstances = [];
        for (var i = 0; i < symbolItems.length; i++) {
            /* シンボル名はドキュメント内で一意 / Symbol names are unique within a document */
            var symbolNameKey = "#" + symbolItems[i].symbol.name;
            if (seenSymbolNames[symbolNameKey]) continue;
            seenSymbolNames[symbolNameKey] = true;
            pickedInstances.push(symbolItems[i]);
        }
        return pickedInstances;
    }

    /**
     * 代表ごとに Find Symbol Instance を実行し、選択されたインスタンスを集約する
     * （代表のシンボル定義はすべて異なるため、結果は重複しない）
     * @param {SymbolItem[]} pickedInstances - シンボル定義ごとの代表インスタンス
     * @returns {SymbolItem[]} 同じシンボルのインスタンスすべて
     */
    function collectInstancesOfSameSymbols(pickedInstances) {
        var matchedInstances = [];
        for (var i = 0; i < pickedInstances.length; i++) {
            activeDoc.selection = null;
            pickedInstances[i].selected = true;
            app.executeMenuCommand('Find Symbol Instance menu item');

            var foundInstances = activeDoc.selection;
            for (var j = 0; j < foundInstances.length; j++) {
                matchedInstances.push(foundInstances[j]);
            }
        }
        return matchedInstances;
    }

    // =========================================
    // ヘルパー: 選択操作 / Helpers: Selection
    // =========================================

    /**
     * 選択を解除してから、渡されたアイテムをまとめて選択する（選択できないものは黙ってスキップ）
     * @param {PageItem[]} itemsToSelect - 選択するアイテム
     * @returns {void}
     */
    function reselectItems(itemsToSelect) {
        activeDoc.selection = null;
        for (var i = 0; i < itemsToSelect.length; i++) {
            try { itemsToSelect[i].selected = true; } catch (err) {}
        }
    }
})();
