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
Script-ID=com.swwwitch.illustrator.ReleaseGuidesAsPaths
Meta-Default-language=ja
Name=「_guide」レイヤーのガイドをパスに戻して移動
Name[en]=Release guides on the _guide layer as paths
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.0.4
Release-Date=2025-07-16
Tags=guide,ガイド
X-com.swwwitch-Script-Name=ReleaseGuidesAsPaths
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ReleaseGuidesAsPaths.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ReleaseGuidesAsPaths.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/guide/ReleaseGuidesAsPaths.jsx
Description-BEGIN
[ja]
「_guide」レイヤー内のガイドを通常のパス（塗りなし、線K100・1pt）に戻し、「ReleasedGuides」レイヤーへ移動します。
移動後、「_guide」レイヤーは再ロックします。
[en]
Turns the guides on the "_guide" layer back into regular paths (no fill, 1pt K100 stroke) and moves them to a "ReleasedGuides" layer.
The "_guide" layer is locked again afterwards.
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
    "Version": "1.0.4",
    "Name": "「_guide」レイヤーのガイドをパスに戻して移動",
    "X-com.swwwitch-Script-Name": "ReleaseGuidesAsPaths",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ReleaseGuidesAsPaths.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ReleaseGuidesAsPaths.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/guide/ReleaseGuidesAsPaths.jsx"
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

// =========================================
// ラベル定義 / Labels
// =========================================
var LABELS = {
    alert: {
        noDocument: { ja: "ドキュメントが開かれていません。", en: "No document is open." },
        noGuideLayer: { ja: "「_guide」レイヤーが見つかりません。", en: "No \"_guide\" layer found." }
    }
};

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

(function () {
    if (!IS_TARGET_APP) return;

    var GUIDE_LAYER_NAME           = "_guide";         /* ガイドを収めたレイヤー / layer holding the guides */
    var RELEASED_LAYER_NAME        = "ReleasedGuides"; /* 解除したガイドの移動先 / destination for released guides */
    var LEGACY_RELEASED_LAYER_NAME = "UnlockedGuides"; /* 以前の移動先（既存ドキュメント用） / former destination kept for existing documents */

    /**
     * 最上位レイヤーから名前が一致する最初のレイヤーを探す
     * @param {Document} targetDoc - 検索するドキュメント
     * @param {string} layerName - 探すレイヤー名
     * @returns {Layer|null} 見つかったレイヤー。なければ null
     */
    function findTopLevelLayer(targetDoc, layerName) {
        for (var i = 0; i < targetDoc.layers.length; i++) {
            if (targetDoc.layers[i].name == layerName) {
                return targetDoc.layers[i];
            }
        }
        return null;
    }

    /**
     * 移動先レイヤー（なければ以前の名前のレイヤー）を取得してロックを解除する。どちらもなければ作成する
     * @param {Document} targetDoc - 対象のドキュメント
     * @returns {Layer} 移動先レイヤー
     */
    function prepareReleasedLayer(targetDoc) {
        var releasedLayer = findTopLevelLayer(targetDoc, RELEASED_LAYER_NAME) || findTopLevelLayer(targetDoc, LEGACY_RELEASED_LAYER_NAME);
        if (releasedLayer) {
            releasedLayer.locked = false; /* ロックを解除 / Unlock the layer */
            return releasedLayer;
        }
        releasedLayer = targetDoc.layers.add();
        releasedLayer.name = RELEASED_LAYER_NAME;
        return releasedLayer;
    }

    /**
     * ガイドを通常のパスに戻し、塗りなし・線1ptにして移動先レイヤーへ移す
     * @param {PageItem} guideItem - 「_guide」レイヤー内のアイテム
     * @param {GrayColor} k100Color - 線に設定するK100のカラー
     * @param {Layer} releasedLayer - 移動先レイヤー
     * @returns {void}
     */
    function releaseGuideItem(guideItem, k100Color, releasedLayer) {
        if (guideItem.guides) {
            guideItem.guides = false; /* ガイドを解除 / Remove guide flag */
        }
        /* 外観設定：塗りなし、線はK100、1pt / Set appearance: no fill, stroke K100, 1pt */
        guideItem.filled = false;
        guideItem.stroked = true;
        guideItem.strokeColor = k100Color;
        guideItem.strokeWidth = 1;
        guideItem.move(releasedLayer, ElementPlacement.PLACEATBEGINNING);
    }

    /**
     * 「_guide」レイヤーのガイドを解除して「ReleasedGuides」レイヤーへ移し、「_guide」レイヤーを再ロックする
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) {
            alert(getLabel(LABELS.alert.noDocument));
            return;
        }

        var activeDoc = app.activeDocument;
        var guideLayer = findTopLevelLayer(activeDoc, GUIDE_LAYER_NAME);
        if (!guideLayer) {
            alert(getLabel(LABELS.alert.noGuideLayer));
            return;
        }

        guideLayer.locked = false; /* ロックを解除 / Unlock the layer */
        var releasedLayer = prepareReleasedLayer(activeDoc);

        /* 取得したカラーの書き換えは反映されないため、作ってから代入する / Build the color first; editing the getter's copy has no effect */
        var k100Color = new GrayColor();
        k100Color.gray = 100;

        var guideLayerItems = guideLayer.pageItems;
        for (var i = guideLayerItems.length - 1; i >= 0; i--) {
            releaseGuideItem(guideLayerItems[i], k100Color, releasedLayer);
        }

        guideLayer.locked = true; /* 再ロック / Relock the layer */
    }

    main();

})();
