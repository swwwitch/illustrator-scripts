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
Script-ID=com.swwwitch.illustrator.CollectGuides
Meta-Default-language=ja
Name=散在するガイドを1つのレイヤーに集約
Name[en]=Gather scattered guides into one layer
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.4.4
Release-Date=2025-08-16
Tags=guide,ガイド
X-com.swwwitch-Script-Name=CollectGuides
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/CollectGuides.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/CollectGuides.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/guide/CollectGuides.jsx
Description-BEGIN
[ja]
複数のレイヤーやサブレイヤーに散在するガイドを、1つのレイヤー（既定は「// guide」）へ集約します。
非表示・ロックされたレイヤーのガイドも一時解除して対象にし、処理後に元の状態へ戻します。
[en]
Collects guides scattered across layers and sublayers into a single layer ("// guide" by default).
Hidden and locked layers are unlocked temporarily so their guides are included, then restored afterwards.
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
    "Version": "1.4.4",
    "Name": "散在するガイドを1つのレイヤーに集約",
    "X-com.swwwitch-Script-Name": "CollectGuides",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/CollectGuides.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/CollectGuides.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/guide/CollectGuides.jsx"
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

    /* ガイドを集めるレイヤー名（プロジェクトごとに変更可） / Layer that receives the guides; change per project */
    var TARGET_GUIDE_LAYER_NAME = "// guide";

    /* 処理後のガイドの表示（"show" / "hide" / null = そのまま） / Guide visibility afterwards (null keeps it) */
    var RESTORE_GUIDES_VISIBILITY = null;

    /* 処理後のガイドのロック（"lock" / "unlock" / null = そのまま） / Guide lock afterwards (null keeps it) */
    var RESTORE_GUIDES_LOCK = null;

    /* true: 処理の前後で［表示］＞［プレビュー］を切り替えて再描画を抑える（2回呼んで元の表示に戻す）
       Toggle View > Preview before and after to suppress redraws; the second call restores the view */
    var USE_PREVIEW_TOGGLE_WRAPPER = true;

    // =========================================
    // メニューコマンド / Menu commands
    // =========================================

    /**
     * メニューコマンドを実行する（コマンド名が無い環境でも止めない）
     * @param {string} commandName - executeMenuCommand に渡すコマンド名
     * @returns {void}
     */
    function runMenuCommandSafely(commandName) {
        /* 存在しないコマンド名は例外になるので握る / Unknown command names throw */
        try {
            app.executeMenuCommand(commandName);
        } catch (e) {}
    }

    /**
     * 処理後のガイドの表示・ロックを、ユーザー設定に従って切り替える
     * @returns {void}
     */
    function restoreGuideSettings() {
        if (RESTORE_GUIDES_VISIBILITY === "show") runMenuCommandSafely("showGuides");
        else if (RESTORE_GUIDES_VISIBILITY === "hide") runMenuCommandSafely("hideGuides");

        if (RESTORE_GUIDES_LOCK === "lock") runMenuCommandSafely("lockGuides");
        else if (RESTORE_GUIDES_LOCK === "unlock") runMenuCommandSafely("unlockGuides");
    }

    // =========================================
    // ガイドの移動 / Moving guides
    // =========================================

    /**
     * レイヤー（サブレイヤーを含む）にガイドがあるかを返す。集約先のレイヤーは対象外
     * @param {Layer} sourceLayer - 調べるレイヤー
     * @returns {boolean} ガイドがあれば true
     */
    function layerHasGuides(sourceLayer) {
        if (!sourceLayer || sourceLayer.name === TARGET_GUIDE_LAYER_NAME) return false;
        for (var i = 0; i < sourceLayer.pageItems.length; i++) {
            if (sourceLayer.pageItems[i].guides === true) return true;
        }
        for (var j = 0; j < sourceLayer.layers.length; j++) {
            if (layerHasGuides(sourceLayer.layers[j])) return true;
        }
        return false;
    }

    /**
     * ガイドを集約先のレイヤーへ移す（ロック・非表示は一時的に外して元に戻す）
     * @param {PageItem} guideItem - 移すガイド
     * @param {Layer} guideLayer - 集約先のレイヤー
     * @returns {void}
     */
    function moveGuideItem(guideItem, guideLayer) {
        var itemWasLocked = guideItem.locked;
        var itemWasHidden = guideItem.hidden;

        /* 移動のため一時的に解除 / Temporarily unlock and show the item to allow moving */
        if (itemWasLocked) guideItem.locked = false;
        if (itemWasHidden) guideItem.hidden = false;

        guideItem.move(guideLayer, ElementPlacement.PLACEATBEGINNING);

        guideItem.locked = itemWasLocked;
        guideItem.hidden = itemWasHidden;
    }

    /**
     * レイヤーとサブレイヤーを再帰的に走査し、ガイドを集約先のレイヤーへ移す
     * @param {Layer} sourceLayer - 走査するレイヤー
     * @param {Layer} guideLayer - 集約先のレイヤー
     * @returns {void}
     */
    function moveGuidesInLayer(sourceLayer, guideLayer) {
        if (sourceLayer.name === TARGET_GUIDE_LAYER_NAME) return;

        var layerWasLocked = sourceLayer.locked;
        var layerWasVisible = sourceLayer.visible;

        /* 一時的にロック解除＆表示 / Temporarily unlock and show the layer */
        if (layerWasLocked) sourceLayer.locked = false;
        if (!layerWasVisible) sourceLayer.visible = true;

        /* 移すと添字がずれるので末尾から / Walk backwards; moving shifts later indexes */
        for (var i = sourceLayer.pageItems.length - 1; i >= 0; i--) {
            var pageItem = sourceLayer.pageItems[i];
            if (pageItem.guides === true) moveGuideItem(pageItem, guideLayer);
        }

        for (var j = 0; j < sourceLayer.layers.length; j++) {
            moveGuidesInLayer(sourceLayer.layers[j], guideLayer);
        }

        sourceLayer.locked = layerWasLocked;
        sourceLayer.visible = layerWasVisible;
    }

    /**
     * 集約先のレイヤーを返す（無ければ作る）
     * @param {Document} doc - 対象ドキュメント
     * @returns {Layer} 集約先のレイヤー
     */
    function getOrCreateGuideLayer(doc) {
        /* getByName は見つからないと例外 / getByName throws when the layer is missing */
        try {
            return doc.layers.getByName(TARGET_GUIDE_LAYER_NAME);
        } catch (e) {
            var guideLayer = doc.layers.add();
            guideLayer.name = TARGET_GUIDE_LAYER_NAME;
            return guideLayer;
        }
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * レイヤーに散在するガイドを、1つのレイヤーへ集める
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) return;
        var doc = app.activeDocument;

        /* ガイドを一時的に表示＆ロック解除（非表示・ロック中でも移動できるように） / Make guides visible and unlocked */
        runMenuCommandSafely("showGuides");
        runMenuCommandSafely("unlockGuides");

        if (USE_PREVIEW_TOGGLE_WRAPPER) runMenuCommandSafely("preview");

        var guideLayer = getOrCreateGuideLayer(doc);

        /* ガイドを含むトップレベルのレイヤーだけ処理 / Only process top-level layers that contain guides */
        for (var i = 0; i < doc.layers.length; i++) {
            if (layerHasGuides(doc.layers[i])) moveGuidesInLayer(doc.layers[i], guideLayer);
        }

        restoreGuideSettings();

        /* 2回目の切り替えで元の表示に戻す / The second toggle restores the view */
        if (USE_PREVIEW_TOGGLE_WRAPPER) runMenuCommandSafely("preview");

        app.redraw();
    }

    main();

})();
