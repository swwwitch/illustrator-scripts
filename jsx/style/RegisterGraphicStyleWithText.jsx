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
Script-ID=com.swwwitch.illustrator.RegisterGraphicStyleWithText
Meta-Default-language=ja
Name=テキストの文字列でグラフィックスタイルを登録
Name[en]=Register the appearance as a graphic style
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.1.4
Tags=style,スタイル
X-com.swwwitch-Script-Name=RegisterGraphicStyleWithText
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RegisterGraphicStyleWithText.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/RegisterGraphicStyleWithText.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/style/RegisterGraphicStyleWithText.jsx
Description-BEGIN
[ja]
オブジェクトとテキストを同時に選択して実行すると、オブジェクトの見た目をグラフィックスタイルとして登録し、テキストの文字列をそのスタイル名にします。
テキスト＋オブジェクトのグループ選択や、複数グループの一括処理にも対応します。
[en]
Registers the appearance of the selected object as a graphic style, using the selected text's content as the style name.
A group containing one text frame plus one object, and several such groups at once, are handled as well.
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
    "Name": "テキストの文字列でグラフィックスタイルを登録",
    "X-com.swwwitch-Script-Name": "RegisterGraphicStyleWithText",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RegisterGraphicStyleWithText.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/RegisterGraphicStyleWithText.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/style/RegisterGraphicStyleWithText.jsx"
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
    // 選択の仕分け / Selection parsing
    // =========================================

    /**
     * 前後の空白を除去する（ES3 には String.trim が無い）
     * @param {string} value - 対象の文字列
     * @returns {string} 前後の空白を除いた文字列
     */
    function trimText(value) {
        return String(value).replace(/^\s+/, '').replace(/\s+$/, '');
    }

    /**
     * 選択からテキストとスタイル対象オブジェクトの組を取り出す
     * 対応: (a) テキスト1点＋オブジェクト1点 / (b) グループ1点（中身がテキスト＋オブジェクト）
     * @param {PageItem[]} selectedItems - 選択中のオブジェクト
     * @returns {{text: TextFrame, target: PageItem}|null} 見つかった組（なければ null）
     */
    function resolveTextAndStyleTarget(selectedItems) {
        /* グループ1点なら、その中身を仕分け対象にする / If a single group is selected, look inside it */
        var candidates = selectedItems;
        if (selectedItems.length === 1 && selectedItems[0].typename === 'GroupItem') {
            candidates = selectedItems[0].pageItems;
        }

        if (candidates.length !== 2) {
            return null;
        }

        /* テキストとスタイル対象オブジェクトに仕分け / Sort into text and style-target */
        var textItem = null;
        var styleTarget = null;
        for (var i = 0; i < candidates.length; i++) {
            if (candidates[i].typename === 'TextFrame') {
                textItem = candidates[i];
            } else {
                styleTarget = candidates[i];
            }
        }
        if (!textItem || !styleTarget) {
            return null;
        }
        return { text: textItem, target: styleTarget };
    }

    /**
     * すべてがグループかどうかを判定する
     * @param {PageItem[]} selectedItems - 選択中のオブジェクト
     * @returns {boolean} 1点以上あり、すべて GroupItem なら true
     */
    function isAllGroups(selectedItems) {
        if (selectedItems.length === 0) {
            return false;
        }
        for (var i = 0; i < selectedItems.length; i++) {
            if (selectedItems[i].typename !== 'GroupItem') {
                return false;
            }
        }
        return true;
    }

    /**
     * 選択から登録ジョブ（テキスト＋スタイル対象オブジェクトの組）を集める
     * 対応: (a) テキスト1点＋オブジェクト1点 / (b) グループ1点 / (c) 複数グループ（グループごと）
     * @param {PageItem[]} selectedItems - 選択中のオブジェクト
     * @returns {Array<{text: TextFrame, target: PageItem}>} 登録ジョブの配列
     */
    function collectStyleJobs(selectedItems) {
        var jobs = [];
        if (selectedItems.length >= 2 && isAllGroups(selectedItems)) {
            /* 複数グループはグループごとに仕分け / Process each group separately */
            for (var i = 0; i < selectedItems.length; i++) {
                var groupJob = resolveTextAndStyleTarget([selectedItems[i]]);
                if (groupJob) {
                    jobs.push(groupJob);
                }
            }
        } else {
            var selectionJob = resolveTextAndStyleTarget(selectedItems);
            if (selectionJob) {
                jobs.push(selectionJob);
            }
        }
        return jobs;
    }

    // 一時アクション（再利用パーツ） / Temporary action (reusable)

    /**
     * 文字列を UTF-8 のバイト列の16進にする（アクション定義の /name・/localizedName 用）
     * @param {string} sourceText - 変換する文字列
     * @returns {string} 16進の文字列（2文字で1バイト）
     */
    function toActionHex(sourceText) {
        var utf8Text = unescape(encodeURIComponent(String(sourceText)));
        var hexText = "";
        for (var i = 0; i < utf8Text.length; i++) {
            var hexByte = utf8Text.charCodeAt(i).toString(16);
            hexText += (hexByte.length < 2 ? "0" : "") + hexByte;
        }
        return hexText;
    }

    /**
     * アクション定義の「/name [ バイト数 16進 ]」の3行を返す
     * @param {string} indent - 行頭の字下げ（"\t" など）
     * @param {string} nameText - 名前
     * @param {string} [fieldName] - 項目名（既定は "name"。"localizedName" など）
     * @returns {string[]} 3行ぶんの配列
     */
    function buildActionNameLines(indent, nameText, fieldName) {
        var nameHex = toActionHex(nameText);
        return [
            indent + "/" + (fieldName || "name") + " [ " + (nameHex.length / 2),
            indent + "\t" + nameHex,
            indent + "]"
        ];
    }

    /**
     * アクション定義を一時ファイルに書き出してセットを読み込む。読み込んだら一時ファイルは消す
     * （読み込んだ時点で解釈済みなので、以降の失敗でファイルが残らない）
     * @param {string} actionSource - アクション定義のテキスト
     * @param {string} setName - アクションセット名
     * @returns {boolean} 読み込めたら true
     */
    function loadTemporaryActionSet(actionSource, setName) {
        var actionFile = new File(Folder.temp + "/" + setName + "_" + new Date().getTime() + ".aia");
        try {
            actionFile.encoding = "UTF-8";
            if (!actionFile.open("w")) throw new Error("cannot open " + actionFile.fsName);
            actionFile.write(actionSource);
            actionFile.close();
            /* 前回の失敗で同じ名前のセットが残っていれば外す / Remove a same-name set left by an earlier failure */
            unloadTemporaryActionSet(setName);
            app.loadAction(actionFile);
            return true;
        } catch (e) {
            $.writeln("loadTemporaryActionSet: " + e);
            return false;
        } finally {
            try { actionFile.close(); } catch (closeError) { /* 閉じ済み / already closed */ }
            try { actionFile.remove(); } catch (removeError) { /* 消せなくても続ける / keep going */ }
        }
    }

    /**
     * 一時アクションのセットを解除する（読み込まれていなくてもエラーにしない）
     * @param {string} setName - アクションセット名
     * @returns {void}
     */
    function unloadTemporaryActionSet(setName) {
        try {
            app.unloadAction(setName, "");
        } catch (e) {
            /* 読み込まれていない / not loaded */
        }
    }

    /**
     * アクション定義を読み込んで1回実行し、解除する。途中で失敗しても解除は必ず試みる
     * @param {string} actionSource - アクション定義のテキスト
     * @param {string} setName - アクションセット名
     * @param {string} actionName - 実行するアクション名
     * @returns {boolean} 実行できたら true
     */
    function runTemporaryAction(actionSource, setName, actionName) {
        if (!loadTemporaryActionSet(actionSource, setName)) return false;
        try {
            app.doScript(actionName, setName);
            return true;
        } catch (e) {
            $.writeln("runTemporaryAction: " + e);
            return false;
        } finally {
            unloadTemporaryActionSet(setName);
        }
    }

    // 一時アクション（再利用パーツ）ここまで / End of the reusable temporary action

    // =========================================
    // グラフィックスタイル関連 / Graphic Style Helpers
    // =========================================

    /* 「新規グラフィックスタイル」を名前なしで実行する一時アクションのセット名・アクション名
       Set and action names of the temporary action that runs New Graphic Style without a name */
    var GRAPHIC_STYLE_ACTION_SET = 'GraphicStyle';
    var GRAPHIC_STYLE_ACTION_NAME = 'AddNewWithoutName';

    /**
     * 「新規グラフィックスタイル」を名前なしで実行するアクション定義を返す
     * @returns {string} アクション定義のテキスト
     */
    function buildForceNewGraphicStyleAction() {
        return '/version 3 /name [ 12 477261706869635374796c65 ] /isOpen 1 /actionCount 1 /action-1 { /name [ 17 4164644e6577576974686f75744e616d65 ] /keyIndex 0 /colorIndex 0 /isOpen 1 /eventCount 1 /event-1 { /useRulersIn1stQuadrant 0 /internalName (ai_plugin_styles) /localizedName [ 30 e382b0e383a9e38395e382a3e38383e382afe382b9e382bfe382a4e383ab ] /isOpen 1 /isOn 1 /hasDialog 1 /showDialog 0 /parameterCount 1 /parameter-1 { /key 1835363957 /showInPalette 4294967295 /type (enumerated) /name [ 36 e696b0e8a68fe382b0e383a9e38395e382a3e38383e382afe382b9e382bfe382 a4e383ab ] /value 1 } } }';
    }

    /**
     * 1ジョブ分のスタイルを登録する（アクションはあらかじめロード済みであること）
     * @param {Document} activeDoc - 対象ドキュメント
     * @param {GraphicStyles} graphicStyles - ドキュメントのグラフィックスタイル
     * @param {{text: TextFrame, target: PageItem}} job - 登録ジョブ
     * @returns {void}
     */
    function registerGraphicStyleFromJob(activeDoc, graphicStyles, job) {
        /* テキストからスタイル名を取得（空なら何もしない） / Get the style name from the text; skip when empty */
        var styleName = trimText(job.text.contents);
        if (styleName === '') {
            return;
        }

        /* 既存の同名スタイルを削除（getByName は見つからないと例外） / Remove the existing style; getByName throws when missing */
        try {
            graphicStyles.getByName(styleName).remove();
        } catch (e) { }

        /* スタイル対象オブジェクトだけを選択（テキストの見た目を含めない） / Select only the target so the text is not included */
        activeDoc.selection = [job.target];

        /* スタイルが追加された場合のみ、末尾を改名 / Rename the last style only when one was added */
        var beforeCount = graphicStyles.length;
        app.doScript(GRAPHIC_STYLE_ACTION_NAME, GRAPHIC_STYLE_ACTION_SET, false);
        if (graphicStyles.length > beforeCount) {
            graphicStyles[graphicStyles.length - 1].name = styleName;
        }
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * 選択から登録ジョブを集め、テキストの文字列を名前にしてグラフィックスタイルを登録する
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) {
            return;
        }

        var activeDoc = app.activeDocument;
        var graphicStyles = activeDoc.graphicStyles;
        var selectedItems = activeDoc.selection;
        /* 文字ツールで文字を選択しているときは TextRange が返り、length は文字数になる / With characters selected by the Type tool, selection is a TextRange whose length is the character count */
        if (selectedItems.typename === "TextRange") {
            return;
        }

        var jobs = collectStyleJobs(selectedItems);
        if (jobs.length === 0) {
            return;
        }

        /* アクションをロード → ジョブごとに実行 → アンロード / Load, run per job, then unload */
        if (!loadTemporaryActionSet(buildForceNewGraphicStyleAction(), GRAPHIC_STYLE_ACTION_SET)) {
            return;
        }
        try {
            for (var i = 0; i < jobs.length; i++) {
                registerGraphicStyleFromJob(activeDoc, graphicStyles, jobs[i]);
            }
        } finally {
            unloadTemporaryActionSet(GRAPHIC_STYLE_ACTION_SET);
        }

        /* 元の選択に戻す / Restore the original selection */
        activeDoc.selection = selectedItems;
    }

    main();

})();
