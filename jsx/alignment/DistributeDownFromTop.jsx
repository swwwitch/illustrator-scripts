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
Script-ID=com.swwwitch.illustrator.DistributeDownFromTop
Meta-Default-language=ja
Name=上を固定して行送りと配置を下方向に調整
Name[en]=Adjust leading and placement downward from the top
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.3.3
Tags=alignment,整列
X-com.swwwitch-Script-Name=DistributeDownFromTop
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/DistributeDownFromTop.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/DistributeDownFromTop.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/DistributeDownFromTop.jsx
Description-BEGIN
[ja]
選択内容に応じて、行送り（leading）と配置を調整します。
最も上のオブジェクトを固定し、以降を下方向へ広げます。
[en]
Adjusts the leading and the placement according to what is selected.
The topmost object stays fixed and the rest spread downwards.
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
    "Version": "1.3.3",
    "Name": "上を固定して行送りと配置を下方向に調整",
    "X-com.swwwitch-Script-Name": "DistributeDownFromTop",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/DistributeDownFromTop.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/DistributeDownFromTop.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/DistributeDownFromTop.jsx"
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
    /* 「Y座標がほぼ同じ（横並び）」とみなす上端Yの許容差（pt）/ tolerance for treating tops as one row */
    var SAME_Y_TOLERANCE_PT = 2.0;

    /* 行送りがこの差以内なら「すでに統一済み」とみなし、再実行で行送りを増やす（pt）
       once leadings are this close, a re-run increases them instead of unifying */
    var LEADING_UNIFORM_TOLERANCE_PT = 0.01;

    // =========================================
    // 単位 / Units
    // =========================================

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

    // =========================================
    // 判定 / Checks
    // =========================================

    /**
     * 選択がすべて TextFrame かどうかを返す
     * @param {PageItem[]} targetItems - 判定するオブジェクト
     * @returns {boolean} すべて TextFrame なら true
     */
    function areAllTextFrames(targetItems) {
        for (var i = 0; i < targetItems.length; i++) {
            if (targetItems[i].typename !== "TextFrame") return false;
        }
        return true;
    }

    /**
     * 上端Y（geometricBounds[1]）の最大差が許容内なら「横並び（同じ行）」とみなす
     * position はベースライン基準でズレるため geometricBounds を使う。
     * @param {PageItem[]} targetItems - 判定するオブジェクト
     * @param {number} tolerancePt - 同じ行とみなす許容差（pt）
     * @returns {boolean} 横並びとみなせるなら true
     */
    function areTopEdgesAligned(targetItems, tolerancePt) {
        var maxTopY = targetItems[0].geometricBounds[1];
        var minTopY = maxTopY;
        for (var i = 1; i < targetItems.length; i++) {
            var topY = targetItems[i].geometricBounds[1];
            if (topY > maxTopY) maxTopY = topY;
            if (topY < minTopY) minTopY = topY;
        }
        return (maxTopY - minTopY) <= tolerancePt;
    }

    /**
     * 全テキストの行送りが許容内で揃っているか（揃っていれば再実行とみなす）
     * @param {TextFrame[]} textFrames - 判定するテキストフレーム
     * @param {number} tolerancePt - 揃っているとみなす許容差（pt）
     * @returns {boolean} 揃っていれば true
     */
    function areLeadingsUniform(textFrames, tolerancePt) {
        var maxLeading = textFrames[0].textRange.characterAttributes.leading;
        var minLeading = maxLeading;
        for (var i = 1; i < textFrames.length; i++) {
            var leading = textFrames[i].textRange.characterAttributes.leading;
            if (leading > maxLeading) maxLeading = leading;
            if (leading < minLeading) minLeading = leading;
        }
        return (maxLeading - minLeading) <= tolerancePt;
    }

    // =========================================
    // 行送り / Leading
    // =========================================

    /**
     * 全テキストの行送りを deltaPt 分だけずらす（位置は動かさない）／自動行送り量（％）で適用
     * @param {TextFrame[]} textFrames - 対象のテキストフレーム
     * @param {number} deltaPt - 行送りの増減量（pt。負値で詰まる）
     * @returns {void}
     */
    function shiftLeadingBy(textFrames, deltaPt) {
        for (var i = 0; i < textFrames.length; i++) {
            applyLeadingAsAutoLeading(textFrames[i], function (currentLeadingPt) {
                return currentLeadingPt + deltaPt;
            });
        }
    }

    /**
     * 各テキストの行送りを平均値に統一する（位置は動かさない）／自動行送り量（％）で適用
     * @param {TextFrame[]} textFrames - 対象のテキストフレーム
     * @returns {void}
     */
    function unifyLeadingToAverage(textFrames) {
        var totalLeading = 0;
        for (var i = 0; i < textFrames.length; i++) {
            /* 自動行送りのときは算出値が返る / Auto leading returns the computed value */
            totalLeading += textFrames[i].textRange.characterAttributes.leading;
        }
        var averageLeading = totalLeading / textFrames.length;
        for (var j = 0; j < textFrames.length; j++) {
            applyLeadingAsAutoLeading(textFrames[j], function () {
                return averageLeading;
            });
        }
    }

    /**
     * 目標行送り（pt）を自動行送り量（％）に逆算して各段落へ設定する（手動行送りは使わない）
     * 各段落の先頭文字のフォントサイズを基準に「目標行送り ÷ サイズ × 100」で autoLeadingAmount を求め、
     * autoLeading=true・基準を TOPTOTOP に固定する。
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @param {function} resolveTargetLeadingPt - 現在の行送り(pt)を受け取り目標行送り(pt)を返す関数
     * @returns {void}
     */
    function applyLeadingAsAutoLeading(textFrame, resolveTargetLeadingPt) {
        var paragraphs = textFrame.textRange.paragraphs;
        for (var i = 0; i < paragraphs.length; i++) {
            var paragraph = paragraphs[i];
            if (paragraph.characters.length === 0) continue;

            var charAttributes = paragraph.characters[0].characterAttributes;
            var fontSizePt = charAttributes.size;
            var currentLeadingPt = charAttributes.leading; /* 自動行送りのときは算出値が返る / computed value under auto leading */
            if (isNaN(fontSizePt) || fontSizePt <= 0 || isNaN(currentLeadingPt)) continue;

            var targetLeadingPt = resolveTargetLeadingPt(currentLeadingPt);
            if (isNaN(targetLeadingPt) || targetLeadingPt <= 0) continue;

            paragraph.paragraphAttributes.autoLeadingAmount = (targetLeadingPt / fontSizePt) * 100;
            paragraph.characterAttributes.autoLeading = true;
        }
        /* leadingType は環境によって TextRange 側に無いことがあるため握る / not exposed on every build */
        try {
            textFrame.textRange.leadingType = AutoLeadingType.TOPTOTOP;
        } catch (e) {}
    }

    // =========================================
    // 選択と並べ替え / Selection and sorting
    // =========================================

    /**
     * 上端Yの降順（上から下）に並べ替えた新しい配列を返す
     * @param {PageItem[]} targetObjects - 並べ替える対象のオブジェクト
     * @returns {PageItem[]} 上から下の順に並べ替えた新しい配列
     */
    function sortTopToBottom(targetObjects) {
        var sortedObjects = [];
        for (var i = 0; i < targetObjects.length; i++) sortedObjects.push(targetObjects[i]);
        sortedObjects.sort(function (itemA, itemB) {
            return itemB.position[1] - itemA.position[1];
        });
        return sortedObjects;
    }

    /**
     * 選択中の TextRange を含む単一の TextFrame を選択し直す
     * @param {Document} doc - 対象のドキュメント
     * @returns {void}
     */
    function selectSingleTextFrameFromTextRange(doc) {
        if (doc.selection.constructor.name !== "TextRange") return;

        var textFramesInStory = doc.selection.story.textFrames;
        if (textFramesInStory.length !== 1) return;

        app.executeMenuCommand("deselectall");  /* 現在の選択を解除 / clear the caret selection */
        doc.selection = [textFramesInStory[0]]; /* 該当の TextFrame を選択 / select that frame */
        app.selectTool("Adobe Select Tool");    /* 選択ツールに戻す / back to the selection tool */
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * 選択内容に応じて、行送りの調整または縦方向の等間隔配置を行う
     * @returns {void}
     */
    function main() {
        if (app.documents.length < 1) return;
        var doc = app.activeDocument;

        /* テキスト範囲（カーソル）を選択しているときは、その story の単一 TextFrame を選択し直す / Reselect the single frame of a caret selection */
        selectSingleTextFrameFromTextRange(doc);

        var selectedObjects = doc.selection;
        if (selectedObjects.length < 1) return;

        /* 「サイズ／行送り」キー増加（text/sizeIncrement）を表示単位（text/units）込みで pt 換算 / Size/Leading increment in points */
        var leadingStepPt = unitToPt(app.preferences.getRealPreference("text/sizeIncrement"), getUnitInfo("text/units"));

        /* テキストを1つだけ選択 → 行送りを「サイズ／行送り」分増やす / One text frame: increase its leading by the increment */
        if (selectedObjects.length === 1 && selectedObjects[0].typename === "TextFrame") {
            shiftLeadingBy([selectedObjects[0]], leadingStepPt);
            return;
        }

        if (selectedObjects.length < 2) return;

        /* 全てテキストで、上端Yがほぼ同じ（横並び）→ 位置は動かさず行送りを調整 / Text frames side by side: adjust leading, keep positions */
        if (areAllTextFrames(selectedObjects) && areTopEdgesAligned(selectedObjects, SAME_Y_TOLERANCE_PT)) {
            if (areLeadingsUniform(selectedObjects, LEADING_UNIFORM_TOLERANCE_PT)) {
                /* 再実行 → 「複数行の1テキスト」のように全体の行送りを増やす / Re-run: increase every leading */
                shiftLeadingBy(selectedObjects, leadingStepPt);
            } else {
                /* 初回 → 行送りを平均値に統一 / First run: unify to the average leading */
                unifyLeadingToAverage(selectedObjects);
            }
            return;
        }

        /* それ以外（縦積み）→ 最上部を固定し、以降を leadingStepPt ずつ下へ等間隔配置 / Stacked: keep the top one, move the rest down step by step */
        var objectsTopToBottom = sortTopToBottom(selectedObjects);
        for (var i = 1; i < objectsTopToBottom.length; i++) {
            objectsTopToBottom[i].translate(0, -i * leadingStepPt);
        }
    }

    main();

})();
