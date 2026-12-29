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
Script-ID=com.swwwitch.illustrator.ExpandPattern
Meta-Default-language=ja
Name=パターンの塗りを通常のパスに展開
Name[en]=Expand pattern fills into regular paths
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.0.3
Release-Date=2026-10-04
Tags=effect,効果
X-com.swwwitch-Script-Name=ExpandPattern
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ExpandPattern.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ExpandPattern.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fx/ExpandPattern.jsx
Description-BEGIN
[ja]
選択オブジェクトをグループ化し、3D 回転（クラシック・前面 0/0/0）と［合流］の効果を掛けてからアピアランスを分割し、パターンなどの塗りを通常のパスに展開します。
[en]
Groups the selected objects, applies 3D Rotate (Classic, Front 0/0/0) and Pathfinder Merge effects, then expands the appearance to turn pattern fills into regular paths.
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
    "Version": "1.0.3",
    "Name": "パターンの塗りを通常のパスに展開",
    "X-com.swwwitch-Script-Name": "ExpandPattern",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ExpandPattern.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ExpandPattern.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fx/ExpandPattern.jsx"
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

    var LABELS = {
        alert: {
            noDocument: { ja: "ドキュメントを開いてください。", en: "Please open a document." },
            noSelection: { ja: "展開するオブジェクトを選択してください。", en: "Please select the objects to expand." }
        },
        fallbackName: {
            expandGroup: { ja: "パターンの分割", en: "Expanded Pattern" }
        }
    };

    // =========================================
    // 効果の XML / Effect XML
    // =========================================

    /**
     * パスファインダー［合流］効果の LiveEffect XML を返す。
     * メニューコマンドや isPre="1" では「内容」の上に入るため、isPre を付けずに「内容」の下へ積む。
     * パラメーターは mark1bean/live-effect-functions-for-illustrator の LE_PathFinder の既定値に準拠。
     * @returns {string} applyEffect() に渡すXML
     */
    function buildMergeEffectXML() {
        var mergeParams = [
            "I Command 8",              /* 8 = 合流 / Merge */
            "B ConvertCustom 1",
            "R Precision 10",           /* 精度（マイクロメートル） / precision (micrometers) */
            "B RemovePoints 1"          /* 余分なポイントを削除 / remove redundant points */
        ].join(" ");
        return '<LiveEffect name="Adobe Pathfinder"><Dict data="' + mergeParams + ' "/></LiveEffect>';
    }

    /**
     * 3D効果（クラシック）回転を「前面」（回転 X/Y/Z すべて 0°）で適用する LiveEffect XML を返す。
     * パラメーターは mark1bean/live-effect-functions-for-illustrator の LE_3DEffect の既定値に準拠。
     * @returns {string} applyEffect() に渡すXML
     */
    function build3DFrontEffectXML() {
        /* 回転 0/0/0 なので回転行列は単位行列 / Rotation 0/0/0, so the matrix is the identity */
        var rotationMatrix = [
            "R mat_00 1", "R mat_01 0", "R mat_02 0", "R mat_03 0",
            "R mat_10 0", "R mat_11 1", "R mat_12 0", "R mat_13 0",
            "R mat_20 0", "R mat_21 0", "R mat_22 1", "R mat_23 0",
            "R mat_30 0", "R mat_31 0", "R mat_32 0", "R mat_33 1"
        ].join(" ");
        var effectParams = [
            rotationMatrix,
            "I effectStyle 2",          /* 2 = 回転 / Rotate */
            "R rotX 0", "R rotY 0", "R rotZ 0",
            "R cameraPerspective 0",
            "R extrudeDepth 100",
            "R surfaceAmbient 70",
            "I shadeMode 2",
            "I surfaceStyle 1",         /* 1 = 陰影なし / No shading */
            "R surfaceMatte 40",
            "R surfaceGloss 10",
            "R blendSteps 25",
            "B preserveSpots 0",
            "B extrudeCap 1",
            "R revolveAngle 360",
            "R revolveOffset 0",
            "B revolveCap 1",
            "I revolveAxisMode 0",
            "R bevelHeight 4",
            "B bevelExtentIn 1",
            "B shadeMaps 0",
            "B showHiddenSurfaces 0",
            "B invisibleGeo 0",
            "I numArtMaps 0",
            "I 3Dversion 2",
            "B paramsDictionaryInitialized 1",
            "I numLights 1"
        ].join(" ");
        var lightParams = "R lightIntensity 1 R lightDirX -0.99 R lightDirY 0 R lightDirZ -1 R lightPosX 0 R lightPosY 0 R lightPosZ -1";
        return [
            '<LiveEffect name="Adobe 3D Effect"><Dict data="', effectParams, ' ">',
            '<Entry name="shadeColor" valueType="F"><Fill color="5 0 0 0"/></Entry>',
            '<Entry name="light0" valueType="D"><Dict data="', lightParams, ' " /></Entry>',
            '</Dict></LiveEffect>'
        ].join("");
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * 選択をグループ化し、3D 回転と［合流］を掛けてアピアランスを分割する
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) {
            alert(getLabel("alert.noDocument"));
            return;
        }
        var targetDoc = app.activeDocument;
        if (targetDoc.selection.length === 0) {
            alert(getLabel("alert.noSelection"));
            return;
        }

        app.executeMenuCommand("group"); /* 選択オブジェクトをグループ化 / Group the selection */
        var expandGroup = targetDoc.selection[0];
        expandGroup.name = getLabel("fallbackName.expandGroup");

        /* applyEffect() は後から掛けた効果ほどパネルの下に並ぶので、上に置く 3D を先に掛ける
           Effects applied later sit lower in the Appearance panel, so apply 3D first to keep it on top */
        expandGroup.applyEffect(build3DFrontEffectXML());
        expandGroup.applyEffect(buildMergeEffectXML());

        /* 効果の適用を確定させてから分割する（redraw しないと分割が効かない）
           Commit the effects before expanding; without redraw the expand has no effect */
        targetDoc.selection = [expandGroup];
        app.redraw();
        app.executeMenuCommand("expandStyle"); /* アピアランスを分割 / Expand Appearance */
    }

    main();

})();
