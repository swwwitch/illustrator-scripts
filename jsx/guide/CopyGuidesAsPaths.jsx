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
Script-ID=com.swwwitch.illustrator.CopyGuidesAsPaths
Meta-Default-language=ja
Name=ガイドを線付きのパスに変換してコピー
Name[en]=Copy guides as stroked paths
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.0.3
Release-Date=2026-09-07
Tags=guide,ガイド
X-com.swwwitch-Script-Name=CopyGuidesAsPaths
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/CopyGuidesAsPaths.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/CopyGuidesAsPaths.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/guide/CopyGuidesAsPaths.jsx
Description-BEGIN
[ja]
アクティブアートボードのガイドを線付きのパスに変換してクリップボードへ送ります。
元のガイドは残し、同じ座標に重なった余分なガイドだけを削除します。
[en]
Converts the guides on the active artboard into stroked paths and sends them to the clipboard.
The original guides are kept, while duplicated guides stacked at the same position are removed.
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
    "Name": "ガイドを線付きのパスに変換してコピー",
    "X-com.swwwitch-Script-Name": "CopyGuidesAsPaths",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/CopyGuidesAsPaths.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/CopyGuidesAsPaths.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/guide/CopyGuidesAsPaths.jsx"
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
// ユーザー設定 / User Settings
// =========================================
var STROKE_WIDTH    = 0.5;                       /* 変換後のパスに付ける線幅（pt） */
var MATCH_TOLERANCE = 0.001;                     /* 同じ座標とみなす誤差（pt） */
var TEMP_LAYER_NAME = "__guide_to_path__";       /* 作業用レイヤー名 */

// =========================================
// ラベル定義 / Labels
// =========================================
var LABELS = {
    alert: {
        noDocument: { ja: "ドキュメントが開かれていません。", en: "No document is open." },
        noGuides: { ja: "対象となるガイドがありません。", en: "No guides found on the active artboard." },
        copied: { ja: "%1本のガイドをコピーしました。", en: "Copied %1 guide(s)." }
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
    /**
     * ドキュメントのカラーモードに合わせた黒の線色を返す
     * @param {Document} doc - 対象ドキュメント
     * @returns {Object} RGBColor または CMYKColor
     */
    function createStrokeColor(doc) {
        if (doc.documentColorSpace === DocumentColorSpace.CMYK) {
            var cmyk = new CMYKColor();
            cmyk.cyan = 0;
            cmyk.magenta = 0;
            cmyk.yellow = 0;
            cmyk.black = 100;
            return cmyk;
        }

        var rgb = new RGBColor();
        rgb.red = 0;
        rgb.green = 0;
        rgb.blue = 0;
        return rgb;
    }

    /**
     * アートボード内にあるガイドを集める（ロックされたオブジェクト・レイヤーも対象）
     * @param {Document} doc - 対象ドキュメント
     * @param {number[]} artboardRect - アートボードの矩形 [左, 上, 右, 下]
     * @returns {PathItem[]} 対象のガイド
     */
    function collectGuidesOnArtboard(doc, artboardRect) {
        var left = artboardRect[0];
        var top = artboardRect[1];
        var right = artboardRect[2];
        var bottom = artboardRect[3];
        var pathItems = doc.pathItems;
        var itemCount = pathItems.length;
        var result = [];

        for (var i = 0; i < itemCount; i++) {
            var item = pathItems[i];

            if (!item.guides) {
                continue;
            }

            /* ロックは無視し、非表示のものだけ除外 / Ignore lock, skip hidden only */
            if (item.hidden || !item.layer.visible) {
                continue;
            }

            var bounds = item.geometricBounds;
            var centerX = (bounds[0] + bounds[2]) / 2;
            var centerY = (bounds[1] + bounds[3]) / 2;

            if (
                centerX >= left &&
                centerX <= right &&
                centerY <= top &&
                centerY >= bottom
            ) {
                result.push(item);
            }
        }

        return result;
    }

    /**
     * 2本のパスが同じ座標かどうかを判定する（描画方向の違いも同一とみなす）
     * @param {PathItem} pathA - 比較するパス
     * @param {PathItem} pathB - 比較するパス
     * @param {number} tolerance - 同一とみなす誤差（pt）
     * @returns {boolean} 同じ座標なら true
     */
    function isSameGeometry(pathA, pathB, tolerance) {
        var pointsA = pathA.pathPoints;
        var pointsB = pathB.pathPoints;

        if (pathA.closed !== pathB.closed || pointsA.length !== pointsB.length) {
            return false;
        }

        var pointCount = pointsA.length;
        var forwardMatched = true;
        var reversedMatched = true;

        for (var i = 0; i < pointCount; i++) {
            var anchorA = pointsA[i].anchor;

            if (forwardMatched) {
                var anchorForward = pointsB[i].anchor;
                if (
                    Math.abs(anchorA[0] - anchorForward[0]) > tolerance ||
                    Math.abs(anchorA[1] - anchorForward[1]) > tolerance
                ) {
                    forwardMatched = false;
                }
            }

            if (reversedMatched) {
                var anchorReversed = pointsB[pointCount - 1 - i].anchor;
                if (
                    Math.abs(anchorA[0] - anchorReversed[0]) > tolerance ||
                    Math.abs(anchorA[1] - anchorReversed[1]) > tolerance
                ) {
                    reversedMatched = false;
                }
            }

            if (!forwardMatched && !reversedMatched) {
                return false;
            }
        }

        return true;
    }

    /**
     * ロックを一時的に解除してページアイテムを削除する
     * @param {PageItem} item - 削除するアイテム
     * @returns {void}
     */
    function removeLockedItem(item) {
        var parentLayer = item.layer;
        var layerWasLocked = parentLayer.locked;

        if (layerWasLocked) {
            parentLayer.locked = false;
        }

        if (item.locked) {
            item.locked = false;
        }

        item.remove();

        if (layerWasLocked) {
            parentLayer.locked = true;
        }
    }

    /**
     * 同じ座標に重なったガイドを1本だけ残し、残りをドキュメントから削除する
     * @param {PathItem[]} items - 対象のガイド
     * @param {number} tolerance - 同一とみなす誤差（pt）
     * @returns {PathItem[]} 重複を取り除いたガイド
     */
    function removeDuplicatedGuides(items, tolerance) {
        var kept = [];

        for (var i = 0; i < items.length; i++) {
            var isDuplicated = false;

            for (var j = 0; j < kept.length; j++) {
                if (isSameGeometry(items[i], kept[j], tolerance)) {
                    isDuplicated = true;
                    break;
                }
            }

            if (isDuplicated) {
                removeLockedItem(items[i]);
            } else {
                kept.push(items[i]);
            }
        }

        return kept;
    }

    /**
     * ガイドの形状を写し取り、線付きの通常パスとして作業用レイヤーに作る
     * @param {PathItem} source - 元のガイド
     * @param {Layer} targetLayer - 作成先のレイヤー
     * @param {Object} strokeColor - 適用する線色
     * @param {number} strokeWidth - 適用する線幅（pt）
     * @returns {PathItem} 作成した通常パス
     */
    function createStrokedCopy(source, targetLayer, strokeColor, strokeWidth) {
        var newPath = targetLayer.pathItems.add();
        var sourcePoints = source.pathPoints;
        var pointCount = sourcePoints.length;

        for (var i = 0; i < pointCount; i++) {
            var sourcePoint = sourcePoints[i];
            var newPoint = newPath.pathPoints.add();
            newPoint.anchor = sourcePoint.anchor;
            newPoint.leftDirection = sourcePoint.leftDirection;
            newPoint.rightDirection = sourcePoint.rightDirection;
            newPoint.pointType = sourcePoint.pointType;
        }

        newPath.closed = source.closed;
        newPath.filled = false;
        newPath.stroked = true;
        newPath.strokeWidth = strokeWidth;
        newPath.strokeColor = strokeColor;

        return newPath;
    }

    if (app.documents.length === 0) {
        alert(getLabel(LABELS.alert.noDocument));
        return;
    }

    var doc = app.activeDocument;
    var artboard = doc.artboards[doc.artboards.getActiveArtboardIndex()];
    var targetGuides = collectGuidesOnArtboard(doc, artboard.artboardRect);

    if (targetGuides.length === 0) {
        alert(getLabel(LABELS.alert.noGuides));
        return;
    }

    /* 同じ座標に重なったガイドを削除 / Remove guides stacked at the same position */
    targetGuides = removeDuplicatedGuides(targetGuides, MATCH_TOLERANCE);

    /* 作業用レイヤーを作り、そこに線付きパスを作成 / Build stroked paths on a temp layer */
    var previousActiveLayer = doc.activeLayer;
    var tempLayer = doc.layers.add();
    tempLayer.name = TEMP_LAYER_NAME;

    var strokeColor = createStrokeColor(doc);
    var createdPaths = [];

    for (var i = 0; i < targetGuides.length; i++) {
        createdPaths.push(
            createStrokedCopy(targetGuides[i], tempLayer, strokeColor, STROKE_WIDTH)
        );
    }

    /* 作成したパスだけを選択 / Select only the new paths */
    app.executeMenuCommand("deselectall");

    for (var j = 0; j < createdPaths.length; j++) {
        createdPaths[j].selected = true;
    }

    /* クリップボードへカット / Cut to clipboard */
    app.redraw();                   /* 作成直後は再描画しないとカット対象にならない */
    app.executeMenuCommand("cut");  /* app.cut() は黙って無視されることがある */
    app.redraw();

    /* 作業用レイヤーを片付け、元の状態に戻す / Clean up the temp layer */
    tempLayer.remove();
    doc.activeLayer = previousActiveLayer;

    alert(getLabel(LABELS.alert.copied, [targetGuides.length]));
})();
