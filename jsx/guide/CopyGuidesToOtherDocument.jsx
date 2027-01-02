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
Script-ID=com.swwwitch.illustrator.CopyGuidesToOtherDocument
Meta-Default-language=ja
Name=ガイドをもう一方のドキュメントへ複製
Name[en]=Copy guides to the other open document
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.0.3
Release-Date=2026-09-07
Tags=guide,ガイド
X-com.swwwitch-Script-Name=CopyGuidesToOtherDocument
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/CopyGuidesToOtherDocument.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/CopyGuidesToOtherDocument.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/guide/CopyGuidesToOtherDocument.jsx
Description-BEGIN
[ja]
開いている2つのドキュメントのうち、最前面のドキュメントのガイドを、もう一方のドキュメントの
同じ番号・同じサイズのアートボードへ複製します。
[en]
Copies the guides of the frontmost document into the other open document, matching artboards
by index and size.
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
    "Name": "ガイドをもう一方のドキュメントへ複製",
    "X-com.swwwitch-Script-Name": "CopyGuidesToOtherDocument",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/CopyGuidesToOtherDocument.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/CopyGuidesToOtherDocument.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/guide/CopyGuidesToOtherDocument.jsx"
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
var MATCH_TOLERANCE = 0.001;   /* 同じ座標・同じサイズとみなす誤差（pt） */
var SKIP_DUPLICATES = true;    /* 複製先に同じ座標のガイドがある場合は作らない */

// =========================================
// ラベル定義 / Labels
// =========================================
var LABELS = {
    alert: {
        needTwoDocuments: { ja: "ドキュメントをちょうど2つ開いた状態で実行してください。", en: "Open exactly two documents before running this script." },
        noGuides: { ja: "複製できるガイドがありません。", en: "No guides to copy." },
        copied: { ja: "%1本のガイドを複製しました。", en: "Copied %1 guide(s)." },
        copiedWithSkip: {
            ja: "%1本のガイドを複製しました。\n番号またはサイズが一致しないアートボード：%2",
            en: "Copied %1 guide(s).\nArtboards skipped for a mismatched index or size: %2"
        }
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
     * 最前面のドキュメント以外の、もう一方のドキュメントを返す
     * @param {Document} sourceDoc - 基準にするドキュメント
     * @returns {Document} 複製先のドキュメント
     */
    function findOtherDocument(sourceDoc) {
        for (var i = 0; i < app.documents.length; i++) {
            if (app.documents[i] !== sourceDoc) {
                return app.documents[i];
            }
        }

        return null;
    }

    /**
     * 2つのアートボードが同じサイズかどうかを判定する
     * @param {number[]} rectA - アートボードの矩形 [左, 上, 右, 下]
     * @param {number[]} rectB - アートボードの矩形 [左, 上, 右, 下]
     * @param {number} tolerance - 同一とみなす誤差（pt）
     * @returns {boolean} 同じサイズなら true
     */
    function isSameArtboardSize(rectA, rectB, tolerance) {
        var widthA = rectA[2] - rectA[0];
        var heightA = rectA[1] - rectA[3];
        var widthB = rectB[2] - rectB[0];
        var heightB = rectB[1] - rectB[3];

        return (
            Math.abs(widthA - widthB) <= tolerance &&
            Math.abs(heightA - heightB) <= tolerance
        );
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
     * 指定した名前のレイヤーを取得する（なければ作成する）
     * @param {Document} doc - 対象ドキュメント
     * @param {string} layerName - レイヤー名
     * @returns {Layer} 見つかった、または作成したレイヤー
     */
    function findOrCreateLayer(doc, layerName) {
        for (var i = 0; i < doc.layers.length; i++) {
            if (doc.layers[i].name === layerName) {
                return doc.layers[i];
            }
        }

        var newLayer = doc.layers.add();
        newLayer.name = layerName;

        return newLayer;
    }

    /**
     * 座標をアートボードの位置差分だけずらす
     * @param {number[]} point - 座標 [x, y]
     * @param {number} offsetX - X方向の差分
     * @param {number} offsetY - Y方向の差分
     * @returns {number[]} ずらした座標 [x, y]
     */
    function offsetPoint(point, offsetX, offsetY) {
        return [point[0] + offsetX, point[1] + offsetY];
    }

    /**
     * ガイドを複製先のレイヤーへ作成する（同じ座標のガイドが既にある場合は作らない）
     * @param {PathItem} source - 元のガイド
     * @param {Layer} targetLayer - 作成先のレイヤー
     * @param {number} offsetX - X方向の差分
     * @param {number} offsetY - Y方向の差分
     * @param {PathItem[]} existingGuides - 複製先に既にあるガイド
     * @param {number} tolerance - 同一とみなす誤差（pt）
     * @returns {PathItem} 作成したガイド（重複で作らなかった場合は null）
     */
    function copyGuideToLayer(source, targetLayer, offsetX, offsetY, existingGuides, tolerance) {
        var layerWasLocked = targetLayer.locked;

        if (layerWasLocked) {
            targetLayer.locked = false;
        }

        var newPath = targetLayer.pathItems.add();
        var sourcePoints = source.pathPoints;
        var pointCount = sourcePoints.length;

        for (var i = 0; i < pointCount; i++) {
            var sourcePoint = sourcePoints[i];
            var newPoint = newPath.pathPoints.add();
            newPoint.anchor = offsetPoint(sourcePoint.anchor, offsetX, offsetY);
            newPoint.leftDirection = offsetPoint(sourcePoint.leftDirection, offsetX, offsetY);
            newPoint.rightDirection = offsetPoint(sourcePoint.rightDirection, offsetX, offsetY);
            newPoint.pointType = sourcePoint.pointType;
        }

        newPath.closed = source.closed;

        var isDuplicated = false;

        if (SKIP_DUPLICATES) {
            for (var j = 0; j < existingGuides.length; j++) {
                if (isSameGeometry(newPath, existingGuides[j], tolerance)) {
                    isDuplicated = true;
                    break;
                }
            }
        }

        if (isDuplicated) {
            newPath.remove();
            newPath = null;
        } else {
            newPath.guides = true;
        }

        if (layerWasLocked) {
            targetLayer.locked = true;
        }

        return newPath;
    }

    if (app.documents.length !== 2) {
        alert(getLabel(LABELS.alert.needTwoDocuments));
        return;
    }

    var sourceDoc = app.activeDocument;
    var targetDoc = findOtherDocument(sourceDoc);
    var artboardCount = sourceDoc.artboards.length;
    var copiedCount = 0;
    var skippedArtboardCount = 0;

    for (var i = 0; i < artboardCount; i++) {
        /* 番号が対応するアートボードがなければ対象外 / Skip when the index has no counterpart */
        if (i >= targetDoc.artboards.length) {
            skippedArtboardCount++;
            continue;
        }

        var sourceRect = sourceDoc.artboards[i].artboardRect;
        var targetRect = targetDoc.artboards[i].artboardRect;

        /* サイズが違うアートボードは対象外 / Skip artboards with a different size */
        if (!isSameArtboardSize(sourceRect, targetRect, MATCH_TOLERANCE)) {
            skippedArtboardCount++;
            continue;
        }

        var sourceGuides = collectGuidesOnArtboard(sourceDoc, sourceRect);

        if (sourceGuides.length === 0) {
            continue;
        }

        /* アートボードの位置差分を求めて、同じ相対位置に複製 / Match the position within the artboard */
        var offsetX = targetRect[0] - sourceRect[0];
        var offsetY = targetRect[1] - sourceRect[1];
        var existingGuides = collectGuidesOnArtboard(targetDoc, targetRect);

        for (var j = 0; j < sourceGuides.length; j++) {
            var sourceGuide = sourceGuides[j];
            var targetLayer = findOrCreateLayer(targetDoc, sourceGuide.layer.name);
            var createdGuide = copyGuideToLayer(
                sourceGuide,
                targetLayer,
                offsetX,
                offsetY,
                existingGuides,
                MATCH_TOLERANCE
            );

            if (createdGuide !== null) {
                existingGuides.push(createdGuide);
                copiedCount++;
            }
        }
    }

    app.redraw();

    if (copiedCount === 0) {
        alert(getLabel(LABELS.alert.noGuides));
        return;
    }

    if (skippedArtboardCount > 0) {
        alert(
            getLabel(LABELS.alert.copiedWithSkip, [copiedCount, skippedArtboardCount])
        );
        return;
    }

    alert(getLabel(LABELS.alert.copied, [copiedCount]));
})();
