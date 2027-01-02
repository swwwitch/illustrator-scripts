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
Script-ID=com.swwwitch.illustrator.ApplySwatchesToSelection
Meta-Default-language=ja
Name=スウォッチの連続適用
Name[en]=Distribute swatch colors across the selection
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.2.4
Release-Date=2026-03-05
Tags=color,カラー
X-com.swwwitch-Script-Name=AutoApplySwatches
X-com.swwwitch-Updated=2027-01-02
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AutoApplySwatches.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AutoApplySwatches.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/AutoApplySwatches.jsx
Description-BEGIN
[ja]
選択したオブジェクトやテキストに、スウォッチや定義済みカラーを自動で適用します。
CMYK／RGBのカラーモードに応じて使う色を切り替え、CMYKでスウォッチ未選択のときは2色混合の色をランダム生成します。
パスやテキストは塗りだけなら塗り、線だけなら線、両方あれば塗りと線に別の色を付けます（線幅0は1ptに）。
[en]
Applies swatches, or predefined colors, to the selected objects and text automatically.
The palette follows the CMYK/RGB color mode, and in CMYK with no swatch selected it generates random two-ink combinations.
Paths and text get the color on the fill, the stroke, or both (in different colors), matching what they already have (zero stroke widths become 1 pt).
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
    "Version": "1.2.4",
    "Name": "スウォッチの連続適用",
    "X-com.swwwitch-Script-Name": "AutoApplySwatches",
    "X-com.swwwitch-Updated": "2027-01-02",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AutoApplySwatches.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AutoApplySwatches.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/AutoApplySwatches.jsx"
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

    /* 線に色を付けるとき、線幅が0なら使う線幅（pt） / Stroke width used when a colored stroke has none (pt) */
    var DEFAULT_LINE_STROKE_WIDTH = 1;

    /* RGB ドキュメントでスウォッチ未選択のときに使う色 / Colors used in RGB documents when no swatches are selected */
    var RGB_FALLBACK_COLORS = [
        [222, 84, 25],
        [245, 233, 40],
        [41, 163, 57],
        [53, 157, 209],
        [173, 127, 71],
        [238, 176, 51]
    ];

    /* ちょうど4つ選択したときの固定プリセット (#B9D3E0, #E19DA1, #FDECAC, #CB4447) / Fixed preset for exactly four objects */
    var FOUR_COLOR_PRESET_CMYK = [
        [19, 7, 2, 12],   /* #B9D3E0 */
        [0, 30, 28, 12],  /* #E19DA1 */
        [0, 7, 32, 1],    /* #FDECAC */
        [0, 67, 65, 20]   /* #CB4447 */
    ];
    var FOUR_COLOR_PRESET_RGB = [
        [185, 211, 224],  /* #B9D3E0 */
        [225, 157, 161],  /* #E19DA1 */
        [253, 236, 172],  /* #FDECAC */
        [203, 68, 71]     /* #CB4447 */
    ];

    /* CMYK で自動生成する2色混合の合計の上限（C+M / C+Y / M+Y） / Max total of the two inks in generated CMYK colors */
    var CMYK_FALLBACK_MAX_TOTAL = 200;

    /* 自動生成する色どうしの最小距離（マンハッタン距離、似た色を避ける） / Min Manhattan distance between generated colors */
    var CMYK_FALLBACK_MIN_DISTANCE = 35;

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
            noDocument: { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            noSelection: { ja: "オブジェクトを選択してください。", en: "Please select objects." },
            unexpected: { ja: "エラーが発生しました：", en: "An error occurred: " }
        }
    };

    // =========================================
    // 選択の取得 / Selection
    // =========================================

    /**
     * 色付け対象（パス・複合パス・テキスト）を集める。グループ内は再帰的にたどる。
     * ロック・非表示のオブジェクトは、グループ内にあっても対象にしない（グループ自体がロック・非表示なら中身もすべて）
     * @param {PageItem} item - 対象のオブジェクト
     * @param {PageItem[]} outItems - 集めたオブジェクトの格納先
     * @returns {void}
     */
    function collectColorTargets(item, outItems) {
        if (!item || item.locked || item.hidden) return;
        if (item.typename === "PathItem" || item.typename === "CompoundPathItem" || item.typename === "TextFrame") {
            outItems.push(item);
            return;
        }
        if (item.typename === "GroupItem") {
            for (var i = 0; i < item.pageItems.length; i++) {
                collectColorTargets(item.pageItems[i], outItems);
            }
        }
        /* それ以外（配置画像など）は無視 / Ignore other items such as placed images */
    }

    /**
     * 選択をフラットにして、色付け対象だけを集める
     * @param {Array} selectedItems - 選択
     * @returns {PageItem[]} 色付け対象
     */
    function flattenSelection(selectedItems) {
        var colorTargets = [];
        if (!selectedItems || selectedItems.length === 0) return colorTargets;
        for (var i = 0; i < selectedItems.length; i++) {
            collectColorTargets(selectedItems[i], colorTargets);
        }
        return colorTargets;
    }

    /**
     * テキスト編集中に文字範囲が選択されていれば、その TextRange を返す
     * @param {Array} selectedItems - 選択
     * @returns {TextRange|null} 文字範囲（なければ null）
     */
    function getSingleSelectedTextRange(selectedItems) {
        if (!selectedItems || selectedItems.length !== 1) return null;
        if (selectedItems[0] && selectedItems[0].typename === "TextRange") return selectedItems[0];
        return null;
    }

    /**
     * テキストフレーム1つだけが選択されているか
     * @param {PageItem[]} colorTargets - 色付け対象
     * @returns {boolean} 1つだけで TextFrame なら true
     */
    function isSingleTextFrame(colorTargets) {
        return colorTargets.length === 1 && colorTargets[0].typename === "TextFrame";
    }

    /**
     * 必要な色の数（文字数またはオブジェクト数）を返す
     * @param {PageItem[]} colorTargets - 色付け対象
     * @param {TextRange|null} selectedTextRange - 選択中の文字範囲
     * @returns {number} 色の数（塗りと線を別の色にするため2以上）
     */
    function getNeededColorCount(colorTargets, selectedTextRange) {
        if (selectedTextRange) {
            return Math.max(2, selectedTextRange.characters.length);
        }
        if (isSingleTextFrame(colorTargets)) {
            return Math.max(2, colorTargets[0].contents.length);
        }
        return Math.max(2, colorTargets.length);
    }

    // =========================================
    // カラー / Colors
    // =========================================

    /**
     * RGB カラーを作る
     * @param {number[]} rgbValues - [R, G, B]
     * @returns {RGBColor} カラー
     */
    function createRGBColor(rgbValues) {
        var color = new RGBColor();
        color.red = rgbValues[0];
        color.green = rgbValues[1];
        color.blue = rgbValues[2];
        return color;
    }

    /**
     * CMYK カラーを作る
     * @param {number[]} cmykValues - [C, M, Y, K]
     * @returns {CMYKColor} カラー
     */
    function createCMYKColor(cmykValues) {
        var color = new CMYKColor();
        color.cyan = cmykValues[0];
        color.magenta = cmykValues[1];
        color.yellow = cmykValues[2];
        color.black = cmykValues[3];
        return color;
    }

    /**
     * 値の表からカラーの配列を作る
     * @param {number[][]} valueTable - カラー値の配列
     * @param {Function} createColor - createRGBColor または createCMYKColor
     * @returns {Color[]} カラーの配列
     */
    function createColors(valueTable, createColor) {
        var colors = [];
        for (var i = 0; i < valueTable.length; i++) {
            colors.push(createColor(valueTable[i]));
        }
        return colors;
    }

    /**
     * 4つ選択したときの固定プリセットを返す
     * @param {DocumentColorSpace} colorSpace - ドキュメントのカラーモード
     * @returns {Color[]} 4色
     */
    function getFourColorPreset(colorSpace) {
        if (colorSpace === DocumentColorSpace.CMYK) {
            return createColors(FOUR_COLOR_PRESET_CMYK, createCMYKColor);
        }
        return createColors(FOUR_COLOR_PRESET_RGB, createRGBColor);
    }

    /**
     * 白（CMYK=0,0,0,0 または RGB=255,255,255）か判定する
     * @param {Color} color - 判定するカラー
     * @returns {boolean} 白なら true
     */
    function isWhiteColor(color) {
        if (color.typename === "CMYKColor") {
            return color.cyan === 0 && color.magenta === 0 && color.yellow === 0 && color.black === 0;
        } else if (color.typename === "RGBColor") {
            return color.red === 255 && color.green === 255 && color.blue === 255;
        }
        return false;
    }

    /**
     * すべてのスウォッチが白か判定する
     * @param {Swatch[]} swatches - スウォッチ
     * @returns {boolean} すべて白なら true
     */
    function allWhiteSwatches(swatches) {
        for (var i = 0; i < swatches.length; i++) {
            if (!isWhiteColor(swatches[i].color)) {
                return false;
            }
        }
        return true;
    }

    /**
     * インデックスに応じてスウォッチの色を取り出す（数が足りなければ繰り返す）
     * @param {number} index - 何番目か
     * @param {Array<{color: Color}>} swatches - スウォッチ（または color を持つオブジェクト）
     * @returns {Color} カラー
     */
    function getSwatchColor(index, swatches) {
        var swatch = swatches[index % swatches.length];
        var color = swatch.color;
        /* 定義済みカラーは常に100% / Predefined colors are always 100% */
        color.opacity = (typeof swatch.opacity !== "undefined") ? swatch.opacity : 100;
        return color;
    }

    // =========================================
    // CMYK の自動生成 / CMYK color generation
    // =========================================

    /**
     * 範囲内の整数の乱数を返す
     * @param {number} min - 最小値
     * @param {number} max - 最大値
     * @returns {number} min 以上 max 以下の整数
     */
    function randInt(min, max) {
        return Math.floor(Math.random() * (max - min + 1)) + min;
    }

    /**
     * 配列をシャッフルした複製を返す
     * @param {Array} sourceArray - 元の配列
     * @returns {Array} シャッフルした配列
     */
    function shuffleArray(sourceArray) {
        var result = sourceArray.slice();
        for (var i = result.length - 1; i > 0; i--) {
            var j = Math.floor(Math.random() * (i + 1));
            var temp = result[i];
            result[i] = result[j];
            result[j] = temp;
        }
        return result;
    }

    /**
     * 既存の色すべてから、CMY のマンハッタン距離で十分に離れているか
     * @param {number[]} cmy - [C, M, Y]
     * @param {CMYKColor[]} existingColors - 採用済みの色
     * @param {number} minDistance - 最小距離
     * @returns {boolean} 離れていれば true
     */
    function isFarEnoughCMY(cmy, existingColors, minDistance) {
        for (var i = 0; i < existingColors.length; i++) {
            var existing = existingColors[i];
            var distance = Math.abs(cmy[0] - existing.cyan) + Math.abs(cmy[1] - existing.magenta) + Math.abs(cmy[2] - existing.yellow);
            if (distance < minDistance) {
                return false;
            }
        }
        return true;
    }

    /**
     * 2チャンネルだけ（K=0）の CMY 値をランダムに作る
     * @param {string} inkPair - "CM" / "CY" / "MY"
     * @param {number} maxTotal - 2チャンネルの合計の上限
     * @returns {number[]|null} [C, M, Y]（作れなければ null）
     */
    function randomTwoInkCMY(inkPair, maxTotal) {
        var first = randInt(1, Math.min(100, maxTotal - 1));
        var secondMax = Math.min(100, maxTotal - first);
        if (secondMax < 1) return null;
        var second = randInt(1, secondMax);

        if (inkPair === "CM") return [first, second, 0];
        if (inkPair === "CY") return [first, 0, second];
        return [0, first, second];
    }

    /**
     * CMYK ドキュメント用に、CM／CY／MY の2色混合（K=0）をできるだけ重複・近似なしで生成する
     * 数が非常に多く組み合わせが尽きたときは重複を許す
     * @param {number} count - 必要な色の数
     * @param {number} maxTotal - 2チャンネルの合計の上限
     * @returns {CMYKColor[]} 生成した色
     */
    function generateRandomCMYPaletteUnique(count, maxTotal) {
        var result = [];
        var seenKeys = {};
        var inkPairs = ["CM", "CY", "MY"];
        var minDistance = CMYK_FALLBACK_MIN_DISTANCE;

        /**
         * 並びが固定されないよう、ときどきペアの順をシャッフルして次のペアを選ぶ
         * @param {number} counter - 試行回数
         * @returns {string} 次に使うペア
         */
        function pickInkPair(counter) {
            if ((counter % 37) === 0) {
                inkPairs = shuffleArray(inkPairs);
            }
            return inkPairs[result.length % inkPairs.length];
        }

        /* 重複も近似も避けて生成（詰まったら距離制約を少しずつ緩める） / Avoid duplicates and near colors; relax the distance when stuck */
        var maxTries = Math.max(1500, count * 80);
        var tries = 0;
        var cmy, key;
        while (result.length < count && tries++ < maxTries) {
            if (minDistance > 0 && (tries % 500) === 0) {
                minDistance = Math.max(0, minDistance - 5);
            }
            cmy = randomTwoInkCMY(pickInkPair(tries), maxTotal);
            if (!cmy) continue;
            key = cmy.join(",");
            if (seenKeys[key]) continue;
            if (minDistance > 0 && !isFarEnoughCMY(cmy, result, minDistance)) continue;
            seenKeys[key] = true;
            result.push(createCMYKColor([cmy[0], cmy[1], cmy[2], 0]));
        }

        /* 埋まらないときは重複を許す（距離はベストエフォート、3000回で打ち切り） / Allow duplicates; distance is best effort */
        var guard = 0;
        while (result.length < count) {
            if (guard++ > 3000) {
                minDistance = 0;
            }
            cmy = randomTwoInkCMY(pickInkPair(guard), maxTotal);
            if (!cmy) continue;
            if (minDistance > 0 && !isFarEnoughCMY(cmy, result, minDistance)) continue;
            result.push(createCMYKColor([cmy[0], cmy[1], cmy[2], 0]));
        }

        return result;
    }

    // =========================================
    // 色付け / Coloring
    // =========================================

    /**
     * 使う色の一覧を決める（スウォッチの選択が1色以下・白のみなら定義済みカラーや自動生成）
     * @param {Document} doc - 対象ドキュメント
     * @param {PageItem[]} colorTargets - 色付け対象
     * @param {TextRange|null} selectedTextRange - 選択中の文字範囲
     * @returns {Array<{color: Color}>} スウォッチ（または color を持つオブジェクト）
     */
    function resolveSwatches(doc, colorTargets, selectedTextRange) {
        var selectedSwatches = doc.swatches.getSelected();
        if (selectedSwatches && selectedSwatches.length > 1 && !allWhiteSwatches(selectedSwatches)) {
            return selectedSwatches;
        }

        var isCMYK = (doc.documentColorSpace === DocumentColorSpace.CMYK);
        var fallbackColors;
        if (colorTargets.length === 4 && !selectedTextRange) {
            fallbackColors = getFourColorPreset(doc.documentColorSpace);
        } else if (isCMYK) {
            /* 対象の数だけ生成 / Generate one color per target */
            fallbackColors = generateRandomCMYPaletteUnique(getNeededColorCount(colorTargets, selectedTextRange), CMYK_FALLBACK_MAX_TOTAL);
        } else {
            fallbackColors = createColors(RGB_FALLBACK_COLORS, createRGBColor);
        }

        var fallbackSwatches = [];
        for (var i = 0; i < fallbackColors.length; i++) {
            fallbackSwatches.push({ color: fallbackColors[i] });
        }
        return fallbackSwatches;
    }

    /**
     * 1文字の塗り・線のうち、今あるほうに色を付け、不透明度を100%にする。
     * 両方あれば線は別の色、どちらもなければ塗りに付ける（線幅0なら既定の線幅に）
     * @param {TextRange} character - 対象の文字
     * @param {Color} color - 付ける色
     * @param {Color} strokeColor - 塗りと線の両方があるときの線の色
     * @returns {void}
     */
    function colorCharacter(character, color, strokeColor) {
        var attrs = character.characterAttributes;
        var colorStroke = attrs.strokeColor.typename !== "NoColor";
        var colorFill = attrs.fillColor.typename !== "NoColor" || !colorStroke;
        if (colorFill) {
            attrs.fillColor = color;
        }
        if (colorStroke) {
            attrs.strokeColor = colorFill ? strokeColor : color;
            if (!(attrs.strokeWeight > 0)) {
                attrs.strokeWeight = DEFAULT_LINE_STROKE_WIDTH;
            }
        }
        character.opacity = 100;
    }

    /**
     * 文字ごとに順に色を付ける
     * @param {Characters} characters - 文字のコレクション
     * @param {number} charCount - 色を付ける文字数
     * @param {Array<{color: Color}>} swatches - 使う色
     * @returns {void}
     */
    function colorCharacters(characters, charCount, swatches) {
        for (var i = 0; i < charCount; i++) {
            colorCharacter(characters[i], getSwatchColor(i, swatches), getSwatchColor(i + 1, swatches));
        }
    }

    /**
     * パスの塗り・線のうち、今あるほうに色を付け、不透明度を100%にする。
     * 両方あれば線は別の色、どちらもなければクローズパスは塗り、オープンパスは線に付ける（線幅0なら既定の線幅に）
     * @param {PathItem} pathItem - 対象のパス
     * @param {Color} color - 付ける色
     * @param {Color} strokeColor - 塗りと線の両方があるときの線の色
     * @returns {void}
     */
    function colorPath(pathItem, color, strokeColor) {
        var colorFill = pathItem.filled;
        var colorStroke = pathItem.stroked;
        if (!colorFill && !colorStroke) {
            colorFill = pathItem.closed;
            colorStroke = !pathItem.closed;
        }
        if (colorFill) {
            pathItem.fillColor = color;
        }
        if (colorStroke) {
            pathItem.stroked = true;
            pathItem.strokeColor = colorFill ? strokeColor : color;
            if (!(pathItem.strokeWidth > 0)) {
                pathItem.strokeWidth = DEFAULT_LINE_STROKE_WIDTH;
            }
        }
        pathItem.opacity = 100;
    }

    /**
     * オブジェクトを位置順に並べ替える（横に広ければ左→右、縦に広ければ上→下）
     * @param {PageItem[]} items - 並べ替えるオブジェクト（その場で並べ替える）
     * @returns {void}
     */
    function sortByPosition(items) {
        var hMin = Infinity, hMax = -Infinity, vMin = Infinity, vMax = -Infinity;
        for (var i = 0; i < items.length; i++) {
            var left = items[i].left;
            var top = items[i].top;
            if (left < hMin) hMin = left;
            if (left > hMax) hMax = left;
            if (top < vMin) vMin = top;
            if (top > vMax) vMax = top;
        }
        if (hMax - hMin > vMax - vMin) {
            items.sort(function (a, b) { return comparePosition(a.left, b.left, b.top, a.top); });
        } else {
            items.sort(function (a, b) { return comparePosition(b.top, a.top, a.left, b.left); });
        }
    }

    /**
     * 主キーで比べ、同じなら副キーで比べる
     * @param {number} primaryA - 主キー（a）
     * @param {number} primaryB - 主キー（b）
     * @param {number} secondaryA - 副キー（a）
     * @param {number} secondaryB - 副キー（b）
     * @returns {number} 比較結果
     */
    function comparePosition(primaryA, primaryB, secondaryA, secondaryB) {
        return primaryA == primaryB ? secondaryA - secondaryB : primaryA - primaryB;
    }

    /**
     * 複数のオブジェクトを位置順に並べ、1つずつ色を付ける
     * @param {PageItem[]} colorTargets - 色付け対象
     * @param {Array<{color: Color}>} swatches - 使う色
     * @returns {void}
     */
    function colorItemsByPosition(colorTargets, swatches) {
        sortByPosition(colorTargets);
        for (var i = 0; i < colorTargets.length; i++) {
            var swatchColor = getSwatchColor(i, swatches);
            /* 塗りと線の両方があるときの線は次の色 / The next color goes to the stroke when both fill and stroke exist */
            var strokeSwatchColor = getSwatchColor(i + 1, swatches);
            var currentItem = colorTargets[i];

            if (currentItem.typename === "PathItem") {
                colorPath(currentItem, swatchColor, strokeSwatchColor);
            } else if (currentItem.typename === "CompoundPathItem" && currentItem.pathItems.length > 0) {
                for (var j = 0; j < currentItem.pathItems.length; j++) {
                    colorPath(currentItem.pathItems[j], swatchColor, strokeSwatchColor);
                }
            } else if (currentItem.typename === "TextFrame") {
                /* 複数テキストはテキスト単位で同じ色。塗り・線は文字ごとに判定 / One color per text frame; fill/stroke is judged per character */
                var frameCharacters = currentItem.textRange.characters;
                for (var k = 0; k < frameCharacters.length; k++) {
                    colorCharacter(frameCharacters[k], swatchColor, strokeSwatchColor);
                }
            }
        }
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * 選択中のオブジェクトやテキストに色を付ける
     * @returns {void}
     */
    function main() {
        /* 予期しない DOM エラーはまとめて通知 / Report unexpected DOM errors */
        try {
            if (app.documents.length === 0) {
                alert(getLabel("alert.noDocument"));
                return;
            }
            var doc = app.activeDocument;
            /* グループ内のテキスト・パスも対象にする / Include text and paths inside groups */
            var colorTargets = flattenSelection(doc.selection);
            /* テキスト編集中の文字範囲 / Character range while editing text */
            var selectedTextRange = getSingleSelectedTextRange(doc.selection);

            if (colorTargets.length === 0 && !selectedTextRange) {
                alert(getLabel("alert.noSelection"));
                return;
            }

            var swatches = resolveSwatches(doc, colorTargets, selectedTextRange);
            /* 3色より多ければシャッフル / Shuffle when there are more than three colors */
            if (swatches.length > 3) {
                swatches = shuffleArray(swatches);
            }

            if (selectedTextRange) {
                colorCharacters(selectedTextRange.characters, selectedTextRange.characters.length, swatches);
            } else if (isSingleTextFrame(colorTargets)) {
                colorCharacters(colorTargets[0].characters, colorTargets[0].contents.length, swatches);
            } else {
                colorItemsByPosition(colorTargets, swatches);
            }
        } catch (e) {
            alert(getLabel("alert.unexpected") + e.message);
        }
    }

    main();

})();
