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
Script-ID=com.swwwitch.illustrator.FontSizeToScaleConverter
Meta-Default-language=ja
Name=混在した文字サイズを先頭文字のサイズに統一
Name[en]=Unify mixed font sizes to the first character's size
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.0.3
Release-Date=2026-06-18
Tags=text,テキスト
X-com.swwwitch-Script-Name=FontSizeToScaleConverter
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/FontSizeToScaleConverter.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/FontSizeToScaleConverter.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/FontSizeToScaleConverter.jsx
Description-BEGIN
[ja]
選択テキスト内で文字サイズが混在しているとき、各テキストの先頭文字のサイズへ統一します。
見た目の大きさは変えず、サイズ差を水平比率・垂直比率に変換して補正します。
[en]
Unifies mixed font sizes in the selected text to the size of each text's first character.
The apparent size is preserved by converting the difference into horizontal and vertical scale.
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
    "Name": "混在した文字サイズを先頭文字のサイズに統一",
    "X-com.swwwitch-Script-Name": "FontSizeToScaleConverter",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/FontSizeToScaleConverter.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/FontSizeToScaleConverter.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/FontSizeToScaleConverter.jsx"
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
    var FONT_SIZE_TOLERANCE = 0.001;  /* 同一サイズとみなす許容誤差（pt） / tolerance for treating sizes as equal (pt) */
    var MIN_CHARACTER_SCALE = 1;      /* 文字比率の下限（%） / minimum character scale (%) */
    var MAX_CHARACTER_SCALE = 10000;  /* 文字比率の上限（%） / maximum character scale (%) */
    var PRESERVE_LEADING    = true;   /* 変換前の行送りを実値で固定する / pin the current leading as a fixed value */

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
            noSelection: { ja: "テキストを選択してください。", en: "Please select text." },
            noText: { ja: "処理できるテキストが選択されていません。", en: "No editable text is selected." }
        }
    };

    // =========================================
    // 文字属性ユーティリティ / Character attribute helpers
    // =========================================

    /**
     * 文字比率が Illustrator で設定できる範囲に収まっているか判定する
     * @param {number} scale - 判定する文字比率（%）
     * @returns {boolean} 範囲内なら true
     */
    function isScaleInRange(scale) {
        return scale >= MIN_CHARACTER_SCALE && scale <= MAX_CHARACTER_SCALE;
    }

    /**
     * 自動行送りの文字について、現在の行送りを実値へ固定する
     * @param {CharacterAttributes} charAttributes - 対象文字の文字属性
     * @returns {void}
     */
    function pinCurrentLeading(charAttributes) {
        try {
            /* 自動行送りでなければ、サイズを変えても行送りは動かない
               A fixed leading is unaffected by the size change */
            if (charAttributes.autoLeading !== true) return;

            var currentLeading = charAttributes.leading;
            if (!currentLeading || currentLeading <= 0) return;

            charAttributes.autoLeading = false;
            charAttributes.leading = currentLeading;
        } catch (e) {
            /* 行送りを扱えない環境では固定をあきらめる / Give up pinning when leading is unavailable */
        }
    }

    /**
     * テキスト内の各文字サイズを先頭文字のサイズへ揃え、差分を文字比率へ変換する
     * @param {TextRange} textRange - 対象のテキスト範囲
     * @returns {boolean} 処理対象として扱えたら true、空テキストや基準サイズが不正なら false
     */
    function convertTextRangeSizes(textRange) {
        /* コレクションと文字数をキャッシュ（毎回参照すると長文で著しく遅くなる）
           Cache the collection and count (re-reading them per iteration is very slow for long text) */
        var characters = textRange.characters;
        var characterCount = characters.length;

        /* 空テキストは処理対象に数えない / Do not count empty text as processed */
        if (characterCount === 0) return false;

        /* 先頭文字のサイズを基準にする / Use the first character's size as the base */
        var baseFontSize = characters[0].characterAttributes.size;

        /* 基準サイズが 0 や不正値なら除算できないのでスキップ / Skip when the base size is zero or invalid (cannot divide) */
        if (!baseFontSize || baseFontSize <= 0) return false;

        for (var i = 0; i < characterCount; i++) {
            var charAttributes = characters[i].characterAttributes;
            var originalFontSize = charAttributes.size;

            /* 許容誤差内は同一サイズとみなす（浮動小数の誤差で無意味な比率が入るのを防ぐ）
               Treat sizes within the tolerance as equal (avoids bogus scales caused by float error) */
            if (Math.abs(originalFontSize - baseFontSize) <= FONT_SIZE_TOLERANCE) continue;

            /* 見た目の大きさを保つための倍率 / Ratio that preserves the visual size */
            var sizeRatio = originalFontSize / baseFontSize;
            var newHorizontalScale = charAttributes.horizontalScale * sizeRatio;
            var newVerticalScale = charAttributes.verticalScale * sizeRatio;

            /* 設定できる範囲を超える文字は見た目を保てないので変換しない
               Skip characters whose scale would fall outside the settable range */
            if (!isScaleInRange(newHorizontalScale) || !isScaleInRange(newVerticalScale)) continue;

            /* 自動行送りはサイズから算出されるため、サイズ変更前に行送りを固定する
               Auto leading is derived from the size, so pin it before changing the size */
            if (PRESERVE_LEADING) pinCurrentLeading(charAttributes);

            charAttributes.size = baseFontSize;
            charAttributes.horizontalScale = newHorizontalScale;
            charAttributes.verticalScale = newVerticalScale;
        }
        return true;
    }

    /**
     * オブジェクト種別ごとに処理を振り分ける（テキストは変換、グループは再帰）
     * @param {PageItem|TextRange} pageItem - 選択オブジェクト、またはグループ内のオブジェクト
     * @returns {number} 処理対象として扱えたテキストの数
     */
    function convertPageItem(pageItem) {
        /* テキスト編集中の選択範囲。ロック・非表示の概念が無いので種別判定を先に行う
           A range selected while editing text has no locked/hidden state, so check the type first */
        if (pageItem.typename === "TextRange") {
            return convertTextRangeSizes(pageItem) ? 1 : 0;
        }

        /* ロック中・非表示のオブジェクトはスキップ / Skip locked or hidden objects */
        if (pageItem.locked || pageItem.hidden) return 0;

        if (pageItem.typename === "TextFrame") {
            /* ポイント文字・エリア内文字・パス上文字はすべて TextFrame として扱える
               Point, area, and path text are all TextFrame objects */
            return convertTextRangeSizes(pageItem.textRange) ? 1 : 0;
        }

        var convertedCount = 0;
        if (pageItem.typename === "GroupItem") {
            /* グループ内のテキストを再帰的にたどる / Recurse into group contents */
            for (var i = 0; i < pageItem.pageItems.length; i++) {
                convertedCount += convertPageItem(pageItem.pageItems[i]);
            }
        }
        return convertedCount;
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * 前提チェックののち、選択したテキストの文字サイズを文字比率へ変換する
     * @returns {void}
     */
    function main() {
        /* ドキュメントの有無を確認 / Check that a document is open */
        if (app.documents.length === 0) {
            alert(getLabel("alert.noDocument"));
            return;
        }

        var doc = app.activeDocument;

        /* 選択の有無を確認 / Check that something is selected */
        if (doc.selection.length === 0) {
            alert(getLabel("alert.noSelection"));
            return;
        }

        /* 処理中に選択が変化しても影響を受けないよう控えを取る / Snapshot the selection before modifying anything */
        var selectedItems = [];
        for (var i = 0; i < doc.selection.length; i++) {
            selectedItems.push(doc.selection[i]);
        }

        /* 選択した各オブジェクトを処理 / Process each selected object */
        var targetTextCount = 0;
        for (var j = 0; j < selectedItems.length; j++) {
            targetTextCount += convertPageItem(selectedItems[j]);
        }

        /* 処理対象が無かった場合の通知 / Notify when nothing could be processed */
        if (targetTextCount === 0) {
            alert(getLabel("alert.noText"));
        }
    }

    main();

})();
