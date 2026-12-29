#target illustrator
#targetengine "SmartFreeDistortEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.SmartFreeDistort
Meta-Default-language=ja
Name=パスの自由変形をアイコンから適用
Name[en]=Apply Free Distort from icon presets
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.5.16
Release-Date=2026-04-24
Tags=effect,効果
X-com.swwwitch-Script-Name=SmartFreeDistort
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SmartFreeDistort.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SmartFreeDistort.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n15a7ae196a23
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fx/SmartFreeDistort.jsx
Description-BEGIN
[ja]
選択オブジェクトにIllustratorの「自由変形」ライブ効果を適用します。
台形・平行四辺形・三角形・対角線の全18プリセットをアイコンから選び、調整可能なプリセットでは変形量と強度を設定できます。
[en]
Applies Illustrator's Free Distort live effect to the selected objects.
Eighteen presets — trapezoids, parallelograms, triangles and diagonals — are picked from icons, and the adjustable ones expose an amount and a strength setting.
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
    "Version": "1.5.16",
    "Name": "パスの自由変形をアイコンから適用",
    "X-com.swwwitch-Script-Name": "SmartFreeDistort",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SmartFreeDistort.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SmartFreeDistort.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n15a7ae196a23",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fx/SmartFreeDistort.jsx"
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
    // ユーザー設定 / User settings
    // =========================================
    /* 自由変形の座標は 0〜1 の正規化値で扱うため、定規単位には依存しない。
       Free Distort coordinates are normalized to 0-1, so the ruler unit is irrelevant. */
    var DISTORT_CONFIG = {
        amountMinPercent: 0,       /* 変形量スライダーの最小値（%） / slider minimum (percent) */
        amountMaxPercent: 49,      /* 変形量スライダーの最大値（%） / slider maximum (percent) */
        amountDefaultPercent: 20,  /* 変形量スライダーの初期値（%） / slider default (percent) */
        previewThrottleMs: 150,    /* プレビュー更新の最小間隔（ミリ秒） / minimum preview interval in ms */
        shearBaseFactor: 2         /* シアー量の基準倍率 / base multiplier for the shear amount */
    };

    /* 強度倍率。台形・平行四辺形で共通（平行四辺形はさらに shearBaseFactor を掛ける）
       Strength factors shared by trapezoid and parallelogram (the latter also uses shearBaseFactor) */
    var STRENGTH_FACTORS = {
        weak: 0.25,
        normal: 0.5,
        strong: 1.0
    };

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

    /* UI 文言の定義 / UI string definitions */
    var LABELS = {
        dialog: {
            title: { ja: "スマート パスの自由変形", en: "Smart Free Distort" }
        },
        alert: {
            noDocument: { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            noSelection: {
                ja: "オブジェクトを選択してください。",
                en: "Please select one or more objects."
            },
            noTarget: {
                ja: "選択内容には効果を適用できません。文字の一部ではなく、オブジェクトを選択してください。",
                en: "The selection cannot take an effect. Select whole objects rather than a range of text."
            },
            partialApply: {
                ja: "{count}件に適用した時点で中断しました。適用前に戻すには取り消してください。",
                en: "Stopped after applying to {count} object(s). Undo to return to the state before the run."
            }
        },
        panel: {
            trapezoid: { ja: "台形", en: "Trapezoid" },
            parallelogram: { ja: "平行四辺形", en: "Parallelogram" },
            triangle: { ja: "三角形", en: "Triangle" },
            diagonal: { ja: "対角線", en: "Diagonal" },
            adjust: { ja: "変形の調整", en: "Adjust" },
            amount: { ja: "変形量", en: "Amount" },
            strength: { ja: "強度", en: "Strength" }
        },
        trapezoid: {
            narrowTop: { ja: "上辺を狭く", en: "Narrow Top" },
            wideTop: { ja: "上辺を広く", en: "Wide Top" },
            narrowBottom: { ja: "下辺を狭く", en: "Narrow Bottom" },
            wideBottom: { ja: "下辺を広く", en: "Wide Bottom" }
        },
        shear: {
            axisHorizontal: { ja: "横にずらす", en: "Shear horizontally" },
            axisVertical: { ja: "縦にずらす", en: "Shear vertically" },
            anchorTopLeft: { ja: "左上", en: "Top Left" },
            anchorTopRight: { ja: "右上", en: "Top Right" },
            anchorBottomLeft: { ja: "左下", en: "Bottom Left" },
            anchorBottomRight: { ja: "右下", en: "Bottom Right" },
            tipFormat: {
                ja: "{axis}（固定：{anchor}）",
                en: "{axis} (fixed: {anchor})"
            }
        },
        triangle: {
            bottomLeft: { ja: "直角を左下に", en: "Right angle at bottom left" },
            bottomRight: { ja: "直角を右下に", en: "Right angle at bottom right" },
            topLeft: { ja: "直角を左上に", en: "Right angle at top left" },
            topRight: { ja: "直角を右上に", en: "Right angle at top right" }
        },
        diagonal: {
            backslash: { ja: "左上から右下へ", en: "Top left to bottom right" },
            slash: { ja: "右上から左下へ", en: "Top right to bottom left" }
        },
        strength: {
            weak: { ja: "弱", en: "Weak" },
            normal: { ja: "標準", en: "Normal" },
            strong: { ja: "強", en: "Strong" }
        },
        readout: {
            amount: { ja: "{amount}%", en: "{amount}%" },
            amountWithEffective: {
                ja: "{amount}%（実効 {effective}%）",
                en: "{amount}% (effective {effective}%)"
            }
        },
        checkbox: {
            preview: { ja: "プレビュー", en: "Preview" }
        },
        button: {
            cancel: { ja: "キャンセル", en: "Cancel" },
            ok: { ja: "OK", en: "OK" }
        },
        tooltip: {
            amount: {
                ja: "変形の大きさ（{min}〜{max}%）。［強度］の倍率が掛かります。",
                en: "How far the shape is distorted ({min}-{max}%). The Strength factor is applied on top."
            },
            strength: {
                ja: "変形量の{percent}%を適用します。",
                en: "Applies {percent}% of the amount."
            },
            preview: {
                ja: "チェックしている間、設定の変更をカンバスに反映します。",
                en: "While checked, every change is applied to the canvas."
            }
        }
    };

    /**
     * テンプレート中の {name} を値で置き換える。自由変形 XML の組み立てに使う（UI 文言は getLabel で差し込む）。
     * @param {string} template - {name} 形式のプレースホルダを含む文字列
     * @param {Object} values - プレースホルダ名をキーにした値のテーブル
     * @returns {string} 置換後の文字列（対応する値が無いプレースホルダはそのまま残る）
     */
    function fillPlaceholders(template, values) {
        return String(template).replace(/\{(\w+)\}/g, function (matched, placeholderName) {
            return (values[placeholderName] == null) ? matched : String(values[placeholderName]);
        });
    }

    // =========================================
    // レイアウト / Layout
    // =========================================

    // UIレイアウト（再利用パーツ） / UI layout (reusable)

    /* ウィンドウ・パネルの余白と間隔 / Window & panel margins and spacing */
    var WINDOW_MARGINS = 16;                 /* ウィンドウ外周の余白 / window margin */
    var WINDOW_SPACING = 12;                 /* ウィンドウ内の要素間隔 / window spacing */
    var PANEL_MARGINS  = [16, 20, 16, 12];   /* パネル余白 [左,上,右,下] / panel margins */
    var PANEL_SPACING  = 12;                 /* パネル内の要素間隔 / panel spacing */
    var COLUMN_SPACING = 12;                 /* 2カラムの間隔 / gap between columns */
    var TAB_MARGINS    = [15, 20, 5, 10];    /* タブ余白 [左,上,右,下] / tab margins */

    /**
     * ウィンドウの共通設定
     * @param {Window} targetWindow - 対象のウィンドウ
     * @param {number} [spacing] - 要素間隔（省略時は WINDOW_SPACING）
     * @returns {void}
     */
    function setupWindow(targetWindow, spacing) {
        targetWindow.orientation = "column";
        targetWindow.alignChildren = "fill";
        targetWindow.margins = WINDOW_MARGINS;
        targetWindow.spacing = (typeof spacing === "number") ? spacing : WINDOW_SPACING;
    }

    /**
     * パネルの共通設定（子は幅いっぱい。ボタンは alignment = "left" で広げない）
     * @param {Panel} targetPanel - 対象のパネル
     * @param {number} [spacing] - 要素間隔（省略時は PANEL_SPACING）
     * @returns {void}
     */
    function setupPanel(targetPanel, spacing) {
        targetPanel.orientation = "column";
        targetPanel.alignChildren = ["fill", "top"];
        targetPanel.alignment = "fill";
        targetPanel.margins = PANEL_MARGINS;
        targetPanel.spacing = (typeof spacing === "number") ? spacing : PANEL_SPACING;
    }

    /**
     * タブの共通設定
     * @param {Tab} targetTab - 対象のタブ
     * @param {number} [spacing] - 要素間隔（省略時は変えない）
     * @returns {void}
     */
    function setupTab(targetTab, spacing) {
        targetTab.orientation = "column";
        targetTab.alignChildren = "fill";
        targetTab.margins = TAB_MARGINS;
        if (typeof spacing === "number") targetTab.spacing = spacing;
    }

    /**
     * 横並びの行グループの共通設定（ボタン列など）。
     * alignment と alignChildren を対で指定し、中のボタンが横に伸びたり天地がずれたりしないようにする
     * @param {Group} rowGroup - 対象のグループ
     * @param {string|string[]} [rowAlignment] - 横方向の alignment（省略時は "left"）。配列ならそのまま使う
     * @param {number} [spacing] - 要素間隔（省略時は PANEL_SPACING）
     * @returns {void}
     */
    function setupRow(rowGroup, rowAlignment, spacing) {
        rowGroup.orientation = "row";
        rowGroup.alignment = (rowAlignment instanceof Array) ? rowAlignment : [rowAlignment || "left", "center"];
        rowGroup.alignChildren = ["left", "center"];
        rowGroup.spacing = (typeof spacing === "number") ? spacing : PANEL_SPACING;
    }

    /**
     * ボタンの高さを指定した px だけ詰める（レイアウトが決まったあとに呼ぶ）
     * @param {Button} targetButton - 対象のボタン
     * @param {number} trimPixels - 詰める量（px）
     * @returns {void}
     */
    function trimButtonHeight(targetButton, trimPixels) {
        /* レイアウト前は size が無い / size is not set until the layout runs */
        if (!targetButton.size) return;
        targetButton.size = [targetButton.size.width, targetButton.size.height - trimPixels];
    }

    // UIレイアウト（再利用パーツ）ここまで / End of the reusable UI layout

    var AMOUNT_SLIDER_WIDTH = 220;           /* 変形量スライダーの幅（px） / amount slider width in pixels */

    // ボタン行（再利用パーツ） / Button row (reusable)

    var BUTTON_ROW_TOP_MARGIN = 5; /* ボタン行の上の余白 / top margin of the button row */
    var BUTTON_ROW_BOTTOM_MARGIN = 14; /* ボタン行の下の余白。ダイアログの下余白と合わせて約30px（Illustrator 標準のダイアログに合わせる） / bottom margin; with the dialog margin about 30px, like Illustrator's own dialogs */
    var BUTTON_ROW_SPACING = 10;   /* ボタンどうしの間隔 / spacing between buttons */
    var BUTTON_ROW_CENTER_MAX_WIDTH = 240; /* 右のボタンだけの行を中央に置く、ダイアログの内側の最大幅（px、左右の余白を除く）。広いダイアログは右揃え / max inner dialog width (px, margins excluded) that centers a right-only row; wider dialogs keep it right-aligned */

    /**
     * ダイアログ下部のボタン行を作る。
     * 通常は「左のグループ・伸びるスペーサー・右のグループ」、centered なら行そのものを左右中央に置く
     * @param {Window|Group|Panel} parent - 行を足す先（ふつうはダイアログ）
     * @param {Object} [rowOptions] - { centered: true } で左右中央に並べる
     * @returns {{rowGroup: Group, leftGroup: Group|null, rightGroup: Group|null}} 行と左右のグループ（centered のときは左右が null）
     */
    function addButtonRow(parent, rowOptions) {
        var isCentered = !!(rowOptions && rowOptions.centered);
        var btnRowGroup = parent.add("group");
        btnRowGroup.orientation = "row";
        btnRowGroup.margins = [0, BUTTON_ROW_TOP_MARGIN, 0, BUTTON_ROW_BOTTOM_MARGIN];
        btnRowGroup.spacing = BUTTON_ROW_SPACING;

        if (isCentered) {
            btnRowGroup.alignment = ["center", "bottom"];
            btnRowGroup.alignChildren = ["center", "center"];
            return { rowGroup: btnRowGroup, leftGroup: null, rightGroup: null };
        }

        btnRowGroup.alignment = ["fill", "bottom"];

        var btnLeftGroup = btnRowGroup.add("group");
        btnLeftGroup.alignChildren = ["left", "center"];
        btnLeftGroup.spacing = BUTTON_ROW_SPACING;

        /* 余りの幅を吸って、右のグループを右端に寄せる / Absorbs the extra width so the right group sits at the right edge */
        var spacer = btnRowGroup.add("group");
        spacer.alignment = ["fill", "fill"];
        spacer.minimumSize.width = 0;

        var btnRightGroup = btnRowGroup.add("group");
        btnRightGroup.alignChildren = ["right", "center"];
        btnRightGroup.spacing = BUTTON_ROW_SPACING;

        return { rowGroup: btnRowGroup, leftGroup: btnLeftGroup, rightGroup: btnRightGroup };
    }

    /**
     * 左のグループにボタンが無い（右のボタンだけの）行を、ダイアログの幅に合わせて揃える。
     * 内側の幅（左右の余白を除く）が BUTTON_ROW_CENTER_MAX_WIDTH 以下なら左右中央、それより広ければ右揃えのまま。
     * 幅はレイアウトが決まるまで分からないので、ダイアログを表示した時点（show イベント）で判定する。
     * ボタンをすべて足したあと、show() の前に呼ぶ。centered で作った行や、左にボタンがある行はそのまま
     * @param {{rowGroup: Group, leftGroup: Group|null, rightGroup: Group|null}} buttonRow - addButtonRow() の戻り値
     * @returns {void}
     */
    function alignRightOnlyButtonRow(buttonRow) {
        if (!buttonRow.leftGroup || buttonRow.leftGroup.children.length > 0) return;
        var dialogWindow = buttonRow.rowGroup.window;
        dialogWindow.addEventListener("show", function () {
            if (!buttonRow.leftGroup) return;
            var btnRowGroup = buttonRow.rowGroup;
            /* 行の幅＝ダイアログの内側の幅（左右の余白を除く）/ The row spans the dialog's inner width (margins excluded) */
            if (!btnRowGroup.size || btnRowGroup.size.width > BUTTON_ROW_CENTER_MAX_WIDTH) return;
            /* 左のグループとスペーサーを外し、右のグループだけを中央に置く / Drop the left group and the spacer so only the right group remains, centered */
            btnRowGroup.remove(buttonRow.leftGroup);
            btnRowGroup.remove(btnRowGroup.children[0]); /* 左のグループを外すと先頭はスペーサー / the spacer is first once the left group is gone */
            btnRowGroup.alignment = ["center", "bottom"];
            btnRowGroup.alignChildren = ["center", "center"];
            buttonRow.leftGroup = null;
            dialogWindow.layout.layout(true);
        });
    }

    // ボタン行（再利用パーツ）ここまで / End of the reusable button row

    // UI の明暗（再利用パーツ） / UI theme (reusable)

    /**
     * UI がダークテーマかどうかを判定する（Illustrator は uiBrightness、InDesign は uiBrightnessPreference）
     * @returns {boolean} ダークなら true。取得できない環境では false（明るいUI扱い）
     */
    function isDarkUI() {
        try {
            if (app.preferences && app.preferences.getRealPreference) {
                return app.preferences.getRealPreference("uiBrightness") <= 0.5; /* Illustrator */
            }
            return app.generalPreferences.uiBrightnessPreference <= 0.5; /* InDesign */
        } catch (e) {
            return false;
        }
    }

    // UI の明暗（再利用パーツ）ここまで / End of the reusable UI theme

    // バージョン表示（再利用パーツ） / Version footer (reusable)

    var VERSION_FOOTER_TOP_MARGIN = 4;    /* バージョンの行の上に足す余白（px。ウィンドウの間隔に足す）/ extra space above the version row, added to the window spacing */
    var VERSION_FOOTER_BOTTOM_MARGIN = 8; /* バージョンの行の下の余白（px。ウィンドウの下余白をこの値にする）/ space below the version row (replaces the window's bottom margin) */
    var VERSION_FOOTER_PIXEL_SIZE = 1;    /* ドット1つの大きさ（px）/ size of one dot (px) */
    var VERSION_FOOTER_LETTER_GAP = 1;    /* 字の間（ドット）/ gap between glyphs (dots) */
    var VERSION_FOOTER_BRAND = "DTP Transit"; /* 右下に出す名前（字形にある文字だけ）/ name shown at the bottom right (glyph characters only) */
    var VERSION_FOOTER_COLOR = isDarkUI() ? [0.45, 0.45, 0.45, 1] : [0.62, 0.62, 0.62, 1]; /* 文字の色（ディム表示に近い灰色）/ text color, a gray close to the dimmed look */

    /* 字形：Sigi 7px Regular（Rasmus Andersson、CC0。https://github.com/rsms/sigi-pixel-font）の大文字・数字・「. - _ +」・空白を
       9 行のドット（# が点。上7行が大文字の高さ、下2行は小文字の下に出る部分）に写したもの。Sigi に小文字が無いので、a〜z は同じ大きさで描き足した。I は l と見分けるよう上下に横棒を足した
       / Glyphs: uppercase, digits, ". - _ +" and space from Sigi 7px Regular by Rasmus Andersson (CC0, https://github.com/rsms/sigi-pixel-font),
         nine rows each ("#" is a dot; seven rows of cap height plus two for descenders). Sigi has no lowercase, so a-z were drawn to match. I has top and bottom bars to tell it from l */
    var VERSION_FOOTER_GLYPH_HEIGHT = 9;  /* 字の高さ（ドット。下2行は g・j・p・q・y の下に出る部分）/ glyph height (dots), including two descender rows */
    var VERSION_FOOTER_GLYPHS = {
        "A": [".###.", "#...#", "#...#", "#####", "#...#", "#...#", "#...#", ".....", "....."],
        "B": ["####.", "#...#", "#...#", "####.", "#...#", "#...#", "####.", ".....", "....."],
        "C": [".###.", "#...#", "#....", "#....", "#....", "#...#", ".###.", ".....", "....."],
        "D": ["####.", "#...#", "#...#", "#...#", "#...#", "#...#", "####.", ".....", "....."],
        "E": ["#####", "#....", "#....", "####.", "#....", "#....", "#####", ".....", "....."],
        "F": ["#####", "#....", "#....", "####.", "#....", "#....", "#....", ".....", "....."],
        "G": [".###.", "#...#", "#....", "#..##", "#...#", "#...#", ".###.", ".....", "....."],
        "H": ["#...#", "#...#", "#...#", "#####", "#...#", "#...#", "#...#", ".....", "....."],
        "I": ["###", ".#.", ".#.", ".#.", ".#.", ".#.", "###", "...", "..."],
        "J": ["....#", "....#", "....#", "....#", "....#", "#...#", ".###.", ".....", "....."],
        "K": ["#...#", "#..#.", "#.#..", "##...", "#.#..", "#..#.", "#...#", ".....", "....."],
        "L": ["#...", "#...", "#...", "#...", "#...", "#...", "####", "....", "...."],
        "M": ["#...#", "##.##", "#.#.#", "#...#", "#...#", "#...#", "#...#", ".....", "....."],
        "N": ["#...#", "#...#", "##..#", "#.#.#", "#..##", "#...#", "#...#", ".....", "....."],
        "O": [".###.", "#...#", "#...#", "#...#", "#...#", "#...#", ".###.", ".....", "....."],
        "P": ["####.", "#...#", "#...#", "####.", "#....", "#....", "#....", ".....", "....."],
        "Q": [".###.", "#...#", "#...#", "#...#", "#...#", "#..##", ".####", ".....", "....."],
        "R": ["####.", "#...#", "#...#", "####.", "#.#..", "#..#.", "#...#", ".....", "....."],
        "S": [".###.", "#...#", "#....", ".###.", "....#", "#...#", ".###.", ".....", "....."],
        "T": ["#####", "..#..", "..#..", "..#..", "..#..", "..#..", "..#..", ".....", "....."],
        "U": ["#...#", "#...#", "#...#", "#...#", "#...#", "#...#", ".###.", ".....", "....."],
        "V": ["#...#", "#...#", "#...#", ".#.#.", ".#.#.", "..#..", "..#..", ".....", "....."],
        "W": ["#..#..#", "#..#..#", "#..#..#", "#..#..#", "#..#..#", "#..#..#", ".##.##.", ".......", "......."],
        "X": ["#...#", "#...#", ".#.#.", "..#..", ".#.#.", "#...#", "#...#", ".....", "....."],
        "Y": ["#...#", "#...#", ".#.#.", "..#..", "..#..", "..#..", "..#..", ".....", "....."],
        "Z": ["#####", "....#", "...#.", "..#..", ".#...", "#....", "#####", ".....", "....."],
        "a": ["....", "....", ".##.", "...#", ".###", "#..#", ".###", "....", "...."],
        "b": ["#...", "#...", "###.", "#..#", "#..#", "#..#", "###.", "....", "...."],
        "c": ["....", "....", ".###", "#...", "#...", "#...", ".###", "....", "...."],
        "d": ["...#", "...#", ".###", "#..#", "#..#", "#..#", ".###", "....", "...."],
        "e": ["....", "....", ".##.", "#..#", "####", "#...", ".###", "....", "...."],
        "f": ["..#", ".#.", "###", ".#.", ".#.", ".#.", ".#.", "...", "..."],
        "g": ["....", "....", ".###", "#..#", "#..#", "#..#", ".###", "...#", "###."],
        "h": ["#...", "#...", "###.", "#..#", "#..#", "#..#", "#..#", "....", "...."],
        "i": ["#", ".", "#", "#", "#", "#", "#", ".", "."],
        "j": [".#", "..", ".#", ".#", ".#", ".#", ".#", ".#", "#."],
        "k": ["#...", "#...", "#..#", "#.#.", "##..", "#.#.", "#..#", "....", "...."],
        "l": ["#.", "#.", "#.", "#.", "#.", "#.", ".#", "..", ".."],
        "m": [".....", ".....", "####.", "#.#.#", "#.#.#", "#.#.#", "#.#.#", ".....", "....."],
        "n": ["....", "....", "###.", "#..#", "#..#", "#..#", "#..#", "....", "...."],
        "o": ["....", "....", ".##.", "#..#", "#..#", "#..#", ".##.", "....", "...."],
        "p": ["....", "....", "###.", "#..#", "#..#", "#..#", "###.", "#...", "#..."],
        "q": ["....", "....", ".###", "#..#", "#..#", "#..#", ".###", "...#", "...#"],
        "r": ["...", "...", "#.#", "##.", "#..", "#..", "#..", "...", "..."],
        "s": ["....", "....", ".###", "#...", ".##.", "...#", "###.", "....", "...."],
        "t": ["...", ".#.", "###", ".#.", ".#.", ".#.", ".##", "...", "..."],
        "u": ["....", "....", "#..#", "#..#", "#..#", "#..#", ".###", "....", "...."],
        "v": [".....", ".....", "#...#", "#...#", ".#.#.", ".#.#.", "..#..", ".....", "....."],
        "w": [".....", ".....", "#...#", "#...#", "#.#.#", "#.#.#", ".#.#.", ".....", "....."],
        "x": ["....", "....", "#..#", "#..#", ".##.", "#..#", "#..#", "....", "...."],
        "y": ["....", "....", "#..#", "#..#", "#..#", "#..#", ".###", "...#", "###."],
        "z": ["....", "....", "####", "...#", ".##.", "#...", "####", "....", "...."],
        "0": [".###.", "#...#", "#...#", "#...#", "#...#", "#...#", ".###.", ".....", "....."],
        "1": [".#.", "##.", ".#.", ".#.", ".#.", ".#.", "###", "...", "..."],
        "2": [".###.", "#...#", "....#", "...#.", "..#..", ".#...", "#####", ".....", "....."],
        "3": [".###.", "#...#", "....#", "..##.", "....#", "#...#", ".###.", ".....", "....."],
        "4": ["...#.", "..##.", ".#.#.", "#..#.", "#####", "...#.", "...#.", ".....", "....."],
        "5": ["#####", "#....", "####.", "....#", "....#", "#...#", ".###.", ".....", "....."],
        "6": [".###.", "#...#", "#....", "####.", "#...#", "#...#", ".###.", ".....", "....."],
        "7": ["#####", "....#", "....#", "...#.", "...#.", "..#..", "..#..", ".....", "....."],
        "8": [".###.", "#...#", "#...#", ".###.", "#...#", "#...#", ".###.", ".....", "....."],
        "9": [".###.", "#...#", "#...#", ".####", "....#", "#...#", ".###.", ".....", "....."],
        ".": [".", ".", ".", ".", ".", ".", "#", ".", "."],
        "-": ["...", "...", "...", "###", "...", "...", "...", "...", "..."],
        "_": ["....", "....", "....", "....", "....", "....", "####", "....", "...."],
        "+": [".....", "..#..", "..#..", "#####", "..#..", "..#..", ".....", ".....", "....."],
        " ": ["...", "...", "...", "...", "...", "...", "...", "...", "..."]
    };

    /**
     * ウィンドウの下端の左にスクリプト名とバージョン（SCRIPT_NAME・SCRIPTMETA の Version）、右に VERSION_FOOTER_BRAND を小さく薄く入れる。部品をすべて足したあと、show() の直前に呼ぶ。
     * 直前の行（ボタン行など）の下余白を 0 にし、ウィンドウの下余白を VERSION_FOOTER_BOTTOM_MARGIN にする。
     * InDesign の ScriptUI は文字サイズの指定を無視するので、onDraw でドットを並べて描く（UITheme の isDarkUI() を使う）
     * @param {Window} targetWindow - ダイアログまたはパレット（縦並び）
     * @returns {Group|null} バージョンを描くグループ。すでに足してあれば null
     */
    function addVersionFooter(targetWindow) {
        if (targetWindow.versionFooter) return null;

        /* ボタン行の下余白（BUTTON_ROW_BOTTOM_MARGIN）は、この行が引き受ける / this row takes over the button row's bottom margin */
        var lastChild = targetWindow.children[targetWindow.children.length - 1];
        if (lastChild && lastChild.type === "group") {
            var rowMargins = lastChild.margins;
            lastChild.margins = [rowMargins[0], rowMargins[1], rowMargins[2], 0];
        }
        var windowMargins = targetWindow.margins;
        targetWindow.margins = [windowMargins[0], windowMargins[1], windowMargins[2], VERSION_FOOTER_BOTTOM_MARGIN];

        var footerGroup = targetWindow.add("group");
        footerGroup.orientation = "row";
        footerGroup.alignment = ["fill", "bottom"];
        footerGroup.alignChildren = ["left", "center"];
        footerGroup.margins = [0, VERSION_FOOTER_TOP_MARGIN, 0, 0];

        /* 左は「スクリプト名 バージョン」。字形に無い文字（日本語など）を含む名前や、幅が足りないときはバージョンだけ。
           左の欄は余りの幅まで伸ばし、ダイアログの幅はバージョンの分しか求めない（名前でダイアログを広げない）
           / Left: "script name version", or just the version when the name has characters without glyphs (e.g. Japanese)
             or does not fit. The left area takes the extra width and only asks for the version's width, so the name never widens the dialog */
        var versionText = getVersionInfoValue("version");
        var leftCandidates = [versionText];
        if (typeof SCRIPT_NAME === "string" && hasVersionFooterGlyphs(SCRIPT_NAME)) leftCandidates.unshift(SCRIPT_NAME + " " + versionText);
        var versionCanvas = addVersionFooterCanvas(footerGroup, leftCandidates);
        versionCanvas.alignment = ["fill", "center"];
        bindVersionInfoClick(versionCanvas); /* クリックで「このスクリプトについて」を開く / click opens About This Script */
        var brandCanvas = addVersionFooterCanvas(footerGroup, [VERSION_FOOTER_BRAND]);
        brandCanvas.alignment = ["right", "center"];
        brandCanvas.maximumSize = brandCanvas.preferredSize;
        targetWindow.versionFooter = footerGroup;
        return versionCanvas;
    }

    /**
     * 文字列のすべての文字に字形があるかを返す
     * @param {string} dotText - 文字列
     * @returns {boolean} すべてあれば true
     */
    function hasVersionFooterGlyphs(dotText) {
        for (var i = 0; i < dotText.length; i++) {
            if (!VERSION_FOOTER_GLYPHS.hasOwnProperty(dotText.charAt(i))) return false;
        }
        return dotText.length > 0;
    }

    /**
     * ドットで文字列を描くグループを足す。候補のうち、欄の幅に収まる最初のものを描く
     * @param {Group} parentGroup - 足す先
     * @param {string[]} dotTexts - 描く文字列の候補（長い順。いちばん短いものの幅を欄の幅として求める）
     * @returns {Group} 描くグループ
     */
    function addVersionFooterCanvas(parentGroup, dotTexts) {
        var dotCanvas = parentGroup.add("group");
        var shortestText = dotTexts[dotTexts.length - 1];
        dotCanvas.preferredSize = [measureVersionFooterDots(shortestText) * VERSION_FOOTER_PIXEL_SIZE, VERSION_FOOTER_GLYPH_HEIGHT * VERSION_FOOTER_PIXEL_SIZE];
        dotCanvas.helpTip = dotTexts[0];
        dotCanvas.onDraw = function () {
            var availableWidth = this.size ? this.size.width : 0;
            var drawText = shortestText;
            for (var i = 0; i < dotTexts.length; i++) {
                if (measureVersionFooterDots(dotTexts[i]) * VERSION_FOOTER_PIXEL_SIZE <= availableWidth) {
                    drawText = dotTexts[i];
                    break;
                }
            }
            drawVersionFooterDots(this.graphics, drawText);
        };
        return dotCanvas;
    }

    /**
     * 文字列の幅をドットの数で返す（字形に無い文字は数えない）
     * @param {string} versionText - 文字列
     * @returns {number} 幅（ドット）
     */
    function measureVersionFooterDots(versionText) {
        var dotCount = 0;
        for (var i = 0; i < versionText.length; i++) {
            var glyphRows = VERSION_FOOTER_GLYPHS[versionText.charAt(i)];
            if (!glyphRows) continue;
            if (dotCount > 0) dotCount += VERSION_FOOTER_LETTER_GAP;
            dotCount += glyphRows[0].length;
        }
        return dotCount;
    }

    /**
     * 文字列をドットで描く。横に続くドットは1つの四角にまとめて塗る
     * @param {ScriptUIGraphics} canvasGraphics - 描く先の graphics
     * @param {string} versionText - 文字列
     * @returns {void}
     */
    function drawVersionFooterDots(canvasGraphics, versionText) {
        var footerBrush = canvasGraphics.newBrush(canvasGraphics.BrushType.SOLID_COLOR, VERSION_FOOTER_COLOR);
        var dotSize = VERSION_FOOTER_PIXEL_SIZE;
        var cursorDots = 0;
        canvasGraphics.newPath();
        for (var i = 0; i < versionText.length; i++) {
            var glyphRows = VERSION_FOOTER_GLYPHS[versionText.charAt(i)];
            if (!glyphRows) continue;
            if (cursorDots > 0) cursorDots += VERSION_FOOTER_LETTER_GAP;
            for (var row = 0; row < glyphRows.length; row++) {
                var rowText = glyphRows[row];
                var runStart = -1;
                for (var col = 0; col <= rowText.length; col++) {
                    var isDot = col < rowText.length && rowText.charAt(col) === "#";
                    if (isDot && runStart < 0) runStart = col;
                    if (!isDot && runStart >= 0) {
                        canvasGraphics.rectPath((cursorDots + runStart) * dotSize, row * dotSize, (col - runStart) * dotSize, dotSize);
                        runStart = -1;
                    }
                }
            }
            cursorDots += glyphRows[0].length;
        }
        canvasGraphics.fillPath(footerBrush);
    }

    // -----------------------------------------
    // このスクリプトについて / About this script
    // -----------------------------------------
    /* 左下のスクリプト名・バージョンをクリックすると開く。SCRIPTMETA の項目を getScriptMetaValue() で直接読み（スクリプト情報の部品）、
       この部品だけで動くよう、文言（VERSION_INFO_LABELS）とレイアウトの値も部品の中に持つ
       Opened by clicking the name and version at the bottom left. Reads the SCRIPTMETA fields directly with getScriptMetaValue(),
       and keeps its own labels and layout values so the part works on its own */

    var VERSION_INFO_LANG = (String($.locale || "").indexOf("ja") === 0) ? "ja" : "en"; /* 文言の言語 / label language */
    var VERSION_INFO_IS_INDESIGN = (String(app.name).indexOf("InDesign") >= 0);         /* InDesign で動いているか / running in InDesign */
    /* 実行中のスクリプトのファイル。ボタンを押すころには $.fileName が別のものを指すことがあるので、読み込んだ時点で控える
       The running script file, captured at load time; $.fileName may point elsewhere by the time the button is clicked */
    var VERSION_INFO_SCRIPT_FILE = new File($.fileName);
    var VERSION_INFO_REVEAL_APP_PATH = "/Applications/RevealInFinder.app";   /* Finder で選択表示する補助アプリ / helper app that reveals a file in the Finder */
    var VERSION_INFO_REVEAL_PATH_FILE = "/tmp/illustrator_reveal_path.txt";  /* 補助アプリが読むパス（アプリの旧名のまま。変えると読めない）/ path the helper reads (keeps the app's old name) */
    var VERSION_INFO_FILE_VIEWER_APP_PATH = "/Applications/OpenInFileViewer.app";   /* Path Finder が起動中なら Path Finder、そうでなければ Finder で選択表示する補助アプリ / helper app that reveals a file in Path Finder when it is running, otherwise in the Finder */
    var VERSION_INFO_FILE_VIEWER_PATH_FILE = "/tmp/open_in_file_viewer_path.txt"; /* OpenInFileViewer.app が読むパス / path the helper reads */

    var VERSION_INFO_WINDOW_MARGINS = 16;               /* ウィンドウの余白 / window margin */
    var VERSION_INFO_WINDOW_SPACING = 12;               /* ウィンドウ内の間隔 / window spacing */
    var VERSION_INFO_PANEL_MARGINS = [16, 20, 16, 12];  /* パネルの余白 [左,上,右,下] / panel margins */
    var VERSION_INFO_ROW_SPACING = 6;                   /* 項目名と値の間隔 / gap between a label and its value */
    var VERSION_INFO_BUTTON_SPACING = 10;               /* ボタンどうしの間隔 / gap between buttons */
    var VERSION_INFO_BUTTON_ROW_MARGINS = [0, 5, 0, 14]; /* ボタン行の余白（Illustrator 標準のダイアログに合わせる）/ button row margins */
    var VERSION_INFO_COPY_BUTTON_SIZE = 22;             /* コピーボタンの一辺 / copy button size */
    /* コピーボタンの配色。∧∨（ステップボタン）と同じく、背景に重ねる半透明 / Copy button colors, translucent overlays like the stepper */
    var VERSION_INFO_COPY_FILL_COLOR    = isDarkUI() ? [0, 0, 0, 0.10] : [1, 1, 1, 0.50]; /* 地 / background */
    var VERSION_INFO_COPY_FRAME_COLOR   = isDarkUI() ? [1, 1, 1, 0.12] : [0, 0, 0, 0.15]; /* 枠線 / frame */
    var VERSION_INFO_COPY_PRESSED_COLOR = isDarkUI() ? [1, 1, 1, 0.12] : [0, 0, 0, 0.13]; /* 押下中 / pressed */
    var VERSION_INFO_COPY_ICON_COLOR    = isDarkUI() ? [1, 1, 1, 0.85] : [0, 0, 0, 0.70]; /* アイコン / icon */

    var VERSION_INFO_LABELS = {
        dialog: {
            title: { ja: "このスクリプトについて", en: "About This Script" }
        },
        panel: {
            generalInfo: { ja: "基本情報", en: "General" },
            links: { ja: "リンク", en: "Links" }
        },
        fieldLabel: {
            scriptName: { ja: "スクリプト名", en: "Script Name" },
            scriptFeature: { ja: "機能", en: "Feature" },
            scriptVersion: { ja: "バージョン", en: "Version" }
        },
        button: {
            openReadme: { ja: "README", en: "README" },
            openSourceCode: { ja: "ソースコード", en: "Source Code" },
            openArticle: { ja: "記事（note）", en: "Article (note)" },
            revealInFinder: { ja: "Finder に表示", en: "Show in Finder" },
            revealInExplorer: { ja: "エクスプローラーに表示", en: "Show in Explorer" },
            close: { ja: "閉じる", en: "Close" }
        },
        tooltip: {
            versionInfo: { ja: "クリックで、このスクリプトについての情報を表示", en: "Click for info about this script" },
            copyScriptName: { ja: "スクリプト名をコピー", en: "Copy Script Name" }
        },
        alert: {
            copyFailed: { ja: "スクリプト名をコピーできませんでした。", en: "Could not copy the script name." }
        }
    };

    /**
     * VERSION_INFO_LABELS の文言を今の言語で返す
     * @param {Object} labelEntry - { ja, en }
     * @returns {string} 文言
     */
    function getVersionInfoLabel(labelEntry) {
        return labelEntry[VERSION_INFO_LANG] || labelEntry.en;
    }

    /**
     * 「このスクリプトについて」とフッターに出す値を返す。SCRIPTMETA の項目を getScriptMetaValue() で直接読み、名前は SCRIPT_NAME。
     * getScriptMetaValue() が無いスクリプトは従来の SCRIPT_* を typeof で読む（未定義でも例外にならない）
     * @param {string} variableKey - "name" / "version" / "feature" / "readme" / "source" / "article"
     * @returns {string} 値（バージョンは「v1.2.0」の形）。無ければ空文字
     */
    function getVersionInfoValue(variableKey) {
        var infoValue = "";
        if (variableKey === "name") {
            infoValue = (typeof SCRIPT_NAME !== "undefined") ? SCRIPT_NAME : "";
        } else if (typeof getScriptMetaValue === "function") {
            var isJapanese = (VERSION_INFO_LANG === "ja");
            if (variableKey === "version") infoValue = getScriptMetaValue("Version") ? "v" + getScriptMetaValue("Version") : "";
            else if (variableKey === "feature") infoValue = getScriptMetaValue("Name");
            else if (variableKey === "readme") infoValue = getScriptMetaValue(isJapanese ? "X-com.swwwitch-README-JA" : "X-com.swwwitch-README-EN");
            else if (variableKey === "source") infoValue = getScriptMetaValue("X-com.swwwitch-Source-URL");
            else if (variableKey === "article") infoValue = getScriptMetaValue("X-com.swwwitch-Article-URL");
        } else {
            if (variableKey === "version") infoValue = (typeof SCRIPT_VERSION !== "undefined") ? SCRIPT_VERSION : "";
            else if (variableKey === "feature") infoValue = (typeof SCRIPT_DESCRIPTION_JA !== "undefined") ? SCRIPT_DESCRIPTION_JA : "";
            else if (variableKey === "readme") {
                if (VERSION_INFO_LANG === "ja") infoValue = (typeof SCRIPT_README_JA !== "undefined") ? SCRIPT_README_JA : "";
                else infoValue = (typeof SCRIPT_README_EN !== "undefined") ? SCRIPT_README_EN : "";
            }
            else if (variableKey === "source") infoValue = (typeof SCRIPT_SOURCE_URL !== "undefined") ? SCRIPT_SOURCE_URL : "";
            else if (variableKey === "article") infoValue = (typeof SCRIPT_ARTICLE_URL !== "undefined") ? SCRIPT_ARTICLE_URL : "";
        }
        return (infoValue === undefined || infoValue === null) ? "" : String(infoValue);
    }

    /**
     * 左下のスクリプト名・バージョンをクリックしたら、「このスクリプトについて」のダイアログを開くようにする
     * @param {Group} versionCanvas - addVersionFooterCanvas() で作った左の欄
     * @returns {void}
     */
    function bindVersionInfoClick(versionCanvas) {
        versionCanvas.helpTip = getVersionInfoLabel(VERSION_INFO_LABELS.tooltip.versionInfo);
        /* mousedown で開くと、離したときのイベントが閉じたあとの欄に届くので mouseup で開く
           Open on mouseup so the release does not land on the footer after the dialog closes */
        versionCanvas.addEventListener("mouseup", function () {
            showVersionInfoDialog(versionCanvas.window.type === "palette");
        });
    }

    /**
     * 「このスクリプトについて」のダイアログを開く。スクリプト名（コピーボタン付き）・機能・バージョンの［基本情報］パネル、
     * README・ソースコード・記事を開く［リンク］パネル、［Finder に表示］［閉じる］を並べる
     * @param {boolean} isFromPalette - 常駐パレットから開いたなら true（Illustrator のコピーを BridgeTalk 経由にする）
     * @returns {void}
     */
    function showVersionInfoDialog(isFromPalette) {
        var infoDialog = new Window("dialog", getVersionInfoLabel(VERSION_INFO_LABELS.dialog.title));
        infoDialog.orientation = "column";
        infoDialog.alignChildren = "fill";
        infoDialog.margins = VERSION_INFO_WINDOW_MARGINS;
        infoDialog.spacing = VERSION_INFO_WINDOW_SPACING;

        var infoPanel = addVersionInfoPanel(infoDialog, VERSION_INFO_LABELS.panel.generalInfo);
        /* コピーボタンはスクリプト名だけ / Only the script name gets a copy button */
        addVersionInfoRow(infoPanel, VERSION_INFO_LABELS.fieldLabel.scriptName, getVersionInfoValue("name"), isFromPalette);
        /* 機能は README の見出しで日本語だけなので、日本語の画面だけに出す / The feature is the Japanese README title, shown only in the Japanese UI */
        if (VERSION_INFO_LANG === "ja" && getVersionInfoValue("feature") !== "") {
            addVersionInfoRow(infoPanel, VERSION_INFO_LABELS.fieldLabel.scriptFeature, getVersionInfoValue("feature"), null);
        }
        addVersionInfoRow(infoPanel, VERSION_INFO_LABELS.fieldLabel.scriptVersion, getVersionInfoValue("version"), null);
        alignVersionInfoLabels(infoPanel);

        /* URL が無いボタンはディム表示にして、並びはスクリプトごとに変えない / Dim buttons without a URL; keep the same buttons everywhere */
        var linksPanel = addVersionInfoPanel(infoDialog, VERSION_INFO_LABELS.panel.links);
        var linkButtonRow = linksPanel.add("group");
        linkButtonRow.orientation = "row";
        linkButtonRow.alignment = ["left", "center"];
        linkButtonRow.alignChildren = ["left", "center"];
        linkButtonRow.spacing = VERSION_INFO_BUTTON_SPACING;
        addVersionInfoLinkButton(infoDialog, linkButtonRow, VERSION_INFO_LABELS.button.openReadme, getVersionInfoValue("readme"));
        addVersionInfoLinkButton(infoDialog, linkButtonRow, VERSION_INFO_LABELS.button.openSourceCode, getVersionInfoValue("source"));
        addVersionInfoLinkButton(infoDialog, linkButtonRow, VERSION_INFO_LABELS.button.openArticle, getVersionInfoValue("article"));

        /* ボタン行：左に［Finder に表示］、右に［閉じる］ / Button row: Show in Finder at the left, Close at the right */
        var buttonRow = infoDialog.add("group");
        buttonRow.orientation = "row";
        buttonRow.alignment = ["fill", "bottom"];
        buttonRow.alignChildren = ["left", "center"];
        buttonRow.margins = VERSION_INFO_BUTTON_ROW_MARGINS;
        buttonRow.spacing = VERSION_INFO_BUTTON_SPACING;
        var revealLabel = (File.fs === "Windows") ? VERSION_INFO_LABELS.button.revealInExplorer : VERSION_INFO_LABELS.button.revealInFinder;
        var revealButton = buttonRow.add("button", undefined, getVersionInfoLabel(revealLabel));
        if (VERSION_INFO_SCRIPT_FILE.exists) {
            revealButton.helpTip = VERSION_INFO_SCRIPT_FILE.fsName;
            revealButton.onClick = function () {
                revealVersionInfoScriptFile(VERSION_INFO_SCRIPT_FILE);
                infoDialog.close();
            };
        } else {
            revealButton.enabled = false;
        }
        /* 余りの幅を吸って、［閉じる］を右端に寄せる / Absorbs the extra width so Close sits at the right edge */
        var buttonSpacer = buttonRow.add("group");
        buttonSpacer.alignment = ["fill", "fill"];
        buttonSpacer.minimumSize.width = 0;
        var closeButton = buttonRow.add("button", undefined, getVersionInfoLabel(VERSION_INFO_LABELS.button.close), { name: "ok" });
        closeButton.alignment = ["right", "center"];
        /* return でも esc でも閉じる / Close with both Return and Esc */
        infoDialog.defaultElement = closeButton;
        infoDialog.cancelElement = closeButton;
        infoDialog.onShow = function () {
            pinVersionInfoCopyButton(infoPanel);
        };
        infoDialog.show();
    }

    /**
     * 「このスクリプトについて」のダイアログにパネルを足す
     * @param {Window} infoDialog - 足す先のダイアログ
     * @param {Object} titleEntry - パネル名の文言 { ja, en }
     * @returns {Panel} パネル
     */
    function addVersionInfoPanel(infoDialog, titleEntry) {
        var infoPanel = infoDialog.add("panel", undefined, getVersionInfoLabel(titleEntry));
        infoPanel.orientation = "column";
        infoPanel.alignChildren = ["fill", "top"];
        infoPanel.alignment = "fill";
        infoPanel.margins = VERSION_INFO_PANEL_MARGINS;
        infoPanel.spacing = VERSION_INFO_WINDOW_SPACING;
        return infoPanel;
    }

    /**
     * ［基本情報］パネルに「項目名 : 値」の1行を足す（値は見せるだけなので statictext）
     * @param {Panel} infoPanel - 足す先のパネル
     * @param {Object} labelEntry - 項目名の文言 { ja, en }
     * @param {string} valueText - 表示する値
     * @param {boolean|null} copyFromPalette - 値の右にコピーボタンを置くなら true / false（常駐パレットから開いたか）、置かないなら null
     * @returns {StaticText} 値の statictext
     */
    function addVersionInfoRow(infoPanel, labelEntry, valueText, copyFromPalette) {
        var infoRow = infoPanel.add("group");
        infoRow.orientation = "row";
        infoRow.alignment = ["fill", "center"];
        infoRow.alignChildren = ["left", "center"];
        infoRow.spacing = VERSION_INFO_ROW_SPACING;
        /* 項目名のコロンは日本語が「 :」、英語が「:」 / Colon: " :" in Japanese, ":" in English */
        var rowLabel = infoRow.add("statictext", undefined, getVersionInfoLabel(labelEntry) + (VERSION_INFO_LANG === "ja" ? " :" : ":"));
        rowLabel.justify = "right";
        var valueLabel = infoRow.add("statictext", undefined, valueText);
        if (copyFromPalette === null) return valueLabel;
        /* statictext の fill では伸びないことがあるので、伸びるスペーサーでコピーボタンをパネルの右端に寄せる
           A stretching spacer (statictext fill is unreliable) pushes the copy button to the panel's right edge */
        var copySpacer = infoRow.add("group");
        copySpacer.alignment = ["fill", "fill"];
        copySpacer.minimumSize.width = 0;
        infoRow.copyButton = addVersionInfoCopyButton(infoRow, valueLabel, copyFromPalette);
        return valueLabel;
    }

    /**
     * コピーボタンを［基本情報］パネルの右端に置き直す（表示時、レイアウトが決まったあとに呼ぶ）。
     * 行の fill・スペーサーだけでは、項目の値が短い行がパネルの幅まで伸びないことがあるので、行の幅とボタンの位置を直接入れる
     * @param {Panel} infoPanel - ［基本情報］パネル
     * @returns {void}
     */
    function pinVersionInfoCopyButton(infoPanel) {
        var innerWidth = infoPanel.size.width - VERSION_INFO_PANEL_MARGINS[0] - VERSION_INFO_PANEL_MARGINS[2];
        for (var i = 0; i < infoPanel.children.length; i++) {
            var infoRow = infoPanel.children[i];
            if (!infoRow.copyButton || !infoRow.size || infoRow.size.width >= innerWidth) continue;
            infoRow.size = [innerWidth, infoRow.size.height];
            infoRow.copyButton.location = [innerWidth - infoRow.copyButton.size.width, infoRow.copyButton.location[1]];
        }
    }

    /**
     * ［基本情報］パネルの項目名を、いちばん長いものの幅にそろえる
     * @param {Panel} infoPanel - 対象のパネル
     * @returns {void}
     */
    function alignVersionInfoLabels(infoPanel) {
        var rowLabels = [];
        var labelWidth = 0;
        for (var i = 0; i < infoPanel.children.length; i++) {
            var rowLabel = infoPanel.children[i].children[0]; /* 行の先頭は項目名 / each row starts with its label */
            rowLabels.push(rowLabel);
            labelWidth = Math.max(labelWidth, rowLabel.graphics.measureString(rowLabel.text)[0]);
        }
        for (var j = 0; j < rowLabels.length; j++) {
            rowLabels[j].preferredSize.width = Math.ceil(labelWidth) + 2;
        }
    }

    /**
     * URL を開くボタンを足す。URL が無ければディム表示にする。開いたらダイアログは閉じる
     * @param {Window} infoDialog - ボタンを置くダイアログ
     * @param {Group} buttonGroup - 足す先のグループ
     * @param {Object} labelEntry - ボタンの文言 { ja, en }
     * @param {string} targetUrl - 開く URL（空ならディム表示）
     * @returns {void}
     */
    function addVersionInfoLinkButton(infoDialog, buttonGroup, labelEntry, targetUrl) {
        var linkButton = buttonGroup.add("button", undefined, getVersionInfoLabel(labelEntry));
        if (!targetUrl) {
            linkButton.enabled = false;
            return;
        }
        linkButton.helpTip = targetUrl;
        linkButton.onClick = function () {
            openVersionInfoUrl(targetUrl);
            infoDialog.close();
        };
    }

    /**
     * 値をクリップボードへコピーするアイコンのボタンを足す。コピーしたらアイコンをチェックマークに変え、ポインタが外れたら戻す
     * @param {Group} infoRow - 足す先の行
     * @param {StaticText} valueLabel - コピーする値の statictext
     * @param {boolean} isFromPalette - 常駐パレットから開いたなら true
     * @returns {Group} ボタンとして使う group
     */
    function addVersionInfoCopyButton(infoRow, valueLabel, isFromPalette) {
        var buttonSize = VERSION_INFO_COPY_BUTTON_SIZE;
        var copyButton = infoRow.add("group");
        copyButton.preferredSize = [buttonSize, buttonSize];
        copyButton.minimumSize = [buttonSize, buttonSize];
        copyButton.maximumSize = [buttonSize, buttonSize];
        copyButton.helpTip = getVersionInfoLabel(VERSION_INFO_LABELS.tooltip.copyScriptName);
        copyButton.isPressed = false;
        copyButton.isCopied = false;

        copyButton.onDraw = function () {
            var buttonGraphics = copyButton.graphics;
            var fillColor = copyButton.isPressed ? VERSION_INFO_COPY_PRESSED_COLOR : VERSION_INFO_COPY_FILL_COLOR;
            buttonGraphics.newPath();
            buttonGraphics.rectPath(0, 0, buttonSize, buttonSize);
            buttonGraphics.fillPath(buttonGraphics.newBrush(buttonGraphics.BrushType.SOLID_COLOR, fillColor));
            buttonGraphics.newPath();
            buttonGraphics.rectPath(0.5, 0.5, buttonSize - 1, buttonSize - 1);
            buttonGraphics.strokePath(buttonGraphics.newPen(buttonGraphics.PenType.SOLID_COLOR, VERSION_INFO_COPY_FRAME_COLOR, 1));
            if (copyButton.isCopied) drawVersionInfoCheckIcon(buttonGraphics, buttonSize);
            else drawVersionInfoCopyIcon(buttonGraphics, buttonSize);
        };

        /**
         * 状態を変えて描き直す（group には notify() が無いので隠して再表示する）
         * @param {boolean} isPressed - 押下中なら true
         * @param {boolean} isCopied - コピー済みなら true
         * @returns {void}
         */
        function repaint(isPressed, isCopied) {
            if (copyButton.isPressed === isPressed && copyButton.isCopied === isCopied) return;
            copyButton.isPressed = isPressed;
            copyButton.isCopied = isCopied;
            copyButton.hide();
            copyButton.show();
        }
        copyButton.addEventListener("mousedown", function () { repaint(true, false); });
        copyButton.addEventListener("mouseup", function () {
            if (!copyButton.isPressed) return;
            var hasCopied = copyVersionInfoText(valueLabel.text, isFromPalette);
            repaint(false, hasCopied);
            if (!hasCopied) alert(getVersionInfoLabel(VERSION_INFO_LABELS.alert.copyFailed));
        });
        /* 押したまま外へ出たとき・コピーのあと離れたときは元の見た目に戻す / Reset when the pointer leaves */
        copyButton.addEventListener("mouseout", function () { repaint(false, false); });
        return copyButton;
    }

    /**
     * コピーのアイコン（後ろの四角に前の四角を重ねた形）を描く
     * @param {ScriptUIGraphics} buttonGraphics - 描画先
     * @param {number} buttonSize - ボタンの一辺
     * @returns {void}
     */
    function drawVersionInfoCopyIcon(buttonGraphics, buttonSize) {
        var iconPen = buttonGraphics.newPen(buttonGraphics.PenType.SOLID_COLOR, VERSION_INFO_COPY_ICON_COLOR, 1);
        var sheetSize = 9;
        var offset = 3;
        var frontLeft = Math.round((buttonSize - sheetSize - offset) / 2) + offset + 0.5;
        var frontTop = Math.round((buttonSize - sheetSize - offset) / 2) + offset + 0.5;
        var backLeft = frontLeft - offset;
        var backTop = frontTop - offset;
        /* 後ろの四角は、前の四角に隠れる部分を描かない（上と左の辺だけ）/ Draw only the visible top and left of the back sheet */
        buttonGraphics.newPath();
        buttonGraphics.moveTo(frontLeft, backTop + sheetSize);
        buttonGraphics.lineTo(backLeft, backTop + sheetSize);
        buttonGraphics.lineTo(backLeft, backTop);
        buttonGraphics.lineTo(backLeft + sheetSize, backTop);
        buttonGraphics.lineTo(backLeft + sheetSize, frontTop);
        buttonGraphics.strokePath(iconPen);
        buttonGraphics.newPath();
        buttonGraphics.rectPath(frontLeft, frontTop, sheetSize, sheetSize);
        buttonGraphics.strokePath(iconPen);
    }

    /**
     * コピーしたあとのチェックマークを描く
     * @param {ScriptUIGraphics} buttonGraphics - 描画先
     * @param {number} buttonSize - ボタンの一辺
     * @returns {void}
     */
    function drawVersionInfoCheckIcon(buttonGraphics, buttonSize) {
        var center = buttonSize / 2;
        buttonGraphics.newPath();
        buttonGraphics.moveTo(center - 4.5, center);
        buttonGraphics.lineTo(center - 1.5, center + 3);
        buttonGraphics.lineTo(center + 4.5, center - 3.5);
        buttonGraphics.strokePath(buttonGraphics.newPen(buttonGraphics.PenType.SOLID_COLOR, VERSION_INFO_COPY_ICON_COLOR, 1.5));
    }

    /**
     * 文字列をクリップボードにコピーする。
     * InDesign は AppleScript（Windows は VBScript）の doScript で書き込む。
     * Illustrator は文字列を直接送る API が無いので、一時レイヤーのテキストフレームを選んでコピーする（プレーンテキストも入る）。
     * Illustrator の常駐パレットからは DOM に触れないので、同じ処理を BridgeTalk でメインエンジンに渡す
     * @param {string} copyText - コピーする文字列
     * @param {boolean} isFromPalette - 常駐パレットから開いたなら true
     * @returns {boolean} コピーの操作まで進めたら true
     */
    function copyVersionInfoText(copyText, isFromPalette) {
        try {
            if (VERSION_INFO_IS_INDESIGN) {
                if (File.fs === "Windows") {
                    app.doScript('CreateObject("htmlfile").parentWindow.clipboardData.setData "text", "' + copyText.replace(/"/g, '""') + '"', ScriptLanguage.VISUAL_BASIC);
                } else {
                    app.doScript('set the clipboard to "' + copyText.replace(/\\/g, "\\\\").replace(/"/g, '\\"') + '"', ScriptLanguage.APPLESCRIPT_LANGUAGE);
                }
                return true;
            }
            var copyScript = buildVersionInfoCopyScript(copyText);
            if (!isFromPalette) return eval(copyScript) === true;
            var copyMessage = new BridgeTalk();
            copyMessage.target = BridgeTalk.appSpecifier; /* 複数バージョンを起動していても、今のバージョンに送る / the running version, even with several installed */
            copyMessage.body = copyScript;
            copyMessage.send();
            return true;
        } catch (e) {
            return false;
        }
    }

    /**
     * Illustrator でコピーする処理を文字列で組み立てる（BridgeTalk でも送れるよう、関数の toString() は使わない）。
     * 一時レイヤーにテキストフレームを作り、フレームを選んでメニューコマンドでコピーして、レイヤーごと消す。
     * 文字として選択（textRange.select()）してコピーすると「オブジェクトをコピーできません」の警告が出るので使わない。
     * 選択と作業レイヤーは元に戻す。ドキュメントが無ければ一時ドキュメントを作って閉じる
     * @param {string} copyText - コピーする文字列
     * @returns {string} 実行すると true / false を返すスクリプト
     */
    function buildVersionInfoCopyScript(copyText) {
        return [
            "(function (copyText) {",
            "    var usingTempDoc = (app.documents.length === 0);",
            "    var targetDoc = usingTempDoc ? app.documents.add() : app.activeDocument;",
            "    var savedSelection = (!usingTempDoc && targetDoc.selection instanceof Array) ? targetDoc.selection : [];",
            "    var savedActiveLayer = usingTempDoc ? null : targetDoc.activeLayer;",
            "    var tempLayer = null;",
            "    var hasCopied = false;",
            "    try {",
            "        tempLayer = targetDoc.layers.add();",
            "        var tempFrame = tempLayer.textFrames.add();",
            "        tempFrame.contents = copyText;",
            "        app.redraw();",
            "        app.executeMenuCommand('deselectall');",
            "        tempFrame.selected = true;",
            "        app.redraw();",
            "        app.executeMenuCommand('copy');",
            "        app.redraw();",
            "        hasCopied = true;",
            "    } catch (e) { }",
            "    if (tempLayer) { try { tempLayer.remove(); } catch (e) { } }",
            "    if (usingTempDoc) { targetDoc.close(SaveOptions.DONOTSAVECHANGES); return hasCopied; }",
            "    try { targetDoc.activeLayer = savedActiveLayer; } catch (e) { }",
            "    targetDoc.selection = null;",
            "    for (var i = 0; i < savedSelection.length; i++) { try { savedSelection[i].selected = true; } catch (e) { } }",
            "    app.redraw();",
            "    return hasCopied;",
            "})(" + quoteVersionInfoString(copyText) + ");"
        ].join(" "); /* 行コメントを含まないので1行につなぐ（BridgeTalk の転送で改行が化けない）/ joined on one line; there are no line comments */
    }

    /**
     * 文字列を、スクリプトに埋め込める二重引用符のリテラルにする
     * @param {string} sourceText - 文字列
     * @returns {string} "…" の形のリテラル
     */
    function quoteVersionInfoString(sourceText) {
        return '"' + String(sourceText).replace(/\\/g, "\\\\").replace(/"/g, '\\"').replace(/\r/g, "\\r").replace(/\n/g, "\\n") + '"';
    }

    /**
     * ファイルを選択した状態で表示する。OpenInFileViewer.app があれば Path Finder が起動中なら Path Finder、そうでなければ Finder で表示し、
     * 無ければ RevealInFinder.app で Finder に表示する。どちらも無いときは入っているフォルダーを開く
     * @param {File} scriptFile - 表示するファイル
     * @returns {void}
     */
    function revealVersionInfoScriptFile(scriptFile) {
        if (launchVersionInfoHelperApp(VERSION_INFO_FILE_VIEWER_APP_PATH, VERSION_INFO_FILE_VIEWER_PATH_FILE, scriptFile.fsName)) return;
        if (launchVersionInfoHelperApp(VERSION_INFO_REVEAL_APP_PATH, VERSION_INFO_REVEAL_PATH_FILE, scriptFile.fsName)) return;
        /* アプリが無い・起動できないときは、何も起きないままにせずフォルダーを開く / Otherwise open the enclosing folder */
        scriptFile.parent.execute();
    }

    /**
     * 補助アプリが読む一時ファイルにパスを書き出してから、アプリを起動する
     * @param {string} appPath - 補助アプリ（.app）のパス
     * @param {string} pathFilePath - アプリが読む一時ファイルのパス
     * @param {string} targetPath - 表示するファイルの絶対パス
     * @returns {boolean} 起動できたら true。Mac 以外・アプリが無い・起動できないときは false
     */
    function launchVersionInfoHelperApp(appPath, pathFilePath, targetPath) {
        /* .app は実体がフォルダーなので File.exists が false になる環境がある。Folder でも確かめる / An .app is a folder, so check with Folder too */
        if (File.fs !== "Macintosh" || !(new Folder(appPath).exists || new File(appPath).exists)) return false;
        return writeVersionInfoRevealPath(pathFilePath, targetPath) && new File(appPath).execute();
    }

    /**
     * 補助アプリに渡すパスを一時ファイルへ書き出す（UTF-8、改行なし）
     * @param {string} pathFilePath - 一時ファイルのパス
     * @param {string} targetPath - 絶対パス
     * @returns {boolean} 書き出せたら true
     */
    function writeVersionInfoRevealPath(pathFilePath, targetPath) {
        var pathFile = new File(pathFilePath);
        pathFile.encoding = "UTF-8";
        pathFile.lineFeed = "Unix";
        if (!pathFile.open("w")) return false;
        var hasWritten = pathFile.write(targetPath);
        pathFile.close();
        return hasWritten;
    }

    /**
     * URL を既定のブラウザーで開く（一時的なショートカットファイルを作って開く）
     * @param {string} targetUrl - 開く URL
     * @returns {void}
     */
    function openVersionInfoUrl(targetUrl) {
        var isMac = (File.fs === "Macintosh");
        var shortcutFile = new File(Folder.temp.fsName + "/VersionInfoLink" + (isMac ? ".webloc" : ".url"));
        shortcutFile.encoding = "UTF-8";
        shortcutFile.open("w");
        if (isMac) {
            var escapedUrl = targetUrl.replace(/&/g, "&amp;").replace(/</g, "&lt;");
            shortcutFile.write('<?xml version="1.0" encoding="UTF-8"?>\n'
                + '<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">\n'
                + '<plist version="1.0"><dict><key>URL</key><string>' + escapedUrl + '</string></dict></plist>\n');
        } else {
            shortcutFile.write("[InternetShortcut]\r\nURL=" + targetUrl + "\r\n");
        }
        shortcutFile.close();
        shortcutFile.execute();
    }

    // バージョン表示（再利用パーツ）ここまで / End of the reusable version footer

    /* 変形プリセットのアイコンボタンの外観 / Appearance of the preset icon buttons */
    var ICON_BUTTON_SIZE = 40;          /* ボタンの一辺（px） / button side in pixels */
    var ICON_BUTTON_PADDING = 5;        /* ボタン枠とタイルの余白（px） / gap between the button edge and the tile */
    var ICON_GRID_COLUMNS = 2;          /* アイコンを並べる既定の列数 / default icons per row */
    var TRAPEZOID_ICON_COLUMNS = 1;     /* 台形は1列に縦積み / the trapezoid presets stack in one column */
    var ICON_GRID_SPACING = 4;          /* アイコン同士の間隔（px） / gap between icons */

    var ICON_TILE_LINE_WIDTH = 2;       /* タイルの枠線の太さ（px） / width of the tile frame */
    var ICON_SHAPE_SHRINK = 0.94;       /* 図形の縮小率（枠に触れさせない） / shrink so the shape clears the frame */
    var ICON_SHAPE_LINE_WIDTH = 1;      /* 図形の輪郭線の太さ（px） / outline width of a filled shape */
    var ICON_DIAGONAL_LINE_WIDTH = 3.5; /* 対角線の太さ（px） / stroke width of the diagonal presets */
    var ICON_SELECTED_LINE_WIDTH = 2;   /* 選択枠の太さ（px） / width of the selection frame */

    /* アイコンに描く変形量のサンプル値。変形の向きが 40px 角でも読み取れるよう、
       既定（変形量20%×強度［標準］）よりも誇張して描いている。形の傾向を示すための
       見本であって、適用結果の寸法そのものではない。
       Sample amounts used when drawing the icons. They are deliberately exaggerated compared
       with the default settings (20 percent at normal strength) so the direction of each
       distortion stays readable at 40 pixels. The icon shows the kind of distortion, not its
       exact magnitude. */
    var ICON_SAMPLE_TRAPEZOID_AMOUNT = 0.20;
    var ICON_SAMPLE_SHEAR_AMOUNT =
        ICON_SAMPLE_TRAPEZOID_AMOUNT * DISTORT_CONFIG.shearBaseFactor;

    /* この面積を下回る図形は線として描く（対角線プリセット用）
       Shapes below this area are drawn as a line; this covers the diagonal presets */
    var DEGENERATE_AREA_THRESHOLD = 0.0001;

    /* アイコンの配色（RGBA、各0〜1） / Icon colors, RGBA in the 0-1 range */
    var ICON_COLORS = {
        tileFill:   [0.91, 0.91, 0.91, 1],  /* 変形前の領域 / the area before distortion */
        tileBorder: [0.76, 0.76, 0.76, 1],  /* タイルの枠線 / the tile frame */
        distorted:  [0.09, 0.07, 0.06, 1],  /* 変形後の形 / the distorted shape */
        selected:   [0.20, 0.55, 0.95, 1]   /* 選択枠 / the selection frame */
    };

    // ダイアログの位置と不透明度（再利用パーツ） / Dialog position and opacity (reusable)

    var DIALOG_OPACITY = 0.98;       /* ダイアログの不透明度 / dialog opacity */
    var DIALOG_AVOID_MARGIN = 60;    /* 選択範囲の推定位置の両側に取る余裕（px）/ margin on each side of the estimated selection (px) */
    var DIALOG_AVOID_MAX_ITEMS = 100; /* 選択範囲を測るオブジェクトの上限 / max items measured for the selection bounds */

    /**
     * ダイアログの不透明度を設定し、前回閉じた位置で開いて、動かした位置を記録するようにする。
     * 開く位置が選択中のオブジェクトに重なりそうなときは、左右の反対側へずらす（Illustrator のみ）。
     * 既存の onShow / onMove / onClose は先に呼んでから、位置の復元・記録を行う。
     * @param {Window} dialog - 対象のダイアログ
     * @param {string} storageKey - 位置を覚えるキー（ふつうは SCRIPT_NAME）
     * @returns {void}
     */
    function prepareDialogWindow(dialog, storageKey) {
        /* 同じダイアログを開き直すときは、選択範囲を測り直すだけにする（ハンドラーを重ねない）
           When the same dialog is shown again, only re-measure the selection (don't stack handlers) */
        if (dialog.dialogWindowState) {
            dialog.dialogWindowState.selectionSpan = getSelectionViewSpan();
            dialog.dialogWindowState.avoidedLocation = null;
            return;
        }
        var locationKey = "__" + storageKey + "_DialogLocation";
        var previousOnShow = dialog.onShow;
        var previousOnMove = dialog.onMove;
        var previousOnClose = dialog.onClose;
        var windowState = {
            selectionSpan: getSelectionViewSpan(), /* 選択範囲は show() の前に測る / measured before show() */
            screenWidth: null,                     /* 最初に開いたときに推定する / estimated on the first show */
            avoidedLocation: null                  /* 避けるためにずらした位置（記録しない）/ location set to avoid the selection (not remembered) */
        };
        dialog.dialogWindowState = windowState;

        dialog.opacity = DIALOG_OPACITY;

        /* 今の位置を記録する / Remember the current location */
        function rememberDialogLocation() {
            var currentLocation = [dialog.location[0], dialog.location[1]];
            var avoidedLocation = windowState.avoidedLocation;
            if (avoidedLocation && currentLocation[0] === avoidedLocation[0] && currentLocation[1] === avoidedLocation[1]) return;
            $.global[locationKey] = currentLocation;
        }

        dialog.onShow = function () {
            /* 最初に開くときの既定の位置は画面の横中央なので、画面の幅を逆算できる。2回目からは前回の位置なので使い回す
               On the first show the default location is centered horizontally, which gives the screen width; reuse it afterwards */
            if (windowState.screenWidth === null) windowState.screenWidth = dialog.location[0] * 2 + dialog.bounds.width;
            if (previousOnShow) previousOnShow.apply(this, arguments);
            /* $.screens は実際の画面の大きさと合わない（Mac で 1280×524 など）ので、画面内かは判定しない
               $.screens does not match the real display (e.g. 1280x524 on a Mac), so no on-screen check */
            var savedLocation = $.global[locationKey];
            if (savedLocation) dialog.location = [savedLocation[0], savedLocation[1]];
            if (windowState.selectionSpan) {
                var avoidLeft = findDialogLeftAvoidingSelection(dialog.location[0], dialog.bounds.width, windowState.screenWidth, windowState.selectionSpan);
                if (avoidLeft !== null) {
                    dialog.location = [avoidLeft, dialog.location[1]];
                    /* 代入後の値で比べる（丸められることがある）/ Compare with the value after assignment, which may be rounded */
                    windowState.avoidedLocation = [dialog.location[0], dialog.location[1]];
                }
            }
        };
        dialog.onMove = function () {
            if (previousOnMove) previousOnMove.apply(this, arguments);
            rememberDialogLocation();
        };
        dialog.onClose = function () {
            rememberDialogLocation();
            /* false を返すと閉じるのを取りやめるので、戻り値は元の onClose のものを返す
               Returning false cancels the close, so pass the original onClose result through */
            if (previousOnClose) return previousOnClose.apply(this, arguments);
        };
    }

    /**
     * 選択中のオブジェクトが、ドキュメントの表示域の左端から画面上で何 px の範囲にあるかを返す。
     * @returns {{left: number, right: number, viewWidth: number}|null} 選択が無い・測れないときは null
     */
    function getSelectionViewSpan() {
        try {
            if (app.name !== "Adobe Illustrator" || !app.documents.length) return null;
            var targetDoc = app.activeDocument;
            var selectedItems = targetDoc.selection;
            /* 文字ツールで文字を選択しているときは TextRange が返り、[0] が無い / Selecting characters with the Type tool returns a TextRange, which has no [0] */
            if (!selectedItems || selectedItems.typename === "TextRange" || !selectedItems.length || !selectedItems[0].visibleBounds) return null;
            var itemCount = Math.min(selectedItems.length, DIALOG_AVOID_MAX_ITEMS);
            var spanLeft = Infinity;
            var spanRight = -Infinity;
            for (var i = 0; i < itemCount; i++) {
                var itemBounds = selectedItems[i].visibleBounds;
                if (itemBounds[0] < spanLeft) spanLeft = itemBounds[0];
                if (itemBounds[2] > spanRight) spanRight = itemBounds[2];
            }
            var activeView = targetDoc.activeView; /* 複数ウィンドウで開いていても今のウィンドウ / the current window even with multiple windows */
            var viewBounds = activeView.bounds;
            var zoom = activeView.zoom;
            var viewWidth = (viewBounds[2] - viewBounds[0]) * zoom;
            /* 表示域の外にはみ出した部分は数えない / Ignore the part outside the view */
            var left = Math.max(0, (spanLeft - viewBounds[0]) * zoom);
            var right = Math.min(viewWidth, (spanRight - viewBounds[0]) * zoom);
            if (right <= left) return null;
            return { left: left, right: right, viewWidth: viewWidth };
        } catch (e) {
            /* テキスト編集中など測れないときは避けない / Do not avoid when it cannot be measured, e.g. while editing text */
            return null;
        }
    }

    /**
     * ダイアログが選択範囲に重なるなら、重ならない左端の位置を返す。
     * 表示域は画面の横中央にあるとみなし、ずれは DIALOG_AVOID_MARGIN で吸収する。
     * @param {number} dialogLeft - 今のダイアログの左端
     * @param {number} dialogWidth - ダイアログの幅
     * @param {number} screenWidth - 画面の幅
     * @param {{left: number, right: number, viewWidth: number}} selectionSpan - getSelectionViewSpan() の結果
     * @returns {number|null} ずらした左端。重ならない・どちらにも収まらないときは null
     */
    function findDialogLeftAvoidingSelection(dialogLeft, dialogWidth, screenWidth, selectionSpan) {
        var viewLeft = (screenWidth - selectionSpan.viewWidth) / 2;
        var avoidLeft = viewLeft + selectionSpan.left - DIALOG_AVOID_MARGIN;
        var avoidRight = viewLeft + selectionSpan.right + DIALOG_AVOID_MARGIN;
        if (dialogLeft + dialogWidth <= avoidLeft || dialogLeft >= avoidRight) return null;

        var leftSideLeft = avoidLeft - dialogWidth;   /* 選択範囲の左に置くとき / placed left of the selection */
        var rightSideLeft = avoidRight;               /* 選択範囲の右に置くとき / placed right of the selection */
        var fitsLeft = leftSideLeft >= 0;
        var fitsRight = rightSideLeft + dialogWidth <= screenWidth;
        /* 選択範囲が画面の右寄りなら左へ、左寄りなら右へ逃がす / Move away from the side the selection leans to */
        var preferLeft = (avoidLeft + avoidRight) / 2 > screenWidth / 2;
        if (preferLeft && fitsLeft) return leftSideLeft;
        if (fitsRight) return rightSideLeft;
        if (fitsLeft) return leftSideLeft;
        return null;
    }

    // ダイアログの位置と不透明度（再利用パーツ）ここまで / End of the reusable dialog position and opacity

    // =========================================
    // プリセット定義 / Preset definitions
    // =========================================

    /* 変形前の4隅。順序は [TL, TR, BL, BR] で、自由変形XMLとアイコン描画の両方で使う。
       The corners before distortion, in [TL, TR, BL, BR] order, shared by the Free Distort
       XML and the icon drawing. */
    var SOURCE_CORNERS = [[0, 0], [1, 0], [0, 1], [1, 1]];

    /* makeCorners は変形後の4隅を [TL, TR, BL, BR] の順で返す。
       引数 trapezoidAmount / shearAmount は強度倍率を掛けたあとの変形量。
       makeCorners returns the destination corners in [TL, TR, BL, BR] order.
       Its arguments are the amounts after the strength factor has been applied.
       UIの並び順・ツールチップ・可変/固定・座標をこのテーブル1か所で管理する。
       Order, tooltip, adjustable flag and geometry all live in this single table. */
    var DISTORT_PRESETS = [
        { presetKey: "trapNarrowTop", tipText: getLabel("trapezoid.narrowTop"), groupKey: "trapezoid", adjustable: true,
          makeCorners: function (trapezoidAmount) {
              return [[trapezoidAmount, 0], [1 - trapezoidAmount, 0], [0, 1], [1, 1]];
          } },

        { presetKey: "trapWideTop", tipText: getLabel("trapezoid.wideTop"), groupKey: "trapezoid", adjustable: true,
          makeCorners: function (trapezoidAmount) {
              return [[-trapezoidAmount, 0], [1 + trapezoidAmount, 0], [0, 1], [1, 1]];
          } },

        { presetKey: "trapNarrowBottom", tipText: getLabel("trapezoid.narrowBottom"), groupKey: "trapezoid", adjustable: true,
          makeCorners: function (trapezoidAmount) {
              return [[0, 0], [1, 0], [trapezoidAmount, 1], [1 - trapezoidAmount, 1]];
          } },

        { presetKey: "trapWideBottom", tipText: getLabel("trapezoid.wideBottom"), groupKey: "trapezoid", adjustable: true,
          makeCorners: function (trapezoidAmount) {
              return [[0, 0], [1, 0], [-trapezoidAmount, 1], [1 + trapezoidAmount, 1]];
          } },

        /* 平行四辺形は 4基準点 × 2軸 の8パターンを後段で生成して追加する
           The eight parallelogram presets are generated further below */

        /* 三角形：名前の角と対角の頂点をたたむ。並び順はアイコングリッドの
           左上→右上→左下→右下に対応させる。
           Triangle: fold the corner opposite to the name. The order matches the icon
           grid, filled top-left, top-right, bottom-left, bottom-right. */
        { presetKey: "triTopLeft", tipText: getLabel("triangle.topLeft"), groupKey: "triangle", adjustable: false,
          makeCorners: function () { return [[0, 0], [1, 0], [0, 1], [0, 1]]; } },

        { presetKey: "triTopRight", tipText: getLabel("triangle.topRight"), groupKey: "triangle", adjustable: false,
          makeCorners: function () { return [[0, 0], [1, 0], [1, 1], [1, 1]]; } },

        { presetKey: "triBottomLeft", tipText: getLabel("triangle.bottomLeft"), groupKey: "triangle", adjustable: false,
          makeCorners: function () { return [[0, 0], [0, 0], [0, 1], [1, 1]]; } },

        { presetKey: "triBottomRight", tipText: getLabel("triangle.bottomRight"), groupKey: "triangle", adjustable: false,
          makeCorners: function () { return [[1, 0], [1, 0], [0, 1], [1, 1]]; } },

        /* 対角線：上辺と下辺をそれぞれ1点につぶす / Diagonal: collapse the top and bottom edges */
        { presetKey: "diagonalBackslash", tipText: getLabel("diagonal.backslash"), groupKey: "diagonal", adjustable: false,
          makeCorners: function () { return [[0, 0], [0, 0], [1, 1], [1, 1]]; } },

        { presetKey: "diagonalSlash", tipText: getLabel("diagonal.slash"), groupKey: "diagonal", adjustable: false,
          makeCorners: function () { return [[1, 0], [1, 0], [0, 1], [0, 1]]; } }
    ];

    /* 平行四辺形の基準点。x=0 が左、y=0 が上。
       Anchor corners for the parallelogram presets; x=0 is left, y=0 is top. */
    var SHEAR_ANCHORS = [
        { anchorKey: "TopLeft",     x: 0, y: 0 },
        { anchorKey: "TopRight",    x: 1, y: 0 },
        { anchorKey: "BottomLeft",  x: 0, y: 1 },
        { anchorKey: "BottomRight", x: 1, y: 1 }
    ];

    /* シアーの方向 / Shear axes */
    var SHEAR_AXES = [
        { axisKey: "Horizontal", labelPath: "shear.axisHorizontal" },
        { axisKey: "Vertical",   labelPath: "shear.axisVertical" }
    ];

    /**
     * 基準点の角を固定し、その角を含む辺を残したまま、反対側の辺を基準点から
     * 遠ざかる向きにずらした4隅を返す。4基準点 × 2軸 の8パターンが一意に決まる。
     * @param {Object} anchor - SHEAR_ANCHORS の要素（x / y は 0 または 1）
     * @param {string} axisKey - "Horizontal"（左右）または "Vertical"（上下）
     * @param {number} shearAmount - ずらす量（0〜1の正規化値）
     * @returns {Array<Array<number>>} 変形後の4隅 [TL, TR, BL, BR]
     */
    function makeShearCorners(anchor, axisKey, shearAmount) {
        var corners = [[0, 0], [1, 0], [0, 1], [1, 1]]; /* [TL, TR, BL, BR] */
        var i;

        if (axisKey === "Horizontal") {
            /* 基準点の反対側の横辺が、左右にずれる / the opposite horizontal edge slides sideways */
            var movingRow = 1 - anchor.y;
            var horizontalShift = (anchor.x === 0) ? shearAmount : -shearAmount;

            for (i = 0; i < corners.length; i++) {
                if (corners[i][1] === movingRow) corners[i][0] += horizontalShift;
            }
        } else {
            /* 基準点の反対側の縦辺が、上下にずれる / the opposite vertical edge slides up or down */
            var movingColumn = 1 - anchor.x;
            var verticalShift = (anchor.y === 0) ? shearAmount : -shearAmount;

            for (i = 0; i < corners.length; i++) {
                if (corners[i][0] === movingColumn) corners[i][1] += verticalShift;
            }
        }
        return corners;
    }

    /* 8パターンを生成してテーブルに追加する。軸ごとに4基準点を並べるので、
       2列のアイコングリッドでは上2行が左右、下2行が上下になる。
       Generate the eight presets; anchors are grouped by axis, so in the two-column icon
       grid the top two rows are the horizontal shears and the bottom two the vertical ones. */
    (function () {
        for (var axisIndex = 0; axisIndex < SHEAR_AXES.length; axisIndex++) {
            for (var anchorIndex = 0; anchorIndex < SHEAR_ANCHORS.length; anchorIndex++) {
                var axis = SHEAR_AXES[axisIndex];
                var anchor = SHEAR_ANCHORS[anchorIndex];

                DISTORT_PRESETS.push({
                    presetKey: "shear" + axis.axisKey + anchor.anchorKey,
                    tipText: getLabel("shear.tipFormat", {
                        axis: getLabel(axis.labelPath),
                        anchor: getLabel("shear.anchor" + anchor.anchorKey)
                    }),
                    groupKey: "parallelogram",
                    adjustable: true,
                    /* クロージャで軸と基準点を閉じ込める / capture the axis and anchor in a closure */
                    makeCorners: (function (capturedAnchor, capturedAxisKey) {
                        return function (trapezoidAmount, shearAmount) {
                            return makeShearCorners(capturedAnchor, capturedAxisKey, shearAmount);
                        };
                    })(anchor, axis.axisKey)
                });
            }
        }
    })();

    var DEFAULT_PRESET_INDEX = 0; /* 初期選択プリセット / initially selected preset */

    /* パネルに割り当てるプリセットグループ。値は DISTORT_PRESETS の groupKey と
       LABELS.panel のキーを兼ねる。
       Preset groups assigned to panels; each value doubles as a groupKey in
       DISTORT_PRESETS and as a key in LABELS.panel. */
    var TRAPEZOID_GROUP_KEY = "trapezoid";
    var SHEAR_GROUP_KEY = "parallelogram";
    var FIXED_GROUP_KEYS = ["triangle", "diagonal"];

    (function () {

        // =========================================
        // 事前チェック / Preflight checks
        // =========================================
        if (app.documents.length === 0) {
            alert(getLabel("alert.noDocument"));
            return;
        }

        var doc = app.activeDocument;
        if (!doc.selection || doc.selection.length === 0) {
            alert(getLabel("alert.noSelection"));
            return;
        }

        // =========================================
        // 適用対象の収集 / Collecting the target objects
        // =========================================

        /**
         * 選択のうち、ライブ効果を適用できるオブジェクトだけを抽出する。
         * TextRange などは applyEffect を持たないため除外する。
         * @returns {Array<PageItem>} 効果を適用できる選択オブジェクト
         */
        function getSelectedEffectTargets() {
            var selectedItems = doc.selection;
            var targetItems = [];

            if (!selectedItems || selectedItems.length == null) return targetItems;

            for (var i = 0; i < selectedItems.length; i++) {
                if (selectedItems[i] && selectedItems[i].applyEffect != undefined) {
                    targetItems.push(selectedItems[i]);
                }
            }
            return targetItems;
        }

        /**
         * 保持しておいた参照のうち、まだ有効なものだけを返す。
         * Undo をまたぐと参照が無効になっていることがあるため、プロパティ参照で確かめる。
         * @param {Array<PageItem>} items - 検査するオブジェクトの配列
         * @returns {Array<PageItem>} まだ有効なオブジェクトだけの配列
         */
        function filterLiveItems(items) {
            var liveItems = [];

            for (var i = 0; i < items.length; i++) {
                try {
                    if (items[i].typename) liveItems.push(items[i]);
                } catch (error) {
                    /* すでに無効な参照は捨てる / drop references that are already dead */
                }
            }
            return liveItems;
        }

        /* ダイアログを開いた時点の適用対象。モーダルダイアログの表示中は選択を変えられないため、
           プレビューでも最終適用でも、常にこの集合が正しい適用対象になる。
           The targets captured when the dialog opens. The selection cannot change while a modal
           dialog is up, so this set stays the correct target for both preview and final apply. */
        var initialTargets = getSelectedEffectTargets();

        /**
         * 適用対象を解決する。プレビュー解除の Undo で選択が変わっても、
         * ダイアログを開いた時点の対象を優先する。
         * @returns {Array<PageItem>} 効果を適用する対象
         */
        function resolveEffectTargets() {
            var liveTargets = filterLiveItems(initialTargets);
            return (liveTargets.length > 0) ? liveTargets : getSelectedEffectTargets();
        }

        // =========================================
        // ライブ効果の適用 / Live effect application
        // =========================================

        /**
         * 変形後の4隅から自由変形の XML を組み立てる。
         * プレースホルダは位置ではなく名前で解決する（src0h と src0v の取り違えを防ぐ）。
         * @param {Array<Array<number>>} destCorners - 変形後の4隅 [TL, TR, BL, BR]
         * @returns {string} applyEffect に渡す LiveEffect XML
         */
        function buildFreeDistortXML(destCorners) {
            var cornerValues = {};

            for (var i = 0; i < 4; i++) {
                /* Y軸は Illustrator の座標系に合わせて符号を反転 / flip Y for the Illustrator axis */
                cornerValues["src" + i + "h"] = SOURCE_CORNERS[i][0];
                cornerValues["src" + i + "v"] = -SOURCE_CORNERS[i][1];
                cornerValues["dst" + i + "h"] = destCorners[i][0];
                cornerValues["dst" + i + "v"] = -destCorners[i][1];
            }

            var xmlTemplate = '<LiveEffect name="Adobe Free Distort"><Dict data="' +
                'R src0h {src0h} R src0v {src0v} R src1h {src1h} R src1v {src1v} ' +
                'R src2h {src2h} R src2v {src2v} R src3h {src3h} R src3v {src3v} ' +
                'R dst0h {dst0h} R dst0v {dst0v} R dst1h {dst1h} R dst1v {dst1v} ' +
                'R dst2h {dst2h} R dst2v {dst2v} R dst3h {dst3h} R dst3v {dst3v} ' +
                '"/></LiveEffect>';

            return fillPlaceholders(xmlTemplate, cornerValues);
        }

        /**
         * 各オブジェクトへ効果を適用する。例外で中断しても、呼び出し側は
         * onApplied で受け取った件数から何件まで適用済みかを把握できる。
         * @param {Array<PageItem>} targetItems - 適用対象
         * @param {Array<Array<number>>} destCorners - 変形後の4隅 [TL, TR, BL, BR]
         * @param {function(number):void} [onApplied] - 1件適用するたびに、それまでの適用件数で呼ばれる
         * @returns {void}
         */
        function applyFreeDistort(targetItems, destCorners, onApplied) {
            var effectXML = buildFreeDistortXML(destCorners);

            for (var i = 0; i < targetItems.length; i++) {
                targetItems[i].applyEffect(effectXML);
                if (onApplied) onApplied(i + 1);
            }
        }

        /**
         * 例外の内容をユーザーに通知する。
         * @param {Error} error - 捕捉した例外
         * @returns {void}
         */
        function showErrorAlert(error) {
            alert(SCRIPT_NAME + ": " + (error && error.message ? error.message : String(error)));
        }

        // =========================================
        // Undo境界の目印 / Undo boundary marker
        // =========================================

        /* applyEffect がオブジェクトごとに別々のアンドゥステップになるか、まとめて1ステップに
           なるかは環境によって変わる。件数ぶん undo すると戻りすぎ、1回だけだと戻し足りない。
           そこで適用前に空レイヤーを1枚足しておき、それが消えるまで undo する。
           上限は「適用件数＋目印レイヤー自身のステップ数」で、目印が消えた時点で必ず止まるため、
           ユーザー自身の操作まで巻き戻すことは決してない。
           Whether applyEffect produces one undo step per object or a single coalesced step
           varies by environment: undoing once can leave effects behind, and undoing once per
           object can eat the user's own edits. So add an empty layer before applying and undo
           until it disappears. The cap covers the applications plus the marker's own steps, and
           the loop stops the moment the marker is gone - never further back. */
        var UNDO_MARK_LAYER_NAME = "__" + SCRIPT_NAME + "_undo_mark__";

        /* 目印レイヤー自体が消費しうるアンドゥステップ数（追加とリネームが分かれる場合がある）
           Undo steps the marker layer itself can take: adding and renaming may be separate */
        var UNDO_MARK_EXTRA_STEPS = 2;

        var undoMarkBaseLayerCount = -1;
        var undoMarkLayer = null;

        /**
         * 目印レイヤーを追加する。
         * @returns {boolean} 追加できたら true、できなければ false
         */
        function beginUndoMark() {
            try {
                undoMarkBaseLayerCount = doc.layers.length;
                undoMarkLayer = doc.layers.add();
                undoMarkLayer.name = UNDO_MARK_LAYER_NAME;
                return true;
            } catch (error) {
                undoMarkBaseLayerCount = -1;
                undoMarkLayer = null;
                return false;
            }
        }

        /**
         * 目印がまだ残っているかを判定する。名前ではなくレイヤー数で見るのは、
         * レイヤー追加とリネームが別のアンドゥステップに分かれる場合があるため。
         * @returns {boolean} 目印が残っていれば true
         */
        function hasUndoMark() {
            return undoMarkBaseLayerCount >= 0 && doc.layers.length > undoMarkBaseLayerCount;
        }

        /**
         * 目印を直接取り除く。undo で消えなかった場合の後始末に使う。
         * 追加時に控えた参照で消すので、リネームが巻き戻っていても取り違えない。
         * @returns {void}
         */
        function removeUndoMark() {
            try {
                if (undoMarkLayer) undoMarkLayer.remove();
                else doc.layers.getByName(UNDO_MARK_LAYER_NAME).remove();
            } catch (error) {
                /* すでに無ければ何もしない / nothing to do when it is already gone */
            }
            undoMarkBaseLayerCount = -1;
            undoMarkLayer = null;
        }

        /**
         * 目印が消えるまで undo する。
         * @param {number} appliedCount - 目印を置いたあとに適用した件数
         * @returns {void}
         */
        function undoToMark(appliedCount) {
            var stepLimit = appliedCount + UNDO_MARK_EXTRA_STEPS;
            var undoneSteps = 0;

            while (undoneSteps < stepLimit && hasUndoMark()) {
                try {
                    app.undo();
                } catch (error) {
                    /* アンドゥ履歴が尽きた、または拒否された。目印は下で直接消す
                       The undo stack is exhausted or refused; the marker is removed below */
                    break;
                }
                undoneSteps++;
            }
            if (hasUndoMark()) removeUndoMark();
            undoMarkBaseLayerCount = -1;
            undoMarkLayer = null;
        }

        // =========================================
        // 変形量の計算 / Amount calculation
        // =========================================

        /**
         * 強度キーから倍率を取得する。
         * @param {string} strengthKey - "weak" / "normal" / "strong"
         * @returns {number} 強度倍率（未知のキーは標準扱い）
         */
        function getStrengthFactor(strengthKey) {
            var factor = STRENGTH_FACTORS[strengthKey];
            return (factor == null) ? STRENGTH_FACTORS.normal : factor;
        }

        /**
         * スライダーの変形量と強度から、実際に座標へ渡す変形量を求める。
         * @param {number} amountRatio - 変形量（0.00〜0.49）
         * @param {string} strengthKey - 強度キー
         * @returns {{trapezoidAmount: number, shearAmount: number}} 台形・シアーそれぞれの変形量
         */
        function getAppliedAmounts(amountRatio, strengthKey) {
            var trapezoidAmount = amountRatio * getStrengthFactor(strengthKey);

            return {
                trapezoidAmount: trapezoidAmount,
                shearAmount: trapezoidAmount * DISTORT_CONFIG.shearBaseFactor
            };
        }

        /**
         * プリセットから変形後の4隅座標を生成する。固定変形では変形量・強度を使わない。
         * @param {Object} preset - DISTORT_PRESETS の要素
         * @param {number} amountRatio - 変形量（0.00〜0.49）
         * @param {string} strengthKey - 強度キー
         * @returns {Array<Array<number>>} 変形後の4隅 [TL, TR, BL, BR]
         */
        function makeDestCorners(preset, amountRatio, strengthKey) {
            if (!preset.adjustable) return preset.makeCorners();

            var amounts = getAppliedAmounts(amountRatio, strengthKey);
            return preset.makeCorners(amounts.trapezoidAmount, amounts.shearAmount);
        }

        /**
         * 数値表示に出す実効変形量を求める。スライダーの値に強度倍率が掛かり、
         * 平行四辺形ではさらにシアーの基準倍率が掛かるため、表示と実際がずれないようにする。
         * @param {Object} preset - DISTORT_PRESETS の要素
         * @param {number} amountRatio - 変形量（0.00〜0.49）
         * @param {string} strengthKey - 強度キー
         * @returns {number} 実際に座標へ渡る変形量（固定変形では 0）
         */
        function getEffectiveAmountRatio(preset, amountRatio, strengthKey) {
            if (!preset.adjustable) return 0;

            var amounts = getAppliedAmounts(amountRatio, strengthKey);
            return (preset.groupKey === SHEAR_GROUP_KEY)
                ? amounts.shearAmount
                : amounts.trapezoidAmount;
        }

        // =========================================
        // 選択の判定 / Selection inspection
        // =========================================

        /**
         * オブジェクト内にテキストが含まれるかを再帰的に判定する（グループの入れ子に対応）。
         * @param {PageItem} item - 検査するオブジェクト
         * @returns {boolean} テキストを含んでいれば true
         */
        function itemContainsText(item) {
            if (!item || !item.typename) return false;
            if (item.typename === "TextFrame") return true;
            if (!item.pageItems) return false;

            /* pageItems へのアクセスはDOM越しで重いため、参照と件数を控えてから回す
               Touching pageItems crosses the DOM bridge, so cache the collection and its length */
            var childItems = item.pageItems;
            var childCount = childItems.length;

            for (var i = 0; i < childCount; i++) {
                if (itemContainsText(childItems[i])) return true;
            }
            return false;
        }

        /**
         * 選択全体にテキストが含まれるかを判定する。
         * @param {Array<PageItem>} selectedItems - 選択オブジェクト
         * @returns {boolean} いずれかにテキストが含まれていれば true
         */
        function selectionContainsText(selectedItems) {
            if (!selectedItems || selectedItems.length == null) return false;

            for (var i = 0; i < selectedItems.length; i++) {
                if (itemContainsText(selectedItems[i])) return true;
            }
            return false;
        }

        // =========================================
        // アイコンの描画 / Icon drawing
        // =========================================

        /**
         * [TL, TR, BL, BR] を外周をたどる順に並べ替える。
         * @param {Array<Array<number>>} corners - 4隅 [TL, TR, BL, BR]
         * @returns {Array<Array<number>>} 外周順に並んだ4点
         */
        function toPerimeterOrder(corners) {
            return [corners[0], corners[1], corners[3], corners[2]];
        }

        /**
         * 点群を囲む矩形を求める。
         * @param {Array<Array<number>>} points - 点の配列
         * @returns {{minX: number, minY: number, maxX: number, maxY: number}} 囲み矩形
         */
        function getPointsBounds(points) {
            var bounds = { minX: points[0][0], minY: points[0][1],
                           maxX: points[0][0], maxY: points[0][1] };

            for (var i = 1; i < points.length; i++) {
                bounds.minX = Math.min(bounds.minX, points[i][0]);
                bounds.minY = Math.min(bounds.minY, points[i][1]);
                bounds.maxX = Math.max(bounds.maxX, points[i][0]);
                bounds.maxY = Math.max(bounds.maxY, points[i][1]);
            }
            return bounds;
        }

        /**
         * 点群を (0.5, 0.5) を中心に縮小する。図形がタイル枠に触れないようにするため。
         * @param {Array<Array<number>>} points - 点の配列
         * @param {number} factor - 縮小率
         * @returns {Array<Array<number>>} 縮小後の点の配列
         */
        function shrinkAboutCenter(points, factor) {
            var shrunkPoints = [];

            for (var i = 0; i < points.length; i++) {
                shrunkPoints.push([
                    0.5 + (points[i][0] - 0.5) * factor,
                    0.5 + (points[i][1] - 0.5) * factor
                ]);
            }
            return shrunkPoints;
        }

        /**
         * 多角形の面積を靴ひも公式で求める。対角線プリセットのように面積が0のとき、
         * 塗りではなく線で描くべきかを判定するために使う。
         * @param {Array<Array<number>>} points - 外周順に並んだ点の配列
         * @returns {number} 面積
         */
        function getPolygonArea(points) {
            var doubledArea = 0;

            for (var i = 0; i < points.length; i++) {
                var nextPoint = points[(i + 1) % points.length];
                doubledArea += points[i][0] * nextPoint[1] - nextPoint[0] * points[i][1];
            }
            return Math.abs(doubledArea) / 2;
        }

        /**
         * 変形前の正方形と変形後の図形の両方が収まるよう、描画領域に合わせて
         * 拡大率と位置を決め、正規化座標をピクセル座標へ移す関数を返す。
         * 平行四辺形や台形は 0〜1 の外へはみ出すため、この収め込みが必要になる。
         * @param {Array<Array<number>>} points - 収めたい点すべて（変形前後の合成）
         * @param {number} areaLeft - 描画領域の左端（px）
         * @param {number} areaTop - 描画領域の上端（px）
         * @param {number} areaSide - 描画領域の一辺（px）
         * @returns {function(Array<number>):Array<number>} 正規化座標をピクセル座標に変換する関数
         */
        function makeIconPointMapper(points, areaLeft, areaTop, areaSide) {
            var bounds = getPointsBounds(points);
            var width = bounds.maxX - bounds.minX;
            var height = bounds.maxY - bounds.minY;
            var scale = areaSide / Math.max(width, height);
            var offsetX = areaLeft + (areaSide - width * scale) / 2 - bounds.minX * scale;
            var offsetY = areaTop + (areaSide - height * scale) / 2 - bounds.minY * scale;

            return function (point) {
                return [offsetX + point[0] * scale, offsetY + point[1] * scale];
            };
        }

        /**
         * 多角形のパスを引く。
         * @param {Object} graphics - ScriptUI の ScriptUIGraphics
         * @param {Array<Array<number>>} points - 外周順に並んだ点の配列
         * @param {function(Array<number>):Array<number>} toPixel - 座標変換関数
         * @returns {void}
         */
        function tracePolygon(graphics, points, toPixel) {
            graphics.newPath();

            for (var i = 0; i < points.length; i++) {
                var pixelPoint = toPixel(points[i]);
                if (i === 0) graphics.moveTo(pixelPoint[0], pixelPoint[1]);
                else graphics.lineTo(pixelPoint[0], pixelPoint[1]);
            }
            graphics.closePath();
        }

        /**
         * アイコンに描く変形後の形を求める。
         * @param {Object} preset - DISTORT_PRESETS の要素
         * @returns {Array<Array<number>>} 外周順・縮小済みの点の配列
         */
        function getPresetIconShape(preset) {
            var corners = preset.adjustable
                ? preset.makeCorners(ICON_SAMPLE_TRAPEZOID_AMOUNT, ICON_SAMPLE_SHEAR_AMOUNT)
                : preset.makeCorners();

            return shrinkAboutCenter(toPerimeterOrder(corners), ICON_SHAPE_SHRINK);
        }

        /**
         * 変形前の領域をタイルとして塗り、枠線を回す。
         * @param {Object} graphics - ScriptUI の ScriptUIGraphics
         * @param {Array<Array<number>>} tilePoints - タイルの4点（外周順）
         * @param {function(Array<number>):Array<number>} toPixel - 座標変換関数
         * @returns {void}
         */
        function drawIconTile(graphics, tilePoints, toPixel) {
            tracePolygon(graphics, tilePoints, toPixel);
            graphics.fillPath(graphics.newBrush(
                graphics.BrushType.SOLID_COLOR, ICON_COLORS.tileFill));
            graphics.strokePath(graphics.newPen(
                graphics.PenType.SOLID_COLOR, ICON_COLORS.tileBorder, ICON_TILE_LINE_WIDTH));
        }

        /**
         * 変形後の形を描く。面積を持たない対角線プリセットだけは太い線で描く。
         * @param {Object} graphics - ScriptUI の ScriptUIGraphics
         * @param {Array<Array<number>>} shapePoints - 変形後の4点（外周順）
         * @param {function(Array<number>):Array<number>} toPixel - 座標変換関数
         * @returns {void}
         */
        function drawIconShape(graphics, shapePoints, toPixel) {
            tracePolygon(graphics, shapePoints, toPixel);

            if (getPolygonArea(shapePoints) < DEGENERATE_AREA_THRESHOLD) {
                /* 対角線は面積が0で塗りが出ないため、太い線として描く
                   The diagonals have no area to fill, so draw them as a thick stroke */
                graphics.strokePath(graphics.newPen(
                    graphics.PenType.SOLID_COLOR, ICON_COLORS.distorted, ICON_DIAGONAL_LINE_WIDTH));
                return;
            }

            /* 塗りだけだと輪郭が粗く出るため、同色の細線を重ねる
               Fill alone leaves ragged edges, so overlay a thin outline in the same color */
            graphics.fillPath(graphics.newBrush(
                graphics.BrushType.SOLID_COLOR, ICON_COLORS.distorted));
            graphics.strokePath(graphics.newPen(
                graphics.PenType.SOLID_COLOR, ICON_COLORS.distorted, ICON_SHAPE_LINE_WIDTH));
        }

        /**
         * 選択中であることを示す枠を、ボタン全体に回す。
         * @param {Object} graphics - ScriptUI の ScriptUIGraphics
         * @param {number} buttonWidth - ボタンの幅（px）
         * @param {number} buttonHeight - ボタンの高さ（px）
         * @returns {void}
         */
        function drawIconSelectionFrame(graphics, buttonWidth, buttonHeight) {
            graphics.newPath();
            graphics.rectPath(1, 1, buttonWidth - 2, buttonHeight - 2);
            graphics.strokePath(graphics.newPen(
                graphics.PenType.SOLID_COLOR, ICON_COLORS.selected, ICON_SELECTED_LINE_WIDTH));
        }

        /**
         * アイコンボタンを描画する。変形後の4隅を makeCorners から直接得るため、
         * アイコンの形と実際に適用される効果の向きは必ず一致する（大きさは誇張。
         * ICON_SAMPLE_TRAPEZOID_AMOUNT のコメントを参照）。
         * this は描画対象のボタン。
         * @returns {void}
         */
        function drawPresetIcon() {
            var graphics = this.graphics;

            var areaSide = Math.min(this.size.width, this.size.height) - ICON_BUTTON_PADDING * 2;
            var areaLeft = (this.size.width - areaSide) / 2;
            var areaTop = (this.size.height - areaSide) / 2;

            var sourceSquare = toPerimeterOrder(SOURCE_CORNERS);
            var distortedShape = getPresetIconShape(this.presetRef);
            var toPixel = makeIconPointMapper(
                sourceSquare.concat(distortedShape), areaLeft, areaTop, areaSide);

            drawIconTile(graphics, sourceSquare, toPixel);
            drawIconShape(graphics, distortedShape, toPixel);

            if (this.value) drawIconSelectionFrame(graphics, this.size.width, this.size.height);
        }

        // =========================================
        // ダイアログの構築 / Dialog construction
        // =========================================

        /**
         * プリセット1つぶんのアイコンボタンを追加する。
         * @param {Group} parentGroup - 追加先のグループ
         * @param {Object} preset - DISTORT_PRESETS の要素
         * @returns {Button} 追加したアイコンボタン
         */
        function addPresetIconButton(parentGroup, preset) {
            var iconButton = parentGroup.add("iconbutton", undefined, undefined,
                { style: "toolbutton", toggle: true });

            iconButton.preferredSize = [ICON_BUTTON_SIZE, ICON_BUTTON_SIZE];
            iconButton.helpTip = preset.tipText;
            iconButton.presetRef = preset;
            iconButton.onDraw = drawPresetIcon;

            return iconButton;
        }

        /**
         * 指定グループのプリセットを、専用パネル内のアイコングリッドとして並べる。
         * @param {Group} parentGroup - 追加先のグループ
         * @param {string} groupKey - DISTORT_PRESETS の groupKey（LABELS.panel のキーも兼ねる）
         * @param {Array<Button>} presetControls - 添字を DISTORT_PRESETS に合わせて埋める配列
         * @param {number} [columns] - 折り返す列数（省略時は ICON_GRID_COLUMNS）
         * @returns {Panel} 追加したパネル
         */
        function addPresetIconPanel(parentGroup, groupKey, presetControls, columns) {
            var groupPanel = parentGroup.add("panel", undefined, getLabel("panel." + groupKey));
            setupPanel(groupPanel);
            groupPanel.alignChildren = ["center", "top"];
            groupPanel.spacing = ICON_GRID_SPACING;

            var iconsPerRow = (typeof columns === "number") ? columns : ICON_GRID_COLUMNS;
            var currentRow = null;
            var iconsInRow = 0;

            for (var i = 0; i < DISTORT_PRESETS.length; i++) {
                if (DISTORT_PRESETS[i].groupKey !== groupKey) continue;

                if (!currentRow || iconsInRow >= iconsPerRow) {
                    currentRow = groupPanel.add("group");
                    setupRow(currentRow, "center", ICON_GRID_SPACING);
                    iconsInRow = 0;
                }

                presetControls[i] = addPresetIconButton(currentRow, DISTORT_PRESETS[i]);
                iconsInRow++;
            }
            return groupPanel;
        }

        /**
         * ［変形の調整］パネルに、変形量スライダーと強度ラジオを組み立てる。
         * @param {Window} parentWindow - 追加先のダイアログ
         * @returns {Object} 調整パネルと各コントロールの参照
         */
        function buildAdjustPanel(parentWindow) {
            var adjustPanel = parentWindow.add("panel", undefined, getLabel("panel.adjust"));
            setupPanel(adjustPanel, 6);

            var amountPanel = adjustPanel.add("panel", undefined, getLabel("panel.amount"));
            setupPanel(amountPanel, 6);

            var amountSlider = amountPanel.add("slider", undefined,
                DISTORT_CONFIG.amountDefaultPercent,
                DISTORT_CONFIG.amountMinPercent,
                DISTORT_CONFIG.amountMaxPercent);
            /* 範囲はスライダーの設定から起こすので、設定を変えても説明がずれない
               The range comes from the slider's own settings, so the tip cannot drift */
            amountSlider.helpTip = getLabel("tooltip.amount", {
                min: DISTORT_CONFIG.amountMinPercent,
                max: DISTORT_CONFIG.amountMaxPercent
            });
            amountSlider.preferredSize.width = AMOUNT_SLIDER_WIDTH;

            /* 空文字で作ると幅が確保されず、あとから入れた文字が切れることがある。
               最長の表示でいったん作り、表示前に updateAmountReadout() が書き換える。
               An empty static text reserves no width, so build it at its widest and let
               updateAmountReadout() replace the text before the dialog is shown. */
            var amountReadout = amountPanel.add("statictext", undefined,
                getLabel("readout.amountWithEffective",
                    { amount: 100, effective: 100 }));
            amountReadout.alignment = ["center", "center"];

            var strengthPanel = adjustPanel.add("panel", undefined, getLabel("panel.strength"));
            setupPanel(strengthPanel, 6);

            /* ラジオを内側のグループにまとめ、パネルの左右中央に置く
               Group the radios so the row can be centered inside the panel */
            var strengthRadioRow = strengthPanel.add("group");
            setupRow(strengthRadioRow, "center", 8);

            return {
                adjustPanel: adjustPanel,
                amountSlider: amountSlider,
                amountReadout: amountReadout,
                weakRadio: addStrengthRadio(strengthRadioRow, "weak"),
                normalRadio: addStrengthRadio(strengthRadioRow, "normal"),
                strongRadio: addStrengthRadio(strengthRadioRow, "strong")
            };
        }

        /**
         * 強度ラジオを1つ追加する。ツールチップの倍率は STRENGTH_FACTORS から起こす。
         * @param {Group} parentGroup - 追加先のグループ
         * @param {string} strengthKey - "weak" / "normal" / "strong"
         * @returns {RadioButton} 追加したラジオボタン
         */
        function addStrengthRadio(parentGroup, strengthKey) {
            var radio = parentGroup.add("radiobutton", undefined, getLabel("strength." + strengthKey));

            radio.helpTip = getLabel("tooltip.strength", {
                percent: Math.round(getStrengthFactor(strengthKey) * 100)
            });
            return radio;
        }

        /**
         * ダイアログ本体を組み立てて各コントロールを返す。
         * @param {boolean} preferWeakStrength - 強度の初期値を［弱］にするか
         * @returns {Object} ダイアログと各コントロールの参照
         */
        function buildDialog(preferWeakStrength) {
            var dialog = new Window("dialog", getLabel("dialog.title"));
            setupWindow(dialog);

            var presetColumnsGroup = dialog.add("group");
            setupRow(presetColumnsGroup, "fill", COLUMN_SPACING);
            presetColumnsGroup.alignChildren = ["fill", "top"];

            /* 添字は DISTORT_PRESETS と対応させる / indices match DISTORT_PRESETS */
            var presetControls = [];

            /* 名前では変形の向きが伝わらないため、すべてアイコンで形を見せる
               Names cannot convey the direction of a distortion, so every preset is an icon */

            /* --- 1カラム目：台形（1列×4行） / Column 1: trapezoid, one column of four --- */
            addPresetIconPanel(presetColumnsGroup, TRAPEZOID_GROUP_KEY, presetControls,
                TRAPEZOID_ICON_COLUMNS);

            /* --- 2カラム目：平行四辺形（2列×4行、上2行が左右・下2行が上下）
                   Column 2: parallelogram, 2 by 4 with horizontal on top and vertical below --- */
            addPresetIconPanel(presetColumnsGroup, SHEAR_GROUP_KEY, presetControls);

            /* --- 3カラム目：三角形と対角線を縦に積む
                   Column 3: the triangle and diagonal panels stacked --- */
            var fixedPresetColumn = presetColumnsGroup.add("group");
            fixedPresetColumn.orientation = "column";
            fixedPresetColumn.alignChildren = ["fill", "top"];
            fixedPresetColumn.spacing = 8;

            for (var i = 0; i < FIXED_GROUP_KEYS.length; i++) {
                addPresetIconPanel(fixedPresetColumn, FIXED_GROUP_KEYS[i], presetControls);
            }

            /* --- 変形の調整：プリセットの3カラムの下に、全幅で置く
                   Adjust: placed full width below the preset columns --- */
            var amountControls = buildAdjustPanel(dialog);
            /* ボタンエリア（左：プレビュー、右：キャンセル / OK） / Button row: preview on the left, Cancel / OK on the right
               プレビューは押しっぱなしの切り替えなので、ボタンではなくチェックボックスにしている
               Preview is a sticky toggle, so it stays a checkbox rather than a button */
            var buttonRow = addButtonRow(dialog);
            var previewCheckbox = buttonRow.leftGroup.add("checkbox", undefined, getLabel("checkbox.preview"));
            previewCheckbox.helpTip = getLabel("tooltip.preview");
            var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
            var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });

            /* --- 初期状態 / Initial state --- */
            presetControls[DEFAULT_PRESET_INDEX].value = true;
            previewCheckbox.value = false;
            /* テキストを含む選択では、崩れを抑えるため［弱］を初期値にする
               Default to Weak when text is selected, to keep the shapes readable */
            amountControls.weakRadio.value = !!preferWeakStrength;
            amountControls.normalRadio.value = !preferWeakStrength;
            amountControls.strongRadio.value = false;

            return {
                dialog: dialog,
                presetControls: presetControls,
                amountControls: amountControls,
                previewCheckbox: previewCheckbox
            };
        }

        // =========================================
        // ダイアログの制御 / Dialog interaction
        // =========================================

        /**
         * ダイアログの現在値を読み出す関数群を作る。
         * @param {Object} dialogUI - buildDialog の戻り値
         * @returns {Object} 現在値を返す関数群
         */
        function createSettingsReaders(dialogUI) {
            var presetControls = dialogUI.presetControls;
            var amountControls = dialogUI.amountControls;

            /**
             * 選択中のプリセットを返す。
             * @returns {Object} DISTORT_PRESETS の要素（未選択時は既定のプリセット）
             */
            function getSelectedPreset() {
                for (var i = 0; i < presetControls.length; i++) {
                    if (presetControls[i].value) return DISTORT_PRESETS[i];
                }
                return DISTORT_PRESETS[DEFAULT_PRESET_INDEX];
            }

            /**
             * スライダー値を整数（%）に丸めて返す。表示・適用・差分判定で同じ値を使うため。
             * @returns {number} 変形量（%）
             */
            function getAmountPercent() {
                return Math.round(amountControls.amountSlider.value);
            }

            /**
             * 実際の変形量を返す。
             * @returns {number} 変形量（0.00〜0.49）
             */
            function getAmountRatio() {
                return getAmountPercent() / 100;
            }

            /**
             * 選択中の強度キーを返す。
             * @returns {string} "weak" / "normal" / "strong"
             */
            function getStrengthKey() {
                if (amountControls.weakRadio.value) return "weak";
                if (amountControls.strongRadio.value) return "strong";
                return "normal";
            }

            return {
                getSelectedPreset: getSelectedPreset,
                getAmountPercent: getAmountPercent,
                getAmountRatio: getAmountRatio,
                getStrengthKey: getStrengthKey
            };
        }

        /**
         * プレビューの適用と巻き戻しを受け持つコントローラーを作る。
         * @param {Object} dialogUI - buildDialog の戻り値
         * @param {Object} readers - createSettingsReaders の戻り値
         * @returns {{clear: function():void, update: function(boolean):void}} プレビュー操作
         */
        function createPreviewController(dialogUI, readers) {
            var previewCheckbox = dialogUI.previewCheckbox;

            /* 取り消すべきプレビューが何件ぶん残っているか。undoToMark の上限に使う。
               How many applications of the pending preview remain; used as the undo cap. */
            var previewAppliedCount = 0;
            var lastPreviewUpdateTime = 0;
            var lastPreviewSignature = null;

            /**
             * 同一条件の再適用を避けるための署名を作る。チェックボックスの状態は
             * updatePreview 側で先に弾いているため、署名には含めない。
             * @returns {string} プリセット・変形量・強度を連結した署名
             */
            function buildPreviewSignature() {
                return [
                    readers.getSelectedPreset().presetKey,
                    readers.getAmountPercent(),
                    readers.getStrengthKey()
                ].join("|");
            }

            /**
             * プレビューを取り消す。目印レイヤーが消えるまで undo する。
             * @returns {void}
             */
            function clearPreview() {
                if (previewAppliedCount > 0 || hasUndoMark()) {
                    undoToMark(previewAppliedCount);
                    app.redraw();
                }
                previewAppliedCount = 0;
                lastPreviewSignature = null;
            }

            /**
             * プレビューを適用する。
             * @param {boolean} ignoreThrottle - true なら更新の間引きを無視する
             * @returns {void}
             */
            function updatePreview(ignoreThrottle) {
                if (!previewCheckbox.value) return;

                var signature = buildPreviewSignature();
                if (signature === lastPreviewSignature) return;

                if (!ignoreThrottle &&
                    (new Date().getTime() - lastPreviewUpdateTime) < DISTORT_CONFIG.previewThrottleMs) {
                    return;
                }

                clearPreview();

                /* 直前の undo で選択が変わっていても、ダイアログを開いた時点の対象に戻す
                   The undo just above can change the selection, so resolve the targets again */
                var targetItems = resolveEffectTargets();
                if (targetItems.length === 0) return;

                /* 目印を置けないと安全に巻き戻せないため、プレビュー自体を諦める
                   Without a marker the preview cannot be reverted safely, so skip it entirely */
                if (!beginUndoMark()) {
                    previewCheckbox.value = false;
                    return;
                }

                var destCorners = makeDestCorners(
                    readers.getSelectedPreset(), readers.getAmountRatio(), readers.getStrengthKey());

                try {
                    applyFreeDistort(targetItems, destCorners,
                        function (appliedCount) { previewAppliedCount = appliedCount; });
                } catch (error) {
                    /* 適用済みのぶんだけ巻き戻す / roll back exactly what was applied */
                    clearPreview();
                    previewCheckbox.value = false;
                    showErrorAlert(error);
                    return;
                }

                app.redraw();
                /* 描画が終わってから計り始める。失敗して何も描いていない回は
                   間引きの起点にしない。
                   Start the window once the redraw is done, so an attempt that drew
                   nothing never consumes it. */
                lastPreviewUpdateTime = new Date().getTime();
                lastPreviewSignature = signature;
            }

            return { clear: clearPreview, update: updatePreview };
        }

        /**
         * ダイアログのイベントを結び、初期表示を整える。
         * @param {Object} dialogUI - buildDialog の戻り値
         * @param {Object} readers - createSettingsReaders の戻り値
         * @param {Object} preview - createPreviewController の戻り値
         * @returns {void}
         */
        function bindDialogEvents(dialogUI, readers, preview) {
            var presetControls = dialogUI.presetControls;
            var amountControls = dialogUI.amountControls;
            var previewCheckbox = dialogUI.previewCheckbox;

            /**
             * 変形量の数値表示を更新する。調整できるプリセットでは、［強度］の倍率を
             * 掛けたあとの実効値を併記する。
             * @returns {void}
             */
            function updateAmountReadout() {
                var preset = readers.getSelectedPreset();
                var amountPercent = readers.getAmountPercent();

                if (!preset.adjustable) {
                    amountControls.amountReadout.text =
                        getLabel("readout.amount", { amount: amountPercent });
                    return;
                }

                var effectiveRatio = getEffectiveAmountRatio(
                    preset, readers.getAmountRatio(), readers.getStrengthKey());

                amountControls.amountReadout.text =
                    getLabel("readout.amountWithEffective", {
                        amount: amountPercent,
                        effective: Math.round(effectiveRatio * 100)
                    });
            }

            /**
             * 固定変形では［変形の調整］をディム表示にする（子コントロールもまとめて無効化）。
             * @returns {void}
             */
            function updateAdjustPanelEnabled() {
                amountControls.adjustPanel.enabled = readers.getSelectedPreset().adjustable;
            }

            /**
             * 押されたプリセットだけを選択状態にする。プリセットは複数パネルに分かれており、
             * さらにラジオとトグルボタンが混在するため、ScriptUI の排他選択は使えない。
             * @param {Button} clickedControl - 押されたアイコンボタン
             * @returns {void}
             */
            function selectPresetControl(clickedControl) {
                for (var k = 0; k < presetControls.length; k++) {
                    presetControls[k].value = (presetControls[k] === clickedControl);
                }
                /* アイコンボタンは onDraw で選択枠を描くので、再描画させる
                   The icon buttons draw their selection frame in onDraw, so force a repaint */
                if (dialogUI.dialog.update) dialogUI.dialog.update();
            }

            amountControls.amountSlider.onChanging = function () {
                updateAmountReadout();
                preview.update(false);
            };

            amountControls.amountSlider.onChange = function () {
                updateAmountReadout();
                preview.update(true);
            };

            previewCheckbox.onClick = function () {
                if (previewCheckbox.value) preview.update(true);
                else preview.clear();
            };

            /* 強度を変えると実効値が変わるので、数値表示も更新する
               The effective amount changes with the strength, so refresh the readout too */
            amountControls.weakRadio.onClick =
            amountControls.normalRadio.onClick =
            amountControls.strongRadio.onClick = function () {
                updateAmountReadout();
                preview.update(true);
            };

            for (var i = 0; i < presetControls.length; i++) {
                presetControls[i].onClick = function () {
                    /* トグルボタンは再クリックで解除されてしまうため、選択状態を維持する
                       A toggle button would clear itself on a second click, so keep it selected */
                    selectPresetControl(this);
                    updateAdjustPanelEnabled();
                    updateAmountReadout();
                    preview.update(true);
                };
            }

            updateAmountReadout();
            updateAdjustPanelEnabled();
        }

        /**
         * ダイアログを表示し、確定した設定を返す。
         * @returns {?Object} プリセット・変形量・強度（キャンセル時は null）
         */
        function showDistortDialog() {
            var dialogUI = buildDialog(selectionContainsText(doc.selection));
            var readers = createSettingsReaders(dialogUI);
            var preview = createPreviewController(dialogUI, readers);

            bindDialogEvents(dialogUI, readers, preview);

            addVersionFooter(dialogUI.dialog);
            prepareDialogWindow(dialogUI.dialog, SCRIPT_NAME);
            var isAccepted = (dialogUI.dialog.show() == 1);

            /* キャンセル時も OK 時も、いったんプレビューを完全に戻してから抜ける
               Either way, revert the preview completely before leaving */
            preview.clear();
            if (!isAccepted) return null;

            return {
                preset: readers.getSelectedPreset(),
                amountRatio: readers.getAmountRatio(),
                strengthKey: readers.getStrengthKey()
            };
        }

        // =========================================
        // 実行 / Run
        // =========================================

        /* 効果を適用できる対象が無いなら、ダイアログを出す前に知らせる
           Tell the user before opening the dialog when nothing can take an effect */
        if (initialTargets.length === 0) {
            alert(getLabel("alert.noTarget"));
            return;
        }

        var distortSettings = showDistortDialog();
        if (!distortSettings) return;

        var targetItems = resolveEffectTargets();
        if (targetItems.length === 0) {
            alert(getLabel("alert.noTarget"));
            return;
        }

        var destCorners = makeDestCorners(
            distortSettings.preset,
            distortSettings.amountRatio,
            distortSettings.strengthKey);

        /* ここでは目印レイヤーを使わない。成功時に目印を消す操作がアンドゥ履歴の最後に残り、
           ユーザーが Undo したときに空レイヤーが復活してしまうため。
           代わりに、途中で失敗したら何件まで適用したかを伝える。
           No marker layer here: removing it on success would sit at the top of the undo stack,
           so the user's first undo would resurrect an empty layer. Report how far the run got
           instead, and leave the undo to the user. */
        var appliedCount = 0;

        try {
            applyFreeDistort(targetItems, destCorners,
                function (count) { appliedCount = count; });
        } catch (error) {
            showErrorAlert(error);
            if (appliedCount > 0) {
                alert(getLabel("alert.partialApply", { count: appliedCount }));
            }
        }

    })();

})();
