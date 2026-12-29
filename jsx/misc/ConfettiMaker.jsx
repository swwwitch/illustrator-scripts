#target illustrator
#targetengine "ConfettiMakerEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.ConfettiMaker
Meta-Default-language=ja
Name=選択オブジェクトの領域に紙吹雪を散らす
Name[en]=Scatter confetti across the selected area
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.7.20
Release-Date=2026-02-16
Tags=misc,その他
X-com.swwwitch-Script-Name=ConfettiMaker
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ConfettiMaker.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ConfettiMaker.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n5a41fb524a5a
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/ConfettiMaker.jsx
Description-BEGIN
[ja]
選択オブジェクト（未選択のときはアートボード）の領域に、紙吹雪を散らします。
形状・生成数・分布・ランダム量をプレビューで確かめながら調整し、［OK］で Confetti レイヤーへ出力します。
[en]
Scatters confetti across the selected object, or across the artboard when nothing is selected.
Shape, count, distribution and randomness are tuned against a live preview, and OK commits the result onto a Confetti layer.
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
    "Version": "1.7.20",
    "Name": "選択オブジェクトの領域に紙吹雪を散らす",
    "X-com.swwwitch-Script-Name": "ConfettiMaker",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ConfettiMaker.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ConfettiMaker.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n5a41fb524a5a",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/ConfettiMaker.jsx"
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

    /* 生成物のレイヤー名・グループ名 / Names of generated layers and groups */
    var PREVIEW_LAYER_NAME = "__ConfettiPreview__"; /* プレビュー専用レイヤー / preview-only layer */
    var OUTPUT_LAYER_NAME  = "Confetti";            /* 確定時の出力先レイヤー / output layer */
    var MASK_GROUP_NAME    = "__ConfettiMasked__";  /* マスク処理用グループ / group to be clipped */
    var OUTPUT_GROUP_NAME  = "__ConfettiGroup__";   /* マスクOFF時のまとめグループ / group used when masking is off */
    var SYMBOL_WRAP_NAME   = "__ConfettiSymbol__";  /* シンボルを包むグループ / wrapper group for a symbol */

    /* 初期値 / Initial values */
    var DEFAULT_BASE_SIZE_PT = 6;   /* 基準サイズ（pt）/ base size in points */
    var DEFAULT_COUNT        = 150; /* 生成数 / number of confetti */
    var DEFAULT_OPACITY_MIN  = 70;  /* 不透明度の下限（%）/ lower bound of random opacity */
    var DEFAULT_ROTATE_MAX   = 360; /* 最大回転角（度）/ maximum rotation in degrees */
    var DEFAULT_STRENGTH     = 2.0; /* 分布の強度 / distribution strength */
    var DEFAULT_RANDOM_SIZE  = 150; /* 大きさのランダム量（100で固定、300で最大±150%）/ size randomness (100 = fixed, 300 = up to ±150%) */

    /* 挙動の調整値 / Behavior tuning */
    var SOLO_RANDOM_SIZE      = 167; /* Option+クリックの単独選択時に設定する大きさランダム量 / size randomness applied on solo click */
    var MARGIN_STEP_ON_ENABLE = 30;  /* マージンをONにしたときに加算する量（pt）/ amount added when margin is switched on */
    var SKEW_MAX_DEG          = 45;  /* 歪みの上限（度）/ upper bound of skew */

    /* カラフルな配色 / Confetti colors */
    var CONFETTI_COLORS = [
        [255, 77, 77],   /* 赤 / red */
        [255, 153, 51],  /* オレンジ / orange */
        [255, 255, 51],  /* 黄色 / yellow */
        [102, 255, 102], /* 緑 / green */
        [51, 153, 255],  /* 青 / blue */
        [153, 102, 255], /* 紫 / purple */
        [255, 102, 178], /* ピンク / pink */
        [255, 204, 51]   /* 金色 / gold */
    ];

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

    var LABEL_WIDTH            = 80;               /* 行ラベルの共通幅 / shared width of row labels */
    var SLIDER_WIDTH           = 240;              /* スライダーの幅 / slider width */
    var NARROW_SLIDER_WIDTH    = 200;              /* 補助スライダーの幅 / width of a secondary slider */
    var SYMBOL_DROPDOWN_WIDTH  = 120;              /* シンボル選択の幅 / width of the symbol dropdown */

    /**
     * ラベル付きパネルを生成する（共通レイアウト適用）
     * @param {Window|Group} parentContainer - 追加先
     * @param {string} panelTitle - パネルの見出し
     * @returns {Panel} 生成したパネル
     */
    function addPanel(parentContainer, panelTitle) {
        var createdPanel = parentContainer.add("panel");
        createdPanel.text = panelTitle;
        setupPanel(createdPanel, 6);
        return createdPanel;
    }

    /**
     * 横並びの行グループを生成する
     * @param {Window|Group|Panel} parentContainer - 追加先
     * @param {string} [horizontalAlign] - 横方向の揃え（省略時は "left"）
     * @returns {Group} 生成したグループ
     */
    function addRow(parentContainer, horizontalAlign) {
        var createdGroup = parentContainer.add("group");
        setupRow(createdGroup, horizontalAlign, 6);
        return createdGroup;
    }

    /**
     * 共通幅で右揃えした行ラベルを追加する
     * @param {Group} parentGroup - 追加先グループ
     * @param {string} rowLabelText - ラベル文字列
     * @returns {StaticText} 追加した statictext
     */
    function addRowLabel(parentGroup, rowLabelText) {
        var rowLabel = parentGroup.add("statictext", undefined, rowLabelText);
        rowLabel.preferredSize.width = LABEL_WIDTH;
        rowLabel.justify = "right";
        return rowLabel;
    }

    /**
     * スライダーを追加する
     * @param {Group} parentGroup - 追加先グループ
     * @param {number} value - 初期値
     * @param {number} minValue - 最小値
     * @param {number} maxValue - 最大値
     * @param {number} [width] - 幅（省略時は SLIDER_WIDTH）
     * @returns {Slider} 追加したスライダー
     */
    function addSlider(parentGroup, value, minValue, maxValue, width) {
        var createdSlider = parentGroup.add("slider", undefined, value, minValue, maxValue);
        createdSlider.preferredSize.width = (typeof width === "number") ? width : SLIDER_WIDTH;
        return createdSlider;
    }

    /**
     * チェックボックスとスライダーを並べた行を追加する。tooltip は両方に同じものを付け、
     * スライダーはチェックの初期値に合わせてディムする
     * @param {Window|Group|Panel} parentContainer - 追加先
     * @param {string} labelKey - LABELS.checkbox と LABELS.tooltip で共通のキー
     * @param {boolean} checked - チェックの初期値
     * @param {number} value - スライダーの初期値
     * @param {number} minValue - スライダーの最小値
     * @param {number} maxValue - スライダーの最大値
     * @returns {{checkbox: Checkbox, slider: Slider}} 追加したチェックボックスとスライダー
     */
    function addCheckboxSliderRow(parentContainer, labelKey, checked, value, minValue, maxValue) {
        var sliderRow = addRow(parentContainer);
        var rowCheckbox = sliderRow.add("checkbox", undefined, getLabel("checkbox." + labelKey));
        rowCheckbox.value = checked;
        var rowSlider = addSlider(sliderRow, value, minValue, maxValue);
        rowCheckbox.helpTip = getLabel("tooltip." + labelKey);
        rowSlider.helpTip = getLabel("tooltip." + labelKey);
        rowSlider.enabled = rowCheckbox.value;
        return { checkbox: rowCheckbox, slider: rowSlider };
    }

    /**
     * チェックボックスのラベル幅を最長のものにそろえる
     * @param {Array<Checkbox>} checkboxList - 対象チェックボックス
     * @returns {void}
     */
    function unifyCheckboxLabelWidth(checkboxList) {
        var unifiedWidth = 0;
        for (var i = 0; i < checkboxList.length; i++) {
            var checkboxText = String(checkboxList[i].text || "");
            var textWidth;
            try {
                /* measureString が使える場合は実測 / Measure the string when the API is available */
                textWidth = checkboxList[i].graphics.measureString(checkboxText).width;
            } catch (e) {
                /* フォールバック: 文字数ベース / Fall back to a character-count estimate */
                textWidth = checkboxText.length * 7;
            }
            var candidateWidth = Math.ceil(textWidth + 18); /* チェック部分の余白を足す / Add room for the check box itself */
            if (candidateWidth > unifiedWidth) unifiedWidth = candidateWidth;
        }
        for (var j = 0; j < checkboxList.length; j++) {
            checkboxList[j].preferredSize.width = unifiedWidth;
        }
    }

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

    /* カテゴリ分けした日英ラベル定義 / Categorized Japanese-English label definitions */
    var LABELS = {
        dialog: {
            title: { ja: "紙吹雪を生成", en: "Generate Confetti" }
        },
        panel: {
            basic:  { ja: "基本設定", en: "Basic" },
            shape:  { ja: "形状", en: "Shapes" },
            random: { ja: "ランダム", en: "Randomize" }
        },
        fieldLabel: {
            baseSize:     { ja: "基準サイズ", en: "Base Size" },
            count:        { ja: "生成数", en: "Count" },
            distribution: { ja: "分布", en: "Distribution" },
            strength:     { ja: "強度", en: "Strength" },
            zoom:         { ja: "画面ズーム", en: "Zoom" }
        },
        radio: {
            distributionEven:     { ja: "全体に均等", en: "Uniform" },
            distributionVertical: { ja: "垂直方向", en: "Top to Bottom" },
            distributionRadial:   { ja: "放射状", en: "Radial Outward" }
        },
        checkbox: {
            circle:     { ja: "円", en: "Circle" },
            rect:       { ja: "長方形", en: "Rectangle" },
            square:     { ja: "正方形", en: "Square" },
            triangle:   { ja: "三角形", en: "Triangle" },
            star:       { ja: "スター", en: "Star" },
            sparkleA:   { ja: "キラキラA", en: "Sparkle A" },
            sparkleB:   { ja: "キラキラB", en: "Sparkle B" },
            heart:      { ja: "ハート", en: "Heart" },
            ribbon:     { ja: "リボン", en: "Ribbon" },
            symbol:     { ja: "シンボル", en: "Symbol" },
            mask:       { ja: "マスク処理", en: "Mask" },
            margin:     { ja: "マージン", en: "Margin" },
            randomSize: { ja: "大きさ", en: "Size" },
            opacity:    { ja: "不透明度", en: "Opacity" },
            skew:       { ja: "歪み", en: "Skew" },
            rotate:     { ja: "回転", en: "Rotation" }
        },
        dropdown: {
            symbolNone: { ja: "（なし）", en: "(None)" }
        },
        tooltip: {
            baseSize: { ja: "紙吹雪1枚あたりの大きさの基準です。", en: "Reference size of a single confetti piece." },
            count:    { ja: "生成する紙吹雪の数です。", en: "How many confetti pieces to generate." },
            mask: {
                ja: "選択した図形の形でクリッピングマスクを作り、はみ出した紙吹雪を隠します。",
                en: "Clips the confetti to the selected shape so nothing spills outside."
            },
            margin: {
                ja: "生成範囲を外側へ広げます。オンにするとマスク処理はオフになります。",
                en: "Extends the generation area outward. Turning it on switches masking off."
            },
            distributionEven:     { ja: "範囲全体に同じ密度で散らします。", en: "Scatters at an even density across the whole area." },
            distributionVertical: { ja: "上から下へ密度を変えて散らします。", en: "Varies the density from top to bottom." },
            distributionRadial:   { ja: "中心から外へ向かって散らします。", en: "Scatters outward from the centre." },
            strength: { ja: "分布の偏りの強さです。", en: "How strongly the distribution is biased." },
            shape: {
                ja: "使う形をオン・オフします。複数選ぶと混ぜて生成します。",
                en: "Turns a shape on or off. Several shapes are mixed together."
            },
            symbol:     { ja: "右で選んだシンボルを紙吹雪として使います。", en: "Uses the symbol chosen on the right as a confetti piece." },
            symbolList: { ja: "ドキュメントに登録済みのシンボルから選びます。", en: "Picks from the symbols registered in the document." },
            randomSize: {
                ja: "1枚ごとに大きさをばらつかせます。スライダーはばらつきの幅です。",
                en: "Varies the size piece by piece. The slider sets the spread."
            },
            opacity: {
                ja: "1枚ごとに不透明度をばらつかせます。スライダーは一番薄い値です。",
                en: "Varies the opacity piece by piece. The slider sets the faintest value."
            },
            skew: {
                ja: "1枚ごとに斜めに歪ませます。スライダーは歪みの最大角度です。",
                en: "Skews each piece. The slider sets the maximum angle."
            },
            rotate: {
                ja: "1枚ごとに回転させます。スライダーは回転の最大角度です。",
                en: "Rotates each piece. The slider sets the maximum angle."
            },
            zoom: {
                ja: "作業中の画面表示倍率を変えます。結果には影響しません。",
                en: "Changes the view zoom while you work. It does not affect the result."
            }
        },
        button: {
            ok:     { ja: "OK", en: "OK" },
            cancel: { ja: "キャンセル", en: "Cancel" }
        },
        alert: {
            noDocument: { ja: "ドキュメントが開かれていません。", en: "No document is open." }
        }
    };

    /**
     * デバッグ用にエラー内容を ExtendScript コンソールへ出力する
     * @param {Error} err - 捕捉した例外
     * @param {string} context - 発生箇所を示す文字列
     * @returns {void}
     */
    function logError(err, context) {
        var message = "[" + SCRIPT_NAME + "] " + String(context || "Error");
        if (err) {
            message += " :: " + String(err.message || err);
            if (err.line) message += " (line: " + String(err.line) + ")";
        }
        $.writeln(message);
    }

    if (!app.documents.length) {
        alert(getLabel("alert.noDocument"));
        return;
    }

    // =========================================
    // 対象の判定 / Target detection
    // =========================================

    var doc = app.activeDocument;

    /* 選択オブジェクト（なければアートボードを対象にする）/ Selected object, or the artboard when nothing is selected */
    var selectedItem = (doc.selection.length > 0) ? doc.selection[0] : null;
    var useArtboardBounds = !selectedItem;
    var isTextSelection = !!(selectedItem && selectedItem.typename === "TextFrame");

    // =========================================
    // ビュー・ズーム / View & zoom
    // =========================================

    /**
     * 現在のビュー状態（ズーム・中心）を控える
     * @param {Document} targetDoc - 対象ドキュメント
     * @returns {object} ビュー状態 { view, zoom, center }
     */
    function captureViewState(targetDoc) {
        var viewState = { view: null, zoom: null, center: null };
        try {
            viewState.view = targetDoc.activeView;
            viewState.zoom = viewState.view.zoom;
            viewState.center = viewState.view.centerPoint;
        } catch (eCaptureView) {
            logError(eCaptureView, "captureViewState");
        }
        return viewState;
    }

    /**
     * 控えておいたビュー状態を復元する
     * @param {Document} targetDoc - 対象ドキュメント
     * @param {object} viewState - captureViewState() の戻り値
     * @returns {void}
     */
    function restoreViewState(targetDoc, viewState) {
        if (!viewState) return;
        try {
            var targetView = viewState.view || targetDoc.activeView;
            if (!targetView) return;
            if (viewState.zoom != null) targetView.zoom = viewState.zoom;
            if (viewState.center != null) targetView.centerPoint = viewState.center;
        } catch (eRestoreView) {
            logError(eRestoreView, "restoreViewState");
        }
    }

    /**
     * 画面ズーム用のスライダー行を追加する
     * @param {Window|Group|Panel} parentContainer - 追加先
     * @param {Document} targetDoc - 対象ドキュメント
     * @param {string} zoomLabelText - 行ラベル
     * @param {object} initialViewState - 初期ビュー状態
     * @param {object} zoomOptions - { min, max, sliderWidth, redraw }
     * @returns {object} ズーム操作用のインターフェイス
     */
    function addZoomControls(parentContainer, targetDoc, zoomLabelText, initialViewState, zoomOptions) {
        var minZoom = zoomOptions.min;
        var maxZoom = zoomOptions.max;
        var doRedraw = (zoomOptions.redraw !== false);

        var zoomGroup = addRow(parentContainer, "center");
        var zoomLabel = addRowLabel(zoomGroup, String(zoomLabelText));

        var initialZoom = 1;
        try {
            initialZoom = Number((initialViewState && initialViewState.zoom != null) ? initialViewState.zoom : targetDoc.activeView.zoom);
        } catch (eReadZoom) {
            logError(eReadZoom, "addZoomControls.readZoom");
        }
        if (!initialZoom || isNaN(initialZoom)) initialZoom = 1;

        var zoomSlider = addSlider(zoomGroup, initialZoom, minZoom, maxZoom, zoomOptions.sliderWidth);
        zoomSlider.helpTip = getLabel("tooltip.zoom");

        /**
         * 操作対象のビューを返す（控えたビューがなければアクティブビュー）
         * @returns {View} 対象のビュー
         */
        function getTargetView() {
            return (initialViewState && initialViewState.view) ? initialViewState.view : targetDoc.activeView;
        }

        /**
         * 指定倍率をビューへ適用する
         * @param {number} zoomValue - 倍率
         * @returns {void}
         */
        function applyZoom(zoomValue) {
            try {
                var targetView = getTargetView();
                if (!targetView) return;
                targetView.zoom = zoomValue;
                if (doRedraw) app.redraw();
            } catch (eApplyZoom) {
                logError(eApplyZoom, "addZoomControls.applyZoom");
            }
        }

        /**
         * 現在のビュー倍率をスライダーへ反映する
         * @returns {void}
         */
        function syncFromView() {
            try {
                var targetView = getTargetView();
                if (targetView) zoomSlider.value = targetView.zoom;
            } catch (eSyncZoom) {
                logError(eSyncZoom, "addZoomControls.syncFromView");
            }
        }

        zoomSlider.onChanging = function () {
            applyZoom(Number(zoomSlider.value));
        };

        return {
            group: zoomGroup,
            label: zoomLabel,
            slider: zoomSlider,
            applyZoom: applyZoom,
            syncFromView: syncFromView,
            restoreInitial: function () { restoreViewState(targetDoc, initialViewState); }
        };
    }

    var initialViewState = captureViewState(doc);

    // =========================================
    // 設定値 / Current settings
    // スライダーの値を丸めて控えたもの。プレビューと確定の両方がここを読む
    // Rounded copies of the slider values, read by both the preview and the final output
    // =========================================

    var confettiCount = DEFAULT_COUNT;
    var generationMarginPt = 0;
    var distributionStrength = DEFAULT_STRENGTH;
    var randomSizeStrength = DEFAULT_RANDOM_SIZE;
    var opacityMin = DEFAULT_OPACITY_MIN;
    var skewMaxDeg = 0;
    var rotateMaxDeg = DEFAULT_ROTATE_MAX;
    var previousRotateMaxDeg = DEFAULT_ROTATE_MAX; /* 回転を一時OFFにしたときの復元値 / Value restored when rotation is turned back on */

    /**
     * 形状の定義（表示位置・既定値・生成関数・単独選択時のプリセット）
     * @typedef {object} ShapeDef
     * @property {string} key - LABELS.checkbox のキー
     * @property {number} column - 表示するカラム番号（0..2）
     * @property {boolean} defaultOn - 初期状態でONにするか
     * @property {number} sizeScale - 基準サイズに掛ける倍率
     * @property {string} soloPreset - Option+クリック時のプリセット（"" / "noRotate" / "noRotateNoSkew"）
     * @property {function} create - 形状を生成する関数
     */
    var SHAPE_DEFS = [
        { key: "circle",   column: 0, defaultOn: true,  sizeScale: 1.0,        soloPreset: "noRotate",       create: createCircle },
        { key: "triangle", column: 0, defaultOn: true,  sizeScale: 1.0,        soloPreset: "",               create: createTriangle },
        { key: "heart",    column: 0, defaultOn: false, sizeScale: 1.3 * 0.9,  soloPreset: "noRotateNoSkew", create: createHeart },
        { key: "square",   column: 1, defaultOn: false, sizeScale: 1.0,        soloPreset: "",               create: createSquare },
        { key: "rect",     column: 1, defaultOn: true,  sizeScale: 1.0,        soloPreset: "",               create: createRectangle },
        { key: "ribbon",   column: 1, defaultOn: false, sizeScale: 1.0,        soloPreset: "",               create: createRibbon },
        { key: "star",     column: 2, defaultOn: false, sizeScale: 1.2,        soloPreset: "",               create: createStar },
        { key: "sparkleA", column: 2, defaultOn: false, sizeScale: 1.4,        soloPreset: "",               create: createSparkleA },
        { key: "sparkleB", column: 2, defaultOn: false, sizeScale: 1.6,        soloPreset: "noRotateNoSkew", create: createSparkleB }
    ];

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
    // ダイアログ / Dialog
    // =========================================

    /**
     * 「基本設定」パネル（基準サイズ・生成数・マスク処理・マージン・分布）を作る
     * @param {Window} parentWindow - 追加先のダイアログ
     * @param {Object} dialogUI - 作ったコントロールを書き込む先
     * @returns {void}
     */
    function buildBasicPanel(parentWindow, dialogUI) {
        var basicPanel = addPanel(parentWindow, getLabel("panel.basic"));

        var baseSizeRow = addRow(basicPanel);
        addRowLabel(baseSizeRow, labelText("fieldLabel.baseSize"));
        /* スライダーの 0 が DEFAULT_BASE_SIZE_PT に対応する相対指定 / Slider 0 maps to DEFAULT_BASE_SIZE_PT */
        dialogUI.baseSizeSlider = addSlider(baseSizeRow, 0, -5, 45);
        dialogUI.baseSizeSlider.helpTip = getLabel("tooltip.baseSize");

        var countRow = addRow(basicPanel);
        addRowLabel(countRow, labelText("fieldLabel.count"));
        dialogUI.countSlider = addSlider(countRow, DEFAULT_COUNT, 10, 500);
        dialogUI.countSlider.helpTip = getLabel("tooltip.count");

        /* マスク処理・マージン / Mask & margin */
        var maskMarginGroup = basicPanel.add("group");
        maskMarginGroup.orientation = "column";
        maskMarginGroup.alignChildren = ["left", "top"];
        maskMarginGroup.margins = [0, 10, 0, 10];

        var maskRow = addRow(maskMarginGroup);
        var maskCheckbox = maskRow.add("checkbox", undefined, getLabel("checkbox.mask"));
        maskCheckbox.helpTip = getLabel("tooltip.mask");
        maskCheckbox.value = true;
        if (isTextSelection || useArtboardBounds) {
            maskCheckbox.value = false;
            maskCheckbox.enabled = false;
        }
        dialogUI.maskCheckbox = maskCheckbox;

        var marginControls = addCheckboxSliderRow(maskMarginGroup, "margin", false, 0, 0, 50);
        dialogUI.marginCheckbox = marginControls.checkbox;
        dialogUI.marginSlider = marginControls.slider;

        /* 配置分布 / Distribution */
        var distributionGroup = basicPanel.add("group");
        distributionGroup.orientation = "column";
        distributionGroup.alignChildren = ["left", "top"];

        var distributionRow = addRow(distributionGroup);
        addRowLabel(distributionRow, labelText("fieldLabel.distribution"));
        dialogUI.evenRadio = distributionRow.add("radiobutton", undefined, getLabel("radio.distributionEven"));
        dialogUI.evenRadio.helpTip = getLabel("tooltip.distributionEven");
        dialogUI.verticalRadio = distributionRow.add("radiobutton", undefined, getLabel("radio.distributionVertical"));
        dialogUI.verticalRadio.helpTip = getLabel("tooltip.distributionVertical");
        dialogUI.radialRadio = distributionRow.add("radiobutton", undefined, getLabel("radio.distributionRadial"));
        dialogUI.radialRadio.helpTip = getLabel("tooltip.distributionRadial");
        dialogUI.evenRadio.value = true;

        var strengthRow = addRow(distributionGroup);
        addRowLabel(strengthRow, labelText("fieldLabel.strength"));
        dialogUI.strengthSlider = addSlider(strengthRow, DEFAULT_STRENGTH, 1.0, 6.0, NARROW_SLIDER_WIDTH);
        dialogUI.strengthSlider.helpTip = getLabel("tooltip.strength");
        strengthRow.enabled = false;
        dialogUI.strengthRow = strengthRow;
    }

    /**
     * 「形状」パネル（形状のチェックボックスとシンボル行）を作る
     * @param {Window} parentWindow - 追加先のダイアログ
     * @param {Object} dialogUI - 作ったコントロールを書き込む先
     * @returns {void}
     */
    function buildShapePanel(parentWindow, dialogUI) {
        var shapePanel = addPanel(parentWindow, getLabel("panel.shape"));

        var shapeColumnsGroup = shapePanel.add("group");
        shapeColumnsGroup.orientation = "row";
        shapeColumnsGroup.alignment = ["left", "top"];
        shapeColumnsGroup.alignChildren = ["left", "top"];
        shapeColumnsGroup.spacing = 0;

        var shapeColumns = [];
        for (var i = 0; i < 3; i++) {
            var shapeColumn = shapeColumnsGroup.add("group");
            shapeColumn.orientation = "column";
            shapeColumn.alignChildren = ["left", "top"];
            shapeColumns.push(shapeColumn);
        }

        /* 形状チェックボックスの一覧（シンボルを含む）/ Shape toggles including the symbol entry */
        var shapeToggles = [];
        for (var j = 0; j < SHAPE_DEFS.length; j++) {
            var shapeDef = SHAPE_DEFS[j];
            shapeDef.checkbox = shapeColumns[shapeDef.column].add("checkbox", undefined, getLabel("checkbox." + shapeDef.key));
            shapeDef.checkbox.value = shapeDef.defaultOn;
            shapeDef.checkbox.helpTip = getLabel("tooltip.shape");
            shapeToggles.push(shapeDef);
        }

        /* シンボル行（チェック + ドロップダウン）/ Symbol row */
        var symbolRow = addRow(shapePanel);
        var symbolCheckbox = symbolRow.add("checkbox", undefined, getLabel("checkbox.symbol"));
        symbolCheckbox.helpTip = getLabel("tooltip.symbol");
        symbolCheckbox.value = false;
        symbolCheckbox.enabled = false; /* シンボル未選択のうちはディム / Dimmed until a symbol is picked */
        var symbolDropdown = symbolRow.add("dropdownlist", undefined, [getLabel("dropdown.symbolNone")]);
        symbolDropdown.selection = 0;
        symbolDropdown.helpTip = getLabel("tooltip.symbolList");
        symbolDropdown.preferredSize.width = SYMBOL_DROPDOWN_WIDTH;

        shapeToggles.push({ key: "symbol", checkbox: symbolCheckbox, soloPreset: "" });

        var shapeCheckboxes = [];
        for (var k = 0; k < shapeToggles.length; k++) {
            shapeCheckboxes.push(shapeToggles[k].checkbox);
        }
        unifyCheckboxLabelWidth(shapeCheckboxes);

        dialogUI.shapeToggles = shapeToggles;
        dialogUI.symbolCheckbox = symbolCheckbox;
        dialogUI.symbolDropdown = symbolDropdown;
    }

    /**
     * 「ランダム」パネル（大きさ・不透明度・歪み・回転）を作る
     * @param {Window} parentWindow - 追加先のダイアログ
     * @param {Object} dialogUI - 作ったコントロールを書き込む先
     * @returns {void}
     */
    function buildRandomPanel(parentWindow, dialogUI) {
        var randomPanel = addPanel(parentWindow, getLabel("panel.random"));

        var randomSizeControls = addCheckboxSliderRow(randomPanel, "randomSize", true, DEFAULT_RANDOM_SIZE, 100, 300);
        /* スライダーは反転指定（値 = 100 − 不透明度の下限）/ Reversed slider: value = 100 − minimum opacity */
        var opacityControls = addCheckboxSliderRow(randomPanel, "opacity", true, 100 - DEFAULT_OPACITY_MIN, 0, 100);
        var skewControls = addCheckboxSliderRow(randomPanel, "skew", false, 0, 0, SKEW_MAX_DEG);
        var rotateControls = addCheckboxSliderRow(randomPanel, "rotate", true, DEFAULT_ROTATE_MAX, 0, 360);

        unifyCheckboxLabelWidth([randomSizeControls.checkbox, opacityControls.checkbox, skewControls.checkbox, rotateControls.checkbox]);

        dialogUI.randomSizeCheckbox = randomSizeControls.checkbox;
        dialogUI.randomSizeSlider = randomSizeControls.slider;
        dialogUI.opacityCheckbox = opacityControls.checkbox;
        dialogUI.opacitySlider = opacityControls.slider;
        dialogUI.skewCheckbox = skewControls.checkbox;
        dialogUI.skewSlider = skewControls.slider;
        dialogUI.rotateCheckbox = rotateControls.checkbox;
        dialogUI.rotateSlider = rotateControls.slider;
    }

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

    /**
     * ダイアログと各コントロールを作る
     * @returns {Object} ダイアログ（dialog）と各コントロールの参照
     */
    function buildDialog() {
        var dialogUI = {};
        var confettiDialog = new Window("dialog", getLabel("dialog.title"));
        setupWindow(confettiDialog);
        dialogUI.dialog = confettiDialog;

        buildBasicPanel(confettiDialog, dialogUI);
        buildShapePanel(confettiDialog, dialogUI);
        buildRandomPanel(confettiDialog, dialogUI);

        /* ズーム / Zoom */
        dialogUI.zoomControls = addZoomControls(confettiDialog, doc, labelText("fieldLabel.zoom"), initialViewState, {
            min: 0.1,
            max: 16,
            sliderWidth: SLIDER_WIDTH,
            redraw: true
        });

        var buttonRow = addButtonRow(confettiDialog);
        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
        alignRightOnlyButtonRow(buttonRow);
        confettiDialog.defaultElement = btnOK;
        return dialogUI;
    }

    var dialogUI = buildDialog();

    // 選択の収集と境界（再利用パーツ） / Selection items and bounds (reusable)

    /* 座標を同じと見なす許容値（pt） / Tolerance for treating coordinates as equal, in points */
    var SELECTION_ITEMS_TOLERANCE = 0.001;

    /**
     * 選択やコレクションを、オブジェクトの配列にそろえる
     * TextRange・PathItem は length を持つので、typename で1個か集まりかを見分ける
     * @param {*} source - doc.selection、配列、DOM のコレクション、または単独のオブジェクト
     * @returns {Array} オブジェクトの配列（空なら []）
     */
    function normalizeSelectionItems(source) {
        var items = [];
        if (!source) return items;
        var typeName = "";
        try { typeName = source.typename || ""; } catch (e) { /* 読めない種類 / unreadable kind */ }
        /* 単数形の typename は1個（PageItems などのコレクションは s で終わる）
           A singular typename is one object (collections such as PageItems end in s) */
        if (typeName && !/s$/.test(typeName)) return [source];
        if (typeof source.length !== "number") return items;
        for (var i = 0; i < source.length; i++) items.push(source[i]);
        return items;
    }

    /**
     * 文字カーソルの選択（TextRange）を、それを含むテキストフレームに読み替える
     * @param {TextRange} textRange - 文字の範囲
     * @returns {TextFrame|null} テキストフレーム（たどれなければ null）
     */
    function resolveTextRangeFrame(textRange) {
        var current = textRange;
        /* parent をたどる（深さは念のため制限） / Walk up the parents, with a safety limit */
        for (var depth = 0; depth < 10 && current; depth++) {
            try {
                if (current.typename === "TextFrame") return current;
                current = current.parent;
            } catch (e) {
                break;
            }
        }
        /* ストーリーの先頭フレームで代用する / Fall back to the first frame of the story */
        try {
            var storyFrames = textRange.story.textFrames;
            if (storyFrames.length > 0) return storyFrames[0];
        } catch (e2) { /* ストーリーを持たない / no story */ }
        return null;
    }

    /**
     * 選択から条件に合うオブジェクトを集める（グループ・レイヤーを再帰でたどり、重複は除く）
     * 条件に合ったオブジェクトの中へは進まない
     * @param {*} source - doc.selection、配列、コレクション、または単独のオブジェクト
     * @param {Object} [options] - 収集の設定
     * @param {function(PageItem): boolean} [options.accept] - 集める条件（既定はグループ・レイヤー以外すべて）
     * @param {boolean} [options.enterGroups] - グループの中をたどる（既定 true）
     * @param {boolean} [options.enterClipGroups] - クリップグループの中をたどる（既定は enterGroups と同じ）
     * @param {boolean} [options.enterCompoundPaths] - 複合パスの中のパスをたどる（既定 false）
     * @param {boolean} [options.textRangeToFrame] - 文字の選択をテキストフレームに読み替える（既定 true）
     * @param {boolean} [options.skipLocked] - ロックされたものを中ごと外す（既定 false）
     * @param {boolean} [options.skipHidden] - 非表示のものを中ごと外す（既定 false）
     * @param {boolean} [options.skipClipMasks] - クリッピングマスクを外す（既定 false）
     * @param {boolean} [options.skipGuides] - ガイドを外す（既定 false）
     * @param {boolean} [options.unique] - 同じ参照を1回だけにする（既定 true。数千件で遅ければ false）
     * @returns {Array} 集めたオブジェクト（前面→背面の順）
     */
    function collectSelectionItems(source, options) {
        var opts = options || {};
        var enterGroups = (opts.enterGroups !== false);
        var enterClipGroups = (opts.enterClipGroups === undefined) ? enterGroups : (opts.enterClipGroups === true);
        var accept = opts.accept || function (item) {
            return item.typename !== "GroupItem" && item.typename !== "Layer";
        };
        var collected = [];

        /**
         * 集めた配列に加える（unique のときは同じ参照を足さない）
         * @param {PageItem} item - 加えるオブジェクト
         * @returns {void}
         */
        function pushItem(item) {
            if (opts.unique !== false) {
                for (var k = 0; k < collected.length; k++) {
                    if (collected[k] === item) return;
                }
            }
            collected.push(item);
        }

        /**
         * 設定に従って外すオブジェクトか判定する
         * @param {PageItem} item - 判定するオブジェクト
         * @returns {boolean} 外すなら true
         */
        function isSkipped(item) {
            try {
                if (item.typename === "Layer") {
                    if (opts.skipLocked && item.locked) return true;
                    if (opts.skipHidden && !item.visible) return true;
                    return false;
                }
                if (opts.skipLocked && item.locked) return true;
                if (opts.skipHidden && item.hidden) return true;
                if (opts.skipGuides && item.guides === true) return true;
                if (opts.skipClipMasks && isClipMaskItem(item)) return true;
            } catch (e) {
                /* 読めないプロパティは「外さない」に倒す / Unreadable properties do not exclude */
            }
            return false;
        }

        /**
         * 1件をたどって集める
         * @param {PageItem} item - 対象のオブジェクト
         * @returns {void}
         */
        function visit(item) {
            if (!item) return;
            var typeName = "";
            try { typeName = item.typename; } catch (e) { return; }

            if (typeName === "TextRange" || typeName === "InsertionPoint") {
                if (opts.textRangeToFrame === false) {
                    if (accept(item)) pushItem(item);
                    return;
                }
                visit(resolveTextRangeFrame(item));
                return;
            }
            if (isSkipped(item)) return;
            if (accept(item)) {
                pushItem(item);
                return;
            }

            var children = null;
            if (typeName === "GroupItem") {
                var isClipped = false;
                try { isClipped = (item.clipped === true); } catch (e2) { }
                if (isClipped ? enterClipGroups : enterGroups) children = item.pageItems;
            } else if (typeName === "CompoundPathItem") {
                if (opts.enterCompoundPaths) children = item.pathItems;
            } else if (typeName === "Layer") {
                /* 重なり順はサブレイヤーとページアイテムで別々なので、ページアイテム→サブレイヤーの順にする
                   Page items and sublayers stack separately; visit page items first, then sublayers */
                walk(item.pageItems);
                walk(item.layers);
                return;
            }
            if (children) walk(children);
        }

        /**
         * 集まりの各要素をたどる
         * @param {*} list - 配列またはコレクション
         * @returns {void}
         */
        function walk(list) {
            var listItems = normalizeSelectionItems(list);
            for (var i = 0; i < listItems.length; i++) visit(listItems[i]);
        }

        walk(source);
        return collected;
    }

    /**
     * テキストフレームの種類を "point" / "area" / "path" で返す
     * @param {TextFrame} textFrame - テキストフレーム
     * @returns {string} 種類のキー（判定できなければ ""）
     */
    function getTextFrameKindKey(textFrame) {
        try {
            if (textFrame.kind === TextType.POINTTEXT) return "point";
            if (textFrame.kind === TextType.AREATEXT) return "area";
            if (textFrame.kind === TextType.PATHTEXT) return "path";
        } catch (e) { /* kind を読めない / kind is unreadable */ }
        return "";
    }

    /**
     * 選択からテキストフレームを集める（グループの中・文字カーソルの選択を含む）
     * @param {*} source - doc.selection など
     * @param {Object} [options] - collectSelectionItems と同じ設定に加えて次を受ける
     * @param {string[]} [options.kinds] - 集める種類（"point" / "area" / "path"。既定はすべて）
     * @returns {TextFrame[]} テキストフレーム（前面→背面の順）
     */
    function collectSelectionTextFrames(source, options) {
        var opts = {};
        var sourceOptions = options || {};
        for (var key in sourceOptions) {
            if (sourceOptions.hasOwnProperty(key)) opts[key] = sourceOptions[key];
        }
        var kindFilter = null;
        if (opts.kinds && opts.kinds.length) {
            kindFilter = {};
            for (var i = 0; i < opts.kinds.length; i++) kindFilter[opts.kinds[i]] = true;
        }
        opts.accept = function (item) {
            if (item.typename !== "TextFrame") return false;
            return !kindFilter || kindFilter[getTextFrameKindKey(item)] === true;
        };
        /* 種類で外したテキストは中をたどらない（accept が false でも子は無い） / Text frames have no children to walk */
        return collectSelectionItems(source, opts);
    }

    /**
     * 選択からパスを集める（グループの中を含む）
     * @param {*} source - doc.selection など
     * @param {Object} [options] - collectSelectionItems と同じ設定に加えて次を受ける
     * @param {string} [options.compoundPaths] - 複合パスの扱い。"children"（中のパス、既定）/ "whole"（複合パスごと）/ "skip"（外す）
     * @returns {Array} PathItem（"whole" のときは CompoundPathItem も）の配列
     */
    function collectSelectionPathItems(source, options) {
        var opts = {};
        var sourceOptions = options || {};
        for (var key in sourceOptions) {
            if (sourceOptions.hasOwnProperty(key)) opts[key] = sourceOptions[key];
        }
        var compoundMode = opts.compoundPaths || "children";
        opts.enterCompoundPaths = (compoundMode === "children");
        opts.accept = function (item) {
            if (item.typename === "PathItem") return true;
            return compoundMode === "whole" && item.typename === "CompoundPathItem";
        };
        return collectSelectionItems(source, opts);
    }

    /**
     * クリッピングマスク（クリップグループの型）か判定する
     * パスは clipping、複合パスは中の先頭パスの clipping、テキストは clipping が無いので「クリップグループの先頭」で見る
     * @param {PageItem} item - 判定するオブジェクト
     * @returns {boolean} マスクなら true
     */
    function isClipMaskItem(item) {
        try {
            if (item.typename === "PathItem") return item.clipping === true;
            if (item.typename === "CompoundPathItem") {
                return item.pathItems.length > 0 && item.pathItems[0].clipping === true;
            }
            if (item.typename === "TextFrame") {
                var parentGroup = item.parent;
                return parentGroup.typename === "GroupItem" && parentGroup.clipped === true &&
                    parentGroup.pageItems.length > 0 && parentGroup.pageItems[0] === item;
            }
        } catch (e) { /* 読めない種類はマスクではない / unreadable kinds are not masks */ }
        return false;
    }

    /**
     * クリップグループの型（マスク）を返す
     * フラグで探し、見つからなければ先頭（pageItems[0]）を返す（型は常に最前面。テキストの型はフラグを持たない）
     * @param {GroupItem} groupItem - 対象のグループ
     * @returns {PageItem|null} マスク（クリップグループでなければ null）
     */
    function getClipMaskItem(groupItem) {
        try {
            if (!groupItem || groupItem.typename !== "GroupItem" || groupItem.clipped !== true) return null;
            var groupChildren = groupItem.pageItems;
            if (groupChildren.length === 0) return null;
            for (var i = 0; i < groupChildren.length; i++) {
                var childType = groupChildren[i].typename;
                if ((childType === "PathItem" || childType === "CompoundPathItem") && isClipMaskItem(groupChildren[i])) {
                    return groupChildren[i];
                }
            }
            return groupChildren[0];
        } catch (e) {
            return null;
        }
    }

    /**
     * グループの中（入れ子を含む）にクリップグループがあるか判定する
     * @param {GroupItem} groupItem - 対象のグループ
     * @returns {boolean} あれば true
     */
    function hasClippedDescendant(groupItem) {
        try {
            var groupChildren = groupItem.pageItems;
            for (var i = 0; i < groupChildren.length; i++) {
                if (groupChildren[i].typename !== "GroupItem") continue;
                if (groupChildren[i].clipped === true || hasClippedDescendant(groupChildren[i])) return true;
            }
        } catch (e) { /* 中を読めない / cannot read the children */ }
        return false;
    }

    /**
     * 環境設定の［プレビュー境界を使用］を読む
     * @returns {boolean} オンなら true（読めなければ false）
     */
    function readUsePreviewBoundsPreference() {
        try {
            return app.preferences.getBooleanPreference("includeStrokeInBounds");
        } catch (e) {
            return false;
        }
    }

    /**
     * 見た目どおりの境界を返す。クリップグループはマスクの境界、
     * 中にクリップグループを含むグループは子の境界を合わせたもの（隠れた部分を含めない）
     * @param {PageItem} item - 対象のオブジェクト
     * @param {boolean} [usePreviewBounds] - true で visibleBounds、false で geometricBounds（省略時は環境設定に従う）
     * @returns {number[]|null} [左, 上, 右, 下] の新しい配列（測れなければ null）
     */
    function getClipAwareBounds(item, usePreviewBounds) {
        var usePreview = (usePreviewBounds === undefined || usePreviewBounds === null) ?
            readUsePreviewBoundsPreference() : (usePreviewBounds === true);
        try {
            var measuredItem = item;
            if (item.typename === "GroupItem") {
                var maskItem = getClipMaskItem(item);
                if (maskItem) {
                    measuredItem = maskItem;
                } else if (hasClippedDescendant(item)) {
                    /* グループ自体の効果（影など）の広がりは含まれなくなる
                       This leaves out the reach of effects applied to the group itself (drop shadows etc.) */
                    var childBounds = getClipAwareUnionBounds(filterMeasurableChildren(item.pageItems), usePreview);
                    if (childBounds) return childBounds;
                }
            }
            var bounds = usePreview ? measuredItem.visibleBounds : measuredItem.geometricBounds;
            return [bounds[0], bounds[1], bounds[2], bounds[3]];
        } catch (e) {
            return null;
        }
    }

    /**
     * 境界の計算に入れる子だけを残す（非表示とガイドを外す）
     * @param {*} childList - 子のコレクション
     * @returns {Array} 残した子
     */
    function filterMeasurableChildren(childList) {
        var childItems = normalizeSelectionItems(childList);
        var measurable = [];
        for (var i = 0; i < childItems.length; i++) {
            try {
                if (childItems[i].hidden === true || childItems[i].guides === true) continue;
            } catch (e) { /* 読めなければ残す / keep when unreadable */ }
            measurable.push(childItems[i]);
        }
        return measurable;
    }

    /**
     * 複数のオブジェクトを囲む外接範囲を返す（クリップグループはマスクで測る）
     * @param {*} items - オブジェクトの配列・コレクション・選択
     * @param {boolean} [usePreviewBounds] - true で visibleBounds、false で geometricBounds（省略時は環境設定に従う）
     * @returns {number[]|null} [左, 上, 右, 下]（測れるものが無ければ null）
     */
    function getClipAwareUnionBounds(items, usePreviewBounds) {
        var usePreview = (usePreviewBounds === undefined || usePreviewBounds === null) ?
            readUsePreviewBoundsPreference() : (usePreviewBounds === true);
        var itemList = normalizeSelectionItems(items);
        var unionBounds = null;
        for (var i = 0; i < itemList.length; i++) {
            var itemBounds = getClipAwareBounds(itemList[i], usePreview);
            if (!itemBounds) continue;
            if (!unionBounds) {
                unionBounds = itemBounds;
                continue;
            }
            if (itemBounds[0] < unionBounds[0]) unionBounds[0] = itemBounds[0];
            if (itemBounds[1] > unionBounds[1]) unionBounds[1] = itemBounds[1];
            if (itemBounds[2] > unionBounds[2]) unionBounds[2] = itemBounds[2];
            if (itemBounds[3] < unionBounds[3]) unionBounds[3] = itemBounds[3];
        }
        return unionBounds;
    }

    /**
     * 2つの座標を許容値つきで比べる
     * @param {number} valueA - 座標A（pt）
     * @param {number} valueB - 座標B（pt）
     * @param {number} [tolerance] - 許容値（pt、既定は SELECTION_ITEMS_TOLERANCE）
     * @returns {boolean} 差が許容値以下なら true
     */
    function isNearlySameCoordinate(valueA, valueB, tolerance) {
        var limit = (typeof tolerance === "number") ? tolerance : SELECTION_ITEMS_TOLERANCE;
        return Math.abs(valueA - valueB) <= limit;
    }

    /**
     * 2つの境界を許容値つきで比べる
     * @param {number[]} boundsA - [左, 上, 右, 下]
     * @param {number[]} boundsB - [左, 上, 右, 下]
     * @param {number} [tolerance] - 許容値（pt、既定は SELECTION_ITEMS_TOLERANCE）
     * @returns {boolean} 4辺とも許容値以内なら true
     */
    function areBoundsNearlyEqual(boundsA, boundsB, tolerance) {
        if (!boundsA || !boundsB) return false;
        for (var i = 0; i < 4; i++) {
            if (!isNearlySameCoordinate(boundsA[i], boundsB[i], tolerance)) return false;
        }
        return true;
    }

    // 選択の収集と境界（再利用パーツ）ここまで / End of the reusable selection items and bounds

    // =========================================
    // 生成エリアの算出 / Generation area
    // =========================================

    /**
     * 基準となる領域（選択オブジェクトまたはアートボード）を取得する
     * @returns {Array<number>|null} [左, 上, 右, 下]（取得できない場合は null）
     */
    function getTargetBounds() {
        try {
            if (useArtboardBounds) {
                return doc.artboards[doc.artboards.getActiveArtboardIndex()].artboardRect;
            }
            /* クリップグループはマスクの範囲 / A clip group is measured by its mask */
            if (selectedItem) return getClipAwareBounds(selectedItem, false);
        } catch (eTargetBounds) {
            logError(eTargetBounds, "getTargetBounds");
        }
        return null;
    }

    /**
     * マージンを反映した生成エリアを取得する
     * @returns {Array<number>|null} [左, 上, 右, 下]（取得できない場合は null）
     */
    function getEffectiveBounds() {
        var bounds = getTargetBounds();
        if (!bounds) return null;

        var left = bounds[0], top = bounds[1], right = bounds[2], bottom = bounds[3];
        if (dialogUI.marginCheckbox.value && generationMarginPt !== 0) {
            left -= generationMarginPt;
            top += generationMarginPt;
            right += generationMarginPt;
            bottom -= generationMarginPt;
        }
        return [left, top, right, bottom];
    }

    /**
     * 対象サイズからマージンの上限値を求める（幅と高さの合計の 1/6）
     * @returns {number} マージンの最大値（pt）
     */
    function computeMaxMarginFromTarget() {
        var bounds = getTargetBounds();
        if (!bounds) return 50;

        var width = Math.abs(Number(bounds[2]) - Number(bounds[0]));
        var height = Math.abs(Number(bounds[1]) - Number(bounds[3]));
        var maxMargin = (width + height) / 6;

        if (!maxMargin || isNaN(maxMargin) || maxMargin < 0) return 50;
        return Math.min(maxMargin, 100000); /* 念のため上限 / Guard against absurd values */
    }

    /**
     * マージンスライダーの上限を対象サイズに合わせて更新する
     * @returns {void}
     */
    function applyMarginMaxToUI() {
        var maxMargin = computeMaxMarginFromTarget();
        dialogUI.marginSlider.maxvalue = maxMargin;
        if (Number(dialogUI.marginSlider.value) > maxMargin) dialogUI.marginSlider.value = maxMargin;
        if (generationMarginPt > maxMargin) generationMarginPt = maxMargin;
    }

    /**
     * 基準サイズ（pt）を取得する
     * @returns {number} 基準サイズ（0.1pt 刻み）
     */
    function getBaseSizePt() {
        var sizePt = DEFAULT_BASE_SIZE_PT + Number(dialogUI.baseSizeSlider.value);
        if (isNaN(sizePt)) sizePt = DEFAULT_BASE_SIZE_PT;
        if (sizePt < 0.1) sizePt = 0.1;
        return Math.round(sizePt * 10) / 10;
    }

    /**
     * 1個ぶんの紙吹雪サイズを求める（ランダム量を反映）
     * @returns {number} サイズ（pt）
     */
    function getConfettiSize() {
        var baseSize = getBaseSizePt();
        if (!dialogUI.randomSizeCheckbox.value) return baseSize;

        var strength = Math.min(Math.max(randomSizeStrength, 100), 300);
        /* 100 でほぼ固定、300 で最大 ±150% の揺れ / 100 keeps the size fixed, 300 allows ±150% */
        var maxRange = baseSize * 1.5 * ((strength - 100) / 200);
        var size = baseSize + randomBetween(-maxRange, maxRange);
        return (size < 0.1) ? 0.1 : size;
    }

    /**
     * min 以上 max 未満の乱数を返す
     * @param {number} min - 下限
     * @param {number} max - 上限
     * @returns {number} 乱数
     */
    function randomBetween(min, max) {
        return Math.random() * (max - min) + min;
    }

    /**
     * 分布設定に従って生成位置をサンプリングする
     * @param {Array<number>} bounds - [左, 上, 右, 下]
     * @returns {object} 生成位置 { x, y }
     */
    function pickConfettiPoint(bounds) {
        var left = bounds[0], top = bounds[1], right = bounds[2], bottom = bounds[3];
        var centerX = (left + right) * 0.5;
        var centerY = (top + bottom) * 0.5;

        /* 全体に均等 / Uniform */
        if (dialogUI.evenRadio.value) {
            return { x: randomBetween(left, right), y: randomBetween(bottom, top) };
        }

        /* 垂直方向（上を濃く、下を薄く）/ Top-biased gradient */
        if (dialogUI.verticalRadio.value) {
            var height = top - bottom;
            var gradientPower = 1 + (distributionStrength - 1) * 0.6; /* 1..4 程度へマップ / Map roughly to 1..4 */
            var verticalRatio = 1 - Math.pow(1 - Math.random(), gradientPower);
            return { x: randomBetween(left, right), y: bottom + height * verticalRatio };
        }

        /* 放射状（中心ほど出にくい）/ Radial outward */
        var angle = randomBetween(0, Math.PI * 2);
        var cosAngle = Math.cos(angle);
        var sinAngle = Math.sin(angle);

        /* その角度で矩形内に収まる最大半径 / Largest radius that stays inside the rectangle */
        var maxRadiusX = (cosAngle === 0) ? 1e12 : (cosAngle > 0 ? (right - centerX) / cosAngle : (left - centerX) / cosAngle);
        var maxRadiusY = (sinAngle === 0) ? 1e12 : (sinAngle > 0 ? (top - centerY) / sinAngle : (bottom - centerY) / sinAngle);
        var maxRadius = Math.min(Math.abs(maxRadiusX), Math.abs(maxRadiusY));

        var strength = Math.min(Math.max(distributionStrength, 1), 6);
        var radius = maxRadius * (1 - Math.pow(1 - Math.random(), strength));

        return { x: centerX + cosAngle * radius, y: centerY + sinAngle * radius };
    }

    // =========================================
    // 形状の生成 / Shape creation
    // =========================================

    /**
     * 長方形を生成する（横長寄りの比率）
     * @param {Layer|GroupItem} container - 追加先
     * @param {number} left - 左端
     * @param {number} top - 上端
     * @param {number} size - 基準サイズ
     * @returns {PathItem} 生成したパス
     */
    function createRectangle(container, left, top, size) {
        return container.pathItems.rectangle(top, left, size * 1.4, size * 1.4 * randomBetween(0.3, 0.6));
    }

    /**
     * 正方形を生成する
     * @param {Layer|GroupItem} container - 追加先
     * @param {number} left - 左端
     * @param {number} top - 上端
     * @param {number} size - 一辺の長さ
     * @returns {PathItem} 生成したパス
     */
    function createSquare(container, left, top, size) {
        return container.pathItems.rectangle(top, left, size, size);
    }

    /**
     * 円を生成する
     * @param {Layer|GroupItem} container - 追加先
     * @param {number} left - 左端
     * @param {number} top - 上端
     * @param {number} size - 直径
     * @returns {PathItem} 生成したパス
     */
    function createCircle(container, left, top, size) {
        return container.pathItems.ellipse(top, left, size, size);
    }

    /**
     * 三角形を生成する
     * @param {Layer|GroupItem} container - 追加先
     * @param {number} left - 左端
     * @param {number} top - 上端
     * @param {number} size - 底辺の長さ
     * @returns {PathItem} 生成したパス
     */
    function createTriangle(container, left, top, size) {
        var triangle = container.pathItems.add();
        var height = size * 1.2;
        triangle.setEntirePath([
            [left, top],
            [left + size, top],
            [left + size * 0.5, top - height]
        ]);
        triangle.closed = true;
        return triangle;
    }

    /**
     * 星型のパスを生成する（外接正方形の左上基準）
     * @param {Layer|GroupItem} container - 追加先
     * @param {number} left - 左端
     * @param {number} top - 上端
     * @param {number} size - 外接正方形の一辺
     * @param {number} pointCount - 頂点の数
     * @param {number} innerRatio - 外側半径に対する内側半径の比
     * @param {number} startDeg - 最初の頂点の角度
     * @returns {PathItem} 生成したパス
     */
    function createStarPath(container, left, top, size, pointCount, innerRatio, startDeg) {
        var outerRadius = size * 0.5;
        var innerRadius = outerRadius * innerRatio;
        var centerX = left + outerRadius;
        var centerY = top - outerRadius;

        var vertexCount = pointCount * 2;
        var angleStep = 360 / vertexCount;
        var starPoints = [];
        for (var i = 0; i < vertexCount; i++) {
            var radius = (i % 2 === 0) ? outerRadius : innerRadius;
            var angle = (startDeg + i * angleStep) * Math.PI / 180;
            starPoints.push([centerX + Math.cos(angle) * radius, centerY + Math.sin(angle) * radius]);
        }

        var star = container.pathItems.add();
        star.setEntirePath(starPoints);
        star.closed = true;
        return star;
    }

    /**
     * 五芒星を生成する
     * @param {Layer|GroupItem} container - 追加先
     * @param {number} left - 左端
     * @param {number} top - 上端
     * @param {number} size - 外接正方形の一辺
     * @returns {PathItem} 生成したパス
     */
    function createStar(container, left, top, size) {
        return createStarPath(container, left, top, size, 5, 0.5, 90);
    }

    /**
     * キラキラA（尖った四芒星）を生成する
     * @param {Layer|GroupItem} container - 追加先
     * @param {number} left - 左端
     * @param {number} top - 上端
     * @param {number} size - 外接正方形の一辺
     * @returns {PathItem} 生成したパス
     */
    function createSparkleA(container, left, top, size) {
        return createStarPath(container, left, top, size, 4, 0.25, -90);
    }

    /**
     * キラキラB（ベジエで辺をへこませた四芒星）を生成する
     * @param {Layer|GroupItem} container - 追加先
     * @param {number} left - 左端
     * @param {number} top - 上端
     * @param {number} size - 外接正方形の一辺
     * @returns {PathItem} 生成したパス
     */
    function createSparkleB(container, left, top, size) {
        var curveFactor = 0.8; /* 中心へハンドルを引き込む量 / How far handles are pulled toward the center */
        var centerX = left + size / 2;
        var centerY = top - size / 2;
        var halfSize = size / 2;
        var handleLength = halfSize * curveFactor;

        /* 上・右・下・左の4頂点と、そのハンドル位置 / Four vertices and their handle positions */
        var vertices = [
            { anchor: [centerX, centerY + halfSize], handle: [centerX, centerY + halfSize - handleLength] },
            { anchor: [centerX + halfSize, centerY], handle: [centerX + halfSize - handleLength, centerY] },
            { anchor: [centerX, centerY - halfSize], handle: [centerX, centerY - halfSize + handleLength] },
            { anchor: [centerX - halfSize, centerY], handle: [centerX - halfSize + handleLength, centerY] }
        ];

        var sparkle = container.pathItems.add();
        for (var i = 0; i < vertices.length; i++) {
            var pathPoint = sparkle.pathPoints.add();
            pathPoint.anchor = vertices[i].anchor;
            pathPoint.leftDirection = vertices[i].handle;
            pathPoint.rightDirection = vertices[i].handle;
            pathPoint.pointType = PointType.CORNER;
        }
        sparkle.closed = true;
        return sparkle;
    }

    /**
     * リボン（1/4円弧を2つつないだS字の帯）を生成する
     * @param {Layer|GroupItem} container - 追加先
     * @param {number} left - 左端
     * @param {number} top - 上端
     * @param {number} size - 基準サイズ
     * @returns {PathItem} 生成したパス
     */
    function createRibbon(container, left, top, size) {
        var centerX = left + size * 0.5;
        var centerY = top - size * 0.5;
        var radius = Math.max(0.8, size * 0.72);   /* 円弧の半径 / arc radius */
        var halfWidth = Math.max(0.25, size * 0.165); /* 帯の半幅 / half width of the band */
        var segmentCount = 10;                     /* 円弧の分割数 / arc subdivisions */

        /**
         * 円周上の点を返す
         * @param {number} circleCenterX - 円の中心X
         * @param {number} circleCenterY - 円の中心Y
         * @param {number} deg - 角度（度）
         * @returns {Array<number>} [x, y]
         */
        function pointOnCircle(circleCenterX, circleCenterY, deg) {
            var angle = deg * Math.PI / 180;
            return [circleCenterX + Math.cos(angle) * radius, circleCenterY + Math.sin(angle) * radius];
        }

        /* 中心線: 1つ目は (0,0) を中心に 180°→90°、2つ目は (0,2r) を中心に -90°→0° / Center line built from two quarter arcs */
        var centerPoints = [];
        for (var i = 0; i <= segmentCount; i++) {
            centerPoints.push(pointOnCircle(0, 0, 180 - 90 * (i / segmentCount)));
        }
        for (var j = 1; j <= segmentCount; j++) {
            centerPoints.push(pointOnCircle(0, 2 * radius, -90 + 90 * (j / segmentCount)));
        }

        /* 中心線のYレンジは 0..2r なので、その中点を (centerX, centerY) に合わせる / Center the 0..2r span on the target point */
        var offsetX = centerX;
        var offsetY = centerY - radius;

        var upperPoints = [];
        var lowerPoints = [];
        for (var k = 0; k < centerPoints.length; k++) {
            var previousPoint = centerPoints[(k === 0) ? 0 : (k - 1)];
            var currentPoint = centerPoints[k];
            var nextPoint = centerPoints[(k === centerPoints.length - 1) ? k : (k + 1)];

            /* 接線から左法線を作り、上下にオフセットして輪郭にする / Offset along the normal to build the outline */
            var tangentX = nextPoint[0] - previousPoint[0];
            var tangentY = nextPoint[1] - previousPoint[1];
            var tangentLength = Math.sqrt(tangentX * tangentX + tangentY * tangentY) || 1;
            var normalX = -(tangentY / tangentLength);
            var normalY = tangentX / tangentLength;

            var x = currentPoint[0] + offsetX;
            var y = currentPoint[1] + offsetY;
            upperPoints.push([x + normalX * halfWidth, y + normalY * halfWidth]);
            lowerPoints.push([x - normalX * halfWidth, y - normalY * halfWidth]);
        }

        var outlinePoints = [];
        for (var upperIndex = 0; upperIndex < upperPoints.length; upperIndex++) outlinePoints.push(upperPoints[upperIndex]);
        for (var lowerIndex = lowerPoints.length - 1; lowerIndex >= 0; lowerIndex--) outlinePoints.push(lowerPoints[lowerIndex]);

        var ribbon = container.pathItems.add();
        ribbon.closed = true;
        ribbon.setEntirePath(outlinePoints);

        /* 角を立てず滑らかに見せる / Smooth every point so the band reads as a ribbon */
        try {
            for (var pointIndex = 0; pointIndex < ribbon.pathPoints.length; pointIndex++) {
                ribbon.pathPoints[pointIndex].pointType = PointType.SMOOTH;
            }
        } catch (eSmoothRibbon) {
            logError(eSmoothRibbon, "createRibbon.smooth");
        }
        ribbon.filled = true;
        ribbon.stroked = false;
        return ribbon;
    }

    /**
     * ハートを生成する（幅120・高さ80の基準座標を size にスケーリング）
     * @param {Layer|GroupItem} container - 追加先
     * @param {number} left - 左端
     * @param {number} top - 上端
     * @param {number} size - 基準サイズ
     * @returns {PathItem} 生成したパス
     */
    function createHeart(container, left, top, size) {
        var scale = size / 120;
        var centerX = left + size / 2;
        var centerY = top - size / 2;

        /**
         * 基準座標をスケーリングして実座標へ変換する
         * @param {number} x - 基準座標のX
         * @param {number} y - 基準座標のY
         * @returns {Array<number>} [x, y]
         */
        function scaled(x, y) {
            return [centerX + x * scale, centerY + y * scale];
        }

        /* 上のくぼみ → 右のふくらみ → 下の尖り → 左のふくらみ / Cleft, right lobe, tip, left lobe */
        var vertices = [
            { anchor: scaled(0, 30),    left: scaled(-20, 60),  right: scaled(20, 60),   type: PointType.CORNER },
            { anchor: scaled(60, 15),   left: scaled(60, 50),   right: scaled(60, -15),  type: PointType.SMOOTH },
            { anchor: scaled(0, -55),   left: scaled(20, -20),  right: scaled(-20, -20), type: PointType.CORNER },
            { anchor: scaled(-60, 15),  left: scaled(-60, -15), right: scaled(-60, 50),  type: PointType.SMOOTH }
        ];

        var heart = container.pathItems.add();
        for (var i = 0; i < vertices.length; i++) {
            var pathPoint = heart.pathPoints.add();
            pathPoint.anchor = vertices[i].anchor;
            pathPoint.leftDirection = vertices[i].left;
            pathPoint.rightDirection = vertices[i].right;
            pathPoint.pointType = vertices[i].type;
        }
        heart.closed = true;
        return heart;
    }

    // =========================================
    // シンボル / Symbols
    // =========================================

    var selectedSymbolName = "";
    var selectedSymbolRef = null;
    var isRefreshingSymbols = false; /* 組み直し中の onChange を無視する / ignore onChange while rebuilding the list */

    /**
     * ドキュメント内のシンボルでドロップダウンを組み直す
     * @returns {void}
     */
    function refreshSymbolDropdown() {
        dialogUI.symbolDropdown.removeAll();
        dialogUI.symbolDropdown.add("item", getLabel("dropdown.symbolNone"));

        var hasSymbols = (doc.symbols.length > 0);
        for (var i = 0; i < doc.symbols.length; i++) {
            var symbolDef = doc.symbols[i];
            var symbolEntry = dialogUI.symbolDropdown.add("item", String(symbolDef.name || ("Symbol " + (i + 1))));
            symbolEntry._symbolDef = symbolDef;
        }
        dialogUI.symbolDropdown.enabled = hasSymbols;
        isRefreshingSymbols = true;
        dialogUI.symbolDropdown.selection = 0;
        isRefreshingSymbols = false;

        /* シンボル未選択なので形状パネルの「シンボル」はディム / Dim the symbol shape until one is picked */
        clearSelectedSymbol();
    }

    /**
     * シンボルの選択を解除し、形状パネルの「シンボル」をオフにしてディムする
     * @returns {void}
     */
    function clearSelectedSymbol() {
        selectedSymbolName = "";
        selectedSymbolRef = null;
        dialogUI.symbolCheckbox.value = false;
        dialogUI.symbolCheckbox.enabled = false;
    }

    /**
     * シンボルが選択されているかを返す
     * @returns {boolean} 選択されていれば true
     */
    function hasSelectedSymbol() {
        return !!(selectedSymbolRef || selectedSymbolName);
    }

    /**
     * 選択中のシンボル定義を取得する（名前からの再探索を含む）
     * @returns {Symbol|null} シンボル定義（見つからない場合は null）
     */
    function resolveSelectedSymbol() {
        if (selectedSymbolRef) return selectedSymbolRef;
        if (!selectedSymbolName) return null;
        for (var i = 0; i < doc.symbols.length; i++) {
            if (String(doc.symbols[i].name) === String(selectedSymbolName)) return doc.symbols[i];
        }
        return null;
    }

    /**
     * シンボルインスタンスを1個生成し、指定サイズへ収める
     * @param {Layer|GroupItem} container - 追加先
     * @param {number} size - 最大辺の長さ
     * @returns {PageItem|null} 生成したアイテム（失敗時は null）
     */
    function createSymbolConfetti(container, size) {
        var symbolDef = resolveSelectedSymbol();
        if (!symbolDef) return null;

        var wrapGroup = null;
        var symbolItem = null;
        try {
            wrapGroup = container.groupItems.add();
            wrapGroup.name = SYMBOL_WRAP_NAME;
            /* SymbolItem はレイヤー直下に作るのが確実 / Creating the instance on a layer is the reliable path */
            symbolItem = doc.activeLayer.symbolItems.add(symbolDef);
            symbolItem.move(wrapGroup, ElementPlacement.PLACEATEND);
        } catch (eCreateSymbol) {
            logError(eCreateSymbol, "createSymbolConfetti");
            if (symbolItem) {
                try { symbolItem.remove(); } catch (e) { }
            }
            if (wrapGroup) {
                try { wrapGroup.remove(); } catch (e) { }
            }
            return null;
        }

        /* 最大辺が size になるよう等比スケール / Scale proportionally so the longest side matches size */
        var longestSide = Math.max(Number(wrapGroup.width), Number(wrapGroup.height));
        if (longestSide > 0) {
            var scalePercent = Math.max(1, (size / longestSide) * 100);
            wrapGroup.resize(scalePercent, scalePercent);
        }
        return wrapGroup;
    }

    // =========================================
    // 変形・体裁 / Transform & appearance
    // =========================================

    /**
     * 中心を基準にX方向のシアー（歪み）を適用する
     * @param {PageItem} targetItem - 対象アイテム
     * @param {number} shearDeg - シアー角度（度）
     * @returns {void}
     */
    function applyShearToItem(targetItem, shearDeg) {
        if (!targetItem || !shearDeg) return;
        var shearMatrix = new Matrix();
        /* X方向シアー: [1 tan; 0 1] / Shear along X */
        shearMatrix.mValueA = 1;
        shearMatrix.mValueB = Math.tan(shearDeg * Math.PI / 180);
        shearMatrix.mValueC = 0;
        shearMatrix.mValueD = 1;
        shearMatrix.mValueTX = 0;
        shearMatrix.mValueTY = 0;

        try {
            targetItem.transform(shearMatrix, true, true, true, true, 1, Transformation.CENTER);
        } catch (e) {
            /* フォールバック: shear API（環境によってはこちらが効く）/ Fall back to the shear API */
            try { targetItem.shear(shearDeg); } catch (eShear) { logError(eShear, "applyShearToItem"); }
        }
    }

    /**
     * 設定に従ってランダムな回転を適用する
     * @param {PageItem} targetItem - 対象アイテム
     * @returns {void}
     */
    function applyRandomRotate(targetItem) {
        if (!dialogUI.rotateCheckbox.value) return;
        var maxDeg = Math.min(Math.max(rotateMaxDeg, 0), 360);
        if (maxDeg > 0) targetItem.rotate(randomBetween(-maxDeg, maxDeg));
    }

    /**
     * 設定に従ってランダムな歪みを適用する
     * @param {PageItem} targetItem - 対象アイテム
     * @returns {void}
     */
    function applyRandomSkew(targetItem) {
        if (!dialogUI.skewCheckbox.value) return;
        var maxDeg = Math.min(Math.max(skewMaxDeg, 0), SKEW_MAX_DEG);
        if (maxDeg > 0) applyShearToItem(targetItem, randomBetween(-maxDeg, maxDeg));
    }

    /**
     * 設定に従ってランダムな不透明度を適用する
     * @param {PageItem} targetItem - 対象アイテム
     * @returns {void}
     */
    function applyRandomOpacity(targetItem) {
        if (!dialogUI.opacityCheckbox.value) {
            targetItem.opacity = 100;
            return;
        }
        targetItem.opacity = randomBetween(Math.min(Math.max(opacityMin, 0), 100), 100);
    }

    /**
     * アイテムの中心を指定座標へ合わせる
     * @param {PageItem} targetItem - 対象アイテム
     * @param {number} centerX - 中心X
     * @param {number} centerY - 中心Y
     * @returns {void}
     */
    function alignItemCenter(targetItem, centerX, centerY) {
        var bounds = targetItem.geometricBounds; /* [左, 上, 右, 下] / [L, T, R, B] */
        targetItem.translate(centerX - (bounds[0] + bounds[2]) / 2, centerY - (bounds[1] + bounds[3]) / 2);
    }

    /**
     * 紙吹雪に色を設定する（開いたパスは線、閉じたパスは塗り）
     * @param {PathItem} targetItem - 対象パス
     * @param {Array<number>} color - [R, G, B]
     * @returns {void}
     */
    function applyConfettiColor(targetItem, color) {
        var rgbColor = new RGBColor();
        rgbColor.red = color[0];
        rgbColor.green = color[1];
        rgbColor.blue = color[2];

        if (targetItem.closed === false) {
            targetItem.filled = false;
            targetItem.stroked = true;
            targetItem.strokeColor = rgbColor;
        } else {
            targetItem.filled = true;
            targetItem.stroked = false;
            targetItem.fillColor = rgbColor;
        }
    }

    /**
     * ONになっている形状からランダムに1つ選ぶ
     * @returns {ShapeDef|null} 選ばれた形状（候補がない場合は null）
     */
    function pickEnabledShape() {
        var candidates = [];
        for (var i = 0; i < dialogUI.shapeToggles.length; i++) {
            var shapeToggle = dialogUI.shapeToggles[i];
            if (!shapeToggle.checkbox.value) continue;
            if (shapeToggle.key === "symbol" && !hasSelectedSymbol()) continue;
            candidates.push(shapeToggle);
        }
        if (candidates.length === 0) return null;
        return candidates[Math.floor(Math.random() * candidates.length)];
    }

    /**
     * 紙吹雪を1個生成する（指定座標を中心に置く）
     * @param {Layer|GroupItem} container - 追加先
     * @param {number} centerX - 中心X
     * @param {number} centerY - 中心Y
     * @param {number} size - 基準サイズ
     * @param {Array<number>} color - [R, G, B]
     * @returns {PageItem|null} 生成したアイテム（生成できなかった場合は null）
     */
    function createConfetti(container, centerX, centerY, size, color) {
        var shapeToggle = pickEnabledShape();
        if (!shapeToggle) return null;

        if (shapeToggle.key === "symbol") {
            var symbolConfetti = createSymbolConfetti(container, size);
            if (!symbolConfetti) return null;
            applyRandomRotate(symbolConfetti);
            applyRandomSkew(symbolConfetti);
            alignItemCenter(symbolConfetti, centerX, centerY);
            applyRandomOpacity(symbolConfetti);
            return symbolConfetti;
        }

        var confetti = shapeToggle.create(container, centerX, centerY, size * shapeToggle.sizeScale);
        if (!confetti) return null;
        alignItemCenter(confetti, centerX, centerY);
        applyConfettiColor(confetti, color);
        applyRandomRotate(confetti);
        applyRandomSkew(confetti);
        applyRandomOpacity(confetti);
        return confetti;
    }

    // =========================================
    // マスク処理 / Masking
    // =========================================

    /**
     * アイテムにクリッピング指定を立てる
     * @param {PageItem} maskItem - 対象アイテム
     * @returns {boolean} 指定できたら true
     */
    function setClippingFlag(maskItem) {
        if (!maskItem) return false;
        try {
            if (maskItem.typename === "PathItem") {
                maskItem.clipping = true;
                return true;
            }
            if (maskItem.typename === "CompoundPathItem" && maskItem.pathItems.length > 0) {
                maskItem.pathItems[0].clipping = true;
                return true;
            }
            if (maskItem.typename === "GroupItem") {
                /* Pathfinder の結果がグループになる場合があるため内側のパスを使う / Pathfinder can return a group */
                if (maskItem.compoundPathItems.length > 0 && maskItem.compoundPathItems[0].pathItems.length > 0) {
                    maskItem.compoundPathItems[0].pathItems[0].clipping = true;
                    return true;
                }
                if (maskItem.pathItems.length > 0) {
                    maskItem.pathItems[0].clipping = true;
                    return true;
                }
            }
        } catch (eSetClipping) {
            logError(eSetClipping, "setClippingFlag");
        }
        return false;
    }

    /**
     * マスク処理の設定に応じて、紙吹雪を入れる器を用意する
     * @param {Layer} parentLayer - 追加先レイヤー
     * @returns {object} { container: 紙吹雪の追加先, maskGroup: マスク対象グループ（不要なら null） }
     */
    function createConfettiContainer(parentLayer) {
        if (!dialogUI.maskCheckbox.value) return { container: parentLayer, maskGroup: null };
        var maskGroup = parentLayer.groupItems.add();
        maskGroup.name = MASK_GROUP_NAME;
        return { container: maskGroup, maskGroup: maskGroup };
    }

    /**
     * グループを複製して合体し、単一のパスにする
     * @param {GroupItem} container - 複製先
     * @param {GroupItem} groupItem - 元グループ
     * @returns {PageItem|null} 合体結果（失敗時は null）
     */
    function uniteGroupToSinglePath(container, groupItem) {
        var previousSelection = doc.selection;
        var duplicatedGroup = null;
        try {
            duplicatedGroup = groupItem.duplicate(container, ElementPlacement.PLACEATEND);
        } catch (eDuplicateGroup) {
            logError(eDuplicateGroup, "uniteGroupToSinglePath.duplicate");
            return null;
        }

        var unitedItem = null;
        try {
            /* 選択を複製グループに切り替えて合体→展開 / Select the copy, then unite and expand */
            doc.selection = null;
            duplicatedGroup.selected = true;
            app.executeMenuCommand('Live Pathfinder Add');
            app.executeMenuCommand('expandStyle');
            if (doc.selection && doc.selection.length > 0) unitedItem = doc.selection[0];
        } catch (eUniteGroup) {
            logError(eUniteGroup, "uniteGroupToSinglePath.pathfinder");
        }

        doc.selection = null;
        var itemsToReselect = (previousSelection && previousSelection.length) ? previousSelection : [selectedItem];
        for (var i = 0; i < itemsToReselect.length; i++) {
            try { itemsToReselect[i].selected = true; } catch (e) { }
        }

        /* 合体できなかった複製は紙吹雪に混ざらないよう消す / Remove the leftover copy so it does not show among the confetti */
        if (!unitedItem) {
            try { duplicatedGroup.remove(); } catch (eRemoveCopy) { }
        }
        return unitedItem;
    }

    /**
     * クリップグループからクリッピングパスの候補を探す
     * @param {GroupItem} groupItem - 対象グループ
     * @returns {PageItem|null} 候補のパス（見つからない場合は null）
     */
    function findClippingCandidate(groupItem) {
        /* クリップグループは型をそのまま使う（テキストの型も含む） / A clip group uses its own mask, text masks included */
        var maskItem = getClipMaskItem(groupItem);
        if (maskItem) return maskItem;
        /* 穴あき形状を想定して CompoundPath を先に探す / Look at compound paths first */
        for (var i = 0; i < groupItem.compoundPathItems.length; i++) {
            var compoundPath = groupItem.compoundPathItems[i];
            if (compoundPath.pathItems.length > 0 && compoundPath.pathItems[0].clipping) return compoundPath;
        }
        for (var j = 0; j < groupItem.pathItems.length; j++) {
            if (groupItem.pathItems[j].clipping) return groupItem.pathItems[j];
        }
        /* 通常のグループは合体して使うので、ここでは返さない / A plain group is united instead */
        return null;
    }

    /**
     * 選択オブジェクトに合わせたマスク図形を作る
     * @param {GroupItem} container - 追加先
     * @param {PageItem} sourceItem - 元になる選択オブジェクト
     * @returns {PageItem|null} マスク図形（作れない場合は null）
     */
    function createMaskShapeFromSelection(container, sourceItem) {
        if (!container || !sourceItem) return null;

        try {
            /* Path / CompoundPath はそのまま複製（テキスト選択ではマスク処理をディムしている）
               Duplicate these as-is (masking is dimmed for a text selection) */
            var typeName = sourceItem.typename;
            if (typeName === "PathItem" || typeName === "CompoundPathItem") {
                return sourceItem.duplicate(container, ElementPlacement.PLACEATEND);
            }
            if (typeName === "GroupItem") {
                var clipCandidate = findClippingCandidate(sourceItem);
                if (clipCandidate) return clipCandidate.duplicate(container, ElementPlacement.PLACEATEND);
                /* 通常グループは合体して単一パス化。できなければ下の矩形に回す / Unite a plain group; fall back to the rectangle below */
                var unitedItem = uniteGroupToSinglePath(container, sourceItem);
                if (unitedItem) return unitedItem;
            }
        } catch (eMaskShape) {
            logError(eMaskShape, "createMaskShapeFromSelection");
        }

        /* フォールバック: バウンディング矩形 / Fall back to the bounding rectangle */
        var bounds;
        try {
            bounds = sourceItem.geometricBounds; /* [左, 上, 右, 下] / [L, T, R, B] */
        } catch (eMaskBounds) {
            logError(eMaskBounds, "createMaskShapeFromSelection.bounds");
            return null;
        }
        var width = bounds[2] - bounds[0];
        var height = bounds[1] - bounds[3];
        if (!width || !height) return null;

        var maskRect = container.pathItems.rectangle(bounds[1], bounds[0], width, height);
        /* クリッピングパスは存在が必要なので、塗りをNoColorにして不可視にする / Keep it present but invisible */
        maskRect.stroked = false;
        maskRect.filled = true;
        maskRect.fillColor = new NoColor();
        return maskRect;
    }

    /**
     * グループへクリッピングマスクを適用する
     * @param {GroupItem} maskGroup - 対象グループ
     * @param {PageItem} sourceItem - マスクの元になる選択オブジェクト
     * @returns {void}
     */
    function applyMaskToGroup(maskGroup, sourceItem) {
        if (!maskGroup || !sourceItem) return;

        var maskItem = createMaskShapeFromSelection(maskGroup, sourceItem);
        if (!maskItem) return;

        /* クリッピングパスはグループの最前面に置く / A clipping path must sit at the front */
        try {
            maskItem.move(maskGroup, ElementPlacement.PLACEATEND);
            maskItem.zOrder(ZOrderMethod.BRINGTOFRONT);
        } catch (eMoveMask) {
            logError(eMoveMask, "applyMaskToGroup.moveMask");
        }

        /* テキストを型にしたクリップグループの型は clipping を立てられないため makeMask を使う / A text mask from a clip group needs the makeMask command */
        if (maskItem.typename === "TextFrame") {
            try {
                doc.selection = null;
                maskGroup.selected = true;
                app.executeMenuCommand('makeMask');
            } catch (eMakeMask) {
                logError(eMakeMask, "applyMaskToGroup.makeMask");
            }
            return;
        }

        setClippingFlag(maskItem);
        try {
            maskGroup.clipped = true;
        } catch (eSetClipped) {
            logError(eSetClipped, "applyMaskToGroup.setGroupClipped");
        }
    }

    // =========================================
    // プレビュー / Preview
    // =========================================

    var previewLayer = null;
    var previewConfettiCount = 0; /* 直近のプレビューで生成できた数 / pieces created by the latest preview */

    /**
     * プレビュー専用レイヤーを用意する
     * @returns {void}
     */
    function ensurePreviewLayer() {
        if (previewLayer) return;
        previewLayer = doc.layers.add();
        previewLayer.name = PREVIEW_LAYER_NAME;
    }

    /**
     * プレビューの中身を消す（グループ・マスクを含む）
     * @returns {void}
     */
    function clearPreview() {
        if (previewLayer) {
            while (previewLayer.pageItems.length > 0) {
                try {
                    previewLayer.pageItems[0].remove();
                } catch (eRemovePreviewItem) {
                    logError(eRemovePreviewItem, "clearPreview");
                    break;
                }
            }
        }
        app.redraw();
    }

    /**
     * 現在の設定でプレビューを描き直す
     * @returns {void}
     */
    function drawPreview() {
        ensurePreviewLayer();
        clearPreview();
        previewConfettiCount = 0;

        try {
            var confettiContainer = createConfettiContainer(previewLayer);
            var bounds = getEffectiveBounds();
            if (!bounds) return;

            for (var i = 0; i < confettiCount; i++) {
                var point = pickConfettiPoint(bounds);
                var color = CONFETTI_COLORS[Math.floor(Math.random() * CONFETTI_COLORS.length)];
                if (createConfetti(confettiContainer.container, point.x, point.y, getConfettiSize(), color)) previewConfettiCount++;
            }
            if (confettiContainer.maskGroup && !useArtboardBounds) {
                applyMaskToGroup(confettiContainer.maskGroup, selectedItem);
            }
        } catch (eDrawPreview) {
            logError(eDrawPreview, "drawPreview");
        }
        app.redraw();
    }

    // =========================================
    // イベント / Events
    // =========================================

    /**
     * 修飾キーの状態を読む（ScriptUI のイベントではなく keyboardState を使う）
     * @returns {object} { altKey, metaKey }
     */
    function getKeyboardState() {
        var keyboardState = ScriptUI.environment.keyboardState;
        return { altKey: !!keyboardState.altKey, metaKey: !!keyboardState.metaKey };
    }

    /**
     * 指定した形状だけをONにする
     * @param {ShapeDef} activeShape - 単独で残す形状
     * @returns {void}
     */
    function setOnlyShape(activeShape) {
        for (var i = 0; i < dialogUI.shapeToggles.length; i++) {
            dialogUI.shapeToggles[i].checkbox.value = (dialogUI.shapeToggles[i] === activeShape);
        }
    }

    /**
     * 指定した形状だけをOFFにする（それ以外をON。ディムしている形状はOFFのまま）
     * @param {ShapeDef} activeShape - OFFにする形状
     * @returns {void}
     */
    function setOnlyOtherShapes(activeShape) {
        for (var i = 0; i < dialogUI.shapeToggles.length; i++) {
            var shapeCheckbox = dialogUI.shapeToggles[i].checkbox;
            shapeCheckbox.value = (dialogUI.shapeToggles[i] !== activeShape) && shapeCheckbox.enabled;
        }
    }

    /**
     * 回転をOFFにして0固定にする
     * @returns {void}
     */
    function disableRotate() {
        if (rotateMaxDeg > 0) previousRotateMaxDeg = rotateMaxDeg;
        dialogUI.rotateCheckbox.value = false;
        rotateMaxDeg = 0;
        dialogUI.rotateSlider.enabled = false;
        dialogUI.rotateSlider.value = 0;
    }

    /**
     * 歪みをOFFにして0固定にする
     * @returns {void}
     */
    function disableSkew() {
        dialogUI.skewCheckbox.value = false;
        skewMaxDeg = 0;
        dialogUI.skewSlider.enabled = false;
        dialogUI.skewSlider.value = 0;
    }

    /**
     * Option+クリックで単独選択したときのプリセットを適用する
     * @param {string} presetName - "noRotate" または "noRotateNoSkew"（それ以外は何もしない）
     * @returns {void}
     */
    function applySoloPreset(presetName) {
        if (presetName !== "noRotate" && presetName !== "noRotateNoSkew") return;
        disableRotate();
        if (presetName !== "noRotateNoSkew") return;

        disableSkew();
        dialogUI.randomSizeCheckbox.value = true;
        dialogUI.randomSizeSlider.enabled = true;
        dialogUI.randomSizeSlider.value = SOLO_RANDOM_SIZE;
        randomSizeStrength = SOLO_RANDOM_SIZE;
    }

    /**
     * 形状チェックボックスにクリック処理を付ける（Option+クリックで単独選択、⌘+Option+クリックで反転）
     * @param {ShapeDef} shapeToggle - 対象の形状
     * @returns {void}
     */
    function bindShapeToggle(shapeToggle) {
        shapeToggle.checkbox.onClick = function () {
            var keyboardState = getKeyboardState();
            if (keyboardState.metaKey && keyboardState.altKey) {
                setOnlyOtherShapes(shapeToggle);
            } else if (keyboardState.altKey) {
                setOnlyShape(shapeToggle);
                applySoloPreset(shapeToggle.soloPreset);
            }
            drawPreview();
        };
    }

    /**
     * チェックボックスでスライダーのディムを切り替え、プレビューを描き直すようにする
     * @param {Checkbox} toggleCheckbox - 切り替えるチェックボックス
     * @param {Slider} targetSlider - 連動してディムするスライダー
     * @returns {void}
     */
    function bindSliderToggle(toggleCheckbox, targetSlider) {
        toggleCheckbox.onClick = function () {
            targetSlider.enabled = toggleCheckbox.value;
            drawPreview();
        };
    }

    /**
     * ランダム量のスライダーに操作中の処理を付ける。値を控え、チェックがONのときだけプレビューを予約する
     * @param {Checkbox} toggleCheckbox - 対応するチェックボックス
     * @param {Slider} targetSlider - 対象のスライダー
     * @param {Function} storeValue - スライダーの値を受け取って設定値へ控える関数
     * @returns {void}
     */
    function bindRandomSlider(toggleCheckbox, targetSlider, storeValue) {
        targetSlider.onChanging = function () {
            storeValue(targetSlider.value);
            if (toggleCheckbox.value) drawPreview();
        };
    }

    /**
     * 分布のラジオボタンにクリック処理を付ける。強度の行のディムを切り替えてプレビューを描き直す
     * @param {RadioButton} distributionRadio - 対象のラジオボタン
     * @param {boolean} enablesStrength - 選んだとき強度の行を使えるようにするか
     * @returns {void}
     */
    function bindDistributionRadio(distributionRadio, enablesStrength) {
        distributionRadio.onClick = function () {
            dialogUI.strengthRow.enabled = enablesStrength;
            drawPreview();
        };
    }

    /**
     * ダイアログの各コントロールに操作時の処理を付ける
     * @returns {void}
     */
    function bindDialogEvents() {
        for (var i = 0; i < dialogUI.shapeToggles.length; i++) {
            bindShapeToggle(dialogUI.shapeToggles[i]);
        }

        dialogUI.symbolDropdown.onChange = function () {
            if (isRefreshingSymbols) return;
            var symbolSelection = dialogUI.symbolDropdown.selection;
            if (!symbolSelection || symbolSelection.index === 0) {
                /* （なし）を選んだらシンボル形状をディム / Dim the symbol shape when "(None)" is picked */
                clearSelectedSymbol();
            } else {
                selectedSymbolName = String(symbolSelection.text);
                selectedSymbolRef = symbolSelection._symbolDef || null;
                dialogUI.symbolCheckbox.enabled = true;
                dialogUI.symbolCheckbox.value = true; /* 選んだ時点で自動でON / Turn it on as soon as a symbol is chosen */
            }
            drawPreview();
        };

        dialogUI.baseSizeSlider.onChanging = function () {
            drawPreview();
        };

        dialogUI.countSlider.onChanging = function () {
            confettiCount = Math.round(dialogUI.countSlider.value);
            drawPreview();
        };

        dialogUI.maskCheckbox.onClick = function () {
            drawPreview();
        };

        dialogUI.marginCheckbox.onClick = function () {
            dialogUI.marginSlider.enabled = dialogUI.marginCheckbox.value;
            if (dialogUI.marginCheckbox.value) {
                /* ONにしたときは少し余白が付いた状態から始める / Start with a visible margin */
                var newValue = Number(dialogUI.marginSlider.value) + MARGIN_STEP_ON_ENABLE;
                if (isNaN(newValue)) newValue = MARGIN_STEP_ON_ENABLE;
                dialogUI.marginSlider.value = Math.min(newValue, Number(dialogUI.marginSlider.maxvalue));
                generationMarginPt = Math.round(Number(dialogUI.marginSlider.value));
                /* マージンONとマスク処理は両立させない / Margin and masking are mutually exclusive */
                if (dialogUI.maskCheckbox.enabled) dialogUI.maskCheckbox.value = false;
            }
            drawPreview();
        };

        dialogUI.marginSlider.onChanging = function () {
            generationMarginPt = Math.round(dialogUI.marginSlider.value);
            drawPreview();
        };

        bindDistributionRadio(dialogUI.evenRadio, false);
        bindDistributionRadio(dialogUI.verticalRadio, true);
        bindDistributionRadio(dialogUI.radialRadio, true);

        dialogUI.strengthSlider.onChanging = function () {
            distributionStrength = Math.round(dialogUI.strengthSlider.value * 10) / 10; /* 0.1刻み / step of 0.1 */
            drawPreview();
        };

        bindSliderToggle(dialogUI.randomSizeCheckbox, dialogUI.randomSizeSlider);
        bindRandomSlider(dialogUI.randomSizeCheckbox, dialogUI.randomSizeSlider, function (sliderValue) {
            randomSizeStrength = Math.round(sliderValue);
        });

        bindSliderToggle(dialogUI.opacityCheckbox, dialogUI.opacitySlider);
        bindRandomSlider(dialogUI.opacityCheckbox, dialogUI.opacitySlider, function (sliderValue) {
            /* スライダーは反転指定 / The slider is reversed */
            opacityMin = Math.min(Math.max(100 - Math.round(sliderValue), 0), 100);
        });

        bindSliderToggle(dialogUI.skewCheckbox, dialogUI.skewSlider);
        bindRandomSlider(dialogUI.skewCheckbox, dialogUI.skewSlider, function (sliderValue) {
            skewMaxDeg = Math.min(Math.max(Math.round(sliderValue), 0), SKEW_MAX_DEG);
        });

        dialogUI.rotateCheckbox.onClick = function () {
            dialogUI.rotateSlider.enabled = dialogUI.rotateCheckbox.value;
            if (!dialogUI.rotateCheckbox.value) {
                disableRotate();
            } else {
                /* ONに戻したときは前回値（なければ既定値）へ復元 / Restore the previous amount */
                if (rotateMaxDeg <= 0) rotateMaxDeg = (previousRotateMaxDeg > 0) ? previousRotateMaxDeg : DEFAULT_ROTATE_MAX;
                dialogUI.rotateSlider.enabled = true;
                dialogUI.rotateSlider.value = rotateMaxDeg;
            }
            drawPreview();
        };
        bindRandomSlider(dialogUI.rotateCheckbox, dialogUI.rotateSlider, function (sliderValue) {
            rotateMaxDeg = Math.min(Math.max(Math.round(sliderValue), 0), 360);
        });

        dialogUI.dialog.onShow = function () {
            refreshSymbolDropdown();
            applyMarginMaxToUI();
            dialogUI.zoomControls.syncFromView();
            drawPreview();
        };
    }

    // =========================================
    // 確定 / Commit
    // =========================================

    /**
     * 出力先レイヤーを取得する（既存があれば、ロック解除・表示して再利用）
     * @returns {Layer} 出力先レイヤー
     */
    function getOutputLayer() {
        for (var i = 0; i < doc.layers.length; i++) {
            if (doc.layers[i].name !== OUTPUT_LAYER_NAME) continue;
            /* ロック・非表示のままだと移動できない / Items cannot be moved onto a locked or hidden layer */
            doc.layers[i].locked = false;
            doc.layers[i].visible = true;
            return doc.layers[i];
        }
        var createdLayer = doc.layers.add();
        createdLayer.name = OUTPUT_LAYER_NAME;
        return createdLayer;
    }

    /**
     * プレビューレイヤーの中身を出力先へ移し、生成物を既存のアートワークより前面にする
     * @param {Layer} confettiLayer - 出力先レイヤー
     * @param {GroupItem|null} confettiGroup - マスクOFF時のまとめグループ（マスクONなら null）
     * @returns {PageItem[]} 移したアイテム
     */
    function movePreviewToOutput(confettiLayer, confettiGroup) {
        /* プレビューの中身を丸ごと移動（マスクグループ含む）/ Move the whole preview, clipping group included */
        var movedItems = [];
        try {
            while (previewLayer && previewLayer.pageItems.length > 0) {
                var previewItem = previewLayer.pageItems[0];
                try {
                    previewItem.move(confettiGroup || confettiLayer, ElementPlacement.PLACEATEND);
                    movedItems.push(previewItem);
                } catch (eMoveItem) {
                    logError(eMoveItem, "finalize.moveItem");
                    try { previewItem.remove(); } catch (e) { break; }
                }
            }

            /* 既存アイテムより生成物が前面になるようにする / Bring the confetti in front of the existing artwork */
            if (confettiGroup) {
                confettiGroup.zOrder(ZOrderMethod.BRINGTOFRONT);
            } else {
                for (var i = 0; i < movedItems.length; i++) {
                    movedItems[i].zOrder(ZOrderMethod.BRINGTOFRONT);
                }
            }
        } catch (eFinalizeMove) {
            logError(eFinalizeMove, "finalize.movePreviewItems");
        }
        return movedItems;
    }

    /**
     * この実行で生成した紙吹雪を選択状態にする（以前の出力は選ばない）
     * @param {GroupItem|null} confettiGroup - マスクOFF時のまとめグループ（マスクONなら null）
     * @param {PageItem[]} movedItems - 出力先へ移したアイテム
     * @returns {void}
     */
    function selectOutput(confettiGroup, movedItems) {
        try {
            doc.selection = null;
            if (confettiGroup) {
                confettiGroup.selected = true;
            } else {
                for (var i = 0; i < movedItems.length; i++) {
                    movedItems[i].selected = true;
                }
            }
        } catch (eSelectResult) {
            logError(eSelectResult, "finalize.selectResult");
        }
    }

    /**
     * プレビューの見た目そのままで Confetti レイヤーへ確定する（再生成しない）
     * @returns {void}
     */
    function commitPreview() {
        if (!previewLayer || previewLayer.pageItems.length === 0) drawPreview();

        /* 形状がすべてOFFなどで1個も作れなかったときは、空のレイヤー・グループを残さない
           When nothing was generated (e.g. every shape is off), leave no empty layer or group behind */
        if (previewConfettiCount === 0) {
            try { previewLayer.remove(); } catch (eRemoveEmpty) { logError(eRemoveEmpty, "finalize.removeEmptyPreview"); }
            return;
        }

        var confettiLayer = getOutputLayer();

        /* マスクOFF時は、この実行で生成したものだけをグループ化する / Group this run's output when masking is off */
        var confettiGroup = null;
        if (!dialogUI.maskCheckbox.value) {
            confettiGroup = confettiLayer.groupItems.add();
            confettiGroup.name = OUTPUT_GROUP_NAME;
        }

        var movedItems = movePreviewToOutput(confettiLayer, confettiGroup);

        try { previewLayer.remove(); } catch (eRemoveLayer) { logError(eRemoveLayer, "finalize.removePreviewLayer"); }

        selectOutput(confettiGroup, movedItems);
    }

    // =========================================
    // 実行 / Run
    // =========================================

    bindDialogEvents();
    addVersionFooter(dialogUI.dialog);
    prepareDialogWindow(dialogUI.dialog, SCRIPT_NAME);
    var dialogResult = dialogUI.dialog.show();

    if (dialogResult !== 1) {
        clearPreview();
        try { if (previewLayer) previewLayer.remove(); } catch (eRemovePreviewLayer) { logError(eRemovePreviewLayer, "cancel.removePreviewLayer"); }
        dialogUI.zoomControls.restoreInitial();
        return;
    }

    commitPreview();

    /* 画面ズームはプレビュー中の操作を尊重して復元しない / Keep whatever zoom the user landed on */

})();
