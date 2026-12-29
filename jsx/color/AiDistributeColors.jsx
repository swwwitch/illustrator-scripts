#target illustrator
#targetengine "AiDistributeColorsEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.AiApplySwatchesToSelection
Meta-Default-language=ja
Name=カラーを配色
Name[en]=Distribute colors across objects and text
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.8.15
Release-Date=2024-11-03
Tags=color,カラー
X-com.swwwitch-Script-Name=AiDistributeColors
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiDistributeColors.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AiDistributeColors.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n5602f3084d2b
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/AiDistributeColors.jsx
Description-BEGIN
[ja]
選択したオブジェクトやテキストに、スウォッチや定義済みカラーを適用するモーダルダイアログです。
配色は選択中のスウォッチかスウォッチグループから取り込め、適用単位（オブジェクト／1文字／単語／行／段落）と適用順（そのまま／逆順／ランダム／完全ランダム）を変えるたびにライブプレビューします。
[en]
A modal dialog that applies swatches, or predefined colors, to the selected objects and text.
Colors are captured from the selected swatches or from a swatch group, and every change to the application unit (object, character, word, line or paragraph) or order (as-is, reversed, random or fully random) is previewed live.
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
    "Version": "1.8.15",
    "Name": "カラーを配色",
    "X-com.swwwitch-Script-Name": "AiDistributeColors",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiDistributeColors.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AiDistributeColors.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n5602f3084d2b",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/AiDistributeColors.jsx"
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

    /* 自動カラー（CMYK ドキュメント）の生成設定 / Auto colors for CMYK documents */
    var CMYK_FALLBACK_MAX_TOTAL = 200;        /* 合計上限 C+M / C+Y / M+Y / total channel limit */
    var CMYK_FALLBACK_MIN_DISTANCE = 35;      /* 近似色回避の最小距離 / min distance to avoid similar colors */

    /* 1文字単位プレビューで着色する最大文字数（超過分は確定時に着色）/ max chars colored in per-character preview */
    var PREVIEW_CHAR_CAP = 500;

    /* 初回プレビューでプログレスバーを出す目安（文字数・オブジェクト数）/ Show a progress bar above these counts */
    var HEAVY_SELECTION_CHAR_COUNT = 1000;
    var HEAVY_SELECTION_ITEM_COUNT = 300;

    // =========================================
    // レイアウト / Layout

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

    // =========================================

    var COLOR_CHIPS_PER_ROW = 12;            /* 1行あたりのチップ数 / chips per row */
    var CHIP_SIZE = 18;                      /* チップの一辺(px) / chip size */
    var CHIP_GAP = 4;                        /* チップ間の間隔(px) / gap between chips */

    var PROGRESS_WIDTH = 320;                /* プログレスバーの幅 / progress bar width */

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

    /* ラベル定義（カテゴリ分け）/ Label definitions (categorized)
       radio.unit / radio.order と tooltip.unit / tooltip.order はキーで引く（addRadioPanel）
       radio.unit / radio.order and tooltip.unit / tooltip.order are looked up by key in addRadioPanel */
    var LABELS = {
        dialog: {
            title: { ja: "カラーを配色", en: "Distribute Colors" }
        },
        panel: {
            unit: { ja: "配色単位", en: "Distribute By" },
            colors: { ja: "使用するカラー", en: "Colors to Use" },
            order: { ja: "配色順", en: "Order" }
        },
        radio: {
            unit: {
                object:    { ja: "オブジェクト", en: "Per object" },
                character: { ja: "1文字", en: "Per character" },
                word:      { ja: "単語", en: "Per word" },
                line:      { ja: "行", en: "Per line" },
                paragraph: { ja: "段落", en: "Per paragraph" }
            },
            order: {
                asis:       { ja: "取り込み順", en: "As captured" },
                reverse:    { ja: "逆順", en: "Reverse" },
                random:     { ja: "ランダム", en: "Random" },
                fullrandom: { ja: "完全ランダム", en: "Fully random" }
            },
            source: {
                selected: { ja: "選択しているスウォッチ", en: "Selected swatches" },
                group:    { ja: "スウォッチグループ", en: "Swatch group" }
            }
        },
        dropdown: {
            noGroup: { ja: "（グループなし）", en: "(no groups)" }
        },
        button: {
            ok:     { ja: "OK", en: "OK" },
            cancel: { ja: "キャンセル", en: "Cancel" }
        },
        tooltip: {
            colors: {
                ja: "開いた時点で選択していたスウォッチを適用に使います。",
                en: "The swatches selected when the dialog opened are used for applying."
            },
            source: {
                selected: {
                    ja: "開いた時点で選択していたスウォッチを使います。選択していない（または白だけの）ときは自動カラーを使います。",
                    en: "Uses the swatches selected when the dialog opened. With none (or only white) selected, auto colors are used."
                },
                group: {
                    ja: "下で選んだスウォッチグループのカラーを使います（［なし］は除きます）。",
                    en: "Uses the colors of the swatch group chosen below ([None] is skipped)."
                },
                groupDropdown: {
                    ja: "使うスウォッチグループを選びます。選ぶと［スウォッチグループ］に切り替わります。",
                    en: "Chooses the swatch group to use. Choosing one switches to Swatch group."
                }
            },
            unit: {
                object: {
                    ja: "選択オブジェクト単位でカラーを順番に適用します。",
                    en: "Applies colors in order, one per selected object."
                },
                character: { ja: "テキストを1文字ずつ分けてカラーを適用します。", en: "Applies a color to each character of the text." },
                word: {
                    ja: "英文テキストを単語ごとに分けてカラーを適用します。英文以外では単語が正しく分割されないことがあります。",
                    en: "Applies a color to each word of English text. Words may not split correctly for non-English text."
                },
                line:      { ja: "テキストの行ごとにカラーを適用します。", en: "Applies a color to each line of the text." },
                paragraph: { ja: "テキストの段落ごとにカラーを適用します。", en: "Applies a color to each paragraph of the text." }
            },
            order: {
                asis: {
                    ja: "取り込んだカラーの並び順で適用します（適用先は位置順・文字順）。",
                    en: "Applies colors in the captured order (targets follow position / reading order)."
                },
                reverse: { ja: "取り込んだカラーの並びを逆にして適用します。", en: "Applies the captured colors in reverse order." },
                random: {
                    ja: "取り込んだカラーの並びをランダムにして適用します（並びは繰り返します）。",
                    en: "Applies the captured colors in a random order (the sequence repeats)."
                },
                fullrandom: {
                    ja: "適用先ごとにカラーを毎回ランダムに選びます（並びは繰り返しません）。",
                    en: "Picks a color at random for each target (no repeating sequence)."
                }
            }
        },
        alert: {
            noDoc: { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            noSel: { ja: "オブジェクトを選択してください。", en: "Please select objects." }
        },
        note: {
            autoColor: { ja: "カラー未選択：自動カラーを使用します", en: "No colors selected: using auto colors" }
        },
        progress: {
            title:    { ja: "準備しています...", en: "Preparing..." },
            analyze:  { ja: "対象を解析しています...", en: "Analyzing selection..." },
            snapshot: { ja: "元の状態を保存しています...", en: "Saving original state..." },
            apply:    { ja: "カラーを適用しています...", en: "Applying colors..." }
        }
    };

    /* 配色単位・配色順の選択肢（LABELS の radio.unit / radio.order のキー）/ Option keys */
    var UNIT_KEYS = ["object", "character", "word", "line", "paragraph"];
    var ORDER_KEYS = ["asis", "reverse", "random", "fullrandom"];

    // =========================================
    // プログレスバー / Progress bar
    // =========================================

    /**
     * 進捗表示用のパレットウィンドウを生成して表示する（非モーダルなので処理中に更新できる）
     *
     * 戻り値の set(fraction 0..1, message) で進捗を更新、close() で閉じる。
     * @param {string} title - ウィンドウのタイトル
     * @returns {{set: function, close: function}} 進捗の更新と終了の操作
     */
    function createProgressWindow(title) {
        var progressWindow = new Window("palette", title);
        setupWindow(progressWindow, 8);
        var progressBar = progressWindow.add("progressbar", undefined, 0, 100);
        progressBar.preferredSize = [PROGRESS_WIDTH, 8];
        var progressLabel = progressWindow.add("statictext", undefined, "");
        progressLabel.preferredSize.width = PROGRESS_WIDTH;
        progressWindow.show();
        progressWindow.update();
        return {
            set: function (fraction, message) {
                var percent = Math.round(fraction * 100);
                progressBar.value = (percent < 0) ? 0 : (percent > 100 ? 100 : percent);
                if (message != null) { progressLabel.text = message; }
                progressWindow.update(); /* 同期ループ中でも再描画させる / force a repaint even inside a synchronous loop */
            },
            close: function () { progressWindow.close(); }
        };
    }

    // =========================================
    // ダイアログ / Dialog
    // =========================================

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

    /**
     * モーダルダイアログを表示し、OK でプレビューを確定、それ以外は元へ戻す
     *
     * メインエンジンで動くので DOM 操作は直接呼ぶ。ライブプレビューは applyColorsToSelection が
     * ベースラインを基準に上書きする。OK でプレビューを確定、キャンセル／Esc／閉じるで元へ戻す。
     * @returns {void}
     */
    function showDialog() {
        if (app.documents.length === 0) { alert(getLabel("alert.noDoc")); return; }

        /* 選択情報を取得（初期単位・チップ・スウォッチ名）/ Read selection info (default unit, chips, swatch names) */
        var selectionInfo = readSelectionInfo();
        if (!selectionInfo.ok || (!selectionInfo.isText && selectionInfo.itemCount === 0)) { alert(getLabel("alert.noSel")); return; }

        var colorDialog = new Window("dialog", getLabel("dialog.title"));
        setupWindow(colorDialog);

        /* ドキュメントのスウォッチグループ（未分類は除外）/ Document swatch groups (uncategorized excluded) */
        var swatchGroups = readSwatchGroupsInfo();

        /* 適用に使うスウォッチ名（スウォッチ名で参照）。カラーソースに応じて差し替える
           Swatch names used for applying (referenced by name); swapped by the chosen color source */
        var loadedSwatchNames = selectionInfo.swatchNames;

        var colorSource = buildColorPanel(colorDialog, selectionInfo.chips, swatchGroups);

        /**
         * カラーソースを適用してチップとプレビューを更新する
         * @returns {void}
         */
        function applyColorSource() {
            var chips;
            if (colorSource.groupRadio.value && swatchGroups.length > 0) {
                var swatchGroup = swatchGroups[colorSource.groupDropdown.selection.index];
                loadedSwatchNames = swatchGroup.swatchNames;
                chips = swatchGroup.chips;
            } else {
                loadedSwatchNames = selectionInfo.swatchNames;
                chips = selectionInfo.chips;
            }
            /* チップを描き直してレイアウトを取り直す / Rebuild chips and relayout */
            clearChildren(colorSource.chipContainer);
            buildColorChips(colorSource.chipContainer, chips);
            colorDialog.layout.layout(true);
            runPreview();
        }

        /**
         * カラーソースのラジオを手動で排他的に切り替える（別のグループに入っているため）
         * @param {boolean} useGroup - スウォッチグループを使うなら true
         * @returns {void}
         */
        function selectColorSource(useGroup) {
            colorSource.groupRadio.value = useGroup;
            colorSource.selectedRadio.value = !useGroup;
        }

        colorSource.selectedRadio.onClick = function () {
            selectColorSource(false);
            applyColorSource();
        };
        colorSource.groupRadio.onClick = function () {
            selectColorSource(true);
            applyColorSource();
        };
        colorSource.groupDropdown.onChange = function () {
            if (!colorSource.groupRadio.value) { selectColorSource(true); }
            applyColorSource();
        };

        /* 配色単位・配色順を2カラムで配置 / Coloring unit and order in two columns */
        var unitsRow = colorDialog.add("group");
        setupRow(unitsRow, "fill", COLUMN_SPACING);
        unitsRow.alignChildren = ["fill", "top"];

        var unitRadioButtons = addRadioPanel(unitsRow, "unit", UNIT_KEYS, selectionInfo.defaultUnit, runPreview);
        updateUnitAvailability(unitRadioButtons, selectionInfo);
        var orderRadioButtons = addRadioPanel(unitsRow, "order", ORDER_KEYS, "asis", runPreview);

        var buttonRow = addButtonRow(colorDialog);
        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
        btnOK.onClick = function () { colorDialog.close(1); };
        btnCancel.onClick = function () { colorDialog.close(2); };

        /**
         * 現在の配色単位と配色順を取得する
         * @returns {{unit: string, order: string}} 配色の設定
         */
        function readColoringOptions() {
            return {
                unit: getSelectedOption(unitRadioButtons, "object"),
                order: getSelectedOption(orderRadioButtons, "asis")
            };
        }

        /**
         * 現在の設定でプレビューを適用する（メインエンジンで直接実行）
         * @returns {void}
         */
        function runPreview() {
            applyColorsToSelection(readColoringOptions(), loadedSwatchNames);
        }

        /* 初回プレビューはダイアログ表示前に済ませる。元状態の保存（全文字読み取り）が重いので、
           重い選択のときはプログレスバーを出して進捗を見せ、終わってから塗り済みのダイアログを開く
           Do the first preview before showing the dialog. Saving originals (reading every character) is
           heavy, so show a progress bar for heavy selections, then open the already-painted dialog */
        commitPreview(); /* 旧ベースラインを破棄（現在の状態を基準にする）/ discard any stale baseline */
        runFirstPreview(readColoringOptions(), loadedSwatchNames);

        /* モーダル実行。OK 以外（キャンセル・Esc・クローズボックス）は元へ戻す
           Run modally; anything other than OK (Cancel, Esc, close box) reverts the preview */
        alignRightOnlyButtonRow(buttonRow);
        addVersionFooter(colorDialog);
        prepareDialogWindow(colorDialog, SCRIPT_NAME);
        if (colorDialog.show() === 1) {
            /* 間引きプレビューだったときだけ、保存した配色で全文字をフル着色（プレビューと同じ結果になる）。
               間引きでなければプレビューが最終結果なので再適用しない（再適用するとランダムが引き直されて変わる）
               Only when the preview was decimated, apply fully using the saved colors (matches the preview);
               otherwise the preview is already final, so skip re-apply (it would re-randomize) */
            if ($.global.__aiApplyWasDecimated) {
                applyColorsToSelection(readColoringOptions(), loadedSwatchNames, true);
            }
            commitPreview();
        } else {
            restoreBaseline();
            app.redraw();
        }
    }

    /**
     * 「使用するカラー」パネル（配色チップとカラーソースの選択）を組み立てる
     * @param {Window} colorDialog - 追加先のダイアログ
     * @param {number[][]} chips - 最初に表示するチップの RGB（0..255）
     * @param {Object[]} swatchGroups - readSwatchGroupsInfo() の結果
     * @returns {{chipContainer: Group, selectedRadio: RadioButton, groupRadio: RadioButton, groupDropdown: DropDownList}} 各コントロール
     */
    function buildColorPanel(colorDialog, chips, swatchGroups) {
        var colorPanel = colorDialog.add("panel", undefined, getLabel("panel.colors"));
        setupPanel(colorPanel, 6);
        colorPanel.helpTip = getLabel("tooltip.colors");
        var chipContainer = colorPanel.add("group");
        chipContainer.orientation = "column";
        chipContainer.alignChildren = ["left", "top"];
        buildColorChips(chipContainer, chips);

        /* カラーソース：選択スウォッチ or スウォッチグループ（ラジオは手動で排他制御）。
           ラジオを group にまとめ、上マージンでチップとの間隔をとる
           Color source radios wrapped in a group; top margin adds space above them */
        var colorSourceGroup = colorPanel.add("group");
        colorSourceGroup.orientation = "column";
        colorSourceGroup.alignChildren = ["left", "top"];
        colorSourceGroup.margins = [0, 10, 0, 0];
        var selectedRadio = colorSourceGroup.add("radiobutton", undefined, getLabel("radio.source.selected"));
        selectedRadio.value = true;
        selectedRadio.helpTip = getLabel("tooltip.source.selected");
        var groupRadio = colorSourceGroup.add("radiobutton", undefined, labelText("radio.source.group"));
        groupRadio.helpTip = getLabel("tooltip.source.group");
        var groupNames = [];
        for (var i = 0; i < swatchGroups.length; i++) { groupNames.push(swatchGroups[i].name); }
        /* ポップアップは次の行に置き、グループラジオの下へ少しインデントする
           Put the dropdown on the next line, slightly indented under the group radio */
        var groupDropdownRow = colorSourceGroup.add("group");
        setupRow(groupDropdownRow, "left");
        groupDropdownRow.margins = [16, 0, 0, 0];
        var groupDropdown = groupDropdownRow.add("dropdownlist", undefined, groupNames.length > 0 ? groupNames : [getLabel("dropdown.noGroup")]);
        groupDropdown.selection = 0;
        groupDropdown.helpTip = getLabel("tooltip.source.groupDropdown");
        if (swatchGroups.length === 0) {
            /* グループが無ければグループ選択は無効 / disable the group option when there are none */
            groupRadio.enabled = false;
            groupDropdown.enabled = false;
        }
        return { chipContainer: chipContainer, selectedRadio: selectedRadio, groupRadio: groupRadio, groupDropdown: groupDropdown };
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
    // ボタン行（再利用パーツ）ここまで / End of the reusable button row

    /**
     * ラジオボタンのパネルを追加して配列を返す
     *
     * パネル名は panel.<category>、ラベルは radio.<category>.<key>、tooltip は tooltip.<category>.<key> から引く。
     * @param {Group} parentGroup - 追加先
     * @param {string} category - "unit" / "order"
     * @param {string[]} optionKeys - 選択肢のキー
     * @param {string} defaultKey - 最初に選ぶキー
     * @param {function} onChange - クリック時に呼ぶ関数
     * @returns {RadioButton[]} 追加したラジオボタン（optionKey にキーを持つ）
     */
    function addRadioPanel(parentGroup, category, optionKeys, defaultKey, onChange) {
        var radioPanel = parentGroup.add("panel", undefined, getLabel("panel." + category));
        setupPanel(radioPanel, 6);
        var radioButtons = [];
        for (var i = 0; i < optionKeys.length; i++) {
            var radioButton = radioPanel.add("radiobutton", undefined, getLabel("radio." + category + "." + optionKeys[i]));
            radioButton.optionKey = optionKeys[i];
            if (optionKeys[i] === defaultKey) radioButton.value = true;
            radioButton.onClick = onChange;
            radioButtons.push(radioButton);
        }
        for (var j = 0; j < radioButtons.length; j++) {
            radioButtons[j].helpTip = getLabel("tooltip." + category + "." + radioButtons[j].optionKey);
        }
        return radioButtons;
    }

    /**
     * 選択中のラジオボタンのキーを取得する
     * @param {RadioButton[]} radioButtons - 対象のラジオボタン
     * @param {string} fallbackKey - どれも選ばれていないときのキー
     * @returns {string} 選択中のキー
     */
    function getSelectedOption(radioButtons, fallbackKey) {
        for (var i = 0; i < radioButtons.length; i++) {
            if (radioButtons[i].value) return radioButtons[i].optionKey;
        }
        return fallbackKey;
    }

    /**
     * 選択内容に応じて配色単位ラジオの有効／無効を更新する
     *
     * - オブジェクトが1個ならオブジェクトを無効
     * - テキストでない場合は文字/単語/行/段落を無効
     * - 段落が1つだけなら段落も無効
     * - すべて無効になる場合（単一図形など）はオブジェクトを残す
     * @param {RadioButton[]} unitRadioButtons - 配色単位のラジオボタン
     * @param {Object} selectionInfo - readSelectionInfo() の結果
     * @returns {void}
     */
    function updateUnitAvailability(unitRadioButtons, selectionInfo) {
        var enabledByUnit = {
            object: (selectionInfo.itemCount !== 1),
            character: selectionInfo.isText,
            word: selectionInfo.isText,
            line: selectionInfo.isText,
            /* 段落は、テキストが複数 or 単一テキストの段落が2つ以上のとき有効
               （＝単一テキストで段落1つのときだけディム）
               Paragraph enabled when multiple text objects, or a single text object with 2+ paragraphs */
            paragraph: (selectionInfo.isText && (selectionInfo.textObjectCount !== 1 || selectionInfo.paragraphCount > 1))
        };

        if (!(enabledByUnit.object || enabledByUnit.character || enabledByUnit.word || enabledByUnit.line || enabledByUnit.paragraph)) {
            enabledByUnit.object = true;
        }

        for (var i = 0; i < unitRadioButtons.length; i++) {
            unitRadioButtons[i].enabled = enabledByUnit[unitRadioButtons[i].optionKey];
        }

        /* 選択中が無効になったら有効な先頭の単位へ寄せる / Move selection to the first enabled unit if the current one is disabled */
        for (var j = 0; j < unitRadioButtons.length; j++) {
            if (unitRadioButtons[j].value && unitRadioButtons[j].enabled) return;
        }
        for (var m = 0; m < unitRadioButtons.length; m++) {
            if (unitRadioButtons[m].enabled) {
                for (var n = 0; n < unitRadioButtons.length; n++) {
                    unitRadioButtons[n].value = (n === m);
                }
                return;
            }
        }
    }

    /**
     * コンテナの子要素をすべて削除する
     * @param {Group} container - 対象のコンテナ
     * @returns {void}
     */
    function clearChildren(container) {
        while (container.children.length > 0) {
            container.remove(container.children[container.children.length - 1]);
        }
    }

    // =========================================
    // カラーチップ表示 / Color chips
    // =========================================

    /**
     * スウォッチのカラーを■で並べる（無いときは注記を表示）
     * @param {Group} container - 追加先
     * @param {number[][]} chips - チップの RGB（0..255）
     * @returns {void}
     */
    function buildColorChips(container, chips) {
        if (!chips || chips.length === 0) {
            container.add("statictext", undefined, getLabel("note.autoColor"));
            return;
        }
        /* 1行を1つの描画キャンバスにまとめて描く（要素ごとのレイアウトずれを避ける）
           Draw each row on a single canvas to avoid per-element vertical misalignment */
        for (var start = 0; start < chips.length; start += COLOR_CHIPS_PER_ROW) {
            addChipRowCanvas(container, chips.slice(start, start + COLOR_CHIPS_PER_ROW));
        }
    }

    /**
     * 1行ぶんのチップを1つの group に手描きする
     * @param {Group} container - 追加先
     * @param {number[][]} rowChips - この行のチップの RGB（0..255）
     * @returns {void}
     */
    function addChipRowCanvas(container, rowChips) {
        var rowWidth = rowChips.length * CHIP_SIZE + (rowChips.length - 1) * CHIP_GAP;
        var chipRowCanvas = container.add("group");
        chipRowCanvas.preferredSize = [rowWidth, CHIP_SIZE];
        chipRowCanvas.minimumSize = [rowWidth, CHIP_SIZE];
        chipRowCanvas.maximumSize = [rowWidth, CHIP_SIZE];
        chipRowCanvas.chipColors = rowChips;
        chipRowCanvas.onDraw = function () {
            var graphics = this.graphics;
            for (var i = 0; i < this.chipColors.length; i++) {
                var chipRgb = this.chipColors[i];
                var brush = graphics.newBrush(graphics.BrushType.SOLID_COLOR, [chipRgb[0] / 255, chipRgb[1] / 255, chipRgb[2] / 255, 1]);
                graphics.newPath();
                graphics.rectPath(i * (CHIP_SIZE + CHIP_GAP), 0, CHIP_SIZE, CHIP_SIZE);
                graphics.fillPath(brush);
            }
        };
    }

    // =========================================
    // 選択情報の取得 / Reading the selection
    // =========================================

    /**
     * 選択情報（初期の配色単位・スウォッチのチップと名前・テキストの統計）を取得する
     * @returns {Object} ok / defaultUnit / chips / swatchNames / itemCount / isText / paragraphCount / textObjectCount
     */
    function readSelectionInfo() {
        var selectionInfo = { ok: false, defaultUnit: "object", chips: [], swatchNames: [], itemCount: 0, isText: false, paragraphCount: 0, textObjectCount: 0 };
        if (app.documents.length === 0) return selectionInfo;
        var doc = app.activeDocument;
        var items = flattenSelection(app.selection);
        var textRange = getSelectedTextRange(app.selection);
        if (textRange) { selectionInfo.defaultUnit = "character"; }
        else if (items.length === 1 && items[0].typename === "TextFrame") { selectionInfo.defaultUnit = "character"; }

        /* 選択スウォッチ（白だけのときは使わない）/ Selected swatches, ignored when all are white */
        var swatches = doc.swatches.getSelected();
        if (swatches && swatches.length >= 1 && !allWhiteSwatches(swatches)) {
            for (var i = 0; i < swatches.length; i++) {
                selectionInfo.chips.push(colorToRGB255(swatches[i].color));
                selectionInfo.swatchNames.push(swatches[i].name);
            }
        }

        var textStats = getSelectionTextStats(items, textRange);
        selectionInfo.itemCount = items.length;
        selectionInfo.isText = textStats.isText;
        selectionInfo.paragraphCount = textStats.paragraphCount;
        selectionInfo.textObjectCount = textStats.textObjectCount;
        selectionInfo.ok = true;
        return selectionInfo;
    }

    /**
     * ドキュメントのスウォッチグループを取得する（未分類＝名前なしと、[なし] のスウォッチは除外）
     * @returns {Object[]} 各グループの { name, swatchNames, chips }
     */
    function readSwatchGroupsInfo() {
        var swatchGroupsInfo = [];
        if (app.documents.length === 0) return swatchGroupsInfo;
        var doc = app.activeDocument;
        for (var i = 0; i < doc.swatchGroups.length; i++) {
            var swatchGroup = doc.swatchGroups[i];
            var groupName, groupSwatches;
            /* 未分類グループの name は ""、getAllSwatches はまれに投げる。1つの try でまとめてスキップ判定
               The uncategorized group's name is ""; getAllSwatches occasionally throws — one try covers both */
            try {
                groupName = swatchGroup.name;
                if (groupName === "") { continue; } /* 未分類グループは除外 / skip the uncategorized group */
                groupSwatches = swatchGroup.getAllSwatches();
            } catch (e) { continue; }
            var swatchNames = [];
            var chips = [];
            for (var j = 0; j < groupSwatches.length; j++) {
                var swatchColor = groupSwatches[j].color;
                if (swatchColor.typename === "NoColor") { continue; } /* [なし] は除外 / skip the None swatch */
                swatchNames.push(groupSwatches[j].name);
                chips.push(colorToRGB255(swatchColor));
            }
            if (swatchNames.length === 0) { continue; }
            swatchGroupsInfo.push({ name: groupName, swatchNames: swatchNames, chips: chips });
        }
        return swatchGroupsInfo;
    }

    /**
     * 選択のテキスト統計（テキスト有無・段落数・テキストオブジェクト数）を求める
     *
     * 段落数はテキストが1つのときだけ数える（ディム判定がその場合しか参照せず、長文では重いため）。
     * @param {PageItem[]} items - 色付け対象のアイテム
     * @param {TextRange|null} textRange - テキスト編集中の選択範囲
     * @returns {{isText: boolean, paragraphCount: number, textObjectCount: number}} テキストの統計
     */
    function getSelectionTextStats(items, textRange) {
        var isText = false;
        var textObjectCount = 0;
        var singleTextRange = null;
        if (textRange) { isText = true; textObjectCount++; singleTextRange = textRange; }
        for (var i = 0; i < items.length; i++) {
            if (items[i].typename === "TextFrame") { isText = true; textObjectCount++; singleTextRange = items[i].textRange; }
        }
        /* 段落数も \r 基準で数える（paragraphs.length は強制改行でも増えるので、
           強制改行入りの1段落が「2段落」に見えて段落単位が有効になってしまう）
           Count paragraphs by \r as well: paragraphs.length also counts forced line breaks,
           which would make a single paragraph look like two and wrongly enable the paragraph unit */
        var paragraphCount = (textObjectCount === 1) ? countParagraphs(singleTextRange) : 0;
        return { isText: isText, paragraphCount: paragraphCount, textObjectCount: textObjectCount };
    }

    /**
     * 選択をフラット化して色付け対象のみ集める
     * @param {PageItem[]} selection - 選択
     * @returns {PageItem[]} パス・複合パス・テキストフレーム
     */
    function flattenSelection(selection) {
        var collected = [];
        if (!selection || selection.length === 0) return collected;
        for (var i = 0; i < selection.length; i++) { collectColorableItems(selection[i], collected); }
        return collected;
    }

    /**
     * 色付け可能な要素を再帰的に集める（グループ内も）
     * @param {PageItem} pageItem - 対象のアイテム
     * @param {PageItem[]} collected - 集めた結果（追加する）
     * @returns {void}
     */
    function collectColorableItems(pageItem, collected) {
        if (!pageItem) return;
        if (pageItem.typename === "PathItem" || pageItem.typename === "CompoundPathItem" || pageItem.typename === "TextFrame") { collected.push(pageItem); return; }
        if (pageItem.typename === "GroupItem") {
            var children = pageItem.pageItems;
            for (var i = 0; i < children.length; i++) { collectColorableItems(children[i], collected); }
        }
    }

    /**
     * テキスト編集中の選択範囲を取得する
     * @param {Object[]} selection - 選択
     * @returns {TextRange|null} 文字を選択中なら TextRange、そうでなければ null
     */
    function getSelectedTextRange(selection) {
        if (!selection || selection.length !== 1) return null;
        if (selection[0] && selection[0].typename === "TextRange") return selection[0];
        return null;
    }

    // =========================================
    // 着色とプレビュー / Coloring and preview
    // =========================================

    /**
     * 初回プレビューを実行する。重い選択（長文・多数オブジェクト）のときだけプログレスバーを出す
     *
     * 軽い選択では一瞬で終わるためバーは出さない（点滅を避ける）。
     * @param {{unit: string, order: string}} coloringOptions - 配色の設定
     * @param {string[]} swatchNames - 適用するスウォッチ名
     * @returns {void}
     */
    function runFirstPreview(coloringOptions, swatchNames) {
        var selection = (app.documents.length > 0) ? app.activeDocument.selection : null;
        var items = selection ? flattenSelection(selection) : [];
        var textRange = selection ? getSelectedTextRange(selection) : null;
        var isHeavy = (countBaselineCharacters(items, textRange) > HEAVY_SELECTION_CHAR_COUNT) || (items.length > HEAVY_SELECTION_ITEM_COUNT);
        if (!isHeavy) { applyColorsToSelection(coloringOptions, swatchNames); return; }
        var progress = createProgressWindow(getLabel("progress.title"));
        /* 失敗してもプログレスバーは必ず閉じる / Always close the progress bar */
        try {
            applyColorsToSelection(coloringOptions, swatchNames, false, progress);
        } finally {
            progress.close();
        }
    }

    /**
     * 選択にカラーを適用する
     *
     * 元の塗り/線/不透明度は開いた最初の1回だけ全選択ぶんスナップショット（ベースライン）し、
     * 以降のプレビューは上書きのみ＝復元も再スナップショットもしない。
     * どの配色単位でも可視グリフ・全オブジェクトを必ず塗り直すので見た目は常に正しく、
     * キャンセル時はベースラインから完全復元する（app.undo はグローバル履歴を巻き戻すため使わない）。
     * @param {{unit: string, order: string}} coloringOptions - 配色の設定
     * @param {string[]} swatchNames - 適用するスウォッチ名
     * @param {boolean} [finalApply] - 確定時の全文字着色なら true（保存した配色を再利用する）
     * @param {Object} [progress] - createProgressWindow() の戻り値（進捗を表示するとき）
     * @returns {void}
     */
    function applyColorsToSelection(coloringOptions, swatchNames, finalApply, progress) {
        if (app.documents.length === 0) return;
        var doc = app.activeDocument;
        var selection = doc.selection;
        var items = flattenSelection(selection);
        var textRange = getSelectedTextRange(selection);
        /* オブジェクト選択は適用後に選択フォーカスを戻すため控える（テキスト編集中は戻さない）
           Save the object selection to restore focus after applying (skip while editing text) */
        var savedSelection = textRange ? null : selection;
        if (progress) { progress.set(0.1, getLabel("progress.analyze")); }
        /* 同一単位のプレビューでは対象集合をキャッシュ再利用（順序変更だけなら作り直さない）
           Reuse the cached target set across previews of the same unit (order-only changes skip the rebuild) */
        var targets = collectTargetsCached(items, textRange, coloringOptions.unit);
        if (targets.length === 0) { restoreBaseline(); app.redraw(); return; }
        /* 元状態は初回だけ取得（重い文字読み取りは1回きり）。進捗はここが主コスト
           Snapshot originals only once (the heavy per-char read happens once); this is the main progress cost */
        if (progress) { progress.set(0.2, getLabel("progress.snapshot")); }
        ensureBaseline(items, textRange, progress ? function (fraction) { progress.set(0.2 + fraction * 0.6, getLabel("progress.snapshot")); } : null);

        /* 着色前の準備（間引きの要否と着色件数を決める）/ Prepare before coloring (decide decimation and count) */
        var coloringPlan = prepareColoring(items, textRange, coloringOptions.unit, targets.length, finalApply);
        if (!finalApply) { $.global.__aiApplyWasDecimated = coloringPlan.decimated; }

        if (progress) { progress.set(0.85, getLabel("progress.apply")); }
        /* ランダム系（並びシャッフル・完全ランダム抽選・自動CMYK生成）はプレビューと確定で結果が変わらないよう、
           プレビュー時に生成した配色と抽選結果を保存し、確定（finalApply）時はそれを再利用する
           Keep random results stable between preview and commit: generate & store the colors and the
           fully-random draws on preview, then reuse them on commit */
        var colors, groupIndexCache;
        if (finalApply && $.global.__aiApplyColors) {
            colors = $.global.__aiApplyColors;
            groupIndexCache = $.global.__aiApplyGroupIndex || {};
        } else {
            colors = orderColors(resolveAppliedColors(doc, targets.length, swatchNames), coloringOptions.order);
            groupIndexCache = {};
            $.global.__aiApplyColors = colors;
            $.global.__aiApplyGroupIndex = groupIndexCache;
        }
        applyColorsToTargets(targets, coloringPlan.limit, colors, coloringOptions.order === "fullrandom", coloringPlan.decimated, groupIndexCache);
        if (progress) { progress.set(1, getLabel("progress.apply")); }

        /* 適用で変わった選択（フォーカス）を元に戻す / Restore the selection changed by applying */
        if (savedSelection) { try { app.selection = savedSelection; } catch (e) {} }
        app.redraw();
    }

    /**
     * 着色前の準備をして、着色ループの制御値を返す
     *
     * 1文字単位で対象が多いプレビューは間引き（先頭 PREVIEW_CHAR_CAP だけ着色し残りは元色）にし、
     * それ以外は線なし・不透明度100 を範囲へ一括設定する。
     * @param {PageItem[]} items - 色付け対象のアイテム
     * @param {TextRange|null} textRange - テキスト編集中の選択範囲
     * @param {string} unitMode - 配色単位
     * @param {number} targetCount - 対象の数
     * @param {boolean} [finalApply] - 確定時の全文字着色なら true
     * @returns {{decimated: boolean, limit: number}} 間引くかどうかと着色する件数
     */
    function prepareColoring(items, textRange, unitMode, targetCount, finalApply) {
        var decimated = (!finalApply && unitMode === "character" && targetCount > PREVIEW_CHAR_CAP);
        if (decimated) {
            /* 前回プレビューの着色を元へ戻してから先頭だけ塗る（残りが元の色で見える）
               Repaint originals first, then color just the head (so the tail shows the original color) */
            paintBaseline();
            return { decimated: true, limit: PREVIEW_CHAR_CAP };
        }
        /* 線なし・不透明度100 は全テキスト対象で共通。文字ごとに書かず範囲へ1回だけ書く
           No stroke / 100% opacity is common to all text targets; write it once per range, not per character */
        resetTextStrokeOpacity(items, textRange);
        return { decimated: false, limit: targetCount };
    }

    /**
     * 対象の先頭 limit 件へ色を適用する
     *
     * 完全ランダムはグループごとに1回抽選（groupIndexCache に保持）。間引き時は文字ごとに線・不透明度も設定する。
     * @param {Object[]} targets - 着色対象
     * @param {number} limit - 着色する件数
     * @param {Color[]} colors - 使うカラー
     * @param {boolean} isFullRandom - 完全ランダムなら true
     * @param {boolean} decimated - 間引きプレビューなら true
     * @param {Object} groupIndexCache - 完全ランダムの抽選結果（グループキー → カラー番号）
     * @returns {void}
     */
    function applyColorsToTargets(targets, limit, colors, isFullRandom, decimated, groupIndexCache) {
        for (var i = 0; i < limit; i++) {
            var colorIndex;
            if (isFullRandom) {
                var groupKey = (typeof targets[i].groupKey === "string") ? targets[i].groupKey : String(i);
                colorIndex = fullRandomColorIndex(groupKey, groupIndexCache, colors.length);
            } else {
                colorIndex = (typeof targets[i].colorIndex === "number") ? targets[i].colorIndex : i;
            }
            var color = pickColorByIndex(colorIndex, colors);
            if (decimated) { applyColorFullToCharacter(targets[i], color); }
            else { applyColorToTarget(targets[i], color); }
        }
    }

    /**
     * 着色対象を配色単位ごとにキャッシュして返す（単位が同じなら作り直さない）
     *
     * モーダル中は選択が変わらないので、Character や TextRange などの参照も次回まで有効。
     * @param {PageItem[]} items - 色付け対象のアイテム
     * @param {TextRange|null} textRange - テキスト編集中の選択範囲
     * @param {string} unitMode - 配色単位
     * @returns {Object[]} 着色対象
     */
    function collectTargetsCached(items, textRange, unitMode) {
        if ($.global.__aiApplyTargetsUnit === unitMode && $.global.__aiApplyTargets) {
            return $.global.__aiApplyTargets;
        }
        var targets = (items.length > 0 || textRange) ? collectColorTargetsByUnit(items, textRange, unitMode) : [];
        $.global.__aiApplyTargets = targets;
        $.global.__aiApplyTargetsUnit = unitMode;
        return targets;
    }

    /**
     * 元状態のベースラインを初回だけ取得する（全選択ぶん・テキストは文字単位で忠実に保存）
     *
     * 単位に依存せず選択全体を控えるので、以後どの単位に切り替えても復元・再取得が不要。
     * @param {PageItem[]} items - 色付け対象のアイテム
     * @param {TextRange|null} textRange - テキスト編集中の選択範囲
     * @param {function|null} onProgress - 進捗（0..1）を受け取る関数
     * @returns {void}
     */
    function ensureBaseline(items, textRange, onProgress) {
        if ($.global.__aiApplyBaseline) { return; }
        var baseline = [];
        /* 進捗コンテキスト：処理済み文字数を総数で割って onProgress へ通知（テキストが無ければ null）
           Progress context: report processed chars / total to onProgress (null when there is no text) */
        var progressContext = onProgress ? { done: 0, total: countBaselineCharacters(items, textRange), report: onProgress } : null;
        if (textRange) { snapshotTarget({ kind: "textrange", node: textRange }, baseline, progressContext); }
        for (var i = 0; i < items.length; i++) {
            var pageItem = items[i];
            if (pageItem.typename === "TextFrame") { snapshotTarget({ kind: "textframe", node: pageItem }, baseline, progressContext); }
            else if (pageItem.typename === "PathItem") { snapshotTarget({ kind: "path", node: pageItem }, baseline, progressContext); }
            else if (pageItem.typename === "CompoundPathItem") { snapshotTarget({ kind: "compound", node: pageItem }, baseline, progressContext); }
        }
        $.global.__aiApplyBaseline = baseline;
    }

    /**
     * ベースライン取得で読む総文字数を見積もる（進捗の分母）
     * @param {PageItem[]} items - 色付け対象のアイテム
     * @param {TextRange|null} textRange - テキスト編集中の選択範囲
     * @returns {number} 総文字数（0 のときは 1）
     */
    function countBaselineCharacters(items, textRange) {
        var total = 0;
        if (textRange) { total += textRange.characters.length; }
        for (var i = 0; i < items.length; i++) {
            if (items[i].typename === "TextFrame") { total += items[i].textRange.characters.length; }
        }
        return total > 0 ? total : 1;
    }

    /**
     * 現在のプレビューを確定する（ベースラインとキャッシュを破棄＝以後 restore しない）
     *
     * 閉じる時・初回開始前に呼ぶ。
     * @returns {void}
     */
    function commitPreview() {
        $.global.__aiApplyBaseline = null;
        $.global.__aiApplySwatchMap = null;
        $.global.__aiApplyTargets = null;
        $.global.__aiApplyTargetsUnit = null;
        $.global.__aiApplyColors = null;
        $.global.__aiApplyGroupIndex = null;
        $.global.__aiApplyWasDecimated = null;
    }

    /**
     * ベースライン（元の塗り/線/不透明度）を画面へ書き戻す（破棄はしない）
     *
     * 間引きプレビューで着色しなかった残りを元の色に戻すのに使う。
     * @returns {void}
     */
    function paintBaseline() {
        var baseline = $.global.__aiApplyBaseline;
        if (!baseline) { return; }
        for (var i = 0; i < baseline.length; i++) {
            /* 書き戻せないものは飛ばす / Skip entries that cannot be restored */
            try { restoreSnapshotEntry(baseline[i]); } catch (e) { }
        }
    }

    /**
     * ベースラインを書き戻して破棄する（キャンセル・Esc・閉じる時。以後 restore しない）
     * @returns {void}
     */
    function restoreBaseline() {
        paintBaseline();
        $.global.__aiApplyBaseline = null;
    }

    /**
     * スナップショット1件を復元する
     * @param {Object} snapshotEntry - snapshotTarget() が記録した1件
     * @returns {void}
     */
    function restoreSnapshotEntry(snapshotEntry) {
        var node = snapshotEntry.node;
        if (snapshotEntry.kind === "textrun") {
            /* 同色ランを範囲1回で書き戻す（1文字ずつより桁違いに速い）/ Restore a run in one span write (far faster than per character) */
            var runRange = snapshotEntry.story.textRange;
            runRange.start = snapshotEntry.start; runRange.end = snapshotEntry.end;
            runRange.fillColor = snapshotEntry.fill; runRange.strokeColor = snapshotEntry.stroke; runRange.opacity = snapshotEntry.opacity;
        }
        else if (snapshotEntry.kind === "path") { node.fillColor = snapshotEntry.fill; node.stroked = snapshotEntry.stroked; node.opacity = snapshotEntry.opacity; }
        else if (snapshotEntry.kind === "compound") {
            for (var i = 0; i < snapshotEntry.subs.length; i++) {
                var subSnapshot = snapshotEntry.subs[i];
                /* 書き戻せないサブパスは飛ばす / Skip sub-paths that cannot be restored */
                try { subSnapshot.sub.fillColor = subSnapshot.fill; subSnapshot.sub.stroked = subSnapshot.stroked; subSnapshot.sub.opacity = subSnapshot.opacity; } catch (e) { }
            }
        }
    }

    /**
     * 着色前の対象の元の状態をスナップショット配列へ保存する（テキストは文字単位で忠実に保存）
     * @param {{kind: string, node: Object}} target - 対象（textrange / textframe / path / compound）
     * @param {Object[]} snapshotEntries - 保存先（追加する）
     * @param {Object|null} progressContext - 進捗の通知先
     * @returns {void}
     */
    function snapshotTarget(target, snapshotEntries, progressContext) {
        var node = target.node;
        if (target.kind === "textrange") { snapshotCharacters(node, snapshotEntries, progressContext); }
        else if (target.kind === "textframe") { snapshotCharacters(node.textRange, snapshotEntries, progressContext); }
        else if (target.kind === "path") { snapshotEntries.push({ kind: "path", node: node, fill: node.fillColor, stroked: node.stroked, opacity: node.opacity }); }
        else if (target.kind === "compound") {
            var subPaths = node.pathItems;
            var subSnapshots = [];
            for (var i = 0; i < subPaths.length; i++) { subSnapshots.push({ sub: subPaths[i], fill: subPaths[i].fillColor, stroked: subPaths[i].stroked, opacity: subPaths[i].opacity }); }
            snapshotEntries.push({ kind: "compound", node: node, subs: subSnapshots });
        }
    }

    /**
     * テキスト範囲を文字単位でスナップショットする（元が混色でも忠実に戻せる）
     *
     * 見た目が同じ連続文字は1つのランにまとめて保存する。
     * @param {TextRange} range - 対象のテキスト範囲
     * @param {Object[]} snapshotEntries - 保存先（追加する）
     * @param {Object|null} progressContext - 進捗の通知先
     * @returns {void}
     */
    function snapshotCharacters(range, snapshotEntries, progressContext) {
        var story = range.story;
        var characters = range.characters;
        var count = characters.length;
        /* 連続範囲なので i 文字目の story オフセットは range.start + i（ch.start の DOM 読み取りを省く）
           The range is contiguous, so character i's story offset is range.start + i (avoids reading ch.start) */
        var rangeStart = range.start;
        var started = false;
        var runFill = null, runStroke = null, runOpacity = 0, runKey = null, runStart = 0, runEnd = 0;
        for (var i = 0; i < count; i++) {
            var character = characters[i];
            var fill = character.fillColor;
            var stroke = character.strokeColor;
            var opacity = character.opacity;
            var charStart = rangeStart + i;
            /* 一定文字ごとに進捗を通知（毎回だと更新自体が重い）/ Report progress every N chars (updating each time is itself costly) */
            if (progressContext) { progressContext.done++; if ((progressContext.done % 200) === 0) { progressContext.report(progressContext.done / progressContext.total); } }
            var runCandidateKey = colorKey(fill) + "|" + colorKey(stroke) + "|" + opacity;
            if (started && runCandidateKey === runKey) {
                /* 見た目が同じ連続文字は run を伸ばす / extend the run for contiguous identical characters */
                runEnd = charStart + 1;
            } else {
                if (started) { snapshotEntries.push({ kind: "textrun", story: story, start: runStart, end: runEnd, fill: runFill, stroke: runStroke, opacity: runOpacity }); }
                started = true;
                runKey = runCandidateKey; runFill = fill; runStroke = stroke; runOpacity = opacity;
                runStart = charStart; runEnd = charStart + 1;
            }
        }
        if (started) { snapshotEntries.push({ kind: "textrun", story: story, start: runStart, end: runEnd, fill: runFill, stroke: runStroke, opacity: runOpacity }); }
    }

    /**
     * 色の同一性キーを返す（NoColor 対応。塗り・線のラン判定に使う）
     * @param {Color} color - 対象の色
     * @returns {string} 同一性キー
     */
    function colorKey(color) {
        if (color.typename === "NoColor") { return "N"; }
        return serializeColor(color);
    }

    /**
     * 配色単位に応じた着色対象を集める
     * @param {PageItem[]} items - 色付け対象のアイテム
     * @param {TextRange|null} textRange - テキスト編集中の選択範囲
     * @param {string} unitMode - 配色単位
     * @returns {Object[]} 着色対象
     */
    function collectColorTargetsByUnit(items, textRange, unitMode) {
        var targets = [];
        if (textRange) { pushTextRangeTargets(textRange, unitMode, targets); return targets; }
        if (items.length === 1 && items[0].typename === "TextFrame") {
            if (unitMode === "object") { targets.push({ kind: "textframe", node: items[0] }); }
            else { pushTextRangeTargets(items[0].textRange, unitMode, targets); }
            return targets;
        }
        var sortedItems = items.slice();
        sortByPosition(sortedItems);
        for (var i = 0; i < sortedItems.length; i++) {
            var pageItem = sortedItems[i];
            if (pageItem.typename === "TextFrame" && unitMode !== "object") { pushTextRangeTargets(pageItem.textRange, unitMode, targets); }
            else if (pageItem.typename === "PathItem") { targets.push({ kind: "path", node: pageItem }); }
            else if (pageItem.typename === "CompoundPathItem") { targets.push({ kind: "compound", node: pageItem }); }
            else if (pageItem.typename === "TextFrame") { targets.push({ kind: "textframe", node: pageItem }); }
        }
        return targets;
    }

    /**
     * テキスト範囲を配色単位ごとに分割して着色対象にする
     * @param {TextRange} textRange - 対象のテキスト範囲
     * @param {string} unitMode - 配色単位
     * @param {Object[]} targets - 着色対象（追加する）
     * @returns {void}
     */
    function pushTextRangeTargets(textRange, unitMode, targets) {
        if (unitMode === "word") { pushStaggeredWordTargets(textRange, targets); return; }
        if (unitMode === "paragraph") { pushParagraphTargets(textRange, targets); return; }
        var ranges = getTextUnitRanges(textRange, unitMode);
        if (!ranges) { targets.push({ kind: "textrange", node: textRange }); return; }
        for (var i = 0; i < ranges.length; i++) { targets.push({ kind: "textrange", node: ranges[i] }); }
    }

    /**
     * 単語ごとの着色対象を作る（Illustrator の単語境界で単語スパンを作り、各行先頭は互い違い）
     *
     * 1文字ずつ塗ると文字数の二乗で重くなるため、単語スパン1回の書き込みにまとめている。
     * スパンは次の単語の開始まで伸ばし、句読点・スペースを直前の単語色にする
     * （行頭は先頭の単語色、行末の残りは最後の単語色。1文字ずつ塗っていた頃と同じ結果）。
     * @param {TextRange} textRange - 対象のテキスト範囲
     * @param {Object[]} targets - 着色対象（追加する）
     * @returns {void}
     */
    function pushStaggeredWordTargets(textRange, targets) {
        var story = textRange.story;
        var lines = textRange.lines;
        var lineCount = lines.length;
        for (var lineIndex = 0; lineIndex < lineCount; lineIndex++) {
            var line = lines[lineIndex];
            var words = line.words;
            var wordCount = words.length;
            for (var wordIndex = 0; wordIndex < wordCount; wordIndex++) {
                /* 行頭の記号類は先頭の単語に、行末の残りは最後の単語に含める
                   Leading symbols join the first word; the tail of the line joins the last word */
                var spanStart = (wordIndex === 0) ? line.start : words[wordIndex].start;
                var spanEnd = (wordIndex === wordCount - 1) ? line.end : words[wordIndex + 1].start;
                if (spanEnd <= spanStart) { continue; }
                /* groupKey は行内で一意（完全ランダムで単語ごとに別色を抽選するため）
                   groupKey is unique per line+word so fully random draws a distinct color per word */
                targets.push({ kind: "span", story: story, start: spanStart, end: spanEnd, colorIndex: wordIndex + lineIndex, groupKey: lineIndex + ":" + wordIndex });
            }
        }
    }

    /**
     * 段落ごとの着色対象を作る（本文を \r で走査してスパンを作る）
     *
     * textRange.paragraphs は強制改行でも区切られてしまい、1段落が複数に割れるため使わない。
     * @param {TextRange} textRange - 対象のテキスト範囲
     * @param {Object[]} targets - 着色対象（追加する）
     * @returns {void}
     */
    function pushParagraphTargets(textRange, targets) {
        var story = textRange.story;
        var storyText = story.textRange.contents;
        var rangeEnd = textRange.end;
        var head = textRange.start;
        while (head < rangeEnd) {
            var returnAt = storyText.indexOf("\r", head);
            /* 改行が無い、または選択範囲の外なら、そこが最後の段落 / No return, or one past the selection, ends the last paragraph */
            var isLastParagraph = (returnAt === -1 || returnAt >= rangeEnd);
            var tail = isLastParagraph ? rangeEnd : returnAt;
            /* 空段落（改行だけ）は塗る文字が無いので飛ばす / An empty paragraph has nothing to color */
            if (tail > head) { targets.push({ kind: "span", story: story, start: head, end: tail }); }
            if (isLastParagraph) break;
            head = returnAt + 1;
        }
    }

    /**
     * 範囲内の段落数を \r 基準で数える（塗る文字が無い空段落は数えない）
     * @param {TextRange} textRange - 対象のテキスト範囲
     * @returns {number} 段落数
     */
    function countParagraphs(textRange) {
        var paragraphSpans = [];
        pushParagraphTargets(textRange, paragraphSpans);
        return paragraphSpans.length;
    }

    /**
     * 配色単位に対応するテキスト範囲のコレクションを返す（単語・段落は pushTextRangeTargets で先に処理）
     * @param {TextRange} textRange - 対象のテキスト範囲
     * @param {string} unitMode - 配色単位
     * @returns {Object|null} characters / lines。該当しなければ null
     */
    function getTextUnitRanges(textRange, unitMode) {
        if (unitMode === "character") return textRange.characters;
        if (unitMode === "line") return textRange.lines;
        return null;
    }

    /**
     * スパン（story 内の start〜end）に対応する TextRange を作る
     *
     * story.textRange は呼ぶたび独立したオブジェクトを返すので、start/end を書き換えて使える。
     * @param {{story: Story, start: number, end: number}} target - スパンの着色対象
     * @returns {TextRange} スパンの範囲
     */
    function getSpanRange(target) {
        var spanRange = target.story.textRange;
        spanRange.start = target.start;
        spanRange.end = target.end;
        return spanRange;
    }

    /**
     * テキストの線・不透明度をまとめて初期化する（線なし・不透明度100）
     *
     * 全テキスト対象で同じ値なので、対象範囲へ1回だけ書き込む（1文字ずつ書くと重い）。
     * @param {PageItem[]} items - 色付け対象のアイテム
     * @param {TextRange|null} textRange - テキスト編集中の選択範囲
     * @returns {void}
     */
    function resetTextStrokeOpacity(items, textRange) {
        if (textRange) { applyNoStrokeFullOpacity(textRange); }
        for (var i = 0; i < items.length; i++) {
            if (items[i].typename === "TextFrame") { applyNoStrokeFullOpacity(items[i].textRange); }
        }
    }

    /**
     * テキスト範囲に「線なし・不透明度100」を1回で設定する
     * @param {TextRange} range - 対象のテキスト範囲（Character も可）
     * @returns {void}
     */
    function applyNoStrokeFullOpacity(range) {
        range.strokeColor = new NoColor();
        range.opacity = 100;
    }

    /**
     * 間引きプレビュー用に、1文字へ塗り・線なし・不透明度100 をまとめて設定する
     *
     * 範囲全体の resetTextStrokeOpacity を使わず文字単位で設定するのは、着色範囲外の元の線・不透明度を保つため。
     * @param {{node: Object}} target - 1文字の着色対象
     * @param {Color} color - 塗りの色
     * @returns {void}
     */
    function applyColorFullToCharacter(target, color) {
        var node = target.node;
        node.fillColor = color;
        applyNoStrokeFullOpacity(node); /* Character も strokeColor/opacity を持つので流用 / a Character also has strokeColor/opacity */
    }

    /**
     * 着色対象に塗りを設定する（テキストの線・不透明度は resetTextStrokeOpacity でまとめて処理済み）
     * @param {Object} target - 着色対象
     * @param {Color} color - 塗りの色
     * @returns {void}
     */
    function applyColorToTarget(target, color) {
        var node = target.node;
        if (target.kind === "span") { getSpanRange(target).fillColor = color; }
        else if (target.kind === "textrange") { node.fillColor = color; }
        else if (target.kind === "textframe") { node.textRange.fillColor = color; }
        else if (target.kind === "path") { node.fillColor = color; node.stroked = false; node.opacity = 100; }
        else if (target.kind === "compound") {
            var subPaths = node.pathItems;
            for (var i = 0; i < subPaths.length; i++) { subPaths[i].fillColor = color; subPaths[i].stroked = false; subPaths[i].opacity = 100; }
        }
    }

    /**
     * アイテムを位置順に並べ替える（横に広がっていれば左から、縦なら上から）
     * @param {PageItem[]} items - 対象（その場で並べ替える）
     * @returns {void}
     */
    function sortByPosition(items) {
        var minLeft = Infinity, maxLeft = -Infinity, minTop = Infinity, maxTop = -Infinity;
        for (var i = 0; i < items.length; i++) {
            var left = items[i].left;
            var top = items[i].top;
            if (left < minLeft) minLeft = left;
            if (left > maxLeft) maxLeft = left;
            if (top < minTop) minTop = top;
            if (top > maxTop) maxTop = top;
        }
        if (maxLeft - minLeft > maxTop - minTop) { items.sort(function (itemA, itemB) { return comparePositionKeys(itemA.left, itemB.left, itemB.top, itemA.top); }); }
        else { items.sort(function (itemA, itemB) { return comparePositionKeys(itemB.top, itemA.top, itemA.left, itemB.left); }); }
    }

    /**
     * ソート用の比較（主キー → 副キー）
     * @param {number} primaryA - 主キー（A）
     * @param {number} primaryB - 主キー（B）
     * @param {number} secondaryA - 副キー（A）
     * @param {number} secondaryB - 副キー（B）
     * @returns {number} 比較結果
     */
    function comparePositionKeys(primaryA, primaryB, secondaryA, secondaryB) {
        return primaryA == primaryB ? secondaryA - secondaryB : primaryA - primaryB;
    }

    // =========================================
    // カラーの決定と生成 / Resolving and generating colors
    // =========================================

    /**
     * 配列をランダムに並べ替えた複製を返す
     * @param {Array} source - 元の配列
     * @returns {Array} シャッフルした複製
     */
    function shuffleArray(source) {
        var shuffled = source.slice();
        for (var i = shuffled.length - 1; i > 0; i--) {
            var j = Math.floor(Math.random() * (i + 1));
            var swappedValue = shuffled[i];
            shuffled[i] = shuffled[j];
            shuffled[j] = swappedValue;
        }
        return shuffled;
    }

    /**
     * 整数の乱数を返す
     * @param {number} minValue - 下限（含む）
     * @param {number} maxValue - 上限（含む）
     * @returns {number} minValue〜maxValue の整数
     */
    function randomInt(minValue, maxValue) {
        return Math.floor(Math.random() * (maxValue - minValue + 1)) + minValue;
    }

    /**
     * 使用するカラーを決める（取り込んだスウォッチ名を最優先、無ければ自動カラー）
     * @param {Document} doc - 対象ドキュメント
     * @param {number} targetCount - 着色対象の数（自動 CMYK の生成数）
     * @param {string[]} swatchNames - 取り込んだスウォッチ名
     * @returns {Color[]} 使うカラー
     */
    function resolveAppliedColors(doc, targetCount, swatchNames) {
        var colors = [];
        if (swatchNames && swatchNames.length > 0) {
            /* 名前→色マップはダイアログ中1回だけ構築してキャッシュ（モーダル中スウォッチは変わらない）。
               プレビューは頻繁に走るので毎回の全スウォッチ走査を避ける
               Build the name->color map once per dialog and cache it (swatches never change during the
               modal); the preview fires often, so avoid rescanning all swatches every time */
            var swatchColorsByName = $.global.__aiApplySwatchMap || ($.global.__aiApplySwatchMap = buildSwatchColorMap(doc));
            for (var i = 0; i < swatchNames.length; i++) {
                var swatchColor = swatchColorsByName["$" + swatchNames[i]];
                if (swatchColor) { colors.push(swatchColor); }
            }
        }
        if (colors.length >= 1) { return colors; }
        if (doc.documentColorSpace === DocumentColorSpace.CMYK) { return generateUniqueCMYPalette(targetCount, CMYK_FALLBACK_MAX_TOTAL); }
        return getDefaultRGBColors();
    }

    /**
     * スウォッチ名 → 色のマップを作る（選択状態に依存しない）。キーは "$"+名前でプロトタイプ汚染を避ける
     * @param {Document} doc - 対象ドキュメント
     * @returns {Object} "$"+スウォッチ名 → 色
     */
    function buildSwatchColorMap(doc) {
        var swatchColorsByName = {};
        var swatches = doc.swatches;
        for (var i = 0; i < swatches.length; i++) {
            var mapKey = "$" + swatches[i].name;
            if (swatchColorsByName[mapKey] === undefined) { swatchColorsByName[mapKey] = swatches[i].color; }
        }
        return swatchColorsByName;
    }

    /**
     * カラーを同一性キー文字列にする（colorKey のラン判定に使う）
     *
     * SpotColor は tint も含める（tint 違いを別色として区別するため）。
     * @param {Color} color - 対象の色
     * @returns {string} 同一性キー
     */
    function serializeColor(color) {
        var colorType = color.typename;
        if (colorType === "CMYKColor") { return "C," + color.cyan + "," + color.magenta + "," + color.yellow + "," + color.black; }
        if (colorType === "RGBColor") { return "R," + color.red + "," + color.green + "," + color.blue; }
        if (colorType === "GrayColor") { return "G," + color.gray; }
        if (colorType === "SpotColor") {
            var tint = (typeof color.tint === "number") ? color.tint : 100;
            return "S," + tint + "," + serializeColor(color.spot.color);
        }
        return "R,128,128,128";
    }

    /**
     * 配色順に並べ替える（完全ランダムは適用側でインデックスを抽選するので並びは変えない）
     * @param {Color[]} colors - 取り込んだカラー
     * @param {string} orderMode - 配色順
     * @returns {Color[]} 並べ替えたカラー
     */
    function orderColors(colors, orderMode) {
        if (orderMode === "reverse") return colors.slice().reverse();
        if (orderMode === "random") return shuffleArray(colors);
        return colors;
    }

    /**
     * 完全ランダム用に、グループキーごとのカラー番号を抽選してキャッシュする
     * @param {string} groupKey - グループキー
     * @param {Object} groupIndexCache - 抽選結果のキャッシュ
     * @param {number} colorCount - カラーの数
     * @returns {number} カラー番号
     */
    function fullRandomColorIndex(groupKey, groupIndexCache, colorCount) {
        if (groupIndexCache[groupKey] === undefined) { groupIndexCache[groupKey] = randomInt(0, colorCount - 1); }
        return groupIndexCache[groupKey];
    }

    /**
     * 番号に応じて色を取得する（末尾を超えたらループ）。不透明度は適用側で設定する
     * @param {number} index - カラー番号
     * @param {Color[]} colors - 使うカラー
     * @returns {Color} 色
     */
    function pickColorByIndex(index, colors) {
        return colors[index % colors.length];
    }

    /**
     * CMYK カラーを作る
     * @param {number} cyan - シアン
     * @param {number} magenta - マゼンタ
     * @param {number} yellow - イエロー
     * @param {number} black - ブラック
     * @returns {CMYKColor} 色
     */
    function buildCMYKColor(cyan, magenta, yellow, black) {
        var color = new CMYKColor();
        color.cyan = cyan; color.magenta = magenta; color.yellow = yellow; color.black = black;
        return color;
    }

    /**
     * RGB カラーを作る
     * @param {number} red - 赤
     * @param {number} green - 緑
     * @param {number} blue - 青
     * @returns {RGBColor} 色
     */
    function buildRGBColor(red, green, blue) {
        var color = new RGBColor();
        color.red = red; color.green = green; color.blue = blue;
        return color;
    }

    /**
     * RGB ドキュメント用の定義済みカラーを返す
     * @returns {RGBColor[]} 定義済みカラー
     */
    function getDefaultRGBColors() {
        var rgbDefinitions = [[222, 84, 25], [245, 233, 40], [41, 163, 57], [53, 157, 209], [173, 127, 71], [238, 176, 51]];
        var colors = [];
        for (var i = 0; i < rgbDefinitions.length; i++) { colors.push(buildRGBColor(rgbDefinitions[i][0], rgbDefinitions[i][1], rgbDefinitions[i][2])); }
        return colors;
    }

    /**
     * CM/CY/MY の2チャンネル（K=0）をランダムに1色ぶん作る
     * @param {string} channelPair - "CM" / "CY" / "MY"
     * @param {number} maxTotal - 2チャンネルの合計上限
     * @returns {{cyan: number, magenta: number, yellow: number}|null} 各チャンネルの値。作れなければ null
     */
    function pickTwoChannelCMY(channelPair, maxTotal) {
        var amountA = randomInt(1, Math.min(100, maxTotal - 1));
        var amountBMax = Math.min(100, maxTotal - amountA);
        if (amountBMax < 1) return null;
        var amountB = randomInt(1, amountBMax);
        if (channelPair === "CM") return { cyan: amountA, magenta: amountB, yellow: 0 };
        if (channelPair === "CY") return { cyan: amountA, magenta: 0, yellow: amountB };
        return { cyan: 0, magenta: amountA, yellow: amountB };
    }

    /**
     * CMYK 用に、CM/CY/MY だけでできるだけ重ならない色を作る
     * @param {number} count - 作る色の数
     * @param {number} maxTotal - 2チャンネルの合計上限
     * @returns {CMYKColor[]} 作った色
     */
    function generateUniqueCMYPalette(count, maxTotal) {
        var palette = [];
        var seen = {};
        var channelPairs = ["CM", "CY", "MY"];
        var minDistance = CMYK_FALLBACK_MIN_DISTANCE;
        var maxAttempts = Math.max(3000, count * 120);
        var attempts = 0;
        while (palette.length < count) {
            attempts++;
            /* 見つかりにくくなったら距離の条件を少しずつ緩める / Relax the distance as attempts grow */
            if (minDistance > 0 && (attempts % 500) === 0) { minDistance = Math.max(0, minDistance - 5); }
            var allowDuplicate = attempts > maxAttempts;
            if (allowDuplicate) { minDistance = 0; }
            if ((attempts % 37) === 0) { channelPairs = shuffleArray(channelPairs); }
            var channelPair = channelPairs[palette.length % channelPairs.length];
            var channels = pickTwoChannelCMY(channelPair, maxTotal);
            if (!channels) continue;
            var channelKey = channels.cyan + "," + channels.magenta + "," + channels.yellow;
            if (!allowDuplicate && seen[channelKey]) continue;
            if (minDistance > 0 && !isFarEnoughCMY(channels.cyan, channels.magenta, channels.yellow, palette, minDistance)) continue;
            seen[channelKey] = true;
            palette.push(buildCMYKColor(channels.cyan, channels.magenta, channels.yellow, 0));
        }
        return palette;
    }

    /**
     * 採用済みの色から十分離れているかを判定する
     * @param {number} cyan - シアン
     * @param {number} magenta - マゼンタ
     * @param {number} yellow - イエロー
     * @param {CMYKColor[]} acceptedColors - 採用済みの色
     * @param {number} minDistance - 必要な最小距離
     * @returns {boolean} 十分離れていれば true
     */
    function isFarEnoughCMY(cyan, magenta, yellow, acceptedColors, minDistance) {
        for (var i = 0; i < acceptedColors.length; i++) {
            if (cmyDistance(cyan, magenta, yellow, acceptedColors[i].cyan, acceptedColors[i].magenta, acceptedColors[i].yellow) < minDistance) return false;
        }
        return true;
    }

    /**
     * CMY のマンハッタン距離を求める
     * @param {number} cyan1 - 色1のシアン
     * @param {number} magenta1 - 色1のマゼンタ
     * @param {number} yellow1 - 色1のイエロー
     * @param {number} cyan2 - 色2のシアン
     * @param {number} magenta2 - 色2のマゼンタ
     * @param {number} yellow2 - 色2のイエロー
     * @returns {number} 距離
     */
    function cmyDistance(cyan1, magenta1, yellow1, cyan2, magenta2, yellow2) {
        return Math.abs(cyan1 - cyan2) + Math.abs(magenta1 - magenta2) + Math.abs(yellow1 - yellow2);
    }

    /**
     * 色が白かを判定する
     * @param {Color} color - 対象の色
     * @returns {boolean} 白なら true
     */
    function isWhiteColor(color) {
        if (color.typename === "CMYKColor") return color.cyan === 0 && color.magenta === 0 && color.yellow === 0 && color.black === 0;
        if (color.typename === "RGBColor") return color.red === 255 && color.green === 255 && color.blue === 255;
        return false;
    }

    /**
     * スウォッチが白だけかを判定する
     * @param {Swatch[]} swatches - 対象のスウォッチ
     * @returns {boolean} すべて白なら true
     */
    function allWhiteSwatches(swatches) {
        for (var i = 0; i < swatches.length; i++) {
            if (!isWhiteColor(swatches[i].color)) return false;
        }
        return true;
    }

    /**
     * Illustrator のカラーを RGB（0..255）に換算する（チップ表示用）
     * @param {Color} color - 対象の色
     * @returns {number[]} [r, g, b]
     */
    function colorToRGB255(color) {
        var colorType = color.typename;
        if (colorType === "RGBColor") return [Math.round(color.red), Math.round(color.green), Math.round(color.blue)];
        if (colorType === "CMYKColor") {
            var blackFactor = 1 - color.black / 100;
            return [
                Math.round(255 * (1 - color.cyan / 100) * blackFactor),
                Math.round(255 * (1 - color.magenta / 100) * blackFactor),
                Math.round(255 * (1 - color.yellow / 100) * blackFactor)
            ];
        }
        if (colorType === "GrayColor") {
            var grayLevel = Math.round(255 * (1 - color.gray / 100));
            return [grayLevel, grayLevel, grayLevel];
        }
        if (colorType === "SpotColor") {
            var baseRgb = colorToRGB255(color.spot.color);
            var tint = (typeof color.tint === "number") ? color.tint / 100 : 1;
            return [
                Math.round(255 - (255 - baseRgb[0]) * tint),
                Math.round(255 - (255 - baseRgb[1]) * tint),
                Math.round(255 - (255 - baseRgb[2]) * tint)
            ];
        }
        return [128, 128, 128];
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    showDialog();

})();
