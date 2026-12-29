#target illustrator
#targetengine "SwwwitchPalettes"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.AiTextOutlineRestorePalette
Meta-Default-language=ja
Name=テキストのアウトライン化と復元
Name[en]=Outline text and restore it later
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=2.3.7
Release-Date=2024-07-23
Tags=outline,アウトライン
X-com.swwwitch-Script-Name=AiTextOutlineRestorePalette
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiTextOutlineRestorePalette.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AiTextOutlineRestorePalette.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/nc476be8ad43c
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/outline/AiTextOutlineRestorePalette.jsx
Description-BEGIN
[ja]
テキストのアウトライン化と、アウトラインからのテキスト復元を常駐パレットから実行します。
アウトライン化の直前に文字・段落属性をオブジェクトのメモ（note）へ保存し、そのメモをもとにテキストフレームを再生成します。
[en]
Outlines text and restores it back from the outlines, driven from a persistent palette.
Character and paragraph attributes are serialized into the object's note just before outlining, and the note is parsed to rebuild the text frame.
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
    "Version": "2.3.7",
    "Name": "テキストのアウトライン化と復元",
    "X-com.swwwitch-Script-Name": "AiTextOutlineRestorePalette",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiTextOutlineRestorePalette.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AiTextOutlineRestorePalette.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/nc476be8ad43c",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/outline/AiTextOutlineRestorePalette.jsx"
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

    (function () {

    // ローカライズ / Localization
    // ==============================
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
    /* 英語環境では和文専用属性（組み方向・禁則・文字組みアキ量設定・文字ツメ）を保存／表示／復元しない */
    var HANDLE_JP = (uiLang === 'ja');

    var LABELS = {
        dialog: {
            title: { ja: 'テキストのアウトライン化と復元', en: 'Outline & Restore Text' }
        },
        panel: {
            outline: { ja: 'アウトライン', en: 'Outline' },
            outlineTip: {
                ja: 'テキストをアウトライン化し、文字・段落属性をメモとして保存します',
                en: 'Outline text and save its character/paragraph attributes as a note'
            },
            selected: { ja: 'メモ付きオブジェクト', en: 'Object with a note' },
            selectedTip: {
                ja: '選択オブジェクトに保存されたメモ（属性）を一覧表示します',
                en: 'Lists the note (attributes) saved on the selected object'
            },
            restore: { ja: 'テキストを復元', en: 'Restore Text' },
            restoreTip: {
                ja: 'メモからテキストを復元します',
                en: 'Restore text from the note'
            }
        },
        button: {
            outline: { ja: 'アウトライン化（メモ付き）', en: 'Outline with Note' },
            outlineTip: {
                ja: 'テキストを選択して実行（Esc で閉じる）',
                en: 'Select text and run (Esc to close)'
            },
            restore: { ja: 'テキストを復元', en: 'Restore Text' },
            restoreTip: {
                ja: 'アウトライン情報（メモ）からテキストを復元（Esc で閉じる）',
                en: 'Restore text from the outline note (Esc to close)'
            },
            load: { ja: 'メモを読み込み', en: 'Load Note' },
            loadTip: {
                ja: '選択オブジェクトのメモを読み込んで表示',
                en: 'Load and show the selected object\'s note'
            },
            attributes: { ja: '属性パネル', en: 'Attributes' },
            attributesTip: {
                ja: '属性パネルを開く／閉じる（メモの確認・編集に使用）',
                en: 'Toggle the Attributes panel (used to view/edit the note)'
            }
        },
        option: {
            keepOutline: { ja: 'アウトラインデータを残す', en: 'Keep outline data' },
            keepOutlineTip: {
                ja: 'OFF にすると復元後にアウトラインを削除し、outlined_text レイヤーを作成しません',
                en: 'When off, outlines are deleted after restore and no outlined_text layer is created'
            },
            separateLayer: { ja: '復元したテキストを別レイヤーに', en: 'Restore text to a separate layer' },
            separateLayerTip: {
                ja: 'OFF にすると復元テキストをアウトライン情報と同じレイヤーに置き、restored_text レイヤーを作成しません',
                en: 'When off, restored text is placed on the same layer as the outline and no restored_text layer is created'
            }
        },
        memo: {
            empty: { ja: '（メモがありません）', en: '(No note)' }
        },
        listCol: {
            item: { ja: '項目', en: 'Item' },
            value: { ja: '値', en: 'Value' },
            hint: { ja: '選択オブジェクトのメモ（保存された属性）', en: 'The selected object\'s note (saved attributes)' }
        },
        status: {
            ready: { ja: 'テキストまたはアウトラインを選択', en: 'Select text or an outline' },
            busy: { ja: '処理中...', en: 'Working...' },
            timeout: { ja: '応答を待っています（Illustrator で処理が続いています）', en: 'Waiting for a response (Illustrator is still working)' },
            waiting: { ja: '前の処理の応答を待っています。終わってからもう一度実行してください', en: 'Still waiting for the previous operation. Try again when it finishes' },
            doneOutline: { ja: 'アウトライン化しました', en: 'Outlined' },
            doneRestore: { ja: 'テキストを復元しました', en: 'Text restored' },
            memoLoaded: { ja: 'メモを読み込みました', en: 'Note loaded' },
            missingFonts: { ja: '見つからないフォント', en: 'Missing fonts' },
            partial: { ja: '一部は処理できませんでした', en: 'Some items could not be processed' },
            nodoc: { ja: 'ドキュメントがありません', en: 'No document is open' },
            nosel: { ja: 'オブジェクトが選択されていません', en: 'No objects are selected' },
            notgt: { ja: 'パス／グループを選択してください', en: 'Please select a path or group' },
            nonote: { ja: '有効なメモが見つかりません', en: 'No usable note found' },
            lockedThread: { ja: '連結したテキストにロック中・非表示のフレームがあるため、処理しませんでした', en: 'Threaded text with locked or hidden frames was skipped' },
            err: { ja: 'エラー', en: 'Error' }
        }
    };

    // ==============================
    // listbox 表示のローカライズ / Localize the listbox contents
    //   note は互換性のため日本語で保存されるので、表示直前に項目名と列挙値だけ現在言語へ変換する
    //   （数値・フォント名・カラー値・true/false はそのまま）
    // ==============================

    /* 項目名（左列）の英訳。日本語環境では note の表記をそのまま使うので en だけ持つ / Item labels (left column) */
    /* 和文専用（jpOnly）の項目は英語環境では workerDisplayLabels が一覧から外すので、ここには持たない */
    var LIST_ITEM_LABELS_EN = {
        '文字列':                     'Text',
        '種類':                       'Type',
        '幅':                         'Width',
        '高さ':                       'Height',
        '連結':                       'Thread',
        '書式の範囲':                 'Format runs',
        '段落ごとの行揃え':           'Per-paragraph alignment',
        'フォント':                   'Font',
        'フォントサイズ':             'Font size',
        '行送り':                     'Leading',
        '自動行送り':                 'Auto leading',
        '水平比率':                   'Horizontal scale',
        '垂直比率':                   'Vertical scale',
        'カーニング':                 'Kerning',
        'プロポーショナルメトリクス': 'Proportional metrics',
        'トラッキング':               'Tracking',
        '行揃え':                     'Alignment',
        '文字カラー':                 'Fill color'
    };

    /* 列挙値（右列）の英訳。ここに無い値（数値・フォント名・カラー・true/false）は素通し / Enumerated values (right column) */
    /* 組み方向・禁則・文字組みは jpOnly なので英語環境の一覧には出ない。残るのはカーニング方式と行揃えだけ */
    var LIST_VALUE_LABELS_EN = {
        'ポイント文字':           'Point type',
        'エリア内文字':           'Area type',
        'パス上文字':             'Type on a path',
        'メトリクス':             'Metrics',
        'オプティカル':           'Optical',
        '和文等幅':               'Metrics (Roman Only)',
        'なし':                   'None',
        '左揃え':                 'Left',
        '中央揃え':               'Center',
        '右揃え':                 'Right',
        '均等配置':               'Justify all lines',
        '均等配置（最終行左）':   'Justify (last left)',
        '均等配置（最終行中央）': 'Justify (last center)',
        '均等配置（最終行右）':   'Justify (last right)'
    };

    /* 日本語表記を現在言語へ（未知＝数値・フォント名・カラー等はそのまま）/ Localize a Japanese label or value */
    /**
     * 和文の文言を、対応表を使って現在のロケールの表記へ変換する
     * @param {Object} table - 和文表記をキーにした対応表
     * @param {string} jaText - 変換元の和文表記
     * @returns {string} ロケールに応じた表記。対応が無ければ入力をそのまま返す
     */
    function localizeFromTable(table, jaText) {
        if (uiLang === 'ja') { return jaText; }
        return (table[jaText] != null) ? table[jaText] : jaText;
    }

    // ==============================
    // レイアウト / Layout
    // ==============================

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

    // 一時アクション・ワーカー版（再利用パーツ） / Temporary action, worker version (reusable)

    /**
     * メインエンジンへ送る文字列を、呼び出し式に埋め込める引数リテラルにする（パレット側で使う）
     * @param {string} sourceText - 送る文字列
     * @returns {string} decodeURIComponent("…") の形の式
     */
    function buildTemporaryActionWorkerArg(sourceText) {
        return 'decodeURIComponent("' + encodeURIComponent(String(sourceText)) + '")';
    }

    /**
     * workerRunTemporaryAction の呼び出し式を組み立てる（パレット側で使う。評価結果は true / false）
     * @param {string} actionSource - アクション定義のテキスト
     * @param {string} setName - アクションセット名
     * @param {string} actionName - 実行するアクション名
     * @returns {string} メインエンジンで評価する呼び出し式
     */
    function buildTemporaryActionWorkerCall(actionSource, setName, actionName) {
        return "workerRunTemporaryAction("
            + buildTemporaryActionWorkerArg(actionSource) + ", "
            + buildTemporaryActionWorkerArg(setName) + ", "
            + buildTemporaryActionWorkerArg(actionName) + ")";
    }

    /* 送るワーカー関数の一覧（関数宣言は巻き上がるのでここで参照できる） / Worker functions to send (declarations are hoisted) */
    var TEMPORARY_ACTION_WORKER_FUNCS = [
        workerToActionHex,
        workerBuildActionNameLines,
        workerUnloadTemporaryActionSet,
        workerLoadTemporaryActionSet,
        workerRunTemporaryAction
    ];

    function workerToActionHex(sourceText) {
        var utf8Text = unescape(encodeURIComponent(String(sourceText)));
        var hexText = "";
        for (var i = 0; i < utf8Text.length; i++) {
            var hexByte = utf8Text.charCodeAt(i).toString(16);
            hexText += (hexByte.length < 2 ? "0" : "") + hexByte;
        }
        return hexText;
    }

    function workerBuildActionNameLines(indent, nameText, fieldName) {
        var nameHex = workerToActionHex(nameText);
        return [
            indent + "/" + (fieldName || "name") + " [ " + (nameHex.length / 2),
            indent + String.fromCharCode(9) + nameHex,
            indent + "]"
        ];
    }

    function workerUnloadTemporaryActionSet(setName) {
        try {
            app.unloadAction(setName, "");
        } catch (e) {
        }
    }

    function workerLoadTemporaryActionSet(actionSource, setName) {
        var actionFile = new File(Folder.temp + "/" + setName + "_" + new Date().getTime() + ".aia");
        try {
            actionFile.encoding = "UTF-8";
            if (!actionFile.open("w")) throw new Error("cannot open " + actionFile.fsName);
            actionFile.write(actionSource);
            actionFile.close();
            workerUnloadTemporaryActionSet(setName);
            app.loadAction(actionFile);
            return true;
        } catch (e) {
            $.writeln("workerLoadTemporaryActionSet: " + e);
            return false;
        } finally {
            try { actionFile.close(); } catch (closeError) { }
            try { actionFile.remove(); } catch (removeError) { }
        }
    }

    function workerRunTemporaryAction(actionSource, setName, actionName) {
        if (!workerLoadTemporaryActionSet(actionSource, setName)) return false;
        try {
            app.doScript(actionName, setName);
            return true;
        } catch (e) {
            $.writeln("workerRunTemporaryAction: " + e);
            return false;
        } finally {
            workerUnloadTemporaryActionSet(setName);
        }
    }

    /* 区切りの文（直後のコメントが最後のワーカーに取り込まれるのを防ぐ） / Separator statement: keeps the comments below out of the last worker */
    var TEMPORARY_ACTION_WORKER_END = true;

    // 一時アクション・ワーカー版（再利用パーツ）ここまで / End of the reusable temporary action worker

    // ==============================
    // DOM 委譲用ワーカー関数 / Worker functions (run in main engine)
    //   ※ 各 worker 関数の「本体内」は行コメント禁止／ブロックコメント /* */ のみ／必ずセミコロンで終える
    //     （Function.toString() で送信する際に改行が落ちるため。関数外のこの見出しコメントは対象外）
    // ==============================

    /* --- アウトライン化 / Outline --- */
    function workerRound(value) {
        return Math.round(value * 100) / 100;
    }

    /* --- 属性を1つだけ代入（null／代入不可なら黙って無視）/ Set one attribute, ignoring nulls and failures --- */
    function workerSetAttr(target, key, value) {
        if (value == null) { return; }
        try { target[key] = value; } catch (e) {}
    }

    /* --- 属性パネルを開閉（メニューコマンド）/ Toggle the Attributes panel via menu command --- */
    function workerToggleAttributesPanel() {
        try {
            app.executeMenuCommand("internal palettes posing as plug-in menus-attributes");
        } catch (e) {
        }
        return "OK";
    }

    /* --- note のフィールド定義（保存順）。組み立て・解析・一覧表示の共通ソース
           Note field table (in saved order): drives build, parse and list display --- */
    /* type は body=複数行の本文／num=数値／bool=true,false／text=そのまま。jpOnly は英語環境で書き出さない属性 */
    /* order は listbox の一覧表示順。配列の並び（＝note の保存順）とは別物で、表示順だけをここで一元管理する */
    /* optional は値のあるときだけ書き出す項目（幅・高さ＝エリア内文字の枠の大きさ pt、連結＝連結したエリア内文字の何番目か）。
       noDisplay は一覧に出さない項目（連結ID）。種類以降は後から足したので配列の末尾に置く。
       パスのガイド＝パス上文字のパスを写したガイドの名前、パスの開始位置・終了位置＝startTValue / endTValue（丸めない）。
       書式の範囲＝先頭の文字と書式が異なる範囲（"開始+文字数 属性=値;…" を "|" でつなぐ）、段落ごとの行揃え＝先頭の段落と異なる段落（"番号=行揃え" を "|" でつなぐ） */
    /* 本文は "文字列：\n" 〜 "\n\nフォント：" で切り出すので、文字列とフォントの並びは変更しないこと */
    function workerNoteFields() {
        return [
            { label: "文字列",                     key: "text",                type: "body", order:  0 },
            { label: "フォント",                   key: "font",                type: "text", order:  5 },
            { label: "フォントサイズ",             key: "fontSize",            type: "num",  order:  6 },
            { label: "行送り",                     key: "leading",             type: "num",  order:  7 },
            { label: "カーニング",                 key: "kerningText",         type: "text", order: 11 },
            { label: "プロポーショナルメトリクス", key: "proportionalMetrics", type: "bool", order: 12 },
            { label: "トラッキング",               key: "tracking",            type: "num",  order: 13 },
            { label: "文字ツメ",                   key: "tsume",               type: "num",  order: 14, jpOnly: true },
            { label: "組み方向",                   key: "orientation",         type: "text", order:  4, jpOnly: true },
            { label: "文字カラー",                 key: "colorText",           type: "text", order: 18 },
            { label: "行揃え",                     key: "justificationText",   type: "text", order: 15 },
            { label: "禁則",                       key: "kinsokuText",         type: "text", order: 16, jpOnly: true },
            { label: "文字組み",                   key: "mojikumiText",        type: "text", order: 17, jpOnly: true },
            { label: "自動行送り",                 key: "autoLeading",         type: "bool", order:  8 },
            { label: "水平比率",                   key: "horizontalScale",     type: "num",  order:  9 },
            { label: "垂直比率",                   key: "verticalScale",       type: "num",  order: 10 },
            { label: "種類",                       key: "kindText",            type: "text", order:  1 },
            { label: "幅",                         key: "width",               type: "num",  order:  2, optional: true },
            { label: "高さ",                       key: "height",              type: "num",  order:  3, optional: true },
            { label: "連結",                       key: "linkText",            type: "text", order: 19, optional: true },
            { label: "連結ID",                     key: "linkId",              type: "text", optional: true, noDisplay: true },
            { label: "書式の範囲",                 key: "formatRuns",          type: "text", order: 20, optional: true },
            { label: "段落ごとの行揃え",           key: "paragraphAlign",      type: "text", order: 21, optional: true },
            { label: "パスのガイド",               key: "pathGuideId",         type: "text", optional: true, noDisplay: true },
            { label: "パスの開始位置",             key: "pathStart",           type: "num",  optional: true, noDisplay: true },
            { label: "パスの終了位置",             key: "pathEnd",             type: "num",  optional: true, noDisplay: true }
        ];
    }

    /* --- note 文字列を組み立て / Build the memo text from gathered values --- */
    /* handleJp が false（英語環境）のときは和文専用属性（jpOnly）を書き出さない */
    function workerBuildMemoText(info, handleJp) {
        var jp = (handleJp !== false);
        var fields = workerNoteFields();
        var memo = "";
        var i;
        for (i = 0; i < fields.length; i++) {
            if (fields[i].jpOnly && !jp) { continue; }
            if (fields[i].optional && info[fields[i].key] == null) { continue; }
            memo += fields[i].label + "：\n" + info[fields[i].key] + "\n\n";
        }
        return memo + "座標：\nL = " + info.left + ", T = " + info.top + ", R = " + info.right + ", B = " + info.bottom;
    }

    /* --- カーニング方式（表示ラベル ↔ AutoKernType）/ Kerning method table --- */
    /* AutoKerning.jsx の createAutoKernOptions と同じ対応（数値代入は不可・必ず enum） */
    function workerKerningPairs() {
        return [
            { labelText: "メトリクス",   kernType: AutoKernType.AUTO },
            { labelText: "和文等幅",     kernType: AutoKernType.METRICSROMANONLY },
            { labelText: "オプティカル", kernType: AutoKernType.OPTICAL }
        ];
    }

    /* --- カーニング方式を保存用テキストへ / Serialize the kerning method to text --- */
    function workerKerningToText(kerningMethod) {
        var pairs = workerKerningPairs();
        var i;
        for (i = 0; i < pairs.length; i++) {
            if (kerningMethod == pairs[i].kernType) { return pairs[i].labelText; }
        }
        return "なし";
    }

    /* --- 復元：カーニング方式名を enum へ / Restore: resolve kerning label to AutoKernType --- */
    function workerResolveKernType(kerningText) {
        var pairs = workerKerningPairs();
        var i;
        for (i = 0; i < pairs.length; i++) {
            if (kerningText === pairs[i].labelText) { return pairs[i].kernType; }
        }
        return AutoKernType.NOAUTOKERN;
    }

    /* --- テキストの種類を保存用テキストへ / Serialize the text kind to text --- */
    function workerKindToText(textKind) {
        if (textKind == TextType.AREATEXT) { return "エリア内文字"; }
        if (textKind == TextType.PATHTEXT) { return "パス上文字"; }
        return "ポイント文字";
    }

    /* --- 1つのテキストフレームの note を組み立てる / Build the note for one text frame --- */
    /* linkInfo（{ id, index, count }）があるときは連結したエリア内文字の1つ。文字列と属性はストーリー全体から取り、
       枠の位置・大きさだけこのフレームのものを書く。アウトライン化で連結がほどける前に全フレーム分を作っておくこと */
    /* pathGuideName は、パス上文字のパスを写したガイドの名前（workerCreatePathGuide で作ったもの） */
    function workerBuildFrameMemo(textFrame, handleJp, linkInfo, pathGuideName) {
        var jp = (handleJp !== false);
        var textRange = linkInfo ? textFrame.story.textRange : textFrame.textRange;
        var charAttrs = textRange.characterAttributes;
        var paraAttrs = textRange.paragraphAttributes;
        var bounds = textFrame.geometricBounds;
        var info = {
            text: textRange.contents,
            font: charAttrs.textFont.name,
            fontSize: workerRound(charAttrs.size),
            leading: workerRound(charAttrs.leading),
            kerningText: workerKerningToText(charAttrs.kerningMethod),
            proportionalMetrics: charAttrs.proportionalMetrics ? "true" : "false",
            tracking: charAttrs.tracking,
            colorText: workerColorToText(charAttrs.fillColor),
            justificationText: workerJustificationToText(paraAttrs.justification),
            autoLeading: charAttrs.autoLeading ? "true" : "false",
            horizontalScale: workerRound(charAttrs.horizontalScale),
            verticalScale: workerRound(charAttrs.verticalScale),
            left: workerRound(bounds[0]),
            top: workerRound(bounds[1]),
            right: workerRound(bounds[2]),
            bottom: workerRound(bounds[3])
        };
        /* 種類。エリア内文字は枠（textPath）の幅・高さも控え、復元で同じ大きさの枠を作る。
           パス上文字は種類だけ記録し、復元はポイント文字で行う */
        info.kindText = workerKindToText(textFrame.kind);
        if (pathGuideName) {
            info.pathGuideId = pathGuideName;
            try {
                info.pathStart = textFrame.startTValue;
                info.pathEnd = textFrame.endTValue;
            } catch (ePathT) {}
        }
        if (textFrame.kind == TextType.AREATEXT) {
            info.width = workerRound(textFrame.textPath.width);
            info.height = workerRound(textFrame.textPath.height);
        }
        if (linkInfo) {
            info.linkText = linkInfo.index + "/" + linkInfo.count;
            info.linkId = linkInfo.id;
        }
        /* 和文専用属性は英語環境では note に書き出さないので、値の取得ごとスキップする
           （workerKinsokuToText／workerMojikumiToText は doc.mojikumiSet を舐めるため無駄が大きい） */
        if (jp) {
            info.tsume = charAttrs.Tsume;
            info.orientation = (textFrame.orientation == TextOrientation.VERTICAL) ? "縦組み" : "横組み";
            info.kinsokuText = workerKinsokuToText(paraAttrs);
            info.mojikumiText = workerMojikumiToText(paraAttrs);
        }
        /* 先頭の文字と書式が異なる範囲・段落。連結したフレームは同じストーリーなので、1回読んだ結果を使い回す */
        var formatCache = linkInfo ? linkInfo.formatCache : null;
        var formatSummary = (formatCache && formatCache.value) ? formatCache.value : workerReadFormatSummary(textRange, info.justificationText, jp);
        if (formatCache) { formatCache.value = formatSummary; }
        if (formatSummary.runsText) { info.formatRuns = formatSummary.runsText; }
        if (formatSummary.paragraphText) { info.paragraphAlign = formatSummary.paragraphText; }
        return workerBuildMemoText(info, handleJp);
    }

    /* --- 書式の範囲で使う属性の名前（note に書く短い名前）/ Attribute codes used in format runs --- */
    function workerFormatRunKeys() {
        return ["font", "size", "auto", "leading", "track", "h", "v", "color", "shift", "tsume"];
    }

    /* --- 1文字の書式を読む（比べやすいよう文字列にそろえる）/ Read one character's format as strings --- */
    /* 自動行送りの文字は行送りの値を持たない（サイズで変わるので比べると差が出てしまう） */
    function workerReadCharFormat(characterAttrs, jp) {
        var autoLeading = characterAttrs.autoLeading ? "true" : "false";
        return {
            font: String(characterAttrs.textFont.name),
            size: String(workerRound(characterAttrs.size)),
            auto: autoLeading,
            leading: (autoLeading === "true") ? "" : String(workerRound(characterAttrs.leading)),
            track: String(characterAttrs.tracking),
            h: String(workerRound(characterAttrs.horizontalScale)),
            v: String(workerRound(characterAttrs.verticalScale)),
            color: workerColorToText(characterAttrs.fillColor),
            shift: String(workerRound(characterAttrs.baselineShift)),
            tsume: jp ? String(characterAttrs.Tsume) : ""
        };
    }

    /* --- note の値に入れられない文字（% ; | = 改行）を % で逃がす / Escape characters that would break the note value --- */
    function workerEscapeRunValue(value) {
        return String(value).replace(/%/g, "%25").replace(/;/g, "%3B").replace(/\|/g, "%7C").replace(/[=]/g, "%3D").replace(/\r/g, "%0D").replace(/\n/g, "%0A");
    }

    /* --- 先頭の文字・段落と書式が異なる範囲を読む / Read the ranges whose format differs from the first character --- */
    /* 戻り値は { runsText, paragraphText }（どちらも無ければ空文字）。復元では先頭の文字の書式を全体に入れたあと、これを上書きする。
       ベースラインシフトは全体には入れないので、基準を 0 として比べる。characters の番号は contents の位置と1対1（実測） */
    function workerReadFormatSummary(textRange, baseJustificationText, jp) {
        var keys = workerFormatRunKeys();
        var characters = textRange.characters;
        var charCount = characters.length;
        var runTexts = [];
        if (charCount > 0) {
            var baseFormat = workerReadCharFormat(characters[0].characterAttributes, jp);
            baseFormat.shift = "0";
            var runStart = 0;
            var runFormat = null;
            var runKey = null;
            var charIndex, keyIndex;
            for (charIndex = 0; charIndex <= charCount; charIndex++) {
                var charFormat = (charIndex < charCount) ? workerReadCharFormat(characters[charIndex].characterAttributes, jp) : null;
                var charKey = null;
                if (charFormat) {
                    var keyParts = [];
                    for (keyIndex = 0; keyIndex < keys.length; keyIndex++) { keyParts.push(charFormat[keys[keyIndex]]); }
                    charKey = keyParts.join(String.fromCharCode(1));
                }
                if (charKey === runKey) { continue; }
                if (runFormat) {
                    var diffPairs = [];
                    for (keyIndex = 0; keyIndex < keys.length; keyIndex++) {
                        var formatKey = keys[keyIndex];
                        if (runFormat[formatKey] !== baseFormat[formatKey]) { diffPairs.push(formatKey + "=" + workerEscapeRunValue(runFormat[formatKey])); }
                    }
                    if (diffPairs.length > 0) { runTexts.push(runStart + "+" + (charIndex - runStart) + " " + diffPairs.join(";")); }
                }
                runStart = charIndex;
                runFormat = charFormat;
                runKey = charKey;
            }
        }
        var paragraphTexts = [];
        try {
            var paragraphs = textRange.paragraphs;
            var paragraphIndex;
            for (paragraphIndex = 0; paragraphIndex < paragraphs.length; paragraphIndex++) {
                var justificationText = workerJustificationToText(paragraphs[paragraphIndex].paragraphAttributes.justification);
                if (justificationText !== baseJustificationText) { paragraphTexts.push(paragraphIndex + "=" + justificationText); }
            }
        } catch (eParagraph) {}
        return { runsText: runTexts.join("|"), paragraphText: paragraphTexts.join("|") };
    }

    /* --- アウトライン化できなかったときにガイドを消す / Remove the guide of a failed outline --- */
    function workerRemovePathGuide(pathGuide) {
        if (!pathGuide) { return; }
        try { pathGuide.remove(); } catch (e) {}
    }

    /* --- パス上文字のパスをガイドとして写す / Copy the path of type on a path as a guide --- */
    /* createOutline() でパスは文字ごと消えるので、アウトライン化の前に同じ形のパスを作ってガイドにし、名前で探せるようにする。
       テキストと同じ入れ物（グループの中ならそのグループ）の、テキストのすぐ後ろに置く。作れなければ null */
    function workerCreatePathGuide(textFrame, guideName) {
        var guidePath = null;
        try {
            var sourcePath = textFrame.textPath;
            var sourcePoints = sourcePath.pathPoints;
            var anchors = [];
            var pointIndex;
            for (pointIndex = 0; pointIndex < sourcePoints.length; pointIndex++) { anchors.push(sourcePoints[pointIndex].anchor); }
            guidePath = textFrame.layer.pathItems.add();
            guidePath.setEntirePath(anchors);
            for (pointIndex = 0; pointIndex < sourcePoints.length; pointIndex++) {
                var guidePoint = guidePath.pathPoints[pointIndex];
                guidePoint.leftDirection = sourcePoints[pointIndex].leftDirection;
                guidePoint.rightDirection = sourcePoints[pointIndex].rightDirection;
                guidePoint.pointType = sourcePoints[pointIndex].pointType;
            }
            guidePath.closed = sourcePath.closed;
            guidePath.filled = false;
            guidePath.stroked = false;
            try { guidePath.move(textFrame, ElementPlacement.PLACEAFTER); } catch (eMove) {}
            guidePath.name = guideName;
            guidePath.guides = true;
            return guidePath;
        } catch (e) {
            if (guidePath) { try { guidePath.remove(); } catch (eRemove) {} }
            return null;
        }
    }

    /* --- 連結したエリア内文字か（連結の全フレームがエリア内文字）/ Whether every frame of a chain is area type --- */
    /* パス上文字・ポイント文字の連結は連結として扱わず、フレームごとに単独で処理する */
    function workerIsAreaTextChain(chain) {
        var i;
        for (i = 0; i < chain.length; i++) {
            if (chain[i].kind != TextType.AREATEXT) { return false; }
        }
        return chain.length > 1;
    }

    /* --- 連結したフレームを連結順に返す（連結していなければ自分だけ）/ Frames of a thread, in thread order --- */
    /* 先頭の previousFrame は null。末尾の nextFrame は null ではなく自分自身を返す（実測）ので、
       同じ参照・既出・ストーリーのフレーム数で打ち切る */
    function workerLinkedFrames(textFrame) {
        var frameCount = 1;
        try { frameCount = textFrame.story.textFrames.length; } catch (eStory) { return [textFrame]; }
        if (frameCount < 2) { return [textFrame]; }
        var firstFrame = textFrame;
        var guard;
        for (guard = 0; guard < frameCount; guard++) {
            var previous = null;
            try { previous = firstFrame.previousFrame; } catch (ePrev) { previous = null; }
            if (!previous || previous === firstFrame) { break; }
            firstFrame = previous;
        }
        var chain = [firstFrame];
        var current = firstFrame;
        while (chain.length < frameCount) {
            var following = null;
            try { following = current.nextFrame; } catch (eNext) { following = null; }
            if (!following || following === current || workerContainsItem(chain, following)) { break; }
            chain.push(following);
            current = following;
        }
        return chain;
    }

    /* --- 選択を取得（ドキュメントなし／選択なしはコード文字列を返す）/ Get the selection or an error code --- */
    function workerGetSelection() {
        if (app.documents.length < 1) { return "NODOC"; }
        var currentSelection = app.activeDocument.selection;
        /* text selected with the Type tool is a TextRange, not an array: treat it as no object selection */
        if (!currentSelection || currentSelection.typename === "TextRange" || currentSelection.length < 1) { return "NOSEL"; }
        return currentSelection;
    }

    /* --- 選択から指定 typename のオブジェクトだけを取り出す / Filter a selection by typename --- */
    function workerFilterByType(selection, typeNames) {
        var picked = [];
        var selectionIndex, typeIndex;
        for (selectionIndex = 0; selectionIndex < selection.length; selectionIndex++) {
            for (typeIndex = 0; typeIndex < typeNames.length; typeIndex++) {
                if (selection[selectionIndex].typename === typeNames[typeIndex]) { picked.push(selection[selectionIndex]); break; }
            }
        }
        return picked;
    }

    /* --- ロック・非表示か（読めないものも対象外にする）/ Locked or hidden --- */
    function workerIsLockedOrHidden(item) {
        var isUnusable = true;
        try { isUnusable = !!(item.locked || item.hidden); } catch (e) { isUnusable = true; }
        return isUnusable;
    }

    /* --- 連結の全フレームを書き換えられるか（ロック・非表示・ロック中や非表示のレイヤーがない）/ Whether every frame of a thread can be changed --- */
    function workerIsChainEditable(chain) {
        var i;
        for (i = 0; i < chain.length; i++) {
            if (workerIsLockedOrHidden(chain[i])) { return false; }
            var isLayerUsable = false;
            try { isLayerUsable = !chain[i].layer.locked && chain[i].layer.visible; } catch (e) { isLayerUsable = false; }
            if (!isLayerUsable) { return false; }
        }
        return true;
    }

    /* --- テキストフレームか / Whether an item is a text frame --- */
    function workerIsTextFrame(item) {
        return item.typename === "TextFrame";
    }

    /* --- クリップグループのマスクになっているテキストか（クリップグループの最前面）/ Whether a text frame is the mask of a clipping group --- */
    function workerIsTextMask(textFrame) {
        try {
            var parentItem = textFrame.parent;
            return parentItem.typename === "GroupItem" && parentItem.clipped && parentItem.pageItems[0] === textFrame;
        } catch (e) {
            return false;
        }
    }

    /* --- このスクリプトのメモ（本文「文字列：」を含む）を持つか。旧形式のメモも同じ見出しを持つ / Whether an item carries an outline note --- */
    function workerHasOutlineNote(item) {
        var noteText = "";
        try { noteText = item.note; } catch (e) { return false; }
        return !!noteText && noteText.indexOf("文字列：") >= 0;
    }

    /* --- 配列に同じ参照が入っているか / Whether a list already holds the item --- */
    function workerContainsItem(list, item) {
        var i;
        for (i = 0; i < list.length; i++) {
            if (list[i] === item) { return true; }
        }
        return false;
    }

    /* --- 選択からグループの中まで辿って集める。matchFn に当たったものはその中を辿らない。ロック・非表示は飛ばす
           Collect matching items, descending into groups; matched items are not descended into --- */
    function workerCollectNested(items, matchFn, collected) {
        var i;
        for (i = 0; i < items.length; i++) {
            var item = items[i];
            if (workerIsLockedOrHidden(item)) { continue; }
            if (matchFn(item)) {
                if (!workerContainsItem(collected, item)) { collected.push(item); }
                continue;
            }
            if (item.typename === "GroupItem") { workerCollectNested(item.pageItems, matchFn, collected); }
        }
        return collected;
    }

    /* --- アウトライン化：エントリ / Outline: entry --- */
    /* 1件失敗しても残りは処理し、生成したアウトラインを選択し直して直後のメモ表示につなげる */
    function workerRunOutline(handleJp) {
        var currentSelection = workerGetSelection();
        if (typeof currentSelection === "string") { return currentSelection; }
        /* グループの中のテキストも対象にする。ただしグループの中で見つけたテキストのマスク（クリップグループの最前面）は
           アウトライン化するとマスクが外れるので除く / Include text inside groups, except text masks found inside them */
        var collectedTextFrames = workerCollectNested(currentSelection, workerIsTextFrame, []);
        var selectedTextFrames = [];
        var collectIndex;
        for (collectIndex = 0; collectIndex < collectedTextFrames.length; collectIndex++) {
            var collectedFrame = collectedTextFrames[collectIndex];
            if (!workerContainsItem(currentSelection, collectedFrame) && workerIsTextMask(collectedFrame)) { continue; }
            selectedTextFrames.push(collectedFrame);
        }
        if (selectedTextFrames.length < 1) { return "NOSEL"; }
        /* geometricBounds を確定させるための再描画は1回だけ（件数分繰り返さない） */
        app.redraw();
        var errorText = null;
        /* 先に全件の note を作る。連結したエリア内文字は1つ選べば連結全体を対象にし、同じ連結ID と「何番目/全体」を書く。
           アウトライン化は連結の後ろのフレームから行う（後ろから外せば前のフレームの文字は動かない。実測） */
        var outlineTasks = [];
        var seenFrames = [];
        var linkStamp = new Date().getTime();
        var linkCounter = 0;
        var pathGuideCounter = 0;
        /* skip a whole thread that has a locked or hidden frame, so the thread is never half unlinked */
        var skippedLockedChain = false;
        var frameIndex, chainIndex;
        for (frameIndex = 0; frameIndex < selectedTextFrames.length; frameIndex++) {
            var selectedFrame = selectedTextFrames[frameIndex];
            if (workerContainsItem(seenFrames, selectedFrame)) { continue; }
            var pathGuide = null;
            try {
                var chain = workerLinkedFrames(selectedFrame);
                if (!workerIsAreaTextChain(chain)) {
                    /* 単独のフレーム。パス上文字はパスをガイドとして残し、そのガイドの名前を note に書く */
                    seenFrames.push(selectedFrame);
                    var pathGuideName = null;
                    if (selectedFrame.kind == TextType.PATHTEXT) {
                        pathGuideCounter++;
                        pathGuideName = "パス上文字のガイド " + linkStamp + "-" + pathGuideCounter;
                        pathGuide = workerCreatePathGuide(selectedFrame, pathGuideName);
                        if (!pathGuide) { pathGuideName = null; }
                    }
                    outlineTasks.push({ textFrame: selectedFrame, memoText: workerBuildFrameMemo(selectedFrame, handleJp, null, pathGuideName), pathGuide: pathGuide });
                    continue;
                }
                for (chainIndex = 0; chainIndex < chain.length; chainIndex++) { seenFrames.push(chain[chainIndex]); }
                if (!workerIsChainEditable(chain)) { skippedLockedChain = true; continue; }
                linkCounter++;
                var linkId = "T" + linkStamp + "-" + linkCounter;
                var chainTasks = [];
                var chainFormatCache = { value: null };
                for (chainIndex = 0; chainIndex < chain.length; chainIndex++) {
                    chainTasks.push({ textFrame: chain[chainIndex], memoText: workerBuildFrameMemo(chain[chainIndex], handleJp, { id: linkId, index: chainIndex + 1, count: chain.length, formatCache: chainFormatCache }) });
                }
                for (chainIndex = chainTasks.length - 1; chainIndex >= 0; chainIndex--) { outlineTasks.push(chainTasks[chainIndex]); }
            } catch (eMemo) {
                /* note を作れなかったフレームのガイドは残さない / Drop the guide when the note could not be built */
                if (pathGuide) { try { pathGuide.remove(); } catch (eGuide) {} }
                if (errorText == null) { errorText = String(eMemo); }
            }
        }
        /* createOutline() の戻り値（生成された GroupItem）へ直接 note を書く。選択に頼るとメモが付かないまま
           テキストだけ失われることがあるため */
        var outlineGroups = [];
        var taskIndex;
        for (taskIndex = 0; taskIndex < outlineTasks.length; taskIndex++) {
            try {
                var outlineGroup = outlineTasks[taskIndex].textFrame.createOutline();
                if (outlineGroup) {
                    outlineGroup.note = outlineTasks[taskIndex].memoText;
                    outlineGroups.push(outlineGroup);
                } else {
                    workerRemovePathGuide(outlineTasks[taskIndex].pathGuide);
                    if (errorText == null) { errorText = "createOutline failed"; }
                }
            } catch (eItem) {
                workerRemovePathGuide(outlineTasks[taskIndex].pathGuide);
                if (errorText == null) { errorText = String(eItem); }
            }
        }
        if (outlineGroups.length < 1) {
            if (errorText) { return "ERR:" + errorText; }
            return skippedLockedChain ? "LOCKEDTHREAD" : "NOSEL";
        }
        workerSetAttr(app.activeDocument, "selection", outlineGroups);
        return "OK:" + outlineGroups.length + ((errorText || skippedLockedChain) ? ":PARTIAL" : "");
    }

    /* --- 表示用：禁則の内部名を日本語ラベルへ / Kinsoku internal name to Japanese label (display only) --- */
    /* note には内部名（Soft/Hard/Soft_v2 等）を保存して復元はそれで行い、listbox 表示だけ日本語化する */
    function workerKinsokuToDisplay(value) {
        var kinsokuPresets = [
            { kinsokuName: "None",    labelText: "なし" },
            { kinsokuName: "なし",    labelText: "なし" },
            { kinsokuName: "Hard",    labelText: "強い禁則" },
            { kinsokuName: "Soft",    labelText: "弱い禁則" },
            { kinsokuName: "Soft_v2", labelText: "弱い禁則 v2" }
        ];
        var i;
        for (i = 0; i < kinsokuPresets.length; i++) {
            if (kinsokuPresets[i].kinsokuName === value) { return kinsokuPresets[i].labelText; }
        }
        return value;
    }

    /* --- 表示用：文字組みアキ量設定を日本語ラベルへ / Mojikumi set name to Japanese label (display only) --- */
    /* 新 note は日本語ラベルで保存されるので大半は素通し。旧 note の内部名（例: Gyomatsu Yakumono Zenkaku Hankaku）は
       (1) プリセット日本語ラベル一致 → (2) doc.mojikumiSet の位置で解決 → (3) 内部ローマ字名フォールバック の順で日本語化 */
    function workerMojikumiToDisplay(value) {
        if (value == null || value === "" || value === "なし" || value === "None") { return "なし"; }
        var preset = workerFindMojikumiPreset(value);
        if (preset) { return preset.labelText; }
        var byCollection = workerMojikumiLabelFromApplied(value);
        if (byCollection != null) { return byCollection; }
        if (workerFindMojikumiSetIndex(value) >= 7) { return value; }
        /* コレクションでも引けない環境向け：内部ローマ字名を前方一致（長い key を先に、zenkaku が zenkakuhankaku を食わないよう） */
        var romajiMap = [
            { key: "gyomatsuyakumonozenkakuhankaku", name: "行末約物全角/半角" },
            { key: "gyomatsuyakumonohankaku",        name: "行末約物半角" },
            { key: "gyomatsuyakumonozenkaku",        name: "行末約物全角" },
            { key: "yakumonohankaku",                name: "約物半角" },
            { key: "yakumonozenkaku",                name: "約物全角" },
            { key: "tsumegumi",                      name: "ツメ組み" },
            { key: "tsume",                          name: "ツメ組み" },
            { key: "betagumi",                       name: "ベタ組み" },
            { key: "beta",                           name: "ベタ組み" }
        ];
        var normalizedValue = workerNormalizeMojikumiName(value);
        var mapIndex;
        for (mapIndex = 0; mapIndex < romajiMap.length; mapIndex++) {
            if (normalizedValue.indexOf(romajiMap[mapIndex].key) === 0) { return romajiMap[mapIndex].name; }
        }
        return value;
    }

    /* --- note の本文（複数行になりうる「文字列」）を取り出す / Extract the multi-line body from a note --- */
    /* "文字列：\n" 〜 "\n\nフォント：" を丸ごと本文とし、残りフィールドの走査開始位置もあわせて返す */
    function workerExtractNoteBody(noteText) {
        var startMarker = "文字列：\n";
        var endMarker = "\n\nフォント：";
        var start = noteText.indexOf(startMarker);
        /* 本文自体が "フォント：" を含むことがあるので、最後の出現を本文の終端とする
           （本文より後ろのフィールドはすべて1行値なので、後方から探せば必ず本物に当たる） */
        var end = noteText.lastIndexOf(endMarker);
        if (start < 0 || end <= start) { return null; }
        return { bodyText: noteText.substring(start + startMarker.length, end), restIndex: end + 2 };
    }

    /* --- 一覧に出す項目名（表示順）/ Item labels to list, in display order --- */
    /* 表示順は workerNoteFields の order から組み立てる（別配列に持つとフィールド追加時の書き漏れで一覧から落ちるため）。
       handleJp が false（英語環境）のときは和文専用属性を一覧に出さない（旧 note に含まれていてもスキップ） */
    function workerDisplayLabels(handleJp) {
        var jp = (handleJp !== false);
        var fields = workerNoteFields();
        var ordered = [];
        var fieldIndex;
        for (fieldIndex = 0; fieldIndex < fields.length; fieldIndex++) {
            if (fields[fieldIndex].jpOnly && !jp) { continue; }
            if (fields[fieldIndex].noDisplay) { continue; }
            ordered[fields[fieldIndex].order] = fields[fieldIndex].label;
        }
        var labels = [];
        var orderIndex;
        for (orderIndex = 0; orderIndex < ordered.length; orderIndex++) {
            if (ordered[orderIndex] != null) { labels.push(ordered[orderIndex]); }
        }
        return labels;
    }

    /* --- 一覧表示用に値を整える（文字ツメ＝%表記、禁則・文字組み＝日本語ラベル）/ Tidy a value for display --- */
    function workerFormatDisplayValue(label, value) {
        /* 書式の範囲・段落ごとの行揃えは中身が長いので、件数だけ出す */
        if (label === "書式の範囲" || label === "段落ごとの行揃え") { return String(String(value).split("|").length); }
        if (label === "文字ツメ") {
            /* Tsume は 0.0〜1.0 で保存されているので %表記に直す */
            var tsumeNumber = parseFloat(value);
            return isNaN(tsumeNumber) ? value : (Math.round(tsumeNumber * 100) + "%");
        }
        if (label === "禁則") { return workerKinsokuToDisplay(value); }
        if (label === "文字組み") { return workerMojikumiToDisplay(value); }
        return value;
    }

    /* --- note を表示用にコンパクト整形 / Format the note for compact display --- */
    function workerFormatNoteForDisplay(noteText, handleJp) {
        var displayLabels = workerDisplayLabels(handleJp);
        var parsedBody = workerExtractNoteBody(noteText);
        /* 単一行フィールドは本文を除いた残りだけを走査（本文行の誤マッチ防止。解析側と同じ方針） */
        var noteLines = (parsedBody ? noteText.substring(parsedBody.restIndex) : noteText).split("\n");
        var displayLines = [];
        var labelIndex;
        for (labelIndex = 0; labelIndex < displayLabels.length; labelIndex++) {
            var currentLabel = displayLabels[labelIndex];
            /* 本文の改行は ↵ に置き換えて1行に畳む */
            if (currentLabel === "文字列" && parsedBody) {
                displayLines.push("文字列： " + parsedBody.bodyText.replace(/[\r\n]/g, "↵"));
                continue;
            }
            var scanIndex;
            for (scanIndex = 0; scanIndex < noteLines.length; scanIndex++) {
                if (noteLines[scanIndex].indexOf(currentLabel + "：") === 0 && scanIndex + 1 < noteLines.length) {
                    displayLines.push(currentLabel + "： " + workerFormatDisplayValue(currentLabel, noteLines[scanIndex + 1]));
                    break;
                }
            }
        }
        return displayLines.join("\n");
    }

    /* --- 選択状態を検査（テキスト有無・メモ有無・表示用note） / Inspect selection state --- */
    function workerInspectSelection(handleJp) {
        var currentSelection = workerGetSelection();
        if (typeof currentSelection === "string") { return currentSelection; }
        /* グループの中まで辿り、最初に見つかったこのスクリプトのメモを表示する / First outline note, searching inside groups */
        var outlineNoteHolders = workerCollectNested(currentSelection, workerHasOutlineNote, []);
        var noteHolder = (outlineNoteHolders.length > 0) ? outlineNoteHolders[0] : null;
        /* 見つからなければ、選択の一番上の階層で何かしらメモを持つ最初のもの（従来どおり） */
        if (!noteHolder) {
            var candidates = workerFilterByType(currentSelection, ["GroupItem", "PathItem", "TextFrame"]);
            var scanIndex;
            for (scanIndex = 0; scanIndex < candidates.length; scanIndex++) {
                if (candidates[scanIndex].note && candidates[scanIndex].note.length > 0) { noteHolder = candidates[scanIndex]; break; }
            }
        }
        if (!noteHolder) { return "NONOTE"; }
        var formattedNote = workerFormatNoteForDisplay(noteHolder.note, handleJp);
        if (!formattedNote || formattedNote.length < 1) { formattedNote = noteHolder.note; }
        /* NOTE:<表示用note> / NONOTE の形式で返す */
        return "NOTE:" + formattedNote;
    }

    /* --- 復元：メモ解析 / Restore: parse note --- */
    function workerExtractTextAttributes(noteText) {
        var fields = workerNoteFields();
        var attributes = { x: null, y: null, savedBounds: null };
        var fieldIndex;
        for (fieldIndex = 0; fieldIndex < fields.length; fieldIndex++) { attributes[fields[fieldIndex].key] = null; }
        /* 本文（文字列）は複数行になりうるので丸ごと本文にする（内部の改行・空行も保持） */
        var parsedBody = workerExtractNoteBody(noteText);
        var restText = noteText;
        if (parsedBody) {
            attributes.text = parsedBody.bodyText;
            restText = noteText.substring(parsedBody.restIndex);
        }
        /* フォント以降の単一行フィールドは、本文を除いた残りだけを走査（本文行の誤マッチ防止） */
        var noteLines = restText.split("\n");
        var lineIndex;
        for (lineIndex = 0; lineIndex < noteLines.length; lineIndex++) {
            var currentLine = noteLines[lineIndex];
            var nextLine = (lineIndex + 1 < noteLines.length) ? noteLines[lineIndex + 1] : null;
            for (fieldIndex = 0; nextLine != null && fieldIndex < fields.length; fieldIndex++) {
                var field = fields[fieldIndex];
                /* 本文は切り出し済み。旧形式（1行だけの文字列）のときだけここで拾う */
                if (field.type === "body" && attributes.text != null) { continue; }
                if (currentLine.indexOf(field.label + "：") !== 0) { continue; }
                if (field.type === "num") { attributes[field.key] = parseFloat(nextLine); }
                else if (field.type === "bool") { attributes[field.key] = (nextLine === "true"); }
                else { attributes[field.key] = nextLine; }
                break;
            }
            if (currentLine.match(/^座標：\s*X\s*=\s*([-]?\d+(\.\d+)?),\s*Y\s*=\s*([-]?\d+(\.\d+)?)/)) {
                attributes.x = parseFloat(RegExp.$1);
                attributes.y = parseFloat(RegExp.$3);
            }
            if (currentLine.match(/L\s*=\s*([-]?\d+(?:\.\d+)?),\s*T\s*=\s*([-]?\d+(?:\.\d+)?),\s*R\s*=\s*([-]?\d+(?:\.\d+)?),\s*B\s*=\s*([-]?\d+(?:\.\d+)?)/)) {
                attributes.savedBounds = [parseFloat(RegExp.$1), parseFloat(RegExp.$2), parseFloat(RegExp.$3), parseFloat(RegExp.$4)];
            }
        }
        return attributes;
    }

    /* --- 復元：位置合わせ（geometricBounds ベース） / Restore: align by geometricBounds --- */
    /* geometricBounds を確定させる app.redraw() は呼び出し側で全件まとめて1回だけ行う */
    function workerAlignTextFrameByBounds(target, textFrame) {
        try {
            var targetBounds;
            if (target && target.length === 4 && typeof target[0] === 'number') { targetBounds = target; }
            else if (target && target.geometricBounds) { targetBounds = target.geometricBounds; }
            else { return; }
            var frameBounds = textFrame.geometricBounds;
            var dx = targetBounds[0] - frameBounds[0];
            var dy = targetBounds[1] - frameBounds[1];
            textFrame.translate(dx, dy);
        } catch (e) {
            /* 位置合わせに失敗しても処理は止めない / keep going on failure */
        }
    }

    /* --- 復元：レイヤーをロック解除＋表示（編集可能な状態に） / Make a layer usable --- */
    function workerSetLayerUsable(layer) {
        try {
            layer.locked = false;
            layer.visible = true;
        } catch (e) {}
    }

    /* --- 名前でレイヤーを探す（無ければ null）/ Find a layer by name --- */
    function workerFindLayerByName(doc, layerName) {
        var findIndex;
        for (findIndex = 0; findIndex < doc.layers.length; findIndex++) {
            if (doc.layers[findIndex].name === layerName) { return doc.layers[findIndex]; }
        }
        return null;
    }

    /* --- 復元：退避（アウトライン）レイヤーを用意（既存 outlined_text があればロック解除して再利用）
           Restore: reuse the existing outlined_text layer (unlocked) if present, otherwise create a fresh stash layer --- */
    /* 新規作成したレイヤーは一時名 __outlined_text_stash__ のままにし、確定時に outlined_text へ改名する。
       この一時名が「今回作ったレイヤーかどうか」の目印を兼ねる（ドキュメントに目印オブジェクトを置かない） */
    function workerCreateOutlineStashLayer(doc) {
        if (!doc) { return null; }
        /* 既存の outlined_text レイヤーがあればロックを解除してそのまま退避先に使う（アウトラインを1枚に集約） */
        var stashLayer = workerFindLayerByName(doc, "outlined_text");
        if (!stashLayer) {
            stashLayer = doc.layers.add();
            stashLayer.name = "__outlined_text_stash__";
        }
        workerSetLayerUsable(stashLayer);
        return stashLayer;
    }

    /* --- 復元：restored_text レイヤーを用意 / Restore: get restored_text layer --- */
    /* 復元は常に同名 restored_text を再利用して集約するため、番号付きレイヤーの自動統合は行わない
       （ユーザーが手動で作った restored_text1 等を巻き込まない） */
    function workerCreateRestoredTextLayer(doc) {
        var targetLayer = workerFindLayerByName(doc, "restored_text");
        if (!targetLayer) {
            targetLayer = doc.layers.add();
            targetLayer.name = "restored_text";
        }
        workerSetLayerUsable(targetLayer);
        return targetLayer;
    }

    /* --- レイヤーが空か（オブジェクトもサブレイヤーも無い）。読めなければ空とみなさない / Whether a layer holds no items and no sublayers (false when unreadable) --- */
    function workerIsLayerEmpty(layer) {
        try {
            if (layer.pageItems.length > 0) { return false; }
            if (layer.layers && layer.layers.length > 0) { return false; }
            return true;
        } catch (e) {
            return false;
        }
    }

    /* --- レイヤーの中身を別のレイヤーへ移す。オブジェクトは重ね順を保って先頭へ、空でないサブレイヤーはそのまま入れ子で移し、
           空のサブレイヤーだけを消す。移せなかったものは元の場所に残す（消さない）
           Move a layer's contents into another layer: items to the top in their stacking order, non-empty sublayers as nested layers.
           Only empty sublayers are removed; anything that cannot be moved stays where it is (never deleted) --- */
    /* オブジェクトは前面から1つずつ移す（これまでと同じ順）。移せないものがあったらそこで止め、回数にも上限を設けて
       ループが終わらなくならないようにする。ロックされたオブジェクト・サブレイヤーは解除して移し、元に戻す */
    function workerMoveLayerContents(sourceLayer, targetLayer) {
        var moveCount;
        var itemCount = sourceLayer.pageItems.length;
        for (moveCount = 0; moveCount < itemCount && sourceLayer.pageItems.length > 0; moveCount++) {
            /* Stashed items are locked and cannot move: unlock, move, then lock again. Stop at the first item that cannot move */
            var movingItem = sourceLayer.pageItems[0];
            var wasLocked = false;
            var isMoved = false;
            try { wasLocked = movingItem.locked; movingItem.locked = false; } catch (eUnlock) {}
            try {
                movingItem.move(targetLayer, ElementPlacement.PLACEATBEGINNING);
                isMoved = true;
            } catch (eMove) {}
            if (wasLocked) { workerSetAttr(movingItem, "locked", true); }
            if (!isMoved) { break; }
        }
        var subLayerIndex;
        var subLayerCount = (sourceLayer.layers) ? sourceLayer.layers.length : 0;
        for (subLayerIndex = subLayerCount - 1; subLayerIndex >= 0; subLayerIndex--) {
            try {
                var subLayer = sourceLayer.layers[subLayerIndex];
                if (workerIsLayerEmpty(subLayer)) {
                    subLayer.remove();
                    continue;
                }
                /* A locked sublayer is unlocked for the move and locked again; on failure it stays in place */
                var wasLayerLocked = false;
                try { wasLayerLocked = subLayer.locked; subLayer.locked = false; } catch (eLayerUnlock) {}
                try { subLayer.move(targetLayer, ElementPlacement.PLACEATBEGINNING); } catch (eLayerMove) {}
                if (wasLayerLocked) { workerSetAttr(subLayer, "locked", true); }
            } catch (eSubLayer) {}
        }
    }

    /* --- 復元：既存 outlined_text（過去の archive/dup 含む）を退避レイヤーに統合して1枚にまとめる
           Merge existing outlined_text layers (incl. old archive/dup) into the target so only one remains --- */
    /* 中身（オブジェクトとサブレイヤー）を移しきって空になったレイヤーだけを消す。
       何か残ったレイヤーは消さない（ユーザーのアートワークを中身ごと消さない） */
    function workerMergeExistingOutlinedLayers(doc, targetLayer) {
        if (!doc || !targetLayer) { return; }
        /* two plain patterns: an optional alternation group has been misevaluated by ExtendScript */
        var mergeNamePattern = /^outlined_text$/;
        var mergeSuffixPattern = /^outlined_text_(archive|dup)\d+$/;
        var mergeIndex;
        for (mergeIndex = doc.layers.length - 1; mergeIndex >= 0; mergeIndex--) {
            var mergeLayer = doc.layers[mergeIndex];
            if (mergeLayer === targetLayer) { continue; }
            if (!mergeLayer.name || !(mergeNamePattern.test(mergeLayer.name) || mergeSuffixPattern.test(mergeLayer.name))) { continue; }
            workerSetLayerUsable(mergeLayer);
            try { workerMoveLayerContents(mergeLayer, targetLayer); } catch (e1) {}
            if (!workerIsLayerEmpty(mergeLayer)) { continue; }
            try { mergeLayer.remove(); } catch (e2) {}
        }
    }

    /* --- 復元：outlined_text の重複名を解消 / Restore: dedupe outlined_text names --- */
    function workerNormalizeOutlinedLayerNames(doc, keepLayer) {
        if (!doc || !keepLayer) { return; }
        var dupCounter = 1;
        var normalizeIndex;
        for (normalizeIndex = 0; normalizeIndex < doc.layers.length; normalizeIndex++) {
            var normalizeLayer = doc.layers[normalizeIndex];
            if (normalizeLayer !== keepLayer && normalizeLayer.name === "outlined_text") {
                workerSetLayerUsable(normalizeLayer);
                workerSetAttr(normalizeLayer, "name", "outlined_text_dup" + dupCounter);
                dupCounter++;
            }
        }
    }

    /* --- 復元：指定レイヤーを確実にアクティブ化 / Restore: force active layer --- */
    function workerSetActiveLayerStrict(doc, layer) {
        if (!doc || !layer) { return false; }
        try {
            doc.activeLayer = layer;
            if (doc.activeLayer === layer) { return true; }
            /* 参照が食い違う環境向けに、同一レイヤーをコレクションから引き直して再指定 */
            var reFindIndex;
            for (reFindIndex = 0; reFindIndex < doc.layers.length; reFindIndex++) {
                if (doc.layers[reFindIndex] === layer) { doc.activeLayer = doc.layers[reFindIndex]; break; }
            }
            return doc.activeLayer === layer;
        } catch (e) {
            return false;
        }
    }

    /* --- 最上位レイヤーと名前の控え / Snapshot of the top-level layers and their names --- */
    function workerSnapshotLayerNames(doc) {
        var snapshot = [];
        var snapIndex;
        for (snapIndex = 0; snapIndex < doc.layers.length; snapIndex++) {
            try { snapshot.push({ layer: doc.layers[snapIndex], name: doc.layers[snapIndex].name }); } catch (e) {}
        }
        return snapshot;
    }

    /* --- テンプレート化のアクションで outlined_text に改名された別のレイヤー（レイヤーパネルで選ばれていたもの）の名前を戻す。
           戻さないと _dupN に改名され、次の復元で中身が outlined_text へ移される
           Give back the names of other layers (targeted in the Layers panel) that the template action renamed to outlined_text.
           Otherwise they become _dupN and the next restore moves their contents into outlined_text --- */
    function workerRestoreRenamedLayers(snapshot, keepLayer) {
        var restoreIndex;
        for (restoreIndex = 0; restoreIndex < snapshot.length; restoreIndex++) {
            var entry = snapshot[restoreIndex];
            if (entry.layer === keepLayer || entry.name === "outlined_text") { continue; }
            try {
                if (entry.layer.name === "outlined_text") { entry.layer.name = entry.name; }
            } catch (e) {}
        }
    }

    /* --- 一時アクションの名前 / Names of the temporary action --- */
    /* セット名は固有名にする（"layer" のような一般名だとユーザーの同名アクションセットを消してしまう） */
    function workerActionNames() {
        return {
            setName: "DynamicActionOutlineRestore",
            actionName: "change-to-template-layer"
        };
    }

    /* --- 文字列を .aia の [ バイト長 16進 ] 形式へ（1行で書く定義用。16進化は workerToActionHex） / Encode a string as an .aia [ length hex ] token --- */
    function workerEncodeActionText(sourceText) {
        var hexText = workerToActionHex(sourceText);
        return "[ " + (hexText.length / 2) + " " + hexText + " ]";
    }

    /* --- 復元：テンプレートレイヤー属性をアクションで付与 / Restore: apply template-layer attribute via action --- */
    /* 読み込み → 実行 → 解放は workerRunTemporaryAction に任せる（.aia とアクションセットは必ず片付く）。
       失敗しても復元は続けるので、結果は見ない
       レイヤー名（titl）は決め打ちにせず対象レイヤーの実際の名前を注入する。決め打ちだと
       アクションがリネーム扱いになり、同名レイヤーが増える原因になるため */
    function workerApplyTemplateLayerAttribute(layerName) {
        /* 「レイヤーオプション」イベントのパラメーター（key は FourCC：muid/name/titl/tmpl/show/lock/prvw/prnt/dim./pcnt） */
        var actionParams = [
            { key: 1836411236, valueType: "integer",   value: "4" },
            { key: 1851878757, valueType: "ustring",   value: "[ 36 e383ace382a4e383a4e383bce38391e3838de383abe382aae38397e382b7e383a7e383b3 ]" },
            { key: 1953068140, valueType: "ustring",   value: workerEncodeActionText(layerName || "outlined_text") },
            { key: 1953329260, valueType: "boolean",   value: "1" },
            { key: 1936224119, valueType: "boolean",   value: "1" },
            { key: 1819239275, valueType: "boolean",   value: "1" },
            { key: 1886549623, valueType: "boolean",   value: "1" },
            { key: 1886547572, valueType: "boolean",   value: "0" },
            { key: 1684630830, valueType: "boolean",   value: "1" },
            { key: 1885564532, valueType: "unit real", value: "50.0", unit: "592474723" }
        ];
        var names = workerActionNames();
        /* アクション定義（.aia）は改行なしの1行。パラメーターだけ上表から組み立てる */
        var actionString = '/version 3/name ' + workerEncodeActionText(names.setName) + '/isOpen 1/actionCount 1/action-1 {' +
            ' /name ' + workerEncodeActionText(names.actionName) + ' /keyIndex 0 /colorIndex 0 /isOpen 1 /eventCount 1' +
            ' /event-1 { /useRulersIn1stQuadrant 0 /internalName (ai_plugin_Layer) /localizedName [ 9 e8a1a8e7a4ba203a20 ]' +
            ' /isOpen 1 /isOn 1 /hasDialog 1 /showDialog 0 /parameterCount ' + actionParams.length;
        var paramIndex;
        for (paramIndex = 0; paramIndex < actionParams.length; paramIndex++) {
            var actionParam = actionParams[paramIndex];
            actionString += ' /parameter-' + (paramIndex + 1) + ' { /key ' + actionParam.key +
                ' /showInPalette 4294967295 /type (' + actionParam.valueType + ') /value ' + actionParam.value +
                (actionParam.unit ? (' /unit ' + actionParam.unit) : '') + ' }';
        }
        actionString += ' }}';
        workerRunTemporaryAction(actionString, names.setName, names.actionName);
    }

    /* --- 復元：残っているテンプレートアクションを解放（パレットを閉じるとき） / Unload the template action on palette close --- */
    /* 通常は workerRunTemporaryAction の中で解放済み。異常終了時の保険として実行する */
    function workerUnloadTemplateAction() {
        workerUnloadTemporaryActionSet(workerActionNames().setName);
        return "OK";
    }

    /* --- 復元：テンプレートレイヤーを確定 / Restore: finalize template layer --- */
    /* 退避レイヤーの参照はアクションを挟んでも有効なので、同名レイヤーが増えた場合も
       「この参照以外の outlined_text をリネームする」だけで1枚に保てる（目印オブジェクトは不要） */
    function workerFinalizeTemplateLayer(outlinedTextLayer) {
        if (!outlinedTextLayer) { return; }
        var doc = app.activeDocument;
        workerSetLayerUsable(outlinedTextLayer);
        workerMergeExistingOutlinedLayers(doc, outlinedTextLayer);
        if (outlinedTextLayer.name !== "outlined_text") { outlinedTextLayer.name = "outlined_text"; }
        try { outlinedTextLayer.zOrder(ZOrderMethod.SENDTOBACK); } catch (eBack) {}
        workerNormalizeOutlinedLayerNames(doc, outlinedTextLayer);
        /* アクティブ化できたときだけテンプレート属性アクションを実行。
           アクティブ化に失敗しても、最背面とロックは必ず通す */
        try {
            if (workerSetActiveLayerStrict(doc, outlinedTextLayer)) {
                var namesBeforeAction = workerSnapshotLayerNames(doc);
                workerApplyTemplateLayerAttribute(outlinedTextLayer.name);
                workerRestoreRenamedLayers(namesBeforeAction, outlinedTextLayer);
                /* 念のためアクション後にもう一度リネームを通す（増えた同名レイヤーは次回の統合で吸収される） */
                workerNormalizeOutlinedLayerNames(doc, outlinedTextLayer);
            }
        } catch (eAct) {}
        try {
            outlinedTextLayer.zOrder(ZOrderMethod.SENDTOBACK);
            outlinedTextLayer.locked = true;
        } catch (eLock) {}
    }

    /* --- 塗り色を文字列へ（CMYK/RGB/Gray/Spot）/ Serialize a fill color to text --- */
    /* ドキュメントカラーに応じて fillColor 型が CMYK/RGB になるので型を見て保存する */
    function workerColorToText(color) {
        if (!color) { return ""; }
        var typeName = color.typename;
        if (typeName == "NoColor") { return "NONE"; }
        if (typeName == "CMYKColor") { return "CMYK " + workerRound(color.cyan) + " " + workerRound(color.magenta) + " " + workerRound(color.yellow) + " " + workerRound(color.black); }
        if (typeName == "RGBColor") { return "RGB " + Math.round(color.red) + " " + Math.round(color.green) + " " + Math.round(color.blue); }
        if (typeName == "GrayColor") { return "GRAY " + workerRound(color.gray); }
        /* 特色は「SPOT <スウォッチ名> <濃淡>%」。濃淡の無い旧形式は 100% として読む */
        if (typeName == "SpotColor") { return "SPOT " + color.spot.name + " " + workerRound(color.tint) + "%"; }
        /* グラデーション／パターン等は保存不可 → 空にして復元時は既定色のまま（不可視化を防ぐ） */
        return "";
    }

    /* --- 文字列から塗り色を再構築 / Rebuild a fill color from text --- */
    function workerColorFromText(colorText) {
        if (!colorText) { return null; }
        if (colorText === "NONE") { return new NoColor(); }
        var parts = colorText.split(" ");
        var kind = parts[0];
        if (kind === "CMYK" && parts.length >= 5) {
            var cmyk = new CMYKColor();
            cmyk.cyan = parseFloat(parts[1]);
            cmyk.magenta = parseFloat(parts[2]);
            cmyk.yellow = parseFloat(parts[3]);
            cmyk.black = parseFloat(parts[4]);
            return cmyk;
        }
        if (kind === "RGB" && parts.length >= 4) {
            var rgb = new RGBColor();
            rgb.red = parseFloat(parts[1]);
            rgb.green = parseFloat(parts[2]);
            rgb.blue = parseFloat(parts[3]);
            return rgb;
        }
        if (kind === "GRAY" && parts.length >= 2) {
            var gray = new GrayColor();
            gray.gray = parseFloat(parts[1]);
            return gray;
        }
        if (kind === "SPOT") {
            /* スウォッチ名で既存スポットを再利用（名前に空白があるので prefix 以降を丸ごと名前に）。
               末尾の「 <数値>%」は濃淡。無ければ旧形式なので 100% */
            var spotName = colorText.substring(5);
            var spotTint = 100;
            var tintMatch = spotName.match(/^(.+) (\d+(?:\.\d+)?)%$/);
            if (tintMatch) {
                spotName = tintMatch[1];
                spotTint = parseFloat(tintMatch[2]);
            }
            try {
                var spotColor = new SpotColor();
                spotColor.spot = app.activeDocument.spots.getByName(spotName);
                spotColor.tint = spotTint;
                return spotColor;
            } catch (e) {
                return null;
            }
        }
        return null;
    }

    /* --- 行揃え（保存用テキスト ↔ Justification）/ Justification table --- */
    function workerJustificationPairs() {
        return [
            { labelText: "中央揃え",               justification: Justification.CENTER },
            { labelText: "右揃え",                 justification: Justification.RIGHT },
            { labelText: "均等配置（最終行左）",   justification: Justification.FULLJUSTIFYLASTLINELEFT },
            { labelText: "均等配置（最終行中央）", justification: Justification.FULLJUSTIFYLASTLINECENTER },
            { labelText: "均等配置（最終行右）",   justification: Justification.FULLJUSTIFYLASTLINERIGHT },
            { labelText: "均等配置",               justification: Justification.FULLJUSTIFY }
        ];
    }

    /* --- 行揃えを保存用テキストへ / Serialize justification to text --- */
    function workerJustificationToText(justification) {
        var pairs = workerJustificationPairs();
        var i;
        for (i = 0; i < pairs.length; i++) {
            if (justification == pairs[i].justification) { return pairs[i].labelText; }
        }
        return "左揃え";
    }

    /* --- 復元：行揃えテキストを enum へ / Restore: resolve alignment label to Justification --- */
    /* 復元先は新規テキストフレームなので既定は LEFT。LEFT は代入が無視されることがあるが既定と一致するため実害なし */
    function workerResolveJustification(justificationText) {
        var pairs = workerJustificationPairs();
        var i;
        for (i = 0; i < pairs.length; i++) {
            if (justificationText === pairs[i].labelText) { return pairs[i].justification; }
        }
        return Justification.LEFT;
    }

    /* --- 禁則を保存用テキストへ / Serialize kinsoku to text --- */
    /* kinsoku はセット名の文字列（"Soft"／"Hard"／"Soft_v2" 等）。取得不能・なしは "なし" とする */
    function workerKinsokuToText(paragraphAttributes) {
        try {
            var value = paragraphAttributes.kinsoku;
            if (value == null) { return "なし"; }
            if (typeof value === "string") {
                if (value === "" || value === "None") { return "なし"; }
                return value;
            }
            if (value.name != null) { return value.name; }
            return "なし";
        } catch (e) {
            return "なし";
        }
    }

    /* --- 復元：禁則を適用 / Restore: apply kinsoku --- */
    /* 「なし」はスクリプトから代入できずエラーになるため、なし／空／不正値はスキップ（既定のまま） */
    function workerApplyKinsoku(textRange, kinsokuText) {
        if (kinsokuText == null || kinsokuText === "" || kinsokuText === "なし" || kinsokuText === "None") { return; }
        try {
            textRange.paragraphAttributes.kinsoku = kinsokuText;
        } catch (e) {
        }
    }

    /* --- 文字組み名の正規化（表記ゆれ吸収）/ Normalize a mojikumi name for tolerant compare --- */
    /* 内部名は環境で空白・区切り・大小が揺れる（例: "Gyomatsu Yakumono Zenkaku Hankaku"）ので畳んで比較 */
    function workerNormalizeMojikumiName(raw) {
        return String(raw).replace(/[\s　_\/／・]/g, "").toLowerCase();
    }

    /* --- 文字組みプリセット（doc.mojikumiSet の index ↔ 日本語ラベル）/ Mojikumi presets (index <-> label) --- */
    /* ApplyMojikumi.jsx と同一。組み込み7セットは doc.mojikumiSet[0..6] に固定対応（「なし」は index -1 で対象外） */
    function workerMojikumiPresets() {
        return [
            { mojikumiIndex: 0, labelText: "行末約物全角/半角" },
            { mojikumiIndex: 1, labelText: "約物半角" },
            { mojikumiIndex: 2, labelText: "行末約物半角" },
            { mojikumiIndex: 3, labelText: "行末約物全角" },
            { mojikumiIndex: 4, labelText: "約物全角" },
            { mojikumiIndex: 5, labelText: "ツメ組み" },
            { mojikumiIndex: 6, labelText: "ベタ組み" }
        ];
    }

    /* --- 表記ゆれを吸収して文字組みプリセットを引く（無ければ null）/ Find a mojikumi preset by tolerant name compare --- */
    function workerFindMojikumiPreset(name) {
        var normalizedName = workerNormalizeMojikumiName(name);
        var presets = workerMojikumiPresets();
        var presetIndex;
        for (presetIndex = 0; presetIndex < presets.length; presetIndex++) {
            if (workerNormalizeMojikumiName(presets[presetIndex].labelText) === normalizedName) { return presets[presetIndex]; }
        }
        return null;
    }

    /* --- doc.mojikumiSet から名前の一致する要素の位置を引く（無ければ -1）/ Find a mojikumi set index by name --- */
    /* 要素は文字列（組み込みは内部ID、index 7 以降のカスタムは表示名）で .name は無い。完全一致 → 正規化一致の順 */
    function workerFindMojikumiSetIndex(name) {
        if (name == null || name === "") { return -1; }
        var sets = null;
        try { sets = app.activeDocument.mojikumiSet; } catch (eSets) { sets = null; }
        if (sets == null) { return -1; }
        var target = String(name);
        var normalizedTarget = workerNormalizeMojikumiName(target);
        var setIndex;
        for (setIndex = 0; setIndex < sets.length; setIndex++) {
            if (String(sets[setIndex]) === target) { return setIndex; }
        }
        for (setIndex = 0; setIndex < sets.length; setIndex++) {
            if (workerNormalizeMojikumiName(String(sets[setIndex])) === normalizedTarget) { return setIndex; }
        }
        return -1;
    }

    /* --- 適用中の文字組み（オブジェクト or 内部名）を doc.mojikumiSet の位置で日本語ラベルへ / Resolve applied mojikumi to preset label --- */
    /* 同一オブジェクト参照 → 正規化した内部名の順で突き合わせ、見つかった index のラベルを返す。引けなければ null */
    function workerMojikumiLabelFromApplied(applied) {
        var presets = workerMojikumiPresets();
        var sets = null;
        try { sets = app.activeDocument.mojikumiSet; } catch (eSets) { sets = null; }
        if (sets == null) { return null; }
        var appliedName = null;
        try { appliedName = (typeof applied === "string") ? applied : applied.name; } catch (eName) { appliedName = null; }
        var normApplied = (appliedName != null) ? workerNormalizeMojikumiName(appliedName) : null;
        var i;
        for (i = 0; i < presets.length; i++) {
            var idx = presets[i].mojikumiIndex;
            if (idx < 0 || idx >= sets.length) { continue; }
            var matched = false;
            try { if (sets[idx] === applied) { matched = true; } } catch (eId) {}
            if (!matched && normApplied != null) {
                try { if (workerNormalizeMojikumiName(String(sets[idx])) === normApplied) { matched = true; } } catch (eNm) {}
            }
            if (matched) { return presets[i].labelText; }
        }
        return null;
    }

    /* --- 文字組みアキ量設定を保存用テキストへ / Serialize mojikumi to text --- */
    /* 可能なら日本語ラベル（doc.mojikumiSet の index で解決）で保存。引けない場合は内部名を素通し（後方互換） */
    function workerMojikumiToText(paragraphAttributes) {
        try {
            var value = paragraphAttributes.mojikumi;
            if (value == null) { return "なし"; }
            if (typeof value === "string") {
                if (value === "" || value === "None") { return "なし"; }
                if (value === "なし") { return "なし"; }
                var labelFromName = workerMojikumiLabelFromApplied(value);
                return (labelFromName != null) ? labelFromName : value;
            }
            var label = workerMojikumiLabelFromApplied(value);
            if (label != null) { return label; }
            if (value.name != null) { return value.name; }
            return "なし";
        } catch (e) {
            return "なし";
        }
    }

    /* --- 復元：文字組みアキ量設定を適用 / Restore: apply mojikumi --- */
    /* 「なし」は代入可。日本語ラベル → その index の doc.mojikumiSet を適用（ApplyMojikumi と同方式）。
       それ以外（カスタムセット名・旧 note の内部ID）は doc.mojikumiSet の文字列と突き合わせ、
       旧 note のローマ字名は表示用ラベル経由でプリセットへ。どれにも当たらなければ変更しない */
    function workerApplyMojikumi(textRange, mojikumiText) {
        if (mojikumiText == null || mojikumiText === "") { return; }
        try {
            if (mojikumiText === "なし" || mojikumiText === "None") {
                textRange.paragraphAttributes.mojikumi = "なし";
                return;
            }
            var sets = app.activeDocument.mojikumiSet;
            var preset = workerFindMojikumiPreset(mojikumiText);
            if (preset && preset.mojikumiIndex >= 0 && preset.mojikumiIndex < sets.length) {
                textRange.paragraphAttributes.mojikumi = sets[preset.mojikumiIndex];
                return;
            }
            var setIndex = workerFindMojikumiSetIndex(mojikumiText);
            if (setIndex >= 0) {
                textRange.paragraphAttributes.mojikumi = sets[setIndex];
                return;
            }
            var legacyPreset = workerFindMojikumiPreset(workerMojikumiToDisplay(mojikumiText));
            if (legacyPreset && legacyPreset.mojikumiIndex >= 0 && legacyPreset.mojikumiIndex < sets.length) {
                textRange.paragraphAttributes.mojikumi = sets[legacyPreset.mojikumiIndex];
            }
        } catch (e) {
        }
    }

    /* --- 復元：カーニング適用（AutoKerning.jsx の applyKerningToRanges と同一） / Apply kerning --- */
    /* proportionalMetrics は note の保存値を優先。未記録の旧 note だけ、メトリクス（AUTO）連動で決める */
    function workerApplyKerning(textRange, kerningMethod, proportionalMetrics) {
        var useProportionalMetrics = (proportionalMetrics != null) ? proportionalMetrics : (kerningMethod === AutoKernType.AUTO);
        try {
            textRange.characterAttributes.kerningMethod = kerningMethod;
            textRange.characterAttributes.proportionalMetrics = useProportionalMetrics;
        } catch (e) {
            /* 適用できない範囲はスキップ / skip ranges that can't take these */
        }
    }

    /* --- 復元：文字属性を適用 / Restore: apply character attributes --- */
    /* 各属性は workerSetAttr 経由で個別に適用（1つ失敗しても他の復元を止めない）。null は未記録の旧 note なので触らない */
    function workerApplyCharacterAttributes(textFrame, attributes, restoreReport, jp) {
        var wholeRange = workerWholeTextRange(textFrame);
        var attrs = wholeRange.characterAttributes;
        /* フォントだけ個別に。見つからなければ既定フォントのまま、他属性の適用は続行する */
        if (attributes.font != null) { workerApplyFontByName(attrs, attributes.font, restoreReport); }
        workerSetAttr(attrs, "size", attributes.fontSize);
        /* 自動行送り ON のときは行送りを明示せず自動計算に任せる（旧 note は autoLeading 未記録なので false 扱い） */
        if (attributes.autoLeading === true) {
            workerSetAttr(attrs, "autoLeading", true);
        } else {
            workerSetAttr(attrs, "autoLeading", false);
            workerSetAttr(attrs, "leading", attributes.leading);
        }
        workerSetAttr(attrs, "tracking", attributes.tracking);
        /* 水平比率・垂直比率（長体／平体） */
        workerSetAttr(attrs, "horizontalScale", attributes.horizontalScale);
        workerSetAttr(attrs, "verticalScale", attributes.verticalScale);
        /* 文字ツメ・組み方向は和文専用。英語環境（jp=false）はスキップ（旧 note に含まれていても適用しない） */
        if (jp) { workerSetAttr(attrs, "Tsume", attributes.tsume); }
        /* 同じ向きなら代入しない（代入するとフレームが作り直され、textFrame の参照が無効になる。
           workerCreateRestoredTextFrame で作るときに向きを渡しているので、通常は代入しない） */
        if (jp && attributes.orientation != null) {
            var savedOrientation = (attributes.orientation === "縦組み") ? TextOrientation.VERTICAL : TextOrientation.HORIZONTAL;
            if (textFrame.orientation != savedOrientation) { workerSetAttr(textFrame, "orientation", savedOrientation); }
        }
        if (attributes.kerningText != null) {
            /* カーニング方式を復元。proportionalMetrics も note の保存値をそのまま渡す */
            workerApplyKerning(wholeRange, workerResolveKernType(attributes.kerningText), attributes.proportionalMetrics);
        } else {
            /* 旧 note（カーニング未記録）は保存済みの proportionalMetrics を復元 */
            workerSetAttr(attrs, "proportionalMetrics", attributes.proportionalMetrics);
        }
        if (attributes.colorText != null) {
            workerSetAttr(attrs, "fillColor", workerColorFromText(attributes.colorText));
        }
    }

    /* --- 復元：書式を入れる（先頭の文字の書式を全体に → 書式の範囲 → 段落ごとの行揃え）/ Restore: apply all formatting --- */
    function workerApplyTextFormatting(textFrame, attributes, restoreReport, jp) {
        workerApplyCharacterAttributes(textFrame, attributes, restoreReport, jp);
        workerApplyParagraphAttributes(textFrame, attributes, jp);
        var wholeRange = workerWholeTextRange(textFrame);
        workerApplyFormatRuns(wholeRange, attributes.formatRuns, restoreReport, jp);
        workerApplyParagraphAlignments(wholeRange, attributes.paragraphAlign);
    }

    /* --- 名前でフォントを当てる。見つからない・仮エントリなら名前を控える / Apply a font by name, recording missing ones --- */
    /* 環境に無いフォントも app.textFonts に仮エントリとして並び getByName が通るので、それも「見つからない」として名前を控える
       （仮エントリは当てておく。フォント名が残るので［フォントの検索と置換］で差し替えられる） */
    function workerApplyFontByName(characterAttrs, fontName, restoreReport) {
        var restoredFont = null;
        try { restoredFont = app.textFonts.getByName(fontName); } catch (eFont) { restoredFont = null; }
        if (restoredFont) { workerSetAttr(characterAttrs, "textFont", restoredFont); }
        if (!restoredFont || workerIsPlaceholderFont(restoredFont)) { workerNoteMissingFont(restoreReport, fontName); }
    }

    /* --- 復元：書式の範囲を入れる / Restore: apply the format runs --- */
    /* 範囲は characters[開始] の length を伸ばして作る（characterOffset への代入は壊れる。実測）。前から順に入れるので、
       改行の直前の文字に入れたサイズが改行へ伝わっても、改行の範囲があとで正しい値に戻る */
    function workerApplyFormatRuns(wholeRange, runsText, restoreReport, jp) {
        if (!runsText) { return; }
        var characters = wholeRange.characters;
        var charCount = characters.length;
        var runTexts = String(runsText).split("|");
        var runIndex, pairIndex;
        for (runIndex = 0; runIndex < runTexts.length; runIndex++) {
            var runMatch = runTexts[runIndex].match(/^(\d+)\+(\d+) (.*)$/);
            if (!runMatch) { continue; }
            var runStart = parseInt(runMatch[1], 10);
            var runLength = parseInt(runMatch[2], 10);
            if (runStart >= charCount || runLength < 1) { continue; }
            var values = {};
            var pairs = runMatch[3].split(";");
            for (pairIndex = 0; pairIndex < pairs.length; pairIndex++) {
                var equalIndex = pairs[pairIndex].indexOf("=");
                if (equalIndex > 0) { values[pairs[pairIndex].substring(0, equalIndex)] = decodeURIComponent(pairs[pairIndex].substring(equalIndex + 1)); }
            }
            try {
                var runRange = characters[runStart];
                runRange.length = Math.min(runLength, charCount - runStart);
                var runAttrs = runRange.characterAttributes;
                if (values.font) { workerApplyFontByName(runAttrs, values.font, restoreReport); }
                if (values.size) { workerSetAttr(runAttrs, "size", parseFloat(values.size)); }
                if (values.auto === "true") { workerSetAttr(runAttrs, "autoLeading", true); }
                if (values.auto === "false") { workerSetAttr(runAttrs, "autoLeading", false); }
                if (values.leading) {
                    workerSetAttr(runAttrs, "autoLeading", false);
                    workerSetAttr(runAttrs, "leading", parseFloat(values.leading));
                }
                if (values.track) { workerSetAttr(runAttrs, "tracking", parseFloat(values.track)); }
                if (values.h) { workerSetAttr(runAttrs, "horizontalScale", parseFloat(values.h)); }
                if (values.v) { workerSetAttr(runAttrs, "verticalScale", parseFloat(values.v)); }
                if (values.color != null) { workerSetAttr(runAttrs, "fillColor", workerColorFromText(values.color)); }
                if (values.shift) { workerSetAttr(runAttrs, "baselineShift", parseFloat(values.shift)); }
                if (jp && values.tsume) { workerSetAttr(runAttrs, "Tsume", parseFloat(values.tsume)); }
            } catch (eRun) {
                /* 1つの範囲で失敗しても残りは続ける / keep going */
            }
        }
    }

    /* --- 復元：段落ごとの行揃えを入れる / Restore: apply per-paragraph alignment --- */
    function workerApplyParagraphAlignments(wholeRange, alignText) {
        if (!alignText) { return; }
        var paragraphs = wholeRange.paragraphs;
        var alignTexts = String(alignText).split("|");
        var alignIndex;
        for (alignIndex = 0; alignIndex < alignTexts.length; alignIndex++) {
            var equalIndex = alignTexts[alignIndex].indexOf("=");
            if (equalIndex < 1) { continue; }
            var paragraphIndex = parseInt(alignTexts[alignIndex].substring(0, equalIndex), 10);
            if (isNaN(paragraphIndex) || paragraphIndex >= paragraphs.length) { continue; }
            try {
                paragraphs[paragraphIndex].paragraphAttributes.justification = workerResolveJustification(alignTexts[alignIndex].substring(equalIndex + 1));
            } catch (eAlign) {}
        }
    }

    /* --- 環境に無いフォントの仮エントリか（style が空で、family に PostScript 名がそのまま入る。実測）/ Placeholder entry for a missing font --- */
    function workerIsPlaceholderFont(textFont) {
        try { return textFont.style === "" && textFont.family === textFont.name; } catch (e) { return false; }
    }

    /* --- 見つからなかったフォント名を重複なしで控える / Record a missing font name once --- */
    function workerNoteMissingFont(restoreReport, fontName) {
        if (!restoreReport) { return; }
        if (!restoreReport.missingFonts) { restoreReport.missingFonts = []; }
        var i;
        for (i = 0; i < restoreReport.missingFonts.length; i++) {
            if (restoreReport.missingFonts[i] === fontName) { return; }
        }
        restoreReport.missingFonts.push(fontName);
    }

    /* --- 復元：段落属性を適用 / Restore: apply paragraph attributes --- */
    function workerApplyParagraphAttributes(textFrame, attributes, jp) {
        var wholeRange = workerWholeTextRange(textFrame);
        /* 行揃え。新規フレームの既定は LEFT なので左揃えは実質そのまま */
        if (attributes.justificationText != null) {
            workerSetAttr(wholeRange.paragraphAttributes, "justification", workerResolveJustification(attributes.justificationText));
        }
        /* 禁則・文字組みアキ量設定は和文専用。英語環境はスキップ（未記録・不正値は各 apply 側で無視される） */
        if (!jp) { return; }
        workerApplyKinsoku(wholeRange, attributes.kinsokuText);
        workerApplyMojikumi(wholeRange, attributes.mojikumiText);
    }

    /* --- 属性を入れる範囲：連結したフレームならストーリー全体、それ以外はフレームの文字 / Range to format --- */
    /* フレームの textRange はそのフレームに入っている分だけなので、連結したときはストーリーから取る（実測） */
    function workerWholeTextRange(textFrame) {
        try {
            if (textFrame.story.textFrames.length > 1) { return textFrame.story.textRange; }
        } catch (e) {}
        return textFrame.textRange;
    }

    /* --- 復元：名前でパス上文字のガイドを探す（無ければ null）/ Find the guide of type on a path by name --- */
    function workerFindPathGuide(guideName) {
        try {
            var guidePath = app.activeDocument.pathItems.getByName(guideName);
            /* ロック中のガイドは書き換えられないので使わない（ポイント文字で復元する）/ Skip locked guides */
            if (!guidePath.guides || guidePath.locked || guidePath.layer.locked) { return null; }
            return guidePath;
        } catch (e) {
            return null;
        }
    }

    /* --- 復元：ガイドをパスに戻してパス上文字を作る / Turn the guide back into a path and put type on it --- */
    /* 作れなかったときはガイドに戻して例外を投げ直す（次の復元でもう一度使えるように）。
       復元先のレイヤーに作れなければ、ガイドのあるレイヤーに作る */
    function workerCreatePathTextOnGuide(pathGuide, attributes, targetLayer, frameOrientation) {
        pathGuide.guides = false;
        pathGuide.name = "";
        var hasTValues = (typeof attributes.pathStart === "number" && !isNaN(attributes.pathStart) && typeof attributes.pathEnd === "number" && !isNaN(attributes.pathEnd));
        try {
            return hasTValues ? targetLayer.textFrames.pathText(pathGuide, attributes.pathStart, attributes.pathEnd, frameOrientation) : targetLayer.textFrames.pathText(pathGuide, undefined, undefined, frameOrientation);
        } catch (eTarget) {
            try {
                return hasTValues ? pathGuide.layer.textFrames.pathText(pathGuide, attributes.pathStart, attributes.pathEnd, frameOrientation) : pathGuide.layer.textFrames.pathText(pathGuide, undefined, undefined, frameOrientation);
            } catch (eGuideLayer) {
                try {
                    pathGuide.name = attributes.pathGuideId;
                    pathGuide.guides = true;
                } catch (eBack) {}
                throw eGuideLayer;
            }
        }
    }

    /* --- 復元：テキストフレーム再生成 / Restore: recreate the text frame --- */
    /* 種類が「パス上文字」でガイドが残っていれば、ガイドをパスに戻してパス上文字を作る（位置合わせはしない）。
       「エリア内文字」で幅・高さがあれば、同じ大きさの長方形からエリア内文字を作る。
       それ以外（ポイント文字・ガイドの無いパス上文字・種類のない旧 note）はポイント文字で作る。
       組み方向はどちらも作るときに渡す。あとから orientation を変えるとフレームが作り直され、控えた参照が無効になるため */
    /* frameOnly が true のときは枠だけ作る（連結したエリア内文字は、連結してから先頭に文字と属性を入れるため） */
    function workerCreateRestoredTextFrame(sourceItem, attributes, restoredLayer, restoreReport, handleJp, frameOnly) {
        var jp = (handleJp !== false);
        var targetLayer = restoredLayer || sourceItem.layer;
        var frameOrientation = (jp && attributes.orientation === "縦組み") ? TextOrientation.VERTICAL : TextOrientation.HORIZONTAL;
        var textFrame;
        var pathGuide = (attributes.kindText === "パス上文字" && attributes.pathGuideId) ? workerFindPathGuide(attributes.pathGuideId) : null;
        if (pathGuide) {
            textFrame = workerCreatePathTextOnGuide(pathGuide, attributes, targetLayer, frameOrientation);
            textFrame.contents = attributes.text;
            /* 文字を入れたあとに開始・終了位置を入れ直す（入れる前の値は文字数で変わることがあるため）/ Reapply the start/end after the text is in */
            if (typeof attributes.pathStart === "number" && !isNaN(attributes.pathStart)) { workerSetAttr(textFrame, "startTValue", attributes.pathStart); }
            if (typeof attributes.pathEnd === "number" && !isNaN(attributes.pathEnd)) { workerSetAttr(textFrame, "endTValue", attributes.pathEnd); }
            attributes.restoredOnPath = true;
        } else if (attributes.kindText === "エリア内文字" && attributes.width > 0 && attributes.height > 0) {
            var areaLeft = attributes.savedBounds ? attributes.savedBounds[0] : sourceItem.left;
            var areaTop = attributes.savedBounds ? attributes.savedBounds[1] : sourceItem.top;
            var areaPath = targetLayer.pathItems.rectangle(areaTop, areaLeft, attributes.width, attributes.height);
            /* 新規パスの既定の塗り・線が枠に残らないように消してから変換する / Clear the default fill/stroke before converting */
            areaPath.filled = false;
            areaPath.stroked = false;
            try {
                textFrame = targetLayer.textFrames.areaText(areaPath, frameOrientation);
            } catch (eArea) {
                /* 変換できなかった長方形（塗り・線なしで見えない）を残さない / Do not leave the invisible rectangle behind */
                try { areaPath.remove(); } catch (eRemove) {}
                throw eArea;
            }
            if (frameOnly) { return textFrame; }
            textFrame.contents = attributes.text;
        } else {
            textFrame = targetLayer.textFrames.pointText([0, 0], frameOrientation);
            textFrame.contents = attributes.text;
            /* この位置は直後の workerAlignTextFrameByBounds で上書きされる。位置合わせが例外で抜けたときの
               フォールバックであり、旧 note の "座標：X =, Y =" もここでしか使われない */
            textFrame.position = [
                (attributes.x !== null) ? attributes.x : sourceItem.left,
                (attributes.y !== null) ? attributes.y : sourceItem.top
            ];
        }
        workerApplyTextFormatting(textFrame, attributes, restoreReport, jp);
        return textFrame;
    }

    /* --- 復元：メモを読んでテキストフレームを作る（位置合わせ・元アウトラインの片付けは workerFinishRestore）
           Restore, step 1: create the text frame from a parsed note --- */
    /* 戻り値は { sourceItem, textFrame, alignTarget } */
    function workerPrepareRestore(parsedItem, restoredTextLayer, restoreReport, handleJp) {
        var textFrame = workerCreateRestoredTextFrame(parsedItem.sourceItem, parsedItem.attributes, restoredTextLayer, restoreReport, handleJp);
        workerNoteRestoreLayer(restoreReport, textFrame);
        return workerPendingRestore(parsedItem, textFrame);
    }

    /* --- 復元：連結したエリア内文字を作り直す / Restore a thread of area type --- */
    /* parsedItems は同じ連結ID のもの（連結の順に並べ済み）。枠を全部作って順に連結し、先頭に文字列を入れて
       ストーリー全体に属性を入れる。選ばれていないフレームがあれば、あるものだけで連結する。戻り値は pending の配列 */
    function workerPrepareLinkedRestore(parsedItems, restoredTextLayer, restoreReport, handleJp) {
        var jp = (handleJp !== false);
        var textFrames = [];
        var pendingRestores = [];
        var itemIndex;
        /* on failure remove the frames made so far, then rethrow; the source outlines stay as they are */
        try {
            for (itemIndex = 0; itemIndex < parsedItems.length; itemIndex++) {
                var linkedFrame = workerCreateRestoredTextFrame(parsedItems[itemIndex].sourceItem, parsedItems[itemIndex].attributes, restoredTextLayer, restoreReport, handleJp, true);
                textFrames.push(linkedFrame);
                pendingRestores.push(workerPendingRestore(parsedItems[itemIndex], linkedFrame));
            }
            for (itemIndex = 0; itemIndex + 1 < textFrames.length; itemIndex++) {
                textFrames[itemIndex].nextFrame = textFrames[itemIndex + 1];
            }
            var firstAttributes = parsedItems[0].attributes;
            textFrames[0].contents = firstAttributes.text;
            workerApplyTextFormatting(textFrames[0], firstAttributes, restoreReport, jp);
        } catch (eLinked) {
            for (itemIndex = textFrames.length - 1; itemIndex >= 0; itemIndex--) {
                try { textFrames[itemIndex].remove(); } catch (eRemoveFrame) {}
            }
            throw eLinked;
        }
        workerNoteRestoreLayer(restoreReport, textFrames[0]);
        return pendingRestores;
    }

    /* --- 復元後にアクティブへ戻すレイヤーを控える。別レイヤー OFF のときは復元先が sourceItem.layer になるので実測する --- */
    function workerNoteRestoreLayer(restoreReport, textFrame) {
        if (restoreReport && !restoreReport.targetLayer) { try { restoreReport.targetLayer = textFrame.layer; } catch (eLayer) {} }
    }

    /* --- 位置合わせと片付けを待つ1件 / One pending restore (savedBounds が無い旧 note は元アウトラインの位置に合わせる) --- */
    /* パス上文字をガイドの上に戻したものは、パスの位置がそのまま正しいので位置合わせしない（alignTarget は null） */
    function workerPendingRestore(parsedItem, textFrame) {
        var alignTarget = parsedItem.attributes.restoredOnPath ? null : (parsedItem.attributes.savedBounds || parsedItem.sourceItem);
        return { sourceItem: parsedItem.sourceItem, textFrame: textFrame, alignTarget: alignTarget };
    }

    /* --- メモを読んで、連結していないものと連結ID ごとのまとまりに分ける / Parse notes and group threads by link ID --- */
    /* 戻り値は { singles: [parsed], threads: [[parsed, …]] }。parsed は { sourceItem, attributes, linkIndex }。
       連結の中は「何番目」の昇順に並べる（比較関数つき sort は使わず挿入で並べる） */
    function workerParseRestorables(restorableItems) {
        var singles = [];
        var threads = [];
        var threadIds = [];
        var itemIndex;
        for (itemIndex = 0; itemIndex < restorableItems.length; itemIndex++) {
            var attributes = workerExtractTextAttributes(restorableItems[itemIndex].note);
            if (!attributes || attributes.text == null) { continue; }
            var parsed = { sourceItem: restorableItems[itemIndex], attributes: attributes, linkIndex: parseInt(String(attributes.linkText), 10) };
            if (attributes.linkId == null || attributes.kindText !== "エリア内文字" || isNaN(parsed.linkIndex)) {
                singles.push(parsed);
                continue;
            }
            var threadPos = -1;
            var idIndex;
            for (idIndex = 0; idIndex < threadIds.length; idIndex++) {
                if (threadIds[idIndex] === attributes.linkId) { threadPos = idIndex; break; }
            }
            if (threadPos < 0) {
                threadIds.push(attributes.linkId);
                threads.push([]);
                threadPos = threads.length - 1;
            }
            var thread = threads[threadPos];
            var insertAt = thread.length;
            while (insertAt > 0 && thread[insertAt - 1].linkIndex > parsed.linkIndex) { insertAt--; }
            thread.splice(insertAt, 0, parsed);
        }
        return { singles: singles, threads: threads };
    }

    /* --- 中身が空になったグループを上へ順に消す / Remove groups left empty, walking upward --- */
    function workerRemoveEmptyGroups(groupItem) {
        var currentGroup = groupItem;
        while (currentGroup && currentGroup.typename === "GroupItem" && currentGroup.pageItems.length < 1) {
            var parentItem = currentGroup.parent;
            currentGroup.remove();
            currentGroup = parentItem;
        }
    }

    /* --- 復元：位置を合わせ、元のアウトラインを退避または削除する / Restore, step 2: align, then stash or delete the outline --- */
    /* 位置合わせは元アウトラインを動かす前に行う（alignTarget が sourceItem のことがあるため） */
    function workerFinishRestore(pendingRestore, outlinedTextLayer, stashOutline) {
        var sourceItem = pendingRestore.sourceItem;
        workerAlignTextFrameByBounds(pendingRestore.alignTarget, pendingRestore.textFrame);
        /* グループの中から取り出したあと空になったグループを残さない / Do not leave emptied groups behind */
        var sourceParent = null;
        try { sourceParent = sourceItem.parent; } catch (eParent) {}
        if (stashOutline === false) {
            /* 「アウトラインデータを残す」OFF：元アウトラインは退避せず削除 */
            try { sourceItem.remove(); } catch (eDel) {}
        } else {
            /* 先に退避してから淡く＋ロック（ロック解除状態で移動する方が確実）。
               ラップ用のグループは作らずレイヤー直下へ置く（1件ごとに空グループが1階層増えるのを避ける） */
            try { sourceItem.moveToBeginning(outlinedTextLayer); } catch (eMove) {}
            /* 種別を問わず淡く＋ロック。失敗しても復元処理は止めない */
            try {
                sourceItem.opacity = 30;
                sourceItem.locked = true;
            } catch (eDim) {}
        }
        try { workerRemoveEmptyGroups(sourceParent); } catch (eEmpty) {}
    }

    /* --- 復元：1件も復元できなかったときに作成したレイヤーを片付ける / Drop the layers created for a failed restore --- */
    /* 退避レイヤーは既存の outlined_text を再利用していることがあるので、今回新規作成したもの
       （一時名のまま）で、空のものだけを削除する。再利用した場合は過去のアウトラインごと消さずロックだけ戻す */
    function workerDiscardUnusedLayers(outlinedTextLayer, restoredTextLayer) {
        try {
            if (outlinedTextLayer) {
                if (outlinedTextLayer.name === "__outlined_text_stash__" && workerIsLayerEmpty(outlinedTextLayer)) { outlinedTextLayer.remove(); }
                else { workerSetAttr(outlinedTextLayer, "locked", true); }
            }
        } catch (eStash) {}
        try {
            if (restoredTextLayer && restoredTextLayer.pageItems.length < 1 && (!restoredTextLayer.layers || restoredTextLayer.layers.length < 1)) { restoredTextLayer.remove(); }
        } catch (eRestored) {}
    }

    /* --- 復元：エントリ / Restore: entry --- */
    function workerRestoreText(keepOutline, separateLayer, handleJp) {
        var currentSelection = workerGetSelection();
        if (typeof currentSelection === "string") { return currentSelection; }
        /* グループの中まで辿り、このスクリプトのメモを持つものを集める / Collect outline-note holders, including inside groups */
        var restorableItems = workerCollectNested(currentSelection, workerHasOutlineNote, []);
        if (restorableItems.length < 1) {
            return (workerFilterByType(currentSelection, ["GroupItem", "PathItem", "CompoundPathItem"]).length < 1) ? "NOTGT" : "NONOTE";
        }
        var doc = app.activeDocument;
        /* 既定はアウトラインを残す。false のときだけ退避レイヤーを作らず元アウトラインを削除 */
        var stashOutline = (keepOutline !== false);
        var outlinedTextLayer = stashOutline ? workerCreateOutlineStashLayer(doc) : null;
        /* 既定は復元テキストを別レイヤー（restored_text）へ。false のときは元アウトラインと同じレイヤーへ置く（null で sourceItem.layer にフォールバック） */
        var restoredTextLayer = (separateLayer !== false) ? workerCreateRestoredTextLayer(doc) : null;
        var restoreReport = { restored: 0, missingFonts: [], targetLayer: null };
        /* 1件ずつ try で囲み、途中で失敗しても残りの復元を続ける。
           先に全件のテキストを作り、再描画を1回だけ挟んでから位置合わせと元アウトラインの片付けを行う（件数分の redraw を避ける） */
        var runError = null;
        var pendingRestores = [];
        var parsedRestorables = workerParseRestorables(restorableItems);
        var restoreIndex;
        for (restoreIndex = 0; restoreIndex < parsedRestorables.singles.length; restoreIndex++) {
            try {
                pendingRestores.push(workerPrepareRestore(parsedRestorables.singles[restoreIndex], restoredTextLayer, restoreReport, handleJp));
            } catch (ePrepare) {
                if (runError == null) { runError = String(ePrepare); }
            }
        }
        /* 連結したエリア内文字は連結ID ごとにまとめて作り直す / Rebuild each thread together */
        for (restoreIndex = 0; restoreIndex < parsedRestorables.threads.length; restoreIndex++) {
            try {
                pendingRestores = pendingRestores.concat(workerPrepareLinkedRestore(parsedRestorables.threads[restoreIndex], restoredTextLayer, restoreReport, handleJp));
            } catch (eThread) {
                if (runError == null) { runError = String(eThread); }
            }
        }
        if (pendingRestores.length > 0) { app.redraw(); }
        for (restoreIndex = 0; restoreIndex < pendingRestores.length; restoreIndex++) {
            try {
                workerFinishRestore(pendingRestores[restoreIndex], outlinedTextLayer, stashOutline);
                restoreReport.restored++;
            } catch (eFinish) {
                if (runError == null) { runError = String(eFinish); }
            }
        }
        if (restoreReport.restored < 1) {
            workerDiscardUnusedLayers(outlinedTextLayer, restoredTextLayer);
            return runError ? ("ERR:" + runError) : "NONOTE";
        }
        /* 一部でも成功していれば、その分を確定（途中エラーでも退避レイヤーを宙ぶらりんにしない） */
        if (stashOutline && outlinedTextLayer) { workerFinalizeTemplateLayer(outlinedTextLayer); }
        /* workerFinalizeTemplateLayer は outlined_text をアクティブにしたうえでロックするので、必ず復元先へ戻す。
           別レイヤー OFF のときは restoredTextLayer が null なので、実際に復元したレイヤーを使う */
        workerSetAttr(doc, "activeLayer", restoredTextLayer || restoreReport.targetLayer);
        /* 最後にもう一度だけ再描画する。途中の redraw は位置合わせ用で、その後の元アウトラインの削除・退避が画面に反映されないまま残るため */
        app.redraw();
        /* 見つからなかったフォント名は末尾の "|FONTS=" のあとに、改行区切りを URI エンコードして付ける */
        var missingFontsText = (restoreReport.missingFonts.length > 0) ? ("|FONTS=" + encodeURIComponent(restoreReport.missingFonts.join("\n"))) : "";
        return "OK:" + restoreReport.restored + (runError ? ":PARTIAL" : "") + missingFontsText;
    }

    // ワーカー関数はすべてここに登録（追加漏れ防止）
    var WORKER_FUNCS = [
        workerRound,
        workerSetAttr,
        workerToggleAttributesPanel,
        workerSetLayerUsable,
        workerFindLayerByName,
        workerActionNames,
        workerEncodeActionText,
        workerNoteFields,
        workerBuildMemoText,
        workerKerningPairs,
        workerKerningToText,
        workerResolveKernType,
        workerKindToText,
        workerBuildFrameMemo,
        workerFormatRunKeys,
        workerReadCharFormat,
        workerEscapeRunValue,
        workerReadFormatSummary,
        workerRemovePathGuide,
        workerCreatePathGuide,
        workerIsAreaTextChain,
        workerIsChainEditable,
        workerLinkedFrames,
        workerGetSelection,
        workerFilterByType,
        workerIsLockedOrHidden,
        workerIsTextFrame,
        workerIsTextMask,
        workerHasOutlineNote,
        workerContainsItem,
        workerCollectNested,
        workerRunOutline,
        workerKinsokuToDisplay,
        workerMojikumiToDisplay,
        workerExtractNoteBody,
        workerDisplayLabels,
        workerFormatDisplayValue,
        workerFormatNoteForDisplay,
        workerInspectSelection,
        workerExtractTextAttributes,
        workerAlignTextFrameByBounds,
        workerCreateOutlineStashLayer,
        workerCreateRestoredTextLayer,
        workerIsLayerEmpty,
        workerMoveLayerContents,
        workerMergeExistingOutlinedLayers,
        workerNormalizeOutlinedLayerNames,
        workerSetActiveLayerStrict,
        workerSnapshotLayerNames,
        workerRestoreRenamedLayers,
        workerApplyTemplateLayerAttribute,
        workerUnloadTemplateAction,
        workerFinalizeTemplateLayer,
        workerColorToText,
        workerColorFromText,
        workerJustificationPairs,
        workerJustificationToText,
        workerResolveJustification,
        workerKinsokuToText,
        workerApplyKinsoku,
        workerNormalizeMojikumiName,
        workerMojikumiPresets,
        workerFindMojikumiPreset,
        workerFindMojikumiSetIndex,
        workerMojikumiLabelFromApplied,
        workerMojikumiToText,
        workerApplyMojikumi,
        workerApplyKerning,
        workerApplyCharacterAttributes,
        workerIsPlaceholderFont,
        workerNoteMissingFont,
        workerApplyTextFormatting,
        workerApplyFontByName,
        workerApplyFormatRuns,
        workerApplyParagraphAlignments,
        workerApplyParagraphAttributes,
        workerWholeTextRange,
        workerFindPathGuide,
        workerCreatePathTextOnGuide,
        workerCreateRestoredTextFrame,
        workerPrepareRestore,
        workerPrepareLinkedRestore,
        workerNoteRestoreLayer,
        workerPendingRestore,
        workerParseRestorables,
        workerRemoveEmptyGroups,
        workerFinishRestore,
        workerDiscardUnusedLayers,
        workerRestoreText
    ].concat(TEMPORARY_ACTION_WORKER_FUNCS);

    // メモの読み込み（選択状態の検査）だけに必要な worker。毎回フルバンドルを送らないための最小構成
    var INSPECT_FUNCS = [
        workerGetSelection,
        workerFilterByType,
        workerIsLockedOrHidden,
        workerHasOutlineNote,
        workerContainsItem,
        workerCollectNested,
        workerNoteFields,
        workerExtractNoteBody,
        workerDisplayLabels,
        workerKinsokuToDisplay,
        workerNormalizeMojikumiName,
        workerMojikumiPresets,
        workerFindMojikumiPreset,
        workerFindMojikumiSetIndex,
        workerMojikumiLabelFromApplied,
        workerMojikumiToDisplay,
        workerFormatDisplayValue,
        workerFormatNoteForDisplay,
        workerInspectSelection
    ];

    // 属性パネルの開閉だけに必要な worker
    var ATTRIBUTES_FUNCS = [workerToggleAttributesPanel];

    // パレットを閉じるときの後始末だけに必要な worker
    var CLEANUP_FUNCS = [workerActionNames, workerUnloadTemporaryActionSet, workerUnloadTemplateAction];

    // ==============================
    // BridgeTalk 委譲 / Delegation to main engine
    // ==============================

    /* Function.toString() は関数の前後に周辺コメントの断片（閉じ記号を欠いたもの）を含めて返すことがある。
       そのまま連結すると未終端コメントが次の関数を飲み込むので、宣言行から閉じ括弧行までを行単位で抜き出す */
    /**
     * 関数のソース文字列から、宣言行〜閉じ括弧行だけを切り出す
     *
     * Function.toString() が周辺コメントを含めて返すことがあるため、BridgeTalkへ送る前に本体だけを抜き出す。
     * @param {string} rawSource - 関数のソース文字列
     * @returns {string} 関数宣言だけを取り出したソース
     */
    function sliceFunctionSource(rawSource) {
        var lines = String(rawSource).replace(/\r\n?/g, "\n").split("\n");
        var first = 0;
        while (first < lines.length && lines[first].indexOf("function ") !== 0) { first++; }
        if (first >= lines.length) { return rawSource; } /* 想定外の形式：そのまま返す */
        var last = lines.length - 1;
        while (last > first && !/^\s*\}\s*$/.test(lines[last])) { last--; }
        return lines.slice(first, last + 1).join("\n");
    }

    /* 束ねたソースは呼び出しのたびに作り直さず、関数配列ごとにキャッシュする */
    var WORKER_SOURCE_CACHE = [];

    /**
     * ワーカー関数群のソースを連結し、末尾に呼び出し式を付けて返す
     *
     * 同じ関数配列に対しては組み立て結果をキャッシュする。
     * @param {Array<Function>} funcs - 同梱するワーカー関数の配列
     * @param {string} entryCall - 末尾に付ける呼び出し式
     * @returns {string} メインエンジンで eval するソース
     */
    function buildWorkerSource(funcs, entryCall) {
        var cacheIndex;
        for (cacheIndex = 0; cacheIndex < WORKER_SOURCE_CACHE.length; cacheIndex++) {
            if (WORKER_SOURCE_CACHE[cacheIndex].funcs === funcs) { return WORKER_SOURCE_CACHE[cacheIndex].source + entryCall; }
        }
        var source = "";
        var funcIndex;
        for (funcIndex = 0; funcIndex < funcs.length; funcIndex++) {
            source += sliceFunctionSource(funcs[funcIndex].toString()) + "\n";
        }
        WORKER_SOURCE_CACHE.push({ funcs: funcs, source: source });
        return source + entryCall;
    }

    /* タイムアウトのあと、遅れて届く結果を待つ上限（ミリ秒）。待つあいだは次の処理を送らない（押し直しで二重に積まないため）
       How long to wait for a late result after a timeout (ms); nothing more is sent meanwhile, so pressing again never queues a second run */
    var LATE_RESULT_WAIT_MS = 120000;
    /* 遅れて届く結果を待っている期限（0 なら待っていない）と、待っている送信 / Deadline while waiting for a late result (0 = not waiting), and the send it belongs to */
    var lateResultDeadline = 0;
    var lateResultOwner = null;

    /* funcs 省略時は全 worker を送信。メモ読み込みなど軽量呼び出しは必要な関数だけ渡す */
    /**
     * BridgeTalkでメインエンジンへ処理を委譲し、結果を同期的に受け取る
     *
     * タイムアウトしたら "TIMEOUT" を返す（メインエンジンでは処理が続いている）。遅れて結果が届くまで
     * （上限 LATE_RESULT_WAIT_MS）は送らずに "BUSY" を返し、届いた結果は onLateResult へ渡す。
     * On a timeout, returns "TIMEOUT" (the main engine is still working). Until the late result arrives
     * (at most LATE_RESULT_WAIT_MS), returns "BUSY" without sending; the late result goes to onLateResult.
     * @param {string} entryCall - メインエンジンで実行する呼び出し式
     * @param {Array<Function>} funcs - 同梱するワーカー関数。省略時は WORKER_FUNCS
     * @param {Function} [onLateResult] - タイムアウトのあとに届いた結果を受け取る関数
     * @returns {string} ワーカーが返した文字列。失敗時は "ERR:" で始まる文字列、"TIMEOUT"、"BUSY"
     */
    function callWorker(entryCall, funcs, onLateResult) {
        if (lateResultDeadline > (new Date()).getTime()) { return "BUSY"; }
        lateResultDeadline = 0;
        lateResultOwner = null;
        var workerFuncs = funcs || WORKER_FUNCS;
        var resultHolder = { value: null, isWaiting: true };
        var bridge = new BridgeTalk();
        bridge.target = BridgeTalk.appSpecifier;
        var code = buildWorkerSource(workerFuncs, entryCall);
        bridge.body = "eval(decodeURIComponent(\"" + encodeURIComponent(code) + "\"));";
        /* 待っているあいだの結果は戻り値に、タイムアウトのあとの結果は onLateResult へ / A result while waiting is returned; a late one goes to onLateResult */
        var receiveResult = function (resultText) {
            if (lateResultOwner === resultHolder) {
                lateResultDeadline = 0;
                lateResultOwner = null;
            }
            if (resultHolder.isWaiting) {
                resultHolder.value = resultText;
                return;
            }
            if (typeof onLateResult === "function") {
                try { onLateResult(resultText); } catch (eLate) {}
            }
        };
        bridge.onResult = function (response) { receiveResult(String(response.body)); };
        bridge.onError = function (errorResponse) { receiveResult("ERR:" + String(errorResponse.body)); };
        bridge.send(60); // 同期待ち上限（秒）。多数オブジェクトの復元やアクション実行に備えて長めに
        resultHolder.isWaiting = false;
        if (resultHolder.value === null) {
            /* メインエンジンはまだ処理を続けている。再送しない / The main engine is still working; do not resend */
            lateResultDeadline = (new Date()).getTime() + LATE_RESULT_WAIT_MS;
            lateResultOwner = resultHolder;
            return "TIMEOUT";
        }
        return resultHolder.value;
    }

    // ==============================
    // パレット / Palette
    // ==============================
    // パレット参照は $.global に保持（IIFE をまたいで常駐させ GC・多重起動を防ぐ）
    var isBusy = false;

    /**
     * ステータス表示を書き換え、レイアウトを取り直す
     * @param {Window} win - 対象のパレット
     * @param {string} message - 表示する文言
     * @param {string} [tipText] - ステータスのヘルプチップ（省略時は空にする）
     * @returns {void}
     */
    function setStatus(win, message, tipText) {
        win.statusText.text = message;
        win.statusText.helpTip = tipText || "";
        win.layout.layout(true);
    }

    // worker が返すコードとステータス文言の対応
    var STATUS_CODE_KEYS = {
        NODOC: 'status.nodoc',
        NOSEL: 'status.nosel',
        NOTGT: 'status.notgt',
        NONOTE: 'status.nonote',
        LOCKEDTHREAD: 'status.lockedThread',
        TIMEOUT: 'status.timeout',
        BUSY: 'status.waiting'
    };

    /* コード（NODOC 等）に対応する文言。未知のコードは null */
    /**
     * ワーカーが返したコードに対応するステータス文言を返す
     * @param {string} result - ワーカーの戻り値
     * @returns {string} 対応する文言。該当が無ければ null
     */
    function statusTextForCode(result) {
        return (result != null && STATUS_CODE_KEYS[result]) ? getLabel(STATUS_CODE_KEYS[result]) : null;
    }

    /* "ERR:" 付きの戻り値は詳細まで出す / Error text, with the detail when present */
    /**
     * ワーカーの戻り値に対応するエラー文言を返す
     * @param {string} result - ワーカーの戻り値
     * @returns {string} "ERR:" で始まる場合は詳細付き、それ以外は汎用のエラー文言
     */
    function errorStatusText(result) {
        if (result != null && result.indexOf("ERR") === 0) { return labelValueText('status.err', result.substring(4)); }
        return getLabel('status.err');
    }

    /**
     * ワーカーの戻り値を解釈して、ステータス表示へ反映する
     * @param {Window} win - 対象のパレット
     * @param {string} result - ワーカーの戻り値
     * @param {string} doneKey - 成功時に表示する文言のキー
     * @returns {void}
     */
    function applyResultToStatus(win, result, doneKey) {
        if (result == null) { setStatus(win, errorStatusText(null)); return; }
        if (result.indexOf("OK") === 0) {
            /* 見つからなかったフォント名（"|FONTS=" のあと）を先に切り離す / Split off the missing font names first */
            var missingFonts = [];
            var fontsMarkerIndex = result.indexOf("|FONTS=");
            if (fontsMarkerIndex >= 0) {
                missingFonts = decodeURIComponent(result.substring(fontsMarkerIndex + 7)).split("\n");
                result = result.substring(0, fontsMarkerIndex);
            }
            var parts = result.split(":");
            var count = (parts.length > 1) ? parts[1] : "";
            var message = getLabel(doneKey) + (count ? " (" + count + ")" : "");
            if (result.indexOf("PARTIAL") >= 0) { message += " / " + getLabel('status.partial'); }
            /* 名前が長いと欄に収まらないので、ヘルプチップにも1行ずつ並べる / Also list the names one per line in the help tip */
            if (missingFonts.length > 0) { message += " / " + labelValueText('status.missingFonts', missingFonts.join(", ")); }
            setStatus(win, message, (missingFonts.length > 0) ? labelText('status.missingFonts') + "\n" + missingFonts.join("\n") : "");
            return;
        }
        var codeText = statusTextForCode(result);
        if (codeText) { setStatus(win, codeText); return; }
        if (result.indexOf("ERR") === 0) { setStatus(win, errorStatusText(result)); return; }
        setStatus(win, result);
    }

    /* 真偽値を worker 呼び出しの引数文字列へ / Boolean as a worker-call argument */
    /**
     * 真偽値を、ワーカーへ渡す引数用の文字列に変換する
     * @param {boolean} value - 変換する値
     * @returns {string} "true" または "false"
     */
    function argBool(value) {
        return value ? "true" : "false";
    }

    /**
     * ワーカーを非同期で呼び出し、結果を待たない（閉じるときの後始末用）。
     * Esc の keydown や onClose の中で完了待ちの send(秒数) を送ると、閉じない・止まることがあるため
     * @param {string} entryCall - メインエンジンで実行する呼び出し式
     * @param {Function[]} [funcs] - 同梱するワーカー関数（省略時は WORKER_FUNCS）
     * @returns {void}
     */
    function callWorkerWithoutWaiting(entryCall, funcs) {
        try {
            var bridge = new BridgeTalk();
            bridge.target = BridgeTalk.appSpecifier;
            var code = buildWorkerSource(funcs || WORKER_FUNCS, entryCall);
            bridge.body = "eval(decodeURIComponent(\"" + encodeURIComponent(code) + "\"));";
            bridge.send();
        } catch (e) {
        }
    }

    /* worker を呼び、送信自体が失敗してもエラー文字列に畳む（isBusy を立てたままにしない）
       Call a worker, folding a send failure into an error string */
    /**
     * ワーカーを呼び出し、送信自体が失敗した場合もエラー文字列に畳んで返す
     *
     * 例外で処理が抜けて isBusy が立ったままになるのを防ぐ。
     * @param {string} entryCall - メインエンジンで実行する呼び出し式
     * @param {Array<Function>} funcs - 同梱するワーカー関数
     * @param {Function} [onLateResult] - タイムアウトのあとに届いた結果を受け取る関数（callWorker を参照）
     * @returns {string} ワーカーの戻り値、または "ERR:" で始まる文字列（"TIMEOUT"・"BUSY" は callWorker を参照）
     */
    function callWorkerSafely(entryCall, funcs, onLateResult) {
        try {
            return callWorker(entryCall, funcs, onLateResult);
        } catch (e) {
            return "ERR:" + e;
        }
    }

    /* 再入防止つきで worker を呼び、結果をステータスへ反映 / Call a worker behind the busy guard */
    /**
     * 再入を防ぎながらワーカーを呼び出し、結果をステータスへ反映する
     * @param {Window} win - 対象のパレット
     * @param {string} entryCall - メインエンジンで実行する呼び出し式
     * @param {string} doneKey - 成功時に表示する文言のキー
     * @returns {string} ワーカーの戻り値。処理中だった場合は null
     */
    function runWorkerTask(win, entryCall, doneKey) {
        if (isBusy) { return null; }
        var result;
        isBusy = true;
        try {
            setStatus(win, getLabel('status.busy'));
            /* タイムアウトのあとに届いた結果も、ステータスへ反映する / A result that arrives after a timeout also updates the status */
            result = callWorkerSafely(entryCall, undefined, function (lateResult) { applyResultToStatus(win, lateResult, doneKey); });
        } finally {
            // 例外で抜けても必ず戻す（立ちっぱなしだと以降のボタンが黙って無反応になる）
            isBusy = false;
        }
        applyResultToStatus(win, result, doneKey);
        return result;
    }

    /**
     * ［アウトライン化］ボタンの処理を実行し、直後のメモを表示する
     * @param {Window} win - 対象のパレット
     * @returns {void}
     */
    function onOutlineClick(win) {
        if (isBusy) return; // 再入防止
        runWorkerTask(win, "workerRunOutline(" + argBool(HANDLE_JP) + ");", 'status.doneOutline');
        refreshSelectedNote(win, true); // アウトライン化直後のメモを表示
    }

    /**
     * ［復元］ボタンの処理を実行する
     *
     * 復元の直前にメモを読み直して表示し、チェックボックスの状態をワーカーへ渡す。
     * @param {Window} win - 対象のパレット
     * @returns {void}
     */
    function onRestoreClick(win) {
        if (isBusy) return;
        // 復元の直前に「読み込み」ロジックを強制実行し、対象のメモを表示（移動前の状態を見せる）
        refreshSelectedNote(win, true);
        // チェックボックスの状態を worker に渡す（残す／別レイヤー）
        var keepOutline = win.keepOutlineCheck ? win.keepOutlineCheck.value : true;
        var separateLayer = win.separateLayerCheck ? win.separateLayerCheck.value : true;
        runWorkerTask(win, "workerRestoreText(" + argBool(keepOutline) + ", " + argBool(separateLayer) + ", " + argBool(HANDLE_JP) + ");", 'status.doneRestore');
    }

    /* 属性パネルの開閉（メインエンジンにメニューコマンドを委譲）/ Toggle Attributes panel (delegated) */
    /**
     * 属性パネルの表示／非表示を切り替える
     * @param {Window} win - 対象のパレット
     * @returns {void}
     */
    function onAttributesClick(win) {
        if (isBusy) return;
        callWorkerSafely("workerToggleAttributesPanel();", ATTRIBUTES_FUNCS);
    }

    /**
     * 整形済みのメモ文字列を、項目と値の2列リストへ流し込む
     * @param {Window} win - 対象のパレット
     * @param {string} formattedNote - 「項目： 値」形式の行を並べた文字列
     * @returns {void}
     */
    function populateNoteList(win, formattedNote) {
        win.noteList.removeAll();
        var noteLines = formattedNote.split("\n");
        var lineIndex;
        for (lineIndex = 0; lineIndex < noteLines.length; lineIndex++) {
            var currentLine = noteLines[lineIndex];
            if (!currentLine) { continue; }
            var separatorPos = currentLine.indexOf("： ");
            var itemLabel, itemValue;
            if (separatorPos >= 0) {
                itemLabel = currentLine.substring(0, separatorPos);
                itemValue = currentLine.substring(separatorPos + 2);
            } else {
                itemLabel = currentLine;
                itemValue = "";
            }
            var row = win.noteList.add("item", localizeFromTable(LIST_ITEM_LABELS_EN, itemLabel));
            row.subItems[0].text = localizeFromTable(LIST_VALUE_LABELS_EN, itemValue);
        }
    }

    /**
     * 選択オブジェクトのメモを読み直して、リストへ表示する
     * @param {Window} win - 対象のパレット
     * @param {boolean} keepStatus - true のときはステータス表示を書き換えない
     * @returns {void}
     */
    function refreshSelectedNote(win, keepStatus) {
        if (isBusy) return;
        var result;
        isBusy = true;
        try {
            result = callWorkerSafely("workerInspectSelection(" + argBool(HANDLE_JP) + ");", INSPECT_FUNCS);
        } finally {
            isBusy = false;
        }
        /* 前の処理の応答待ち・タイムアウト：一覧はそのまま / Waiting for a previous result or timed out: keep the list */
        if (result === "BUSY" || result === "TIMEOUT") {
            if (!keepStatus) { setStatus(win, statusTextForCode(result)); }
            return;
        }
        if (result != null && result.indexOf("NOTE:") === 0) {
            // 一覧の作り直し（removeAll）は populateNoteList 側で行う
            populateNoteList(win, result.substring(5));
            if (!keepStatus) { setStatus(win, getLabel('status.memoLoaded')); }
            return;
        }
        win.noteList.removeAll();
        if (keepStatus) { return; }
        setStatus(win, statusTextForCode(result) || errorStatusText(result));
    }

    /* パレットを閉じるときの後始末：読み込んだアクションを解放 */
    /**
     * パレットを閉じるときの後始末を行う
     *
     * 一時アクションをアンロードし、常駐参照を解放する。
     * @returns {void}
     */
    function performCloseCleanup() {
        /* 結果を待たずに送る（閉じる処理を止めない） / send without waiting so closing is never blocked */
        callWorkerWithoutWaiting("workerUnloadTemplateAction();", CLEANUP_FUNCS);
        $.global.__textOutlineMemoPalette = null;
    }

    /* パネル内のボタンを1つ追加 / Add a button with its help tip */
    /**
     * ヘルプチップ付きのボタンをパネルへ追加する
     * @param {Group} parent - 追加先のグループ
     * @param {string} labelKey - ラベルの文言キー
     * @param {string} tipKey - ヘルプチップの文言キー
     * @param {Function} handler - onClick に割り当てる処理
     * @returns {Button} 追加したボタン
     */
    function addButton(parent, labelKey, tipKey, handler) {
        var button = parent.add("button", undefined, getLabel(labelKey));
        button.helpTip = getLabel(tipKey);
        button.onClick = handler;
        return button;
    }

    /* パネルを1つ追加 / Add a panel with its help tip */
    /**
     * ヘルプチップ付きのパネルをウィンドウへ追加する
     * @param {Window} win - 追加先のウィンドウ
     * @param {string} labelKey - ラベルの文言キー
     * @param {string} tipKey - ヘルプチップの文言キー
     * @returns {Panel} 追加したパネル
     */
    function addPanel(win, labelKey, tipKey) {
        var panel = win.add("panel", undefined, getLabel(labelKey));
        panel.helpTip = getLabel(tipKey);
        setupPanel(panel, 6);
        return panel;
    }

    /* アウトライン化パネル（最上部） / Outline panel */
    /**
     * アウトライン化パネルを組み立てる
     * @param {Window} win - 追加先のパレット
     * @returns {void}
     */
    function buildOutlinePanel(win) {
        var outlinePanel = addPanel(win, 'panel.outline', 'panel.outlineTip');
        var outlineButtonRow = outlinePanel.add("group");
        setupRow(outlineButtonRow, "left", 8); // ボタン列は左寄せ
        addButton(outlineButtonRow, 'button.outline', 'button.outlineTip', function () { onOutlineClick(win); });
    }

    /* 選択オブジェクトのメモ一覧パネル / Selected object's note panel */
    /**
     * 選択オブジェクトのメモ一覧パネルを組み立てる
     * @param {Window} win - 追加先のパレット
     * @returns {void}
     */
    function buildNotePanel(win) {
        var selectedObjectPanel = addPanel(win, 'panel.selected', 'panel.selectedTip');

        win.noteList = selectedObjectPanel.add("listbox", undefined, [], {
            numberOfColumns: 2,
            showHeaders: true,
            columnTitles: [getLabel('listCol.item'), getLabel('listCol.value')],
            columnWidths: [140, 170]
        });
        win.noteList.preferredSize = [320, 340]; // 16行分 / 16 rows
        win.noteList.helpTip = getLabel('listCol.hint');

        // メモ操作の行：左＝属性パネル / 中央＝スペーサー / 右＝メモを読み込み
        var noteActionRow = selectedObjectPanel.add("group");
        noteActionRow.orientation = "row";
        noteActionRow.alignment = "fill"; // パネル幅いっぱいに広げて左右に振り分ける
        noteActionRow.alignChildren = ["fill", "center"];
        noteActionRow.margins = [0, 6, 0, 0]; // 行の上に余白 +6
        noteActionRow.spacing = 8;

        var attributesButton = addButton(noteActionRow, 'button.attributes', 'button.attributesTip', function () { onAttributesClick(win); });
        attributesButton.alignment = ["left", "center"];

        // 中央：フレキシブルスペーサー（左右のボタンを両端へ押し広げる）
        var noteActionSpacer = noteActionRow.add("group");
        noteActionSpacer.alignment = ["fill", "center"];

        var loadNoteButton = addButton(noteActionRow, 'button.load', 'button.loadTip', function () { refreshSelectedNote(win, false); });
        loadNoteButton.alignment = ["right", "center"];
    }

    /* 復元パネル（ボタン＋オプション） / Restore panel */
    /**
     * 復元パネルを組み立てる
     * @param {Window} win - 追加先のパレット
     * @returns {void}
     */
    function buildRestorePanel(win) {
        var restorePanel = addPanel(win, 'panel.restore', 'panel.restoreTip');

        var restoreButtonRow = restorePanel.add("group");
        setupRow(restoreButtonRow, "left", 8); // ボタン列は左寄せ
        restoreButtonRow.margins = [0, 0, 0, 5]; // ボタンの下に余白 +5
        addButton(restoreButtonRow, 'button.restore', 'button.restoreTip', function () { onRestoreClick(win); });

        // 復元オプション：アウトラインを残す／別レイヤーに復元（いずれも既定 ON）
        win.keepOutlineCheck = restorePanel.add("checkbox", undefined, getLabel('option.keepOutline'));
        win.keepOutlineCheck.helpTip = getLabel('option.keepOutlineTip');
        win.keepOutlineCheck.value = true;

        win.separateLayerCheck = restorePanel.add("checkbox", undefined, getLabel('option.separateLayer'));
        win.separateLayerCheck.helpTip = getLabel('option.separateLayerTip');
        win.separateLayerCheck.value = true;
    }

    /**
     * パレットを組み立てて表示する
     *
     * 多重起動を防ぐため、既存のパレットがあれば閉じてから作り直す。
     * @returns {void}
     */
    function showPalette() {
        // 多重起動防止：既存パレットがあれば閉じる（$.global で常駐参照して IIFE をまたいで保持）
        if ($.global.__textOutlineMemoPalette) {
            try { $.global.__textOutlineMemoPalette.close(); } catch (e) {}
            $.global.__textOutlineMemoPalette = null;
        }

        var win = new Window("palette", getLabel('dialog.title'), undefined, { resizeable: false });
        setupWindow(win);

        buildOutlinePanel(win);
        buildNotePanel(win);
        buildRestorePanel(win);

        // ステータス表示 / Status
        win.statusText = win.add("statictext", undefined, getLabel('status.ready'));
        /* 見つからないフォント名などの長い文言が切れにくいよう、ウィンドウの幅いっぱいに広げる / Span the window width */
        win.statusText.alignment = "fill";

        // Esc で閉じる
        win.addEventListener("keydown", function (ev) {
            if (ev.keyName == "Escape") {
                try { win.close(); } catch (e) {}
            }
        });

        // 閉じるとき（× / Esc）に読み込んだアクションを解放
        win.onClose = function () {
            performCloseCleanup();
            return true;
        };

        $.global.__textOutlineMemoPalette = win;
        refreshSelectedNote(win, true); // 起動時に選択オブジェクトの note を表示
        addVersionFooter(win);
        win.show();
        return win;
    }

    // ==============================
    // 実行 / Run
    // ==============================
    showPalette();

    })();

})();
