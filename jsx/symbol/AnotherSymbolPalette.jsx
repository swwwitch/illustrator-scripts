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
Script-ID=com.swwwitch.illustrator.AnotherSymbolPalette
Meta-Default-language=ja
Name=シンボルを見本から選んで配置するパレット
Name[en]=Place symbols by clicking samples in a palette
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.10.0
Release-Date=2027-01-01
Tags=symbol,シンボル
X-com.swwwitch-Script-Name=AnotherSymbolPalette
X-com.swwwitch-Updated=2027-01-01
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AnotherSymbolPalette.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AnotherSymbolPalette.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/symbol/AnotherSymbolPalette.jsx
Description-BEGIN
[ja]
ドキュメントのシンボルを見本で一覧表示する常駐パレットです。見本を選んで、ウィンドウの中央に配置したり、選択したオブジェクトと置き換えたりできます。
[en]
A persistent palette that shows the document's symbols as samples. Pick a sample to place it at the center of the window or to replace the selected objects with it.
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
    "Version": "1.10.0",
    "Name": "シンボルを見本から選んで配置するパレット",
    "X-com.swwwitch-Script-Name": "AnotherSymbolPalette",
    "X-com.swwwitch-Updated": "2027-01-01",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AnotherSymbolPalette.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AnotherSymbolPalette.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/symbol/AnotherSymbolPalette.jsx"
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
    var DEFAULT_SAMPLE_VIEW = "normal";   /* 表示の初期値（SAMPLE_VIEWS の key）/ default view */
    var DEFAULT_BACKDROP = "white";       /* 見本の背景の初期値（SAMPLE_BACKDROPS の key）/ default backdrop of the samples */
    var MAX_SAMPLE_COUNT = 300;           /* 見本を作る数の上限。超えた分は名前だけ / symbols beyond this get no sample */

    // =========================================
    // 内部の設定 / Internal settings
    // =========================================
    var PALETTE_GLOBAL_KEY = "__anotherSymbolPaletteWindow"; /* CloseAllPalettes からも参照する / also read by CloseAllPalettes */
    var ACTION_SET_NAME = "SwwwitchSymbolPalette"; /* 一時的に読み込むアクションのセット名 / name of the temporary action set */
    var ACTION_NAME = "Run";
    var JOBS_GLOBAL_KEY = "__anotherSymbolPaletteJobs";      /* 送信中の BridgeTalk を、返事が来るまで残しておく / keeps messages alive until they are answered */
    /* ［一覧作成...］で実行するスクリプト。$.fileName はあとで変わることがあるので、読み込み時に決める / run by Create List; resolved at load time */
    var SYMBOL_LIST_SCRIPT = new File(new File($.fileName).parent.fsName + "/SymbolListBuilder.jsx");
    var BREAK_LINK_SCRIPT = new File(new File($.fileName).parent.fsName + "/AiBreakLink.jsx");
    var SYMBOLIZE_SCRIPT = new File(new File($.fileName).parent.fsName + "/SymbolizeEach.jsx");
    var SYMBOLIZE_REPLACE_SCRIPT = new File(new File($.fileName).parent.fsName + "/SymbolizeAndReplace.jsx");
    var SAMPLE_SIDE_PT = 120;             /* 見本を作るときの、シンボルの長いほうの辺（pt）/ longer side of a symbol when it is captured */
    var SAMPLE_RESOLUTION = 108;          /* 見本の解像度（120pt で 180px）/ sample resolution (180px for 120pt) */

    // =========================================
    // レイアウト / Layout
    // =========================================
    /* 表示ごとの、見本1つの一辺（枠を含む）と、一度に見える列数・行数（多いときはスクロール）。どれも幅 約280px・高さ 190px 以内にして、切り替えても大きさを変えない
       Cell side and visible columns and rows per view; each fits in about 280 x 190 px, so switching keeps the palette size */
    var SAMPLE_VIEWS = [
        { key: "normal", cellSize: 56, columns: 5, rows: 3 },
        { key: "large", cellSize: 93, columns: 3, rows: 2 }
    ];
    var SAMPLE_CELL_INSET = 2;            /* 選択の枠と見本の間 / gap between the selection frame and the sample */
    var SYMBOL_SAMPLE_INSET = 4;          /* 見本の中で、シンボルのまわりに空けるアキ / space around a symbol inside its sample */
    var SAMPLE_CELL_SPACING = 0;          /* マスの間。見本どうしの間隔は、これに SAMPLE_CELL_INSET の2倍を足したもの / between cells; samples are also apart by twice the inset */
    var SAMPLE_SCROLLBAR_SPACING = 4;     /* 見本とスクロールバーの間 / between the samples and the scrollbar */
    var SAMPLE_GRID_HEIGHT = 186;         /* 見本の欄の高さ / height of the sample area */
    var SAMPLE_SCROLLBAR_WIDTH = 16;
    var CHECK_ROW_COUNT = 6;              /* 削除・統合の確認で、一度に見える行数 / visible rows in the dialogs that confirm deleting and merging */
    var CHECK_SAMPLE_SIZE = 40;
    var CHECK_NAME_WIDTH = 280;
    var RENAME_LABEL_WIDTH = 60;          /* 一括変更のダイアログボックスの項目名の幅 / label width in the rename dialog */
    var RENAME_FIELD_CHARACTERS = 24;
    var RENAME_LIST_SIZE = [420, 220];    /* 変更後の名前の一覧の大きさ / size of the list of new names */
    var TEXT_FIELD_WIDTH = 400;           /* シンボル内のテキストの入力欄の幅 / width of the text fields */
    var TEXT_FIELD_LINE_WIDTH = 58;       /* テキストの入力欄の1行に入る文字数（半角で数える）/ characters per line of the text fields, in half-width units */
    var TEXT_FIELD_SINGLE_HEIGHT = 22;    /* 1行の入力欄の高さ / height of a one-line field */
    var TEXT_FIELD_LINE_HEIGHT = 17;      /* 複数行の入力欄の、1行分の高さ / height per line of a multiline field */
    var TEXT_FIELD_MIN_LINES = 3;         /* 1行に収まらないときの、最小の行数 / least lines when the text does not fit in one */
    var TEXT_FIELD_MAX_LINES = 8;         /* これより長いテキストはスクロール / longer text scrolls */
    var FORCED_BREAK_MARK = "@#";         /* 入力欄での強制改行の代替文字（TextScopeEdit.jsx と同じ）/ stands for a forced line break in the fields, as in TextScopeEdit.jsx */
    var INSERT_BUTTON_HEIGHT = 20;        /* 改行の挿入ボタンの高さ / height of the break insert buttons */
    var INSERT_FONT_SHRINK = 2;           /* 挿入ボタンの文字を小さくする量（pt）/ how much smaller the insert button font is (pt) */
    var TEXT_LABEL_MAX_LENGTH = 30;       /* ［対象］のメニューに出すテキストの文字数の上限 / longest text shown in the Target menu */
    var REFRESH_BUTTON_WIDTH = 80;
    var ACTION_PANEL_MARGINS = [12, 16, 12, 10]; /* ボタンのパネルの余白 [左,上,右,下] / margins of the button panels */
    var VIEW_ROW_TOP_SPACE = 10;          /* ［表示］の行の上に足すアキ / extra space above the View row */
    var STANDARD_PANEL_TOP_SPACE = 10;    /* ［標準機能］のパネルの上に足すアキ / extra space above the Standard panel */
    var ACTION_SPACING = 8;               /* ボタンどうしの間隔 / spacing between the buttons */
    var SAMPLE_BACKDROPS = [
        { key: "white", color: [1, 1, 1, 1] },
        { key: "gray", color: [0.5, 0.5, 0.5, 1] },
        { key: "black", color: [0, 0, 0, 1] }
    ];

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

    // 縮小図（再利用パーツ） / Thumbnail canvas (reusable)

    var thumbnailFontCache = {}; /* 文字サイズごとの書体 / fonts per size */
    var THUMBNAIL_MEASURED_FONT_SIZE = 13; /* measureString が文字サイズの指定を無視するときに、実際に測っている文字サイズ（px） / size measureString really uses when it ignores the font size */
    var thumbnailIgnoresFontSize = null;   /* measureString だけが文字サイズの指定を無視するか（最初に測るときに調べる） / whether only measureString ignores the font size; checked on first use */

    /**
     * 縮小図を自作描画する描画域（group）を追加する
     * @param {Window|Panel|Group} parent - 追加先
     * @param {number[]} canvasSize - [幅, 高さ]（px）。fillWidth のときの幅は最小幅
     * @param {Function} drawFn - 描くたびに drawFn(canvasGraphics, canvasWidth, canvasHeight) で呼ぶ関数
     * @param {boolean} [fillWidth] - true なら親の幅いっぱいに伸ばす（ダイアログの幅は広げない）
     * @returns {Group} 描画域
     */
    function addThumbnailCanvas(parent, canvasSize, drawFn, fillWidth) {
        var thumbnailCanvas = parent.add("group");
        thumbnailCanvas.preferredSize = [canvasSize[0], canvasSize[1]];
        thumbnailCanvas.minimumSize = [canvasSize[0], canvasSize[1]];
        thumbnailCanvas.maximumSize = [fillWidth ? 10000 : canvasSize[0], canvasSize[1]];
        if (fillWidth) thumbnailCanvas.alignment = ["fill", "top"];
        thumbnailCanvas.onDraw = function () {
            var drawnSize = thumbnailCanvas.size;
            drawFn(thumbnailCanvas.graphics, drawnSize.width, drawnSize.height);
        };
        return thumbnailCanvas;
    }

    /**
     * 縮小図を描き直す（group には notify() が無いので、隠して再表示する）
     * @param {Group} thumbnailCanvas - addThumbnailCanvas() の戻り値
     * @returns {void}
     */
    function redrawThumbnailCanvas(thumbnailCanvas) {
        thumbnailCanvas.hide();
        thumbnailCanvas.show();
    }

    /**
     * 縮小図に矩形を塗る（rectPath の前に newPath を呼ばないとパスが重なって線画になる）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {number} left - 左（px）
     * @param {number} top - 上（px）
     * @param {number} width - 幅（px）
     * @param {number} height - 高さ（px）
     * @param {number[]} color - RGBA
     * @returns {void}
     */
    function fillThumbnailRect(canvasGraphics, left, top, width, height, color) {
        canvasGraphics.newPath();
        canvasGraphics.rectPath(left, top, width, height);
        canvasGraphics.fillPath(canvasGraphics.newBrush(canvasGraphics.BrushType.SOLID_COLOR, color));
    }

    /**
     * 縮小図に矩形の枠を描く（1px の線が内側に収まるよう 0.5px 内に寄せる）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {number} left - 左（px）
     * @param {number} top - 上（px）
     * @param {number} width - 幅（px）
     * @param {number} height - 高さ（px）
     * @param {number[]} color - RGBA
     * @returns {void}
     */
    function strokeThumbnailRect(canvasGraphics, left, top, width, height, color) {
        canvasGraphics.newPath();
        canvasGraphics.rectPath(left + 0.5, top + 0.5, Math.max(width - 1, 0), Math.max(height - 1, 0));
        canvasGraphics.strokePath(canvasGraphics.newPen(canvasGraphics.PenType.SOLID_COLOR, color, 1));
    }

    /**
     * 縮小図の文字の書体を返す（作れない環境ではコントロールの書体を使う）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {number} fontSize - 文字サイズ（px。InDesign では無視される）
     * @returns {ScriptUIFont} 書体
     */
    function getThumbnailFont(canvasGraphics, fontSize) {
        if (thumbnailFontCache[fontSize]) return thumbnailFontCache[fontSize];
        try {
            thumbnailFontCache[fontSize] = ScriptUI.newFont(canvasGraphics.font.name, "REGULAR", fontSize);
        } catch (e) {
            thumbnailFontCache[fontSize] = canvasGraphics.font;
        }
        return thumbnailFontCache[fontSize];
    }

    /**
     * 文字列の幅と高さを、指定した書体の文字サイズで測る。
     * Illustrator の measureString は文字サイズの指定を無視して 13px 相当で測るので、比率で直す
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {string} text - 文字列
     * @param {ScriptUIFont} font - 書体
     * @returns {number[]} [幅, 高さ]（px）
     */
    function measureThumbnailText(canvasGraphics, text, font) {
        if (thumbnailIgnoresFontSize === null) {
            /* InDesign は描くときの文字サイズも無視するので、直さない / InDesign ignores the size when drawing too, so nothing to correct */
            thumbnailIgnoresFontSize = BridgeTalk.appName === "illustrator" &&
                readThumbnailTextSize(canvasGraphics, "MMMM", getThumbnailFont(canvasGraphics, 10))[0] ===
                readThumbnailTextSize(canvasGraphics, "MMMM", getThumbnailFont(canvasGraphics, 20))[0];
        }
        var measuredSize = readThumbnailTextSize(canvasGraphics, text, font);
        var sizeRatio = thumbnailIgnoresFontSize ? font.size / THUMBNAIL_MEASURED_FONT_SIZE : 1;
        return [measuredSize[0] * sizeRatio, measuredSize[1] * sizeRatio];
    }

    /**
     * measureString の戻り値を配列にそろえる（配列か {width, height} で返る）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {string} text - 文字列
     * @param {ScriptUIFont} font - 書体
     * @returns {number[]} [幅, 高さ]（px）
     */
    function readThumbnailTextSize(canvasGraphics, text, font) {
        var measured = canvasGraphics.measureString(text, font);
        if (measured.width !== undefined) return [measured.width, measured.height];
        return [measured[0], measured[1]];
    }

    // 縮小図（再利用パーツ）ここまで / End of the reusable thumbnail canvas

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
        symbol: {
            /* ほかのシンボルの中で使われていて消せない、もとのシンボルの名前に付ける / added to an old symbol kept because another symbol uses it */
            keptSuffix: { ja: "（旧）", en: " (old)" }
        },
        dialog: {
            title: { ja: "シンボル", en: "Symbols" },
            rename: { ja: "シンボル名を一括変更", en: "Rename Symbols" },
            unused: { ja: "未使用項目を削除", en: "Delete Unused Symbols" },
            replaceText: { ja: "シンボル内のテキストの検索置換", en: "Find and Replace Text in Symbols" },
            merge: { ja: "重複を統合", en: "Merge Duplicate Symbols" }
        },
        fieldLabel: {
            filter: { ja: "絞り込み", en: "Filter" },
            sampleView: { ja: "表示", en: "View" },
            backdrop: { ja: "背景", en: "Backdrop" },
            textTarget: { ja: "対象", en: "Target" },
            find: { ja: "検索", en: "Find" },
            replaceWith: { ja: "置換", en: "Replace" },
            baseName: { ja: "名前", en: "Name" },
            prefix: { ja: "接頭辞", en: "Prefix" },
            suffix: { ja: "接尾辞", en: "Suffix" }
        },
        panel: {
            standard: { ja: "標準機能", en: "Standard" },
            option: { ja: "オプション", en: "Options" },
            renameTarget: { ja: "対象", en: "Apply To" },
            renameRule: { ja: "変更のしかた", en: "New Names" },
            textRule: { ja: "検索置換", en: "Find and Replace" }
        },
        unusedDialog: {
            message: { ja: "次のシンボルを削除します。残すものは、チェックを外してください。", en: "These symbols will be deleted. Clear the ones to keep." },
            all: { ja: "すべて（{count}個中{checked}個を削除）", en: "All ({checked} of {count} will be deleted)" }
        },
        mergeDialog: {
            message: { ja: "左のシンボルを、右のシンボルに統合します。見本を見比べて、統合するものにチェックを付けてください。", en: "Each symbol on the left is merged into the one on the right. Compare the samples and check the ones to merge." },
            all: { ja: "すべて（{count}個中{checked}個を統合）", en: "All ({checked} of {count} will be merged)" },
            pair: { ja: "{name} → {kept}", en: "{name} → {kept}" }
        },
        renameDialog: {
            all: { ja: "すべて（{count}個）", en: "All ({count})" },
            selected: { ja: "選択したシンボル（{count}個）", en: "Selected Symbols ({count})" },
            serial: { ja: "末尾に連番を付ける（01、02…）", en: "Add numbers at the end (01, 02...)" },
            currentColumn: { ja: "もとの名前", en: "Current Name" },
            newColumn: { ja: "変更後の名前", en: "New Name" }
        },
        textDialog: {
            instanceNote: { ja: "同じシンボルのインスタンスは、選択していないものも変わります。", en: "Every instance of the symbol changes, including the ones not selected." },
            breakNote: { ja: "{mark} は強制改行です。", en: "{mark} stands for a forced line break." },
            targetItem: { ja: "{name} : {text}", en: "{name}: {text}" }
        },
        sampleView: {
            normal: { ja: "サムネール", en: "Thumbnails" },
            large: { ja: "サムネール（大）", en: "Large Thumbnails" }
        },
        backdrop: {
            white: { ja: "白", en: "White" },
            gray: { ja: "グレー", en: "Gray" },
            black: { ja: "黒", en: "Black" }
        },
        button: {
            symbolList: { ja: "一覧作成...", en: "Create List..." },
            place: { ja: "配置", en: "Place" },
            replace: { ja: "置換", en: "Replace" },
            anchors: { ja: "アンカーに配置", en: "To Anchors" },
            selectSame: { ja: "共通を選択", en: "Select Same" },
            reset: { ja: "変形をリセット", en: "Reset" },
            symbolize: { ja: "シンボル化...", en: "Make Symbol..." },
            symbolizeReplace: { ja: "シンボル化して置換...", en: "Make & Replace..." },
            breakLink: { ja: "リンクを解除...", en: "Break Link..." },
            deleteUnused: { ja: "未使用項目を削除...", en: "Delete Unused..." },
            deleteChecked: { ja: "削除", en: "Delete" },
            merge: { ja: "重複を統合...", en: "Merge Duplicates..." },
            mergeChecked: { ja: "統合", en: "Merge" },
            rename: { ja: "名前を一括変更...", en: "Rename..." },
            paragraphBreak: { ja: "改行", en: "Paragraph Break" },
            lineBreak: { ja: "強制改行", en: "Forced Line Break" },
            replaceText: { ja: "テキストの検索置換...", en: "Find & Replace Text..." },
            refresh: { ja: "更新", en: "Refresh" },
            cancel: { ja: "キャンセル", en: "Cancel" },
            ok: { ja: "OK", en: "OK" }
        },
        tooltip: {
            place: { ja: "選んだシンボルを、ウィンドウの中央に1つ配置します（見本のダブルクリックでも配置）。Option＋クリックで、現在のアートボードの中央に配置します", en: "Places the chosen symbol at the center of the window (or double-click a sample). Option-click to place it at the center of the active artboard" },
            replace: {
                ja: "選択したオブジェクトを、選んだシンボルに置き換えます。中心の位置をそろえ、シンボルはもとの大きさで配置します。Option＋クリックで、置き換える前のオブジェクトの大きさに合わせます（縦横比は維持）。Shift＋クリックで、選択したシンボルと共通のインスタンスを、変形を保ったまますべて差し替えます",
                en: "Replaces the selected objects with the chosen symbol, centered on each object at the symbol's original size. Option-click to scale the symbol to fit each object, keeping its proportions. Shift-click to switch every instance of the selected symbols to the chosen one, keeping their transformations"
            },
            anchors: {
                ja: "選択しているアンカーポイントのそれぞれに、選んだシンボルを中心をそろえて配置します",
                en: "Places the chosen symbol on each selected anchor point, centered on the point"
            },
            selectSame: {
                ja: "選択しているシンボルと共通のインスタンスを、ドキュメント全体から選択します。シンボルを選択していないときは、見本で選んだシンボルのインスタンスを選択します",
                en: "Selects every instance of the same symbols as the selected ones. With no symbol selected in the document, uses the symbol chosen in the samples"
            },
            reset: {
                ja: "ドキュメントで選択しているシンボルの大きさや角度などを、もとに戻します。基準点の位置は変えません。Option＋クリックで、不透明度も100%に戻します",
                en: "Returns the symbols selected in the document to their original size and angle, keeping their registration points. Option-click to return the opacity to 100% as well"
            },
            rename: {
                ja: "シンボル名を一括変更するダイアログボックスを開きます。すべてのシンボルか、選択したシンボルを対象にします",
                en: "Opens the dialog that renames all symbols or the selected ones at once"
            },
            deleteUnused: {
                ja: "ドキュメントで使っていないシンボルを一覧で確かめて、削除します。ほかのシンボルの中で使っているものは対象にしません",
                en: "Lists the symbols not used in the document and deletes the checked ones. Symbols used inside other symbols are not listed"
            },
            renameSelected: {
                ja: "ドキュメントで選択しているシンボルが対象です。選択していないときは、見本で選んだシンボルを対象にします",
                en: "The symbols selected in the document, or the one chosen in the samples when none is selected"
            },
            find: { ja: "もとの名前の中で、置き換える文字列です。大文字と小文字を区別します", en: "The text to replace in the current names (case-sensitive)" },
            paragraphBreak: { ja: "カーソルのある入力欄に、改行を入れます", en: "Inserts a paragraph break at the cursor in the current field" },
            lineBreak: { ja: "カーソルのある入力欄に、強制改行（@#）を入れます（Shift+Enter）", en: "Inserts a forced line break (@#) at the cursor in the current field (Shift+Enter)" },
            textReplaceWith: { ja: "検索した文字列の代わりに入れる文字列です。はじめは、［検索］と同じテキストが入っています。空欄なら、検索した文字列を削除します。Shift+Enter で強制改行（@#）を入れます", en: "The text put in its place, filled in with the same text as Find at first. Leave blank to delete the found text. Shift+Enter inserts a forced line break (@#)" },
            textFind: { ja: "シンボル内のテキストの中で、置き換える文字列です。はじめは、そのテキストが入っています。大文字と小文字を区別します。Shift+Enter で強制改行（@#）を入れます", en: "The part of the text to replace. The text in the symbol is filled in at first (case-sensitive). Shift+Enter inserts a forced line break (@#)" },
            replaceText: {
                ja: "ドキュメントで選択しているシンボルの中のテキストを、検索・置換するダイアログボックスを開きます。シンボルを選択していないときは、見本で選んだシンボルを対象にします",
                en: "Opens the dialog that finds and replaces text in the symbols selected in the document, or in the symbol chosen in the samples when none is selected"
            },
            replaceWith: { ja: "検索した文字列の代わりに入れる文字列です。空欄なら、検索した文字列を削除します", en: "The text put in its place. Leave blank to delete the found text" },
            baseName: { ja: "空欄可／入力すると、もとの名前の代わりに使います", en: "Optional. Used instead of the current names" },
            symbolize: {
                ja: "ドキュメントで選択しているオブジェクトを、シンボルに登録するダイアログボックスを開きます（SymbolizeEach.jsx を実行）",
                en: "Opens the dialog that turns the objects selected in the document into symbols (runs SymbolizeEach.jsx)"
            },
            symbolizeReplace: {
                ja: "ドキュメントで選択しているオブジェクトをシンボルに登録し、一致するオブジェクトをまとめて置き換えるダイアログボックスを開きます（SymbolizeAndReplace.jsx を実行）",
                en: "Opens the dialog that turns the selected object into a symbol and replaces every matching object with it (runs SymbolizeAndReplace.jsx)"
            },
            breakLink: {
                ja: "ドキュメントで選択しているシンボルを解除して、通常のオブジェクトにするダイアログボックスを開きます（AiBreakLink.jsx を実行）",
                en: "Opens the dialog that breaks the links of the symbols selected in the document (runs AiBreakLink.jsx)"
            },
            symbolList: {
                ja: "シンボルの一覧のアートボードを作るダイアログボックスを開きます（SymbolListBuilder.jsx を実行）",
                en: "Opens the dialog that makes an artboard listing the symbols (runs SymbolListBuilder.jsx)"
            },
            merge: {
                ja: "中身が同じシンボルを探し、一覧で確かめて1つにまとめます。使っている場所も差し替えます",
                en: "Finds symbols with the same artwork, lists them for you to check, and merges them. Their instances are switched too"
            },
            filter: { ja: "空欄可／入力した文字を名前に含むシンボルだけを、見本に表示します", en: "Optional. Shows only the symbols whose names contain this text" },
            sampleView: { ja: "見本の大きさを切り替えます", en: "Switches the size of the samples" },
            backdrop: { ja: "見本の背景の色です。配置するシンボルには影響しません", en: "The color behind the samples. It does not affect the placed symbols" },
            refresh: {
                ja: "作業中のドキュメントのシンボルを読み込み直します。シンボルの絵柄だけを変えたときにクリックします（ドキュメントの切り替えや、シンボルの追加・削除・名前の変更は、パレットをクリックすると自動で読み込みます）",
                en: "Reads the symbols of the active document again. Click after editing the artwork of a symbol (switching documents and adding, deleting or renaming symbols are picked up when you click the palette)"
            }
        },
        statusText: {
            loading: { ja: "シンボルを読み込んでいます...", en: "Loading symbols..." },
            symbolCount: { ja: "{count}個のシンボル", en: "{count} symbols" },
            picked: { ja: "選択 : {name}", en: "Selected: {name}" },
            pickedCount: { ja: "選択 : {name}（{count}個）", en: "Selected: {name} ({count})" },
            filtered: { ja: "{count}個中{shown}個のシンボル", en: "{shown} of {count} symbols" },
            switched: { ja: "差し替え（{count}個） : {name}", en: "Switched {count}: {name}" },
            noSwitch: { ja: "差し替えるインスタンスがありません", en: "No instances to switch" },
            merged: { ja: "{count}個を統合（差し替え：{switched}個）", en: "Merged {count} (switched {switched})" },
            mergedPartly: { ja: "{count}個を統合、{failed}個は残しました", en: "Merged {count}, kept {failed}" },
            noDuplicate: { ja: "重複したシンボルはありません", en: "No duplicate symbols" },
            finding: { ja: "重複を調べています...", en: "Looking for duplicates..." },
            replaced: { ja: "置換（{count}個） : {name}", en: "Replaced {count}: {name}" },
            scriptMissing: { ja: "{name}が見つかりません", en: "{name} was not found" },
            anchorsPlaced: { ja: "アンカーに配置（{count}個） : {name}", en: "To anchors {count}: {name}" },
            resetDone: { ja: "変形をリセット（{count}個）", en: "Reset {count}" },
            resetOpacityDone: { ja: "変形と不透明度をリセット（{count}個）", en: "Reset {count} with opacity" },
            noAnchor: { ja: "アンカーポイントを選択してください", en: "Select anchor points" },
            noInstance: { ja: "シンボルを選択してください", en: "Select a symbol" },
            unusedDeleted: { ja: "未使用項目を削除（{count}個）", en: "Deleted {count} unused" },
            noUnused: { ja: "未使用のシンボルはありません", en: "No unused symbols" },
            textReplaced: { ja: "テキストを置換 : {name}", en: "Replaced text: {name}" },
            noText: { ja: "シンボルの中に、テキストがありません", en: "No text in the symbols" },
            renamed: { ja: "名前を変更（{count}個）", en: "Renamed {count}" },
            sameSelected: { ja: "共通のインスタンスを選択（{count}個）", en: "Selected {count} instances" },
            noMatch: { ja: "選択できるインスタンスがありません", en: "No instances to select" },
            noSelection: { ja: "オブジェクトを選択してください", en: "Select objects" },
            placed: { ja: "配置 : {name}", en: "Placed: {name}" },
            noDocument: { ja: "ドキュメントを開いて［更新］をクリック", en: "Open a document and click Refresh" },
            noSymbol: { ja: "このドキュメントには、シンボルがありません", en: "This document has no symbols" },
            otherDocument: { ja: "別のドキュメントです。［更新］をクリック", en: "The document has changed. Click Refresh" },
            symbolMissing: { ja: "シンボルがありません。［更新］をクリック", en: "Symbol not found. Click Refresh" },
            layerLocked: { ja: "選択中のレイヤーが、ロックまたは非表示です", en: "The active layer is locked or hidden" },
            failed: { ja: "エラー : {message}", en: "Error: {message}" }
        }
    };

    // =========================================
    // 設定の保存 / Saved settings
    // =========================================

    // 設定の保存（再利用パーツ） / Settings store (reusable)

    var SETTINGS_STORE_FOLDER_NAME = "illustrator-scripts"; /* Folder.userData の下に作るフォルダー / folder created under Folder.userData */
    var SETTINGS_STORE_MAX_DEPTH = 32;                                /* 入れ子の上限（循環参照よけ）/ nesting limit (guards against cycles) */

    /**
     * 設定の保存先を作る。寿命は "session"（Illustrator の終了まで）か "persistent"（ファイルに保存）
     * @param {string} storeName - 保存名（ふつうは SCRIPT_NAME）。ファイル名と $.global のキーに使う
     * @param {string} lifetime - "session" または "persistent"
     * @param {Object} [storeOptions] - { legacy: function () → 旧形式の保存値のオブジェクト|null }
     * @returns {{load: Function, save: Function, clear: Function}} 読み込み・保存・消去の関数
     */
    function createSettingsStore(storeName, lifetime, storeOptions) {
        var isPersistent = (lifetime === "persistent");
        var legacyReader = (storeOptions && typeof storeOptions.legacy === "function") ? storeOptions.legacy : null;
        var safeStoreName = String(storeName).replace(/[\\\/:*?"<>|]/g, "_");
        var sessionKey = "__" + safeStoreName + "_Settings";
        var settingsFile = isPersistent
            ? new File(Folder.userData + "/" + SETTINGS_STORE_FOLDER_NAME + "/" + safeStoreName + ".json")
            : null;

        /**
         * 保存してある文字列を返す
         * @returns {string|null} 保存文字列。1度も保存していなければ null
         */
        function readStoredText() {
            if (!isPersistent) {
                return (typeof $.global[sessionKey] === "string") ? $.global[sessionKey] : null;
            }
            return settingsStoreReadTextFile(settingsFile);
        }

        /**
         * 文字列を保存する
         * @param {string} storedText - 保存する文字列
         * @returns {boolean} 保存できたら true
         */
        function writeStoredText(storedText) {
            if (!isPersistent) {
                $.global[sessionKey] = storedText;
                return true;
            }
            return settingsStoreWriteTextFile(settingsFile, storedText);
        }

        /**
         * 保存値を読み込み、既定値と突き合わせて返す（型の合わない値・知らない項目は捨てる）
         * @param {Object} defaultSettings - 既定値
         * @returns {Object} 設定（毎回新しいオブジェクト）
         */
        function load(defaultSettings) {
            var savedSettings = null;
            try {
                var storedText = readStoredText();
                if (storedText !== null) {
                    savedSettings = settingsStoreParse(storedText);
                } else if (legacyReader) {
                    savedSettings = legacyReader();
                }
            } catch (e) {
                $.writeln("SettingsStore.load(" + storeName + "): " + e);
                savedSettings = null;
            }
            return settingsStoreMerge(defaultSettings, savedSettings);
        }

        /**
         * 設定を保存する
         * @param {Object} settingValues - 保存する値
         * @returns {boolean} 保存できたら true
         */
        function save(settingValues) {
            try {
                return writeStoredText(settingsStoreSerialize(settingValues, "", 0));
            } catch (e) {
                $.writeln("SettingsStore.save(" + storeName + "): " + e);
                return false;
            }
        }

        /**
         * 保存を消す。旧形式を読み継ぐストアでは空の保存を書き、旧設定が戻らないようにする
         * @returns {boolean} 消せたら true
         */
        function clear() {
            if (legacyReader) return writeStoredText("{}");
            if (!isPersistent) {
                try { delete $.global[sessionKey]; } catch (e) { $.global[sessionKey] = undefined; }
                return true;
            }
            try {
                return settingsFile.exists ? settingsFile.remove() : true;
            } catch (e) {
                $.writeln("SettingsStore.clear(" + storeName + "): " + e);
                return false;
            }
        }

        return { load: load, save: save, clear: clear };
    }

    /**
     * 旧形式の設定ファイルを読む（key=value の行 / toSource / JSON を自動判別。eval は使わない）
     * @param {File|string} legacyFileOrPath - 旧ファイルかそのパス
     * @returns {Object|null} 読み込んだ値（key=value は値がすべて文字列）。無い・読めないときは null
     */
    function readSettingsLegacyFile(legacyFileOrPath) {
        try {
            var legacyFile = (legacyFileOrPath instanceof File) ? legacyFileOrPath : new File(legacyFileOrPath);
            var legacyText = settingsStoreReadTextFile(legacyFile);
            return (legacyText === null) ? null : settingsStoreParseLegacyText(legacyText);
        } catch (e) {
            $.writeln("readSettingsLegacyFile: " + e);
            return null;
        }
    }

    /**
     * app.preferences に文字列で保存していた旧設定を読む（形式は readSettingsLegacyFile と同じく自動判別）
     * @param {string} preferenceKey - 環境設定のキー
     * @returns {Object|null} 読み込んだ値。無い・読めないときは null
     */
    function readSettingsLegacyPreference(preferenceKey) {
        try {
            var legacyText = app.preferences.getStringPreference(preferenceKey);
            if (!legacyText) return null;
            return settingsStoreParseLegacyText(String(legacyText));
        } catch (e) {
            $.writeln("readSettingsLegacyPreference: " + e);
            return null;
        }
    }

    /**
     * テキストファイルを UTF-8 で読む
     * @param {File} textFile - 読むファイル
     * @returns {string|null} 中身。ファイルが無ければ null
     */
    function settingsStoreReadTextFile(textFile) {
        if (!textFile.exists) return null;
        textFile.encoding = "UTF-8";
        if (!textFile.open("r")) throw new Error("cannot open " + textFile.fsName);
        try {
            return textFile.read().replace(/^\uFEFF/, "");
        } finally {
            textFile.close();
        }
    }

    /**
     * テキストファイルを UTF-8 で書く（フォルダーが無ければ作る）
     * @param {File} textFile - 書くファイル
     * @param {string} fileText - 中身
     * @returns {boolean} 書けたら true
     */
    function settingsStoreWriteTextFile(textFile, fileText) {
        try {
            var parentFolder = textFile.parent;
            if (!parentFolder.exists && !parentFolder.create()) throw new Error("cannot create " + parentFolder.fsName);
            textFile.encoding = "UTF-8";
            textFile.lineFeed = "Unix";
            if (!textFile.open("w")) throw new Error("cannot open " + textFile.fsName);
            try {
                textFile.write(fileText);
            } finally {
                textFile.close();
            }
            return true;
        } catch (e) {
            $.writeln("SettingsStore write: " + e);
            return false;
        }
    }

    /**
     * 値が配列か
     * @param {*} checkedValue - 調べる値
     * @returns {boolean} 配列なら true
     */
    function settingsStoreIsArray(checkedValue) {
        return Object.prototype.toString.call(checkedValue) === "[object Array]";
    }

    /**
     * 値が素のオブジェクト（{ } で作ったもの）か
     * @param {*} checkedValue - 調べる値
     * @returns {boolean} 素のオブジェクトなら true
     */
    function settingsStoreIsPlainObject(checkedValue) {
        return checkedValue !== null && typeof checkedValue === "object"
            && Object.prototype.toString.call(checkedValue) === "[object Object]"
            && checkedValue.constructor === Object;
    }

    /**
     * 文字列を JSON の文字列リテラルにする（ASCII 以外は \uXXXX にして、文字コードの取り違えに強くする）
     * @param {string} sourceText - 文字列
     * @returns {string} 引用符つきの文字列
     */
    function settingsStoreQuote(sourceText) {
        var quotedText = "\"";
        for (var i = 0; i < sourceText.length; i++) {
            var charCode = sourceText.charCodeAt(i);
            var oneChar = sourceText.charAt(i);
            if (oneChar === "\"" || oneChar === "\\") quotedText += "\\" + oneChar;
            else if (oneChar === "\n") quotedText += "\\n";
            else if (oneChar === "\r") quotedText += "\\r";
            else if (oneChar === "\t") quotedText += "\\t";
            else if (charCode < 0x20 || charCode > 0x7E) quotedText += "\\u" + ("0000" + charCode.toString(16)).slice(-4);
            else quotedText += oneChar;
        }
        return quotedText + "\"";
    }

    /**
     * 値を JSON の文字列にする（オブジェクトは1項目1行、中身が値だけの配列は1行）。
     * undefined・関数・DOM オブジェクトは項目ごと省き、配列の中では null にする。有限でない数値は null
     * @param {*} sourceValue - 値
     * @param {string} indentText - 今の字下げ
     * @param {number} depth - 入れ子の深さ
     * @returns {string|undefined} JSON の文字列。書けない値は undefined
     */
    function settingsStoreSerialize(sourceValue, indentText, depth) {
        if (depth > SETTINGS_STORE_MAX_DEPTH) throw new Error("settings are nested too deeply");
        if (sourceValue === null) return "null";
        var valueType = typeof sourceValue;
        if (valueType === "boolean") return sourceValue ? "true" : "false";
        if (valueType === "number") return isFinite(sourceValue) ? String(sourceValue) : "null";
        if (valueType === "string") return settingsStoreQuote(sourceValue);
        var innerIndent = indentText + "  ";
        var itemTexts = [];
        var i;
        if (settingsStoreIsArray(sourceValue)) {
            var hasNested = false;
            for (i = 0; i < sourceValue.length; i++) {
                var itemText = settingsStoreSerialize(sourceValue[i], innerIndent, depth + 1);
                itemTexts.push(itemText === undefined ? "null" : itemText);
                if (sourceValue[i] !== null && typeof sourceValue[i] === "object") hasNested = true;
            }
            if (!itemTexts.length) return "[]";
            if (!hasNested) return "[" + itemTexts.join(", ") + "]";
            return "[\n" + innerIndent + itemTexts.join(",\n" + innerIndent) + "\n" + indentText + "]";
        }
        if (settingsStoreIsPlainObject(sourceValue)) {
            for (var key in sourceValue) {
                if (!sourceValue.hasOwnProperty(key)) continue;
                var memberText = settingsStoreSerialize(sourceValue[key], innerIndent, depth + 1);
                if (memberText !== undefined) itemTexts.push(settingsStoreQuote(key) + ": " + memberText);
            }
            if (!itemTexts.length) return "{}";
            return "{\n" + innerIndent + itemTexts.join(",\n" + innerIndent) + "\n" + indentText + "}";
        }
        return undefined; /* 関数・DOM オブジェクトなど / functions, DOM objects, etc. */
    }

    /**
     * JSON（と toSource の出力）を読む。eval は使わない。
     * キーの引用符なし・'…' の文字列・全体の ( ) ・末尾のカンマ・(void 0) も受け付ける
     * @param {string} sourceText - 読む文字列
     * @returns {*} 読み込んだ値
     */
    function settingsStoreParse(sourceText) {
        var readPos = 0;
        var textLength = sourceText.length;

        /**
         * 読み取り位置で失敗を知らせる
         * @param {string} reasonText - 理由
         * @returns {void}
         */
        function fail(reasonText) {
            throw new Error("settings parse error at " + readPos + ": " + reasonText);
        }

        /**
         * 空白を読み飛ばす
         * @returns {void}
         */
        function skipSpaces() {
            while (readPos < textLength && /\s/.test(sourceText.charAt(readPos))) readPos++;
        }

        /**
         * 識別子（英数字・_・$）を読む
         * @returns {string} 識別子。無ければ空文字
         */
        function readWord() {
            var startPos = readPos;
            while (readPos < textLength && /[\w$]/.test(sourceText.charAt(readPos))) readPos++;
            return sourceText.substring(startPos, readPos);
        }

        /**
         * 引用符で囲んだ文字列を読む（" と ' のどちらでも）
         * @returns {string} 文字列
         */
        function readString() {
            var quoteChar = sourceText.charAt(readPos++);
            var resultText = "";
            while (readPos < textLength) {
                var oneChar = sourceText.charAt(readPos++);
                if (oneChar === quoteChar) return resultText;
                if (oneChar !== "\\") { resultText += oneChar; continue; }
                var escapeChar = sourceText.charAt(readPos++);
                if (escapeChar === "n") resultText += "\n";
                else if (escapeChar === "r") resultText += "\r";
                else if (escapeChar === "t") resultText += "\t";
                else if (escapeChar === "b") resultText += "\b";
                else if (escapeChar === "f") resultText += "\f";
                else if (escapeChar === "v") resultText += "\v";
                else if (escapeChar === "0") resultText += "\0";
                else if (escapeChar === "u" || escapeChar === "x") {
                    var hexLength = (escapeChar === "u") ? 4 : 2;
                    var hexText = sourceText.substr(readPos, hexLength);
                    if (!new RegExp("^[0-9A-Fa-f]{" + hexLength + "}$").test(hexText)) fail("bad escape");
                    resultText += String.fromCharCode(parseInt(hexText, 16));
                    readPos += hexLength;
                } else resultText += escapeChar;
            }
            fail("unterminated string");
        }

        /**
         * 値を1つ読む
         * @param {number} depth - 入れ子の深さ
         * @returns {*} 値
         */
        function readValue(depth) {
            if (depth > SETTINGS_STORE_MAX_DEPTH) fail("nested too deeply");
            skipSpaces();
            var oneChar = sourceText.charAt(readPos);
            if (oneChar === "{") return readObject(depth);
            if (oneChar === "[") return readArray(depth);
            if (oneChar === "\"" || oneChar === "'") return readString();
            if (oneChar === "(") {
                readPos++;
                var innerValue = readValue(depth + 1);
                skipSpaces();
                if (sourceText.charAt(readPos) !== ")") fail("expected )");
                readPos++;
                return innerValue;
            }
            var numberMatch = /^-?(\d+\.?\d*|\.\d+)([eE][+\-]?\d+)?/.exec(sourceText.substring(readPos, readPos + 64));
            if (numberMatch) {
                readPos += numberMatch[0].length;
                return Number(numberMatch[0]);
            }
            var wordText = readWord();
            if (wordText === "true") return true;
            if (wordText === "false") return false;
            if (wordText === "null") return null;
            if (wordText === "NaN") return NaN;
            if (wordText === "Infinity") return Infinity;
            if (wordText === "void") { readValue(depth + 1); return undefined; } /* toSource の (void 0) */
            fail("unexpected " + (wordText || oneChar || "end of text"));
        }

        /**
         * 配列を読む
         * @param {number} depth - 入れ子の深さ
         * @returns {Array} 配列
         */
        function readArray(depth) {
            var resultArray = [];
            readPos++;
            skipSpaces();
            while (sourceText.charAt(readPos) !== "]") {
                resultArray.push(readValue(depth + 1));
                skipSpaces();
                if (sourceText.charAt(readPos) === ",") { readPos++; skipSpaces(); continue; }
                if (sourceText.charAt(readPos) !== "]") fail("expected , or ]");
            }
            readPos++;
            return resultArray;
        }

        /**
         * オブジェクトを読む（__proto__ のキーは捨てる）
         * @param {number} depth - 入れ子の深さ
         * @returns {Object} オブジェクト
         */
        function readObject(depth) {
            var resultObject = {};
            readPos++;
            skipSpaces();
            while (sourceText.charAt(readPos) !== "}") {
                var keyChar = sourceText.charAt(readPos);
                var memberKey = (keyChar === "\"" || keyChar === "'") ? readString() : readWord();
                if (memberKey === "") fail("expected a key");
                skipSpaces();
                if (sourceText.charAt(readPos) !== ":") fail("expected :");
                readPos++;
                var memberValue = readValue(depth + 1);
                if (memberKey !== "__proto__") resultObject[memberKey] = memberValue;
                skipSpaces();
                if (sourceText.charAt(readPos) === ",") { readPos++; skipSpaces(); continue; }
                if (sourceText.charAt(readPos) !== "}") fail("expected , or }");
            }
            readPos++;
            return resultObject;
        }

        var parsedValue = readValue(0);
        skipSpaces();
        if (readPos < textLength) fail("unexpected text after the value");
        return parsedValue;
    }

    /**
     * 旧形式の文字列を読む。{ [ ( で始まれば JSON / toSource、それ以外は key=value の行とみなす
     * @param {string} legacyText - 旧形式の文字列
     * @returns {Object|null} 読み込んだ値
     */
    function settingsStoreParseLegacyText(legacyText) {
        var trimmedText = legacyText.replace(/^\uFEFF/, "").replace(/^\s+|\s+$/g, "");
        if (trimmedText === "") return null;
        if (/^[\{\[\(]/.test(trimmedText)) return settingsStoreParse(trimmedText);
        var keyValues = {};
        var textLines = trimmedText.split(/\r\n|\r|\n/);
        for (var i = 0; i < textLines.length; i++) {
            var separatorIndex = textLines[i].indexOf("=");
            if (separatorIndex < 1) continue;
            var lineKey = textLines[i].substring(0, separatorIndex).replace(/^\s+|\s+$/g, "");
            if (lineKey !== "" && lineKey !== "__proto__") keyValues[lineKey] = textLines[i].substring(separatorIndex + 1);
        }
        return keyValues;
    }

    /**
     * 値を深くコピーする（素のデータだけ。関数・DOM オブジェクトは null）
     * @param {*} sourceValue - コピー元
     * @returns {*} コピー
     */
    function settingsStoreClone(sourceValue) {
        if (sourceValue === null || typeof sourceValue !== "object") {
            return (typeof sourceValue === "function" || sourceValue === undefined) ? null : sourceValue;
        }
        var i;
        if (settingsStoreIsArray(sourceValue)) {
            var arrayCopy = [];
            for (i = 0; i < sourceValue.length; i++) arrayCopy.push(settingsStoreClone(sourceValue[i]));
            return arrayCopy;
        }
        if (!settingsStoreIsPlainObject(sourceValue)) return null;
        var objectCopy = {};
        for (var key in sourceValue) {
            if (sourceValue.hasOwnProperty(key)) objectCopy[key] = settingsStoreClone(sourceValue[key]);
        }
        return objectCopy;
    }

    /**
     * 保存値を既定値と突き合わせる。型は既定値に合わせ、合わなければ既定値を使う。
     * 既定値が {} か null なら中身を問わず受け取り、配列は配列なら受け取る。既定値に無い項目は捨てる
     * @param {*} defaultValue - 既定値
     * @param {*} savedValue - 保存値
     * @returns {*} 突き合わせた値（新しいオブジェクト）
     */
    function settingsStoreMerge(defaultValue, savedValue) {
        if (defaultValue === null || defaultValue === undefined) {
            return (savedValue === undefined) ? null : settingsStoreClone(savedValue);
        }
        var defaultType = typeof defaultValue;
        var savedType = typeof savedValue;
        if (defaultType === "boolean") {
            if (savedType === "boolean") return savedValue;
            if (savedValue === 1 || savedValue === "1" || savedValue === "true") return true;
            if (savedValue === 0 || savedValue === "0" || savedValue === "false") return false;
            return defaultValue;
        }
        if (defaultType === "number") {
            if (savedType === "number" && isFinite(savedValue)) return savedValue;
            if (savedType === "string" && /\S/.test(savedValue)) {
                var parsedNumber = Number(savedValue);
                if (isFinite(parsedNumber)) return parsedNumber;
            }
            return defaultValue;
        }
        if (defaultType === "string") {
            if (savedType === "string") return savedValue;
            if (savedType === "number" && isFinite(savedValue)) return String(savedValue);
            if (savedType === "boolean") return String(savedValue);
            return defaultValue;
        }
        if (settingsStoreIsArray(defaultValue)) {
            return settingsStoreClone(settingsStoreIsArray(savedValue) ? savedValue : defaultValue);
        }
        if (defaultType === "object") {
            var savedIsObject = settingsStoreIsPlainObject(savedValue);
            var hasDefaultKeys = false;
            var mergedObject = {};
            for (var key in defaultValue) {
                if (!defaultValue.hasOwnProperty(key)) continue;
                hasDefaultKeys = true;
                mergedObject[key] = settingsStoreMerge(defaultValue[key], savedIsObject ? savedValue[key] : undefined);
            }
            /* 既定値が {} なら自由な入れ物として中身ごと受け取る / an empty default {} is a free-form map */
            if (!hasDefaultKeys && savedIsObject) return settingsStoreClone(savedValue);
            return mergedObject;
        }
        return defaultValue;
    }

    // 設定の保存（再利用パーツ）ここまで / End of the reusable settings store

    // キーボードショートカット（再利用パーツ） / Keyboard shortcuts (reusable)

    /* 入力中はショートカットを止めるコントロールの種類 / Control types that swallow keys while focused */
    var KEY_SHORTCUT_TYPING_TYPES = { edittext: true, dropdownlist: true, listbox: true };

    /* 修飾キーの並び順（キーの表記をそろえる）/ Canonical order of modifiers in a key spec */
    var KEY_SHORTCUT_MODIFIERS = ["SHIFT", "ALT", "CMD"];

    /* 修飾キーの別名 / Aliases accepted for the modifiers */
    var KEY_SHORTCUT_MODIFIER_ALIASES = {
        SHIFT: "SHIFT",
        ALT: "ALT", OPTION: "ALT", OPT: "ALT",
        CMD: "CMD", COMMAND: "CMD", META: "CMD", CTRL: "CMD", CONTROL: "CMD"
    };

    /**
     * キーの指定（"Shift+R" など）を、照合用の表記（"SHIFT+R"）にそろえる
     * @param {string} keySpec - キーの指定。修飾キーは "Shift+" / "Alt+" / "Cmd+" を前に付ける
     * @returns {string} 照合用の表記（大文字、修飾キーは SHIFT → ALT → CMD の順）
     */
    function normalizeKeyShortcutSpec(keySpec) {
        var specParts = String(keySpec).split("+");
        var baseKey = specParts.pop().toUpperCase();
        var modifierFlags = {};
        for (var i = 0; i < specParts.length; i++) {
            var modifierName = KEY_SHORTCUT_MODIFIER_ALIASES[specParts[i].toUpperCase()];
            if (modifierName) modifierFlags[modifierName] = true;
        }
        return buildKeyShortcutSpec(modifierFlags, baseKey);
    }

    /**
     * 修飾キーの状態とキー名から照合用の表記を組み立てる
     * @param {Object} modifierFlags - { SHIFT: true, ALT: true, CMD: true } のうち押されているもの
     * @param {string} baseKey - 大文字のキー名
     * @returns {string} 照合用の表記
     */
    function buildKeyShortcutSpec(modifierFlags, baseKey) {
        var specText = "";
        for (var i = 0; i < KEY_SHORTCUT_MODIFIERS.length; i++) {
            if (modifierFlags[KEY_SHORTCUT_MODIFIERS[i]]) specText += KEY_SHORTCUT_MODIFIERS[i] + "+";
        }
        return specText + baseKey;
    }

    /**
     * keydown イベントから照合用の表記を作る。修飾キーはイベントと keyboardState の両方を見る
     * @param {Object} keyEvent - keydown イベント
     * @returns {string} 照合用の表記。キー名が無いときは空文字
     */
    function readKeyShortcutSpec(keyEvent) {
        if (!keyEvent || !keyEvent.keyName) return "";
        var keyboardState = {};
        try { keyboardState = ScriptUI.environment.keyboardState; } catch (e) { }
        var modifierFlags = {
            SHIFT: !!(keyEvent.shiftKey || keyboardState.shiftKey),
            ALT: !!(keyEvent.altKey || keyboardState.altKey),
            CMD: !!(keyEvent.metaKey || keyEvent.ctrlKey || keyboardState.metaKey || keyboardState.ctrlKey)
        };
        return buildKeyShortcutSpec(modifierFlags, String(keyEvent.keyName).toUpperCase());
    }

    /**
     * コントロールが押せる状態か（自分と親がすべて有効で表示中か）を返す
     * @param {Object} control - コントロール
     * @returns {boolean} 押せるなら true
     */
    function isKeyShortcutControlUsable(control) {
        for (var node = control; node; node = node.parent) {
            if (node.enabled === false) return false;
            /* モーダルのダイアログは表示中も visible が false なので、ウィンドウ自体の visible は見ない
               A modal dialog reports visible=false even while shown, so ignore it on the window itself */
            var isWindow = node.type === "dialog" || node.type === "palette" || node.type === "window";
            if (!isWindow && node.visible === false) return false;
        }
        return true;
    }

    /**
     * キーを受けたコントロールが、文字を入力する欄か
     * @param {Object} focusedControl - イベントの発生元
     * @param {Object[]} numericFields - 数値だけの欄（ショートカットを効かせる）
     * @returns {boolean} 入力中としてショートカットを止めるなら true
     */
    function isKeyShortcutTypingTarget(focusedControl, numericFields) {
        if (!focusedControl || !KEY_SHORTCUT_TYPING_TYPES[focusedControl.type]) return false;
        for (var i = 0; i < numericFields.length; i++) {
            if (numericFields[i] === focusedControl) return false;
        }
        return true;
    }

    /**
     * コントロールをクリックしたときと同じ動作をする
     * ラジオは同じ親のラジオを外して選び、チェックボックスは反転してから onClick を呼ぶ
     * @param {Object} control - ラジオボタン・チェックボックス・ボタンなど
     * @returns {void}
     */
    function pressKeyShortcutControl(control) {
        if (control.type === "radiobutton") {
            /* 同じ親の直下だけが排他になるので、クリックと同じく兄弟を外す / Clear siblings like a click would */
            var siblings = control.parent ? control.parent.children : [];
            for (var i = 0; i < siblings.length; i++) {
                if (siblings[i] !== control && siblings[i].type === "radiobutton") siblings[i].value = false;
            }
            control.value = true;
        } else if (control.type === "checkbox") {
            control.value = !control.value;
        }
        if (typeof control.onClick === "function") {
            control.onClick.call(control);
        } else if (control.type === "button" && typeof control.notify === "function") {
            /* onClick の無い OK・キャンセルは notify で既定の動作（閉じる）を起こす / Let default buttons close the dialog */
            control.notify("onClick");
        }
    }

    /**
     * 1つのショートカットを実行する
     * @param {Object|Function} shortcutTarget - コントロール、または関数
     * @param {Object} keyEvent - keydown イベント
     * @returns {boolean} キーを使ったなら true（false なら文字をそのまま通す）
     */
    function runKeyShortcutTarget(shortcutTarget, keyEvent) {
        var targetControl = shortcutTarget;
        if (typeof shortcutTarget === "function") {
            var runResult = shortcutTarget(keyEvent);
            if (runResult === false || runResult === null) return false;
            if (!runResult || typeof runResult !== "object" || !runResult.type) return true;
            targetControl = runResult;
        }
        /* 無効なコントロールのキーも使ったことにして、数値欄へ文字を入れない / Consume the key even when disabled */
        if (isKeyShortcutControlUsable(targetControl)) pressKeyShortcutControl(targetControl);
        return true;
    }

    /**
     * キーの指定に修飾キーの表示名を当てて、ツールチップ用の表記にする
     * @param {string} normalizedSpec - 照合用の表記（"SHIFT+R" など）
     * @returns {string} 表示用の表記（"Shift+R" など）
     */
    function formatKeyShortcutLabel(normalizedSpec) {
        var isMac = ($.os.indexOf("Mac") === 0);
        var displayNames = { SHIFT: "Shift", ALT: isMac ? "Option" : "Alt", CMD: isMac ? "Cmd" : "Ctrl" };
        var specParts = normalizedSpec.split("+");
        var baseKey = specParts.pop();
        var labelText = "";
        for (var i = 0; i < specParts.length; i++) labelText += displayNames[specParts[i]] + "+";
        if (baseKey.length > 1) baseKey = baseKey.charAt(0) + baseKey.substring(1).toLowerCase();
        return labelText + baseKey;
    }

    /**
     * コントロールのツールチップの末尾にキーを足す（すでに書いてあれば足さない）
     * @param {Object} control - コントロール
     * @param {string} normalizedSpec - 照合用の表記
     * @returns {void}
     */
    function appendKeyShortcutToTip(control, normalizedSpec) {
        var keyLabel = formatKeyShortcutLabel(normalizedSpec);
        var currentTip = control.helpTip ? String(control.helpTip) : "";
        if (currentTip.indexOf("（" + keyLabel) >= 0 || currentTip.indexOf("(" + keyLabel) >= 0) return;
        var keySuffix = (uiLang === "ja") ? "（" + keyLabel + "）" : " (" + keyLabel + ")";
        control.helpTip = currentTip ? currentTip + keySuffix : keyLabel;
    }

    /**
     * ダイアログ・パレットに文字キーのショートカットを付ける
     * @param {Window} targetWindow - キーを受けるダイアログ・パレット
     * @param {Object} shortcutMap - { "L": ラジオ, "Shift+R": ボタン, "G": 関数, "Escape": { target: 関数, inFields: true } }
     * @param {Object} [shortcutOptions] - numericFields（数値だけの欄の配列）/ afterKey（キーを使ったあとに呼ぶ関数）/ showInTip（ツールチップにキーを足す）
     * @returns {Object} 照合用の表記 → { target, inFields } の表（テスト・デバッグ用）
     */
    function addKeyShortcuts(targetWindow, shortcutMap, shortcutOptions) {
        var shortcutSettings = shortcutOptions || {};
        var numericFields = shortcutSettings.numericFields || [];
        var bindingTable = {};

        for (var keySpec in shortcutMap) {
            if (!shortcutMap.hasOwnProperty(keySpec)) continue;
            var mapEntry = shortcutMap[keySpec];
            if (!mapEntry) continue;
            var isWrapped = (typeof mapEntry === "object" && !mapEntry.type && mapEntry.target);
            var normalizedSpec = normalizeKeyShortcutSpec(keySpec);
            bindingTable[normalizedSpec] = {
                target: isWrapped ? mapEntry.target : mapEntry,
                inFields: !!(isWrapped && mapEntry.inFields)
            };
            var tipControl = bindingTable[normalizedSpec].target;
            if (shortcutSettings.showInTip && typeof tipControl === "object" && tipControl.type) {
                appendKeyShortcutToTip(tipControl, normalizedSpec);
            }
        }

        /* キャプチャで受けて、数値欄に文字が入る前に止める / Capture phase keeps the letter out of numeric fields */
        targetWindow.addEventListener("keydown", function (keyEvent) {
            var binding = bindingTable[readKeyShortcutSpec(keyEvent)];
            if (!binding) return;
            if (!binding.inFields && isKeyShortcutTypingTarget(keyEvent.target, numericFields)) return;
            if (!runKeyShortcutTarget(binding.target, keyEvent)) return;
            if (keyEvent.preventDefault) keyEvent.preventDefault();
            if (typeof shortcutSettings.afterKey === "function") shortcutSettings.afterKey(keyEvent);
        }, true);

        return bindingTable;
    }

    // キーボードショートカット（再利用パーツ）ここまで / End of the reusable keyboard shortcuts

    // =========================================
    // パレット / Palette
    // =========================================

    /* 開いたままのパレットは、閉じてから作り直す / close a palette left open, then build a new one */
    if ($.global[PALETTE_GLOBAL_KEY]) {
        try {
            $.global[PALETTE_GLOBAL_KEY].close();
        } catch (e) { /* すでに破棄されている / already gone */ }
        $.global[PALETTE_GLOBAL_KEY] = null;
    }
    if (!$.global[JOBS_GLOBAL_KEY]) $.global[JOBS_GLOBAL_KEY] = [];

    /* 表示、背景、パレットの位置を、Illustrator を終了するまで覚える / remember the view, backdrop and position until Illustrator quits */
    var settingsStore = createSettingsStore(SCRIPT_NAME, "session");
    var settings = settingsStore.load({ sampleView: DEFAULT_SAMPLE_VIEW, backdrop: DEFAULT_BACKDROP, location: [] });
    showSymbolPalette();

    /**
     * パレットを作って表示し、シンボルを読み込む
     * @returns {void}
     */
    function showSymbolPalette() {
        var symbolNames = [];
        var symbolImages = [];      /* 見本の画像（symbolNames と同じ順）/ sample images, in the order of symbolNames */
        var shownIndexes = [];      /* 絞り込んで見せているシンボルの番号（symbolNames の中での位置）/ indexes of the symbols left by the filter */
        var pickedSymbolIndex = -1; /* 見本で選んだシンボルの番号 / index of the symbol picked in the samples */
        var documentKey = "";       /* 見本を読み込んだドキュメントの名前（エンコード済み）/ encoded name of the document the samples came from */
        var sampleFolder = null;    /* 今の見本の画像を置いたフォルダー / folder that holds the current sample images */
        var isLoading = false;
        var isChecking = false;
        var isWorking = false;      /* ボタンの処理で、作業用のドキュメントやレイヤーを使っている間 / while a button's work uses a throwaway document or layer */
        var waitingAction = null;   /* 読み込みや変更の確認が終わるのを待っている処理 / work held until loading or checking ends */
        var isClosed = false;
        var statusAfterLoad = null; /* 読み込みのあとに、シンボルの数の代わりに出す文言 { key, values } / shown instead of the symbol count after the next load */
        var loadedState = null;     /* 読み込んだときのドキュメントとシンボル名（symbolCheckWorker の返した項目）/ document and symbol names at the last load */

        var symbolPalette = new Window("palette", getLabel("dialog.title"));
        $.global[PALETTE_GLOBAL_KEY] = symbolPalette;
        setupWindow(symbolPalette, 8);

        var filterRowGroup = symbolPalette.add("group");
        setupRow(filterRowGroup, ["fill", "top"], 6);
        filterRowGroup.add("statictext", undefined, labelText("fieldLabel.filter"));
        var filterField = filterRowGroup.add("edittext", undefined, "");
        filterField.alignment = ["fill", "center"];
        filterField.helpTip = getLabel("tooltip.filter");
        filterField.onChanging = function () {
            showFilteredSamples();
            showSymbolCount();
        };

        /* Enter でデフォルトボタンの［配置］が動かないようにする / keeps Enter from pressing Place, the default button */
        filterField.addEventListener("keydown", function (keyEvent) {
            if (keyEvent.keyName === "Enter") keyEvent.preventDefault();
        });

        var sampleGrid = addSampleGrid(symbolPalette, function (shownIndex) {
            pickSymbol(shownIndexes[shownIndex]);
            showPickedCount();
        }, function () { usePickedSymbol("place"); });

        var statusText = symbolPalette.add("statictext", undefined, "", { truncate: "end" });
        statusText.alignment = ["fill", "top"];

        var viewRowGroup = symbolPalette.add("group");
        setupRow(viewRowGroup, ["fill", "top"], 6);
        viewRowGroup.margins = [0, VIEW_ROW_TOP_SPACE, 0, 0];
        viewRowGroup.add("statictext", undefined, labelText("fieldLabel.sampleView"));
        for (var viewIndex = 0; viewIndex < SAMPLE_VIEWS.length; viewIndex++) addViewRadio(SAMPLE_VIEWS[viewIndex]);

        var backdropRowGroup = symbolPalette.add("group");
        setupRow(backdropRowGroup, ["fill", "top"], 6);
        backdropRowGroup.add("statictext", undefined, labelText("fieldLabel.backdrop"));
        for (var i = 0; i < SAMPLE_BACKDROPS.length; i++) addBackdropRadio(SAMPLE_BACKDROPS[i]);
        var refreshButton = backdropRowGroup.add("button", undefined, getLabel("button.refresh"));
        refreshButton.alignment = ["right", "center"];
        refreshButton.preferredSize.width = REFRESH_BUTTON_WIDTH;
        refreshButton.helpTip = getLabel("tooltip.refresh");
        refreshButton.onClick = loadSymbols;

        /* 標準機能：Illustrator のシンボルパネルにもある操作 / Standard: also found in Illustrator's Symbols panel */
        var standardPanelGroup = symbolPalette.add("group");
        standardPanelGroup.orientation = "column";
        standardPanelGroup.alignChildren = ["fill", "top"];
        standardPanelGroup.margins = [0, STANDARD_PANEL_TOP_SPACE, 0, 0];
        var standardPanel = addActionPanel(standardPanelGroup, "standard");
        var placeRowGroup = addActionRow(standardPanel);
        var placeButton = addActionButton(placeRowGroup, "place", function () {
            usePickedSymbol(ScriptUI.environment.keyboardState.altKey ? "placeOnArtboard" : "place");
        });
        symbolPalette.defaultElement = placeButton;
        var replaceButton = addActionButton(placeRowGroup, "replace", function () {
            if (ScriptUI.environment.keyboardState.shiftKey) switchSameInstances();
            else usePickedSymbol(ScriptUI.environment.keyboardState.altKey ? "replaceToFit" : "replace");
        });
        addActionButton(placeRowGroup, "reset", function () { resetInstances(ScriptUI.environment.keyboardState.altKey); });
        var registerRowGroup = addActionRow(standardPanel);
        addActionButton(registerRowGroup, "symbolize", function () { runCompanionScript(SYMBOLIZE_SCRIPT, "selection"); });
        addActionButton(registerRowGroup, "breakLink", function () { runCompanionScript(BREAK_LINK_SCRIPT, "instance"); });
        var selectRowGroup = addActionRow(standardPanel);
        addActionButton(selectRowGroup, "selectSame", selectSameInstances);
        addActionButton(selectRowGroup, "deleteUnused", deleteUnusedSymbols);

        /* オプション：シンボルパネルにない操作 / Options: not found in the Symbols panel */
        var optionPanel = addActionPanel(symbolPalette, "option");
        var replaceRowGroup = addActionRow(optionPanel);
        addActionButton(replaceRowGroup, "symbolizeReplace", function () { runCompanionScript(SYMBOLIZE_REPLACE_SCRIPT, "selection"); });
        addActionButton(replaceRowGroup, "symbolList", function () { runCompanionScript(SYMBOL_LIST_SCRIPT, ""); });
        var renameRowGroup = addActionRow(optionPanel);
        addActionButton(renameRowGroup, "rename", renameSymbols);
        var anchorsButton = addActionButton(renameRowGroup, "anchors", function () { usePickedSymbol("anchors"); });
        var textRowGroup = addActionRow(optionPanel);
        addActionButton(textRowGroup, "replaceText", replaceSymbolTexts);
        addActionButton(textRowGroup, "merge", mergeDuplicateSymbols);

        /* パレットは Esc で閉じないので、閉じる処理を割り当てる / palettes do not close on Esc by themselves */
        addKeyShortcuts(symbolPalette, {
            "Escape": { target: function () { symbolPalette.close(); }, inFields: true }
        });
        symbolPalette.onShow = function () {
            if (settings.location.length === 2) symbolPalette.location = settings.location;
        };
        /* ドキュメントやシンボルが変わっていたら、読み込み直す / reload when the document or its symbols have changed */
        symbolPalette.onActivate = checkForChanges;
        /* ここで DOM に触ると Illustrator が落ちるので、ファイルと参照だけを片付ける / touching the DOM here crashes Illustrator */
        symbolPalette.onClose = function () {
            isClosed = true;
            settings.location = [symbolPalette.location[0], symbolPalette.location[1]];
            settingsStore.save(settings);
            removeSampleFolder(sampleFolder);
            $.global[PALETTE_GLOBAL_KEY] = null;
        };

        addVersionFooter(symbolPalette);
        symbolPalette.show();
        loadSymbols();

        /**
         * ボタンをまとめるパネルを1つ作る
         * @param {Window|Group} parent - 追加先
         * @param {string} panelKey - LABELS.panel のキー
         * @returns {Panel} パネル
         */
        function addActionPanel(parent, panelKey) {
            var actionPanel = parent.add("panel", undefined, getLabel("panel." + panelKey));
            setupPanel(actionPanel, ACTION_SPACING);
            actionPanel.margins = ACTION_PANEL_MARGINS;
            return actionPanel;
        }

        /**
         * ボタンを幅いっぱいに並べる行を1つ作る
         * @param {Panel} actionPanel - 追加先のパネル
         * @returns {Group} 行
         */
        function addActionRow(actionPanel) {
            var rowGroup = actionPanel.add("group");
            setupRow(rowGroup, ["fill", "top"], ACTION_SPACING);
            rowGroup.alignChildren = ["fill", "center"];
            return rowGroup;
        }

        /**
         * ツールチップ付きのボタンを1つ作る
         * @param {Group} rowGroup - 追加先の行
         * @param {string} buttonKey - LABELS.button と LABELS.tooltip のキー
         * @param {function(): void} onClick - クリックしたときに呼ぶ関数
         * @returns {Button} ボタン
         */
        function addActionButton(rowGroup, buttonKey, onClick) {
            var actionButton = rowGroup.add("button", undefined, getLabel("button." + buttonKey));
            actionButton.helpTip = getLabel("tooltip." + buttonKey);
            actionButton.onClick = onClick;
            return actionButton;
        }

        /**
         * 見本の大きさを選ぶラジオボタンを1つ作る
         * @param {{key: string}} sampleView - SAMPLE_VIEWS の1つ
         * @returns {void}
         */
        function addViewRadio(sampleView) {
            var viewRadio = viewRowGroup.add("radiobutton", undefined, getLabel("sampleView." + sampleView.key));
            viewRadio.helpTip = getLabel("tooltip.sampleView");
            viewRadio.value = (sampleView.key === settings.sampleView);
            if (viewRadio.value) sampleGrid.setView(sampleView.key);
            viewRadio.onClick = function () {
                settings.sampleView = sampleView.key;
                sampleGrid.setView(sampleView.key);
            };
        }

        /**
         * 見本の背景を選ぶラジオボタンを1つ作る
         * @param {{key: string, color: number[]}} backdrop - SAMPLE_BACKDROPS の1つ
         * @returns {void}
         */
        function addBackdropRadio(backdrop) {
            var backdropRadio = backdropRowGroup.add("radiobutton", undefined, getLabel("backdrop." + backdrop.key));
            backdropRadio.helpTip = getLabel("tooltip.backdrop");
            backdropRadio.value = (backdrop.key === settings.backdrop);
            if (backdropRadio.value) sampleGrid.setBackdrop(backdrop.color);
            backdropRadio.onClick = function () {
                settings.backdrop = backdrop.key;
                sampleGrid.setBackdrop(backdrop.color);
            };
        }

        /**
         * 状態の文言を出す
         * @param {string} statusKey - LABELS.statusText のキー
         * @param {Object} [placeholderValues] - 差し込む値
         * @returns {void}
         */
        function showStatus(statusKey, placeholderValues) {
            statusText.text = getLabel("statusText." + statusKey, placeholderValues);
            statusText.helpTip = statusText.text;
        }

        /**
         * 作業中のドキュメントのシンボルを、メインエンジンで読み込んで並べる
         * @returns {void}
         */
        function loadSymbols() {
            if (isLoading) return;
            isLoading = true;
            refreshButton.enabled = false;
            showStatus("loading");
            symbolPalette.update();
            /* 画像は名前で使い回されることがあるので、読み込むたびに別のフォルダーに置く / a new folder each time, since images may be cached by path */
            var newFolder = new Folder(Folder.temp + "/AnotherSymbolPalette-" + new Date().getTime());
            newFolder.create();
            runInMainEngine(symbolListWorker, "/* @@symbol-list-worker-end@@ */",
                [newFolder.fsName, SAMPLE_SIDE_PT, SAMPLE_RESOLUTION, MAX_SAMPLE_COUNT],
                function (status, resultFields) {
                    if (isClosed) {
                        removeSampleFolder(newFolder);
                        return;
                    }
                    isLoading = false;
                    refreshButton.enabled = true;
                    var previousFolder = sampleFolder;
                    sampleFolder = newFolder;
                    showLoadedSymbols(status, resultFields);
                    removeSampleFolder(previousFolder);
                    loadedState = null;
                    checkForChanges();
                });
        }

        /**
         * ドキュメントの切り替えや、シンボルの追加・削除・名前の変更を調べ、変わっていれば読み込み直す。読み込んだ直後は、今の状態を覚えるだけ
         * @returns {void}
         */
        function checkForChanges() {
            if (isLoading || isChecking || isWorking || isClosed) return;
            isChecking = true;
            runInMainEngine(symbolCheckWorker, "/* @@symbol-check-worker-end@@ */", [],
                function (status, resultFields) {
                    isChecking = false;
                    if (isLoading || isClosed) return;
                    if (status === "OK") {
                        if (loadedState && !isSameState(loadedState, resultFields)) {
                            loadSymbols();
                            return;
                        }
                        loadedState = resultFields;
                    }
                    var heldAction = waitingAction;
                    waitingAction = null;
                    if (heldAction) heldAction();
                });
        }

        /**
         * 読み込みや変更の確認をしている間なら、終わってから実行するように預かる。パレットをクリックすると変更の確認が始まるので、預からないとボタンのクリックが無視されることがある
         * @param {function(): void} action - 実行する処理
         * @returns {boolean} 今は実行できないなら true（ほかのボタンの処理中なら、預からない）
         */
        function holdUntilReady(action) {
            if (isWorking) return true;
            if (!isLoading && !isChecking) return false;
            waitingAction = action;
            return true;
        }

        /**
         * 2つの状態が同じかを返す。名前を読めなかったシンボル（空）は、同じとみなす
         * @param {string[]} stateA - [ドキュメント名, シンボルの数, 名前を ; でつないだもの]
         * @param {string[]} stateB - 比べる状態
         * @returns {boolean} 同じなら true
         */
        function isSameState(stateA, stateB) {
            if (stateA[0] !== stateB[0] || stateA[1] !== stateB[1]) return false;
            var namesA = stateA[2].split(";");
            var namesB = stateB[2].split(";");
            for (var i = 0; i < namesA.length; i++) {
                if (namesA[i] && namesB[i] && namesA[i] !== namesB[i]) return false;
            }
            return true;
        }

        /**
         * 読み込みの結果を見本に反映する
         * @param {string} status - "OK"・"NODOC"・"NOSYMBOL"・"ERROR"
         * @param {string[]} resultFields - 残りの項目。OK では [ドキュメント名, シンボル名を ; でつないだもの]（どちらもエンコード済み）
         * @returns {void}
         */
        function showLoadedSymbols(status, resultFields) {
            /* 同じドキュメントなら、選んでいたシンボルを選び直す / keep the picked symbol when the document is the same */
            var previousName = pickedSymbolIndex >= 0 ? symbolNames[pickedSymbolIndex] : "";
            var previousKey = documentKey;
            var restoredIndex = -1;
            symbolNames = [];
            documentKey = "";
            if (status === "OK") {
                documentKey = resultFields[0];
                var encodedNames = resultFields[1].split(";");
                for (var i = 0; i < encodedNames.length; i++) symbolNames.push(decodeURIComponent(encodedNames[i]));
            }
            symbolImages = [];
            for (var j = 0; j < symbolNames.length; j++) {
                var sampleFile = new File(sampleFolder.fsName + "/s" + j + ".png");
                symbolImages.push(sampleFile.exists ? ScriptUI.newImage(sampleFile) : null);
            }
            for (var k = 0; k < symbolNames.length && previousName && previousKey === documentKey; k++) {
                if (symbolNames[k] === previousName) restoredIndex = k;
            }
            /* 別のドキュメントでは、前の絞り込みを残さない / a filter does not carry over to another document */
            if (previousKey !== documentKey) filterField.text = "";
            pickSymbol(restoredIndex);
            showFilteredSamples();
            if (status === "OK" && statusAfterLoad) showStatus(statusAfterLoad.key, statusAfterLoad.values);
            else if (status === "OK") showSymbolCount();
            else showFailure(status, resultFields);
            statusAfterLoad = null;
        }

        /**
         * 名前に［絞り込み］の文字を含むシンボルだけを、見本に並べる（大文字と小文字は区別しない）。選んでいたシンボルが隠れたら、選択を外す
         * @returns {void}
         */
        function showFilteredSamples() {
            var filterText = filterField.text.toLowerCase();
            var shownNames = [];
            var shownImages = [];
            var shownPickedIndex = -1;
            shownIndexes = [];
            for (var i = 0; i < symbolNames.length; i++) {
                if (filterText && symbolNames[i].toLowerCase().indexOf(filterText) < 0) continue;
                if (i === pickedSymbolIndex) shownPickedIndex = shownIndexes.length;
                shownIndexes.push(i);
                shownNames.push(symbolNames[i]);
                shownImages.push(symbolImages[i]);
            }
            if (shownPickedIndex < 0) pickSymbol(-1);
            sampleGrid.setSamples(shownNames, shownImages, shownPickedIndex);
        }

        /**
         * シンボルの数を出す。絞り込んでいるときは、そのうちいくつを見せているかも出す
         * @returns {void}
         */
        function showSymbolCount() {
            if (filterField.text) showStatus("filtered", { shown: shownIndexes.length, count: symbolNames.length });
            else showStatus("symbolCount", { count: symbolNames.length });
        }

        /**
         * 見本で選んだシンボルを、ドキュメントでいくつ使っているかを数えて出す
         * @returns {void}
         */
        function showPickedCount() {
            if (isLoading || pickedSymbolIndex < 0) return;
            var symbolName = symbolNames[pickedSymbolIndex];
            var pickedText = statusText.text;
            runInMainEngine(symbolCountWorker, "/* @@symbol-count-worker-end@@ */", [documentKey, encodeURIComponent(symbolName)],
                function (status, resultFields) {
                    /* 数えている間に別の文言に変わっていたら、上書きしない / leave a newer message alone */
                    if (isClosed || status !== "OK" || statusText.text !== pickedText) return;
                    showStatus("pickedCount", { name: symbolName, count: resultFields[0] });
                });
        }

        /**
         * 見本で選んだシンボルを覚え、ボタンを使えるようにする
         * @param {number} symbolIndex - シンボルの番号（symbolNames の中での位置）。選んでいなければ -1
         * @returns {void}
         */
        function pickSymbol(symbolIndex) {
            pickedSymbolIndex = symbolIndex;
            placeButton.enabled = replaceButton.enabled = anchorsButton.enabled = (symbolIndex >= 0);
            if (symbolIndex >= 0) showStatus("picked", { name: symbolNames[symbolIndex] });
        }

        /**
         * 見本で選んだシンボルを、ドキュメントに配置する
         * @param {string} mode - "place"（ウィンドウの中央）・"placeOnArtboard"（現在のアートボードの中央）・"replace"（選択したオブジェクトと置き換え）・"replaceToFit"（大きさも合わせて置き換え）・"anchors"（選択したアンカーポイント）
         * @returns {void}
         */
        function usePickedSymbol(mode) {
            if (isLoading || pickedSymbolIndex < 0) return;
            var symbolName = symbolNames[pickedSymbolIndex];
            var doneKeys = { place: "placed", placeOnArtboard: "placed", replace: "replaced", replaceToFit: "replaced", anchors: "anchorsPlaced" };
            runInMainEngine(symbolPlaceWorker, "/* @@symbol-place-worker-end@@ */", [documentKey, encodeURIComponent(symbolName), mode],
                function (status, resultFields) {
                    if (isClosed) return;
                    if (status === "OK") showStatus(doneKeys[mode], { name: symbolName, count: resultFields[0] });
                    else showFailure(status, resultFields);
                });
        }

        /**
         * 選択しているシンボルと共通のインスタンスを、変形を保ったまま、見本で選んだシンボルにすべて差し替える
         * @returns {void}
         */
        function switchSameInstances() {
            if (isLoading || pickedSymbolIndex < 0) return;
            var symbolName = symbolNames[pickedSymbolIndex];
            runInMainEngine(symbolSwitchWorker, "/* @@symbol-switch-worker-end@@ */", [documentKey, encodeURIComponent(symbolName)],
                function (status, resultFields) {
                    if (isClosed) return;
                    if (status === "OK") showStatus("switched", { name: symbolName, count: resultFields[0] });
                    else showFailure(status, resultFields);
                });
        }

        /**
         * 中身が同じシンボルを調べ、ダイアログボックスで確かめてから統合する。見本の画像も比べるので、先に読み込み直す
         * @returns {void}
         */
        function mergeDuplicateSymbols() {
            if (holdUntilReady(mergeDuplicateSymbols)) return;
            waitingAction = findDuplicateSymbols;
            loadSymbols();
        }

        /**
         * 中身が同じシンボルを調べて、ダイアログボックスを開く
         * @returns {void}
         */
        function findDuplicateSymbols() {
            if (holdUntilReady(findDuplicateSymbols)) return;
            isWorking = true; /* 作業用のレイヤーを作るので、その間は変更を調べない / a work layer is added, so hold off change checks */
            showStatus("finding");
            runInMainEngine(symbolDuplicateWorker, "/* @@symbol-duplicate-worker-end@@ */", [documentKey],
                function (status, resultFields) {
                    isWorking = false;
                    if (isClosed) return;
                    if (status !== "OK") {
                        showFailure(status, resultFields);
                        return;
                    }
                    var mergePairs = buildMergePairs(resultFields[0]);
                    if (mergePairs.length === 0) {
                        showStatus("noDuplicate");
                        return;
                    }
                    showSymbolCount();
                    var checkRows = [];
                    for (var i = 0; i < mergePairs.length; i++) {
                        checkRows.push({
                            text: getLabel("mergeDialog.pair", { name: symbolNames[mergePairs[i].removed], kept: symbolNames[mergePairs[i].kept] }),
                            images: [symbolImages[mergePairs[i].removed], symbolImages[mergePairs[i].kept]],
                            isChecked: mergePairs[i].hasSameImage
                        });
                    }
                    var checkedIndexes = null;
                    isWorking = true;
                    try {
                        checkedIndexes = showSymbolCheckDialog(checkRows, getBackdropColor(settings.backdrop), { title: "dialog.merge", message: "mergeDialog.message", all: "mergeDialog.all", button: "button.mergeChecked" });
                    } finally {
                        isWorking = false;
                    }
                    if (!checkedIndexes) return;
                    var checkedPairs = [];
                    for (var j = 0; j < checkedIndexes.length; j++) checkedPairs.push(mergePairs[checkedIndexes[j]]);
                    applyMerge(checkedPairs);
                });
        }

        /**
         * 中身が同じシンボルの組から、消すシンボルと残すシンボルの対を作る。残すのは名前が短いほう（同じ長さなら先のほう）
         * @param {string} encodedEntries - symbolDuplicateWorker の結果（「名前,組の番号,画像で比べるなら1」を ; でつないだもの）
         * @returns {Array<{removed: number, kept: number, hasSameImage: boolean}>} 対。番号は symbolNames の中での位置
         */
        function buildMergePairs(encodedEntries) {
            var mergePairs = [];
            var symbolGroups = [];
            var entries = encodedEntries ? encodedEntries.split(";") : [];
            for (var i = 0; i < entries.length; i++) {
                var entryFields = entries[i].split(",");
                var symbolIndex = findSymbolIndex(decodeURIComponent(entryFields[0]));
                if (symbolIndex < 0) continue;
                var sampleBytes = readSampleBytes(symbolIndex);
                var needsImage = entryFields[2] === "1"; /* 埋め込み画像など、中身を読めないものを含む / holds artwork that scripts cannot read */
                if (needsImage && !sampleBytes) continue;
                var symbolGroup = null;
                for (var g = 0; g < symbolGroups.length && !symbolGroup; g++) {
                    var firstMember = symbolGroups[g][0];
                    if (firstMember.classId === entryFields[1] && (!needsImage || firstMember.bytes === sampleBytes)) symbolGroup = symbolGroups[g];
                }
                if (!symbolGroup) {
                    symbolGroup = [];
                    symbolGroups.push(symbolGroup);
                }
                symbolGroup.push({ index: symbolIndex, classId: entryFields[1], bytes: sampleBytes });
            }
            for (var j = 0; j < symbolGroups.length; j++) {
                var kept = symbolGroups[j][0];
                for (var k = 1; k < symbolGroups[j].length; k++) {
                    if (symbolNames[symbolGroups[j][k].index].length < symbolNames[kept.index].length) kept = symbolGroups[j][k];
                }
                for (var m = 0; m < symbolGroups[j].length; m++) {
                    var member = symbolGroups[j][m];
                    if (member === kept) continue;
                    mergePairs.push({ removed: member.index, kept: kept.index, hasSameImage: member.bytes !== "" && member.bytes === kept.bytes });
                }
            }
            return mergePairs;
        }

        /**
         * 名前からシンボルの番号を探す
         * @param {string} symbolName - シンボルの名前
         * @returns {number} symbolNames の中での位置。なければ -1
         */
        function findSymbolIndex(symbolName) {
            for (var i = 0; i < symbolNames.length; i++) if (symbolNames[i] === symbolName) return i;
            return -1;
        }

        /**
         * 見本の画像ファイルの中身を読む（同じ絵柄かを比べるため）
         * @param {number} symbolIndex - シンボルの番号
         * @returns {string} ファイルの中身。なければ空
         */
        function readSampleBytes(symbolIndex) {
            var sampleFile = new File(sampleFolder.fsName + "/s" + symbolIndex + ".png");
            sampleFile.encoding = "BINARY";
            if (!sampleFile.open("r")) return "";
            var sampleBytes = sampleFile.read();
            sampleFile.close();
            return sampleBytes;
        }

        /**
         * 重複したシンボルを、メインエンジンで統合し、読み込み直す
         * @param {Array<{removed: number, kept: number}>} mergePairs - 統合する対
         * @returns {void}
         */
        function applyMerge(mergePairs) {
            var encodedPairs = [];
            var pickedName = "";
            for (var i = 0; i < mergePairs.length; i++) {
                encodedPairs.push(encodeURIComponent(symbolNames[mergePairs[i].removed]) + "," + encodeURIComponent(symbolNames[mergePairs[i].kept]));
                if (mergePairs[i].removed === pickedSymbolIndex) pickedName = symbolNames[mergePairs[i].kept];
            }
            isWorking = true;
            runInMainEngine(symbolMergeWorker, "/* @@symbol-merge-worker-end@@ */", [documentKey, encodedPairs.join(";")],
                function (status, resultFields) {
                    isWorking = false;
                    if (isClosed) return;
                    if (status !== "OK") {
                        showFailure(status, resultFields);
                        return;
                    }
                    /* 選んでいた見本が統合されたら、残したほうを選び直す / pick the kept symbol when the picked one was merged */
                    if (pickedName) symbolNames[pickedSymbolIndex] = pickedName;
                    statusAfterLoad = Number(resultFields[2]) > 0
                        ? { key: "mergedPartly", values: { count: resultFields[0], failed: resultFields[2] } }
                        : { key: "merged", values: { count: resultFields[0], switched: resultFields[1] } };
                    loadSymbols();
                });
        }

        /**
         * 選択しているシンボル（なければ見本で選んだシンボル）と共通のインスタンスを、すべて選択する
         * @returns {void}
         */
        function selectSameInstances() {
            if (isLoading) return;
            var pickedName = pickedSymbolIndex >= 0 ? symbolNames[pickedSymbolIndex] : "";
            runInMainEngine(symbolSelectWorker, "/* @@symbol-select-worker-end@@ */", [documentKey, encodeURIComponent(pickedName)],
                function (status, resultFields) {
                    if (isClosed) return;
                    if (status === "OK") showStatus("sameSelected", { count: resultFields[0] });
                    else showFailure(status, resultFields);
                });
        }

        /**
         * 選択しているシンボルの大きさや角度などを戻す
         * @param {boolean} withOpacity - true なら、不透明度も100%に戻す
         * @returns {void}
         */
        function resetInstances(withOpacity) {
            if (isLoading) return;
            var actionSource = buildSymbolActionSource([{ name: "変形をリセット", value: 31 }]);
            runInMainEngine(symbolResetWorker, "/* @@symbol-reset-worker-end@@ */", [actionSource, ACTION_SET_NAME, ACTION_NAME, withOpacity],
                function (status, resultFields) {
                    if (isClosed) return;
                    if (status === "OK") showStatus(withOpacity ? "resetOpacityDone" : "resetDone", { count: resultFields[0] });
                    else showFailure(status, resultFields);
                });
        }

        /**
         * 使っていないシンボルを調べ、ダイアログボックスで確かめてから削除する
         * @returns {void}
         */
        function deleteUnusedSymbols() {
            if (holdUntilReady(deleteUnusedSymbols)) return;
            isWorking = true; /* 作業用のドキュメントを開くので、その間は変更を調べない / a throwaway document opens, so hold off change checks */
            runInMainEngine(symbolUnusedWorker, "/* @@symbol-unused-worker-end@@ */", [],
                function (status, resultFields) {
                    isWorking = false;
                    if (isClosed) return;
                    if (status !== "OK") {
                        showFailure(status, resultFields);
                        return;
                    }
                    if (!resultFields[1]) {
                        showStatus("noUnused");
                        return;
                    }
                    var unusedNames = resultFields[1].split(";");
                    var checkRows = [];
                    for (var i = 0; i < unusedNames.length; i++) {
                        unusedNames[i] = decodeURIComponent(unusedNames[i]);
                        var symbolIndex = resultFields[0] === documentKey ? findSymbolIndex(unusedNames[i]) : -1;
                        checkRows.push({ text: unusedNames[i], images: [symbolIndex >= 0 ? symbolImages[symbolIndex] : null], isChecked: true });
                    }
                    var checkedIndexes = showSymbolCheckDialog(checkRows, getBackdropColor(settings.backdrop), { title: "dialog.unused", message: "unusedDialog.message", all: "unusedDialog.all", button: "button.deleteChecked" });
                    if (!checkedIndexes) return;
                    var targetNames = [];
                    for (var j = 0; j < checkedIndexes.length; j++) targetNames.push(unusedNames[checkedIndexes[j]]);
                    pruneSymbols(resultFields[0], targetNames);
                });
        }

        /**
         * 指定したシンボルを、使っていなければ削除する
         * @param {string} targetKey - 対象のドキュメントの名前（エンコード済み）
         * @param {string[]} targetNames - 削除するシンボルの名前
         * @returns {void}
         */
        function pruneSymbols(targetKey, targetNames) {
            var encodedNames = [];
            for (var i = 0; i < targetNames.length; i++) encodedNames.push(encodeURIComponent(targetNames[i]));
            var actionSource = buildSymbolActionSource([{ name: "Select All Unused", value: 12 }, { name: "Delete Symbol", value: 5, hasDialog: true }]);
            runInMainEngine(symbolPruneWorker, "/* @@symbol-prune-worker-end@@ */", [targetKey, encodedNames.join(";"), actionSource, ACTION_SET_NAME, ACTION_NAME],
                function (status, resultFields) {
                    if (isClosed) return;
                    if (status === "OK") showStatus("unusedDeleted", { count: resultFields[0] });
                    else showFailure(status, resultFields);
                    checkForChanges();
                });
        }

        /**
         * 作業中のドキュメントのシンボル名を調べてダイアログボックスを開き、決めた名前に変更する
         * @returns {void}
         */
        function renameSymbols() {
            if (holdUntilReady(renameSymbols)) return;
            runInMainEngine(symbolNamesWorker, "/* @@symbol-names-worker-end@@ */", [],
                function (status, resultFields) {
                    if (isClosed) return;
                    if (status !== "OK") {
                        showFailure(status, resultFields);
                        return;
                    }
                    var currentNames = resultFields[1].split(";");
                    var selectedIndexes = [];
                    var pickedName = pickedSymbolIndex >= 0 && resultFields[0] === documentKey ? symbolNames[pickedSymbolIndex] : "";
                    for (var i = 0; i < currentNames.length; i++) {
                        currentNames[i] = decodeURIComponent(currentNames[i]);
                        if (resultFields[2].charAt(i) === "1") selectedIndexes.push(i);
                    }
                    for (var j = 0; j < currentNames.length && resultFields[2].indexOf("1") < 0; j++) {
                        if (pickedName && currentNames[j] === pickedName) selectedIndexes.push(j);
                    }
                    var newNames = showRenameDialog(currentNames, selectedIndexes);
                    if (newNames) applyNewNames(resultFields[0], currentNames, newNames);
                });
        }

        /**
         * 変わった名前だけを、メインエンジンで書き換える
         * @param {string} targetKey - 対象のドキュメントの名前（エンコード済み）
         * @param {string[]} currentNames - もとの名前
         * @param {string[]} newNames - 変更後の名前（currentNames と同じ順）
         * @returns {void}
         */
        function applyNewNames(targetKey, currentNames, newNames) {
            var encodedCurrent = [];
            var encodedNew = [];
            for (var i = 0; i < currentNames.length; i++) {
                if (currentNames[i] === newNames[i]) continue;
                encodedCurrent.push(encodeURIComponent(currentNames[i]));
                encodedNew.push(encodeURIComponent(newNames[i]));
            }
            runInMainEngine(symbolRenameWorker, "/* @@symbol-rename-worker-end@@ */", [targetKey, encodedCurrent.join(";"), encodedNew.join(";")],
                function (status, resultFields) {
                    if (isClosed) return;
                    if (status !== "OK") {
                        showFailure(status, resultFields);
                        return;
                    }
                    /* 読み込み直しのあとも、選んでいた見本を選び直せるようにする / so the picked sample survives the reload */
                    if (pickedSymbolIndex >= 0 && targetKey === documentKey) {
                        for (var j = 0; j < currentNames.length; j++) {
                            if (currentNames[j] !== symbolNames[pickedSymbolIndex]) continue;
                            symbolNames[pickedSymbolIndex] = newNames[j];
                            break;
                        }
                    }
                    showStatus("renamed", { count: resultFields[0] });
                    checkForChanges();
                });
        }

        /**
         * 選択しているシンボル（なければ見本で選んだシンボル）の中のテキストを調べ、ダイアログボックスで決めた文字列に置き換える
         * @returns {void}
         */
        function replaceSymbolTexts() {
            if (holdUntilReady(replaceSymbolTexts)) return;
            isWorking = true; /* 作業用のレイヤーを作るので、その間は変更を調べない / a work layer is added, so hold off change checks */
            var pickedName = pickedSymbolIndex >= 0 ? symbolNames[pickedSymbolIndex] : "";
            runInMainEngine(symbolTextWorker, "/* @@symbol-text-worker-end@@ */", ["list", documentKey, encodeURIComponent(pickedName), 0, "", "", ""],
                function (status, resultFields) {
                    isWorking = false;
                    if (isClosed) return;
                    if (status !== "OK") {
                        showFailure(status, resultFields);
                        return;
                    }
                    var encodedEntries = resultFields[1].split(";");
                    var textEntries = [];
                    for (var i = 0; i < encodedEntries.length; i++) {
                        var entryFields = encodedEntries[i].split(",");
                        textEntries.push({ symbolName: decodeURIComponent(entryFields[0]), frameIndex: Number(entryFields[1]), contents: decodeURIComponent(entryFields[2]) });
                    }
                    var textRule = null;
                    isWorking = true;
                    try {
                        textRule = showTextDialog(textEntries);
                    } finally {
                        isWorking = false;
                    }
                    if (textRule) applyTextRule(resultFields[0], textRule);
                });
        }

        /**
         * シンボル内のテキストの1つを、メインエンジンで置き換える。シンボルを作り直すので、終わったら読み込み直す
         * @param {string} targetKey - 対象のドキュメントの名前（エンコード済み）
         * @param {{entry: Object, find: string, replaceWith: string}} textRule - showTextDialog() の結果
         * @returns {void}
         */
        function applyTextRule(targetKey, textRule) {
            isWorking = true;
            runInMainEngine(symbolTextWorker, "/* @@symbol-text-worker-end@@ */",
                ["replace", targetKey, encodeURIComponent(textRule.entry.symbolName), textRule.entry.frameIndex, textRule.find, textRule.replaceWith, getLabel("symbol.keptSuffix")],
                function (status, resultFields) {
                    isWorking = false;
                    if (isClosed) return;
                    if (status !== "OK") {
                        showFailure(status, resultFields);
                        return;
                    }
                    statusAfterLoad = { key: "textReplaced", values: { name: textRule.entry.symbolName } };
                    loadSymbols();
                });
        }

        /**
         * 同じフォルダーの別のスクリプトを、メインエンジンで実行する。終わったら、シンボルが変わっていないかを調べる
         * @param {File} scriptFile - 実行するスクリプト
         * @param {string} requiredSelection - 実行に必要な選択。"selection"（オブジェクト）・"instance"（シンボル）・""（なし）。足りなければ実行せずに知らせる
         * @returns {void}
         */
        function runCompanionScript(scriptFile, requiredSelection) {
            if (holdUntilReady(function () { runCompanionScript(scriptFile, requiredSelection); })) return;
            if (!scriptFile.exists) {
                showStatus("scriptMissing", { name: decodeURI(scriptFile.name) });
                return;
            }
            runInMainEngine(scriptFileWorker, "/* @@script-file-worker-end@@ */", [scriptFile.fsName, requiredSelection],
                function (status, resultFields) {
                    if (isClosed) return;
                    if (status === "OK") checkForChanges();
                    else showFailure(status, resultFields);
                });
        }

        /**
         * うまくいかなかった理由を出す
         * @param {string} status - ワーカーが返した状態
         * @param {string[]} resultFields - 残りの項目。ERROR では [エラーの内容（エンコード済み）]
         * @returns {void}
         */
        function showFailure(status, resultFields) {
            var statusKeys = { NODOC: "noDocument", NOSYMBOL: "noSymbol", OTHERDOC: "otherDocument", MISSING: "symbolMissing", LOCKED: "layerLocked", NOSELECTION: "noSelection", NOANCHOR: "noAnchor", NOINSTANCE: "noInstance", NOMATCH: "noMatch", NOTEXT: "noText", NOSWITCH: "noSwitch" };
            if (statusKeys.hasOwnProperty(status)) showStatus(statusKeys[status]);
            else showStatus("failed", { message: decodeURIComponent(resultFields[0] || "") });
        }
    }

    // =========================================
    // シンボルパネルのアクション / Symbols panel actions
    // =========================================

    /**
     * シンボルパネルのメニューを順に実行するアクションの定義を作る
     * @param {Array<{name: string, value: number, hasDialog: (boolean|undefined)}>} commands - 実行するメニュー（表示名と、アクションに記録される番号）
     * @returns {string} アクション定義のテキスト
     */
    function buildSymbolActionSource(commands) {
        var actionLines = ["/version 3"].concat(nameLines("name", ACTION_SET_NAME), ["/isOpen 1", "/actionCount 1", "/action-1 {"],
            nameLines("name", ACTION_NAME), ["/keyIndex 0", "/colorIndex 0", "/isOpen 1", "/eventCount " + commands.length]);
        for (var i = 0; i < commands.length; i++) {
            actionLines = actionLines.concat(["/event-" + (i + 1) + " {", "/useRulersIn1stQuadrant 0", "/internalName (ai_plugin_symbol_palette)"],
                nameLines("localizedName", "シンボル"), ["/isOpen 0", "/isOn 1", "/hasDialog " + (commands[i].hasDialog ? 1 : 0)],
                commands[i].hasDialog ? ["/showDialog 0"] : [],
                ["/parameterCount 1", "/parameter-1 {", "/key 1835363957", "/showInPalette 4294967295", "/type (enumerated)"],
                nameLines("name", commands[i].name), ["/value " + commands[i].value, "}", "}"]);
        }
        return actionLines.concat(["}"]).join("\n");

        /**
         * 名前の項目の3行（バイト数と、UTF-8 の16進）を返す
         * @param {string} fieldName - 項目名
         * @param {string} nameText - 名前
         * @returns {string[]} 3行
         */
        function nameLines(fieldName, nameText) {
            var utf8Text = unescape(encodeURIComponent(nameText));
            var hexText = "";
            for (var j = 0; j < utf8Text.length; j++) hexText += (utf8Text.charCodeAt(j) < 16 ? "0" : "") + utf8Text.charCodeAt(j).toString(16);
            return ["/" + fieldName + " [ " + utf8Text.length, hexText, "]"];
        }
    }

    // =========================================
    // 処理するシンボルの確認 / Confirming the symbols to process
    // =========================================

    /**
     * 見本の背景の色を返す
     * @param {string} backdropKey - SAMPLE_BACKDROPS の key
     * @returns {number[]} RGBA
     */
    function getBackdropColor(backdropKey) {
        for (var i = 0; i < SAMPLE_BACKDROPS.length; i++) if (SAMPLE_BACKDROPS[i].key === backdropKey) return SAMPLE_BACKDROPS[i].color;
        return SAMPLE_BACKDROPS[0].color;
    }

    /**
     * 処理するシンボルを、見本とチェックボックスの一覧で確かめるダイアログボックスを出す
     * @param {Array<{text: string, images: Array<ScriptUIImage|null>, isChecked: boolean}>} checkRows - 行ごとの文言、見本の画像（どの行も同じ数）、はじめにオンにするか
     * @param {number[]} backdropColor - 見本の背景の色（RGBA）
     * @param {{title: string, message: string, all: string, button: string}} labelKeys - タイトル、説明、［すべて］、実行するボタンの文言のキー
     * @returns {number[]|null} オンにした行の番号。キャンセルなら null
     */
    function showSymbolCheckDialog(checkRows, backdropColor, labelKeys) {
        var isChecked = [];
        for (var i = 0; i < checkRows.length; i++) isChecked.push(checkRows[i].isChecked);
        var firstRow = 0;
        var rowCount = Math.min(CHECK_ROW_COUNT, checkRows.length);
        var rows = [];
        var frameColor = isDarkUI() ? [1, 1, 1, 0.25] : [0, 0, 0, 0.25];
        var emptyColor = isDarkUI() ? [1, 1, 1, 0.08] : [0, 0, 0, 0.06];

        var checkDialog = new Window("dialog", getLabel(labelKeys.title));
        setupWindow(checkDialog);
        checkDialog.add("statictext", undefined, getLabel(labelKeys.message));
        var allCheckbox = checkDialog.add("checkbox", undefined, getLabel(labelKeys.all, { checked: checkRows.length, count: checkRows.length }));
        allCheckbox.onClick = function () {
            for (var j = 0; j < isChecked.length; j++) isChecked[j] = allCheckbox.value;
            updateRows(false);
        };

        var listRowGroup = checkDialog.add("group");
        setupRow(listRowGroup, ["fill", "top"], 8);
        var rowsGroup = listRowGroup.add("group");
        rowsGroup.orientation = "column";
        rowsGroup.alignment = ["fill", "top"]; /* スクロールバーを右端に寄せる / pushes the scrollbar to the right edge */
        rowsGroup.alignChildren = ["left", "center"];
        rowsGroup.spacing = 4;
        for (var k = 0; k < rowCount; k++) rows.push(addCheckRow(k));
        var hiddenRowCount = checkRows.length - rowCount;
        if (hiddenRowCount > 0) {
            var listHeight = rowCount * CHECK_SAMPLE_SIZE + (rowCount - 1) * rowsGroup.spacing;
            var listScrollbar = listRowGroup.add("scrollbar", [0, 0, SAMPLE_SCROLLBAR_WIDTH, listHeight], 0, 0, hiddenRowCount);
            listScrollbar.preferredSize = [SAMPLE_SCROLLBAR_WIDTH, listHeight];
            listScrollbar.alignment = ["right", "top"];
            listScrollbar.stepdelta = 1;
            listScrollbar.jumpdelta = rowCount;
            listScrollbar.onChanging = listScrollbar.onChange = function () {
                var scrolledRow = Math.round(listScrollbar.value);
                if (scrolledRow === firstRow) return;
                firstRow = scrolledRow;
                updateRows(true);
            };
        }

        var buttonRow = addButtonRow(checkDialog);
        var cancelButton = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var runButton = buttonRow.rightGroup.add("button", undefined, getLabel(labelKeys.button), { name: "ok" });
        checkDialog.cancelElement = cancelButton;
        checkDialog.defaultElement = runButton;
        alignRightOnlyButtonRow(buttonRow);
        updateRows(false);
        return checkDialog.show() === 1 ? getCheckedIndexes() : null;

        /**
         * 見本と、名前のチェックボックスの行を1つ作る
         * @param {number} rowIndex - 見えている行の中での番号
         * @returns {{sampleCanvases: Group[], nameCheckbox: Checkbox}} 見本とチェックボックス
         */
        function addCheckRow(rowIndex) {
            var rowGroup = rowsGroup.add("group");
            setupRow(rowGroup, "left", 10);
            var sampleCanvases = [];
            for (var j = 0; j < checkRows[0].images.length; j++) sampleCanvases.push(addRowSample(rowGroup, rowIndex, j));
            var nameCheckbox = rowGroup.add("checkbox", undefined, "");
            nameCheckbox.preferredSize.width = CHECK_NAME_WIDTH;
            nameCheckbox.onClick = function () {
                isChecked[firstRow + rowIndex] = nameCheckbox.value;
                updateRows(false);
            };
            return { sampleCanvases: sampleCanvases, nameCheckbox: nameCheckbox };
        }

        /**
         * 行の見本を1つ作る
         * @param {Group} rowGroup - 追加先の行
         * @param {number} rowIndex - 見えている行の中での番号
         * @param {number} imageIndex - 行の中での見本の番号
         * @returns {Group} 見本
         */
        function addRowSample(rowGroup, rowIndex, imageIndex) {
            return addThumbnailCanvas(rowGroup, [CHECK_SAMPLE_SIZE, CHECK_SAMPLE_SIZE], function (canvasGraphics, canvasWidth, canvasHeight) {
                var sampleImage = checkRows[firstRow + rowIndex].images[imageIndex];
                fillThumbnailRect(canvasGraphics, 0, 0, canvasWidth, canvasHeight, sampleImage ? backdropColor : emptyColor);
                if (sampleImage) canvasGraphics.drawImage(sampleImage, 3, 3, canvasWidth - 6, canvasHeight - 6);
                strokeThumbnailRect(canvasGraphics, 0, 0, canvasWidth, canvasHeight, frameColor);
            });
        }

        /**
         * 見えている行、個数、実行するボタンを、今の状態に合わせる
         * @param {boolean} redrawsSamples - スクロールして見本が変わったときは true
         * @returns {void}
         */
        function updateRows(redrawsSamples) {
            for (var j = 0; j < rows.length; j++) {
                rows[j].nameCheckbox.text = checkRows[firstRow + j].text;
                rows[j].nameCheckbox.helpTip = checkRows[firstRow + j].text;
                rows[j].nameCheckbox.value = isChecked[firstRow + j];
                if (redrawsSamples) for (var m = 0; m < rows[j].sampleCanvases.length; m++) redrawThumbnailCanvas(rows[j].sampleCanvases[m]);
            }
            var checkedCount = getCheckedIndexes().length;
            allCheckbox.text = getLabel(labelKeys.all, { checked: checkedCount, count: checkRows.length });
            allCheckbox.value = checkedCount === checkRows.length;
            runButton.enabled = checkedCount > 0;
        }

        /**
         * オンになっている行の番号を返す
         * @returns {number[]} 番号
         */
        function getCheckedIndexes() {
            var checkedIndexes = [];
            for (var j = 0; j < checkRows.length; j++) if (isChecked[j]) checkedIndexes.push(j);
            return checkedIndexes;
        }
    }

    // =========================================
    // シンボル名の一括変更 / Renaming symbols
    // =========================================

    /**
     * 変更後の名前を決める。ほかのシンボルと重なる名前には「_2」「_3」…を付ける。空になる名前と、読めなかった名前（空）は変えない
     * @param {string[]} currentNames - すべてのシンボルの今の名前
     * @param {number[]} targetIndexes - 対象の番号（currentNames の中での位置）
     * @param {{find: string, replaceWith: string, baseName: string, prefix: string, suffix: string, hasSerial: boolean}} renameRule - 変更のしかた
     * @returns {string[]} 変更後の名前（currentNames と同じ順。対象でないものは今の名前）
     */
    function buildNewNames(currentNames, targetIndexes, renameRule) {
        var newNames = currentNames.slice(0);
        var usedNames = {};
        var isTarget = {};
        for (var i = 0; i < targetIndexes.length; i++) isTarget[targetIndexes[i]] = true;
        for (var j = 0; j < currentNames.length; j++) if (!isTarget[j]) usedNames["#" + currentNames[j]] = true;
        var digitCount = Math.max(2, String(targetIndexes.length).length);
        for (var k = 0; k < targetIndexes.length; k++) {
            var currentName = currentNames[targetIndexes[k]];
            if (!currentName) continue;
            var coreName = renameRule.baseName || (renameRule.find ? currentName.split(renameRule.find).join(renameRule.replaceWith) : currentName);
            var serialText = String(k + 1);
            while (serialText.length < digitCount) serialText = "0" + serialText;
            var wantedName = renameRule.prefix + coreName + renameRule.suffix + (renameRule.hasSerial ? serialText : "");
            if (!wantedName) wantedName = currentName;
            var uniqueName = wantedName;
            for (var copyNumber = 2; usedNames["#" + uniqueName]; copyNumber++) uniqueName = wantedName + "_" + copyNumber;
            usedNames["#" + uniqueName] = true;
            newNames[targetIndexes[k]] = uniqueName;
        }
        return newNames;
    }

    /**
     * シンボル名を一括変更するダイアログボックスを出す
     * @param {string[]} currentNames - すべてのシンボルの今の名前
     * @param {number[]} selectedIndexes - 選択したシンボルの番号。なければ［選択したシンボル］は選べない
     * @returns {string[]|null} 変更後の名前（currentNames と同じ順）。キャンセルなら null
     */
    function showRenameDialog(currentNames, selectedIndexes) {
        var allIndexes = [];
        for (var i = 0; i < currentNames.length; i++) if (currentNames[i]) allIndexes.push(i);
        var newNames = currentNames;

        var renameDialog = new Window("dialog", getLabel("dialog.rename"));
        setupWindow(renameDialog);

        var targetPanel = renameDialog.add("panel", undefined, getLabel("panel.renameTarget"));
        setupPanel(targetPanel);
        var targetRowGroup = targetPanel.add("group");
        setupRow(targetRowGroup);
        var allRadio = targetRowGroup.add("radiobutton", undefined, getLabel("renameDialog.all", { count: allIndexes.length }));
        var selectedRadio = targetRowGroup.add("radiobutton", undefined, getLabel("renameDialog.selected", { count: selectedIndexes.length }));
        selectedRadio.helpTip = getLabel("tooltip.renameSelected");
        selectedRadio.enabled = selectedIndexes.length > 0;
        selectedRadio.value = selectedRadio.enabled;
        allRadio.value = !selectedRadio.value;
        allRadio.onClick = selectedRadio.onClick = fillList;

        var rulePanel = renameDialog.add("panel", undefined, getLabel("panel.renameRule"));
        setupPanel(rulePanel, 8);
        var findField = addRuleField(rulePanel, "find", "find", updateNames);
        var replaceField = addRuleField(rulePanel, "replaceWith", "replaceWith", updateNames);
        var baseNameField = addRuleField(rulePanel, "baseName", "baseName", updateNames);
        var prefixField = addRuleField(rulePanel, "prefix", "prefix", updateNames);
        var suffixField = addRuleField(rulePanel, "suffix", "suffix", updateNames);
        var serialCheckbox = rulePanel.add("checkbox", undefined, getLabel("renameDialog.serial"));
        serialCheckbox.onClick = updateNames;

        var nameList = renameDialog.add("listbox", undefined, [], {
            numberOfColumns: 2,
            showHeaders: true,
            columnTitles: [getLabel("renameDialog.currentColumn"), getLabel("renameDialog.newColumn")],
            columnWidths: [RENAME_LIST_SIZE[0] / 2 - 10, RENAME_LIST_SIZE[0] / 2 - 10]
        });
        nameList.preferredSize = RENAME_LIST_SIZE;

        var buttonRow = addButtonRow(renameDialog);
        var cancelButton = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var okButton = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
        renameDialog.cancelElement = cancelButton;
        renameDialog.defaultElement = okButton;
        alignRightOnlyButtonRow(buttonRow);
        fillList();
        findField.active = true;
        return renameDialog.show() === 1 ? newNames : null;

        /**
         * 対象のシンボルを一覧に並べ直す
         * @returns {void}
         */
        function fillList() {
            var targetIndexes = getTargetIndexes();
            nameList.removeAll();
            for (var j = 0; j < targetIndexes.length; j++) nameList.add("item", currentNames[targetIndexes[j]]);
            updateNames();
        }

        /**
         * 変更後の名前を求めて、一覧と［OK］に反映する。［名前］を入れている間は、検索・置換を使えなくする
         * @returns {void}
         */
        function updateNames() {
            var targetIndexes = getTargetIndexes();
            findField.parent.enabled = replaceField.parent.enabled = !baseNameField.text;
            newNames = buildNewNames(currentNames, targetIndexes, {
                find: findField.text,
                replaceWith: replaceField.text,
                baseName: baseNameField.text,
                prefix: prefixField.text,
                suffix: suffixField.text,
                hasSerial: serialCheckbox.value
            });
            var hasChange = false;
            for (var j = 0; j < targetIndexes.length; j++) {
                var newName = newNames[targetIndexes[j]];
                nameList.items[j].subItems[0].text = newName;
                if (newName !== currentNames[targetIndexes[j]]) hasChange = true;
            }
            okButton.enabled = hasChange;
        }

        /**
         * 今の対象の番号を返す
         * @returns {number[]} 対象の番号
         */
        function getTargetIndexes() {
            return allRadio.value ? allIndexes : selectedIndexes;
        }
    }

    /**
     * 項目名と入力欄の行を1つ作る
     * @param {Panel} rulePanel - 追加先のパネル
     * @param {string} labelKey - LABELS.fieldLabel のキー
     * @param {string} tooltipKey - LABELS.tooltip のキー（なければツールヒントを付けない）
     * @param {function(): void} onChanging - 入力するたびに呼ぶ関数
     * @param {number} [lineCount] - 改行を入れられる入力欄にするときの行数。省略すると、ふつうの1行の入力欄
     * @returns {EditText} 入力欄
     */
    function addRuleField(rulePanel, labelKey, tooltipKey, onChanging, lineCount) {
        var isMultiline = lineCount > 1;
        var fieldRowGroup = rulePanel.add("group");
        setupRow(fieldRowGroup, ["fill", "center"], 8);
        var fieldLabel = fieldRowGroup.add("statictext", undefined, labelText("fieldLabel." + labelKey));
        fieldLabel.preferredSize.width = RENAME_LABEL_WIDTH;
        fieldLabel.justify = "right";
        var inputField = fieldRowGroup.add("edittext", undefined, "", { multiline: lineCount > 0, scrolling: isMultiline, wantReturn: isMultiline });
        inputField.characters = RENAME_FIELD_CHARACTERS;
        if (isMultiline) fieldRowGroup.alignChildren = ["left", "top"];
        if (lineCount > 0) inputField.preferredSize.height = getFieldHeight(lineCount);
        inputField.alignment = ["fill", "center"];
        if (LABELS.tooltip.hasOwnProperty(tooltipKey)) inputField.helpTip = getLabel("tooltip." + tooltipKey);
        inputField.onChanging = onChanging;
        return inputField;
    }

    /**
     * 改行を入れられる入力欄の高さを返す
     * @param {number} lineCount - 行数
     * @returns {number} 高さ（px）
     */
    function getFieldHeight(lineCount) {
        return lineCount > 1 ? lineCount * TEXT_FIELD_LINE_HEIGHT + 8 : TEXT_FIELD_SINGLE_HEIGHT;
    }

    /**
     * 入力欄のカーソルの位置を読む。位置を返すプロパティがないので、目印の文字を差し込んで測り、もとの文字列に戻す
     * @param {EditText} inputField - 入力欄（カーソルがあるうちに呼ぶ）
     * @returns {{start: number, length: number}|null} 位置と、選択している文字数。わからなければ null
     */
    function readCaret(inputField) {
        var caretMarker = "\u0001";
        var originalText = inputField.text;
        var selectedLength = inputField.textselection.length;
        inputField.textselection = caretMarker;
        var markerIndex = inputField.text.indexOf(caretMarker);
        inputField.text = originalText;
        /* カーソルを失った入力欄では目印が先頭に入るので、先頭は信用しない / a field that lost its caret puts the marker at the start */
        if (markerIndex < 0 || (markerIndex === 0 && originalText.length > 0)) return null;
        return { start: markerIndex, length: selectedLength };
    }

    /**
     * シンボル内のテキストを検索・置換するダイアログボックスを出す。置き換えるのは1つだけで、複数あるときは［対象］で選ぶ
     * @param {Array<{symbolName: string, frameIndex: number, contents: string}>} textEntries - 選択したシンボルの中のテキスト
     * @returns {{entry: Object, find: string, replaceWith: string}|null} 選んだテキスト（textEntries の1つ）と、検索・置換する文字列。キャンセルなら null
     */
    function showTextDialog(textEntries) {
        var chosenEntry = textEntries[0];
        var lineCount = 1;
        for (var i = 0; i < textEntries.length; i++) lineCount = Math.max(lineCount, countFieldLines(textEntries[i].contents));
        var textDialog = new Window("dialog", getLabel("dialog.replaceText"));
        setupWindow(textDialog);

        var rulePanel = textDialog.add("panel", undefined, getLabel("panel.textRule"));
        setupPanel(rulePanel, 8);
        if (textEntries.length > 1) addTargetMenu();
        var findField = addRuleField(rulePanel, "find", "textFind", updateOkButton, lineCount);
        var replaceField = addRuleField(rulePanel, "replaceWith", "textReplaceWith", updateOkButton, lineCount);
        findField.preferredSize.width = replaceField.preferredSize.width = TEXT_FIELD_WIDTH;
        var currentField = replaceField; /* 最後にカーソルのあった入力欄 / the field that had the cursor last */
        watchField(findField);
        watchField(replaceField);
        var insertRowGroup = rulePanel.add("group");
        setupRow(insertRowGroup, ["right", "top"], 4);
        addInsertButton("paragraphBreak", "\n");
        addInsertButton("lineBreak", FORCED_BREAK_MARK);
        var hasForcedBreak = false;
        for (var k = 0; k < textEntries.length; k++) if (textEntries[k].contents.indexOf("\x03") >= 0) hasForcedBreak = true;
        if (hasForcedBreak) textDialog.add("statictext", undefined, getLabel("textDialog.breakNote", { mark: FORCED_BREAK_MARK }));
        textDialog.add("statictext", undefined, getLabel("textDialog.instanceNote"));

        var buttonRow = addButtonRow(textDialog);
        var cancelButton = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var okButton = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
        textDialog.cancelElement = cancelButton;
        textDialog.defaultElement = okButton;
        alignRightOnlyButtonRow(buttonRow);
        fillTextFields();
        replaceField.active = true;
        return textDialog.show() === 1 ? { entry: chosenEntry, find: fromFieldText(findField.text), replaceWith: fromFieldText(replaceField.text) } : null;

        /**
         * カーソルのある入力欄を覚え、Shift+Enter で強制改行を入れられるようにする
         * @param {EditText} inputField - 入力欄
         * @returns {void}
         */
        function watchField(inputField) {
            inputField.onActivate = function () { currentField = inputField; };
            inputField.addEventListener("keydown", function (keyEvent) {
                if (!ScriptUI.environment.keyboardState.shiftKey || keyEvent.keyName !== "Enter") return;
                inputField.textselection = FORCED_BREAK_MARK;
                keyEvent.preventDefault();
                updateOkButton();
            });
        }

        /**
         * 押すと、カーソルの位置に改行を入れる小さいボタンを作る。位置がわからないときは末尾に入れる
         * @param {string} buttonKey - LABELS.button と LABELS.tooltip のキー
         * @param {string} insertedText - 入れる文字
         * @returns {void}
         */
        function addInsertButton(buttonKey, insertedText) {
            var savedCaret = null;
            var insertButton = insertRowGroup.add("button", undefined, getLabel("button." + buttonKey));
            insertButton.helpTip = getLabel("tooltip." + buttonKey);
            var buttonFont = insertButton.graphics.font;
            insertButton.graphics.font = ScriptUI.newFont(buttonFont.name, buttonFont.style, buttonFont.size - INSERT_FONT_SHRINK);
            insertButton.preferredSize.height = INSERT_BUTTON_HEIGHT;
            /* 押すとカーソルが失われるので、押し下げたときに読んでおく / the cursor is lost on click, so read it on mouse down */
            insertButton.addEventListener("mousedown", function () { savedCaret = readCaret(currentField); });
            insertButton.onClick = function () {
                var fieldText = currentField.text;
                var caret = savedCaret || { start: fieldText.length, length: 0 };
                savedCaret = null;
                currentField.text = fieldText.substring(0, caret.start) + insertedText + fieldText.substring(caret.start + caret.length);
                if (insertedText === "\n") growFields();
                updateOkButton();
            };
        }

        /**
         * 1行の入力欄に改行を入れたときに、見えるように高さを広げる
         * @returns {void}
         */
        function growFields() {
            if (lineCount > 1) return;
            lineCount = TEXT_FIELD_MIN_LINES;
            /* 表示したあとは、preferredSize を変えても広がらない / once shown, changing preferredSize has no effect */
            findField.size = [findField.size.width, getFieldHeight(lineCount)];
            replaceField.size = [replaceField.size.width, getFieldHeight(lineCount)];
            textDialog.layout.layout(true);
        }

        /**
         * 置き換えるテキストを選ぶメニューの行を作る
         * @returns {void}
         */
        function addTargetMenu() {
            var targetRowGroup = rulePanel.add("group");
            setupRow(targetRowGroup, ["fill", "center"], 8);
            var targetLabel = targetRowGroup.add("statictext", undefined, labelText("fieldLabel.textTarget"));
            targetLabel.preferredSize.width = RENAME_LABEL_WIDTH;
            targetLabel.justify = "right";
            var targetMenu = targetRowGroup.add("dropdownlist", undefined, []);
            targetMenu.alignment = ["fill", "center"];
            for (var i = 0; i < textEntries.length; i++) {
                var menuText = textEntries[i].contents.replace(/[\r\n\x03]+/g, " ");
                if (menuText.length > TEXT_LABEL_MAX_LENGTH) menuText = menuText.substring(0, TEXT_LABEL_MAX_LENGTH) + "...";
                targetMenu.add("item", getLabel("textDialog.targetItem", { name: textEntries[i].symbolName, text: menuText }));
            }
            targetMenu.selection = 0;
            targetMenu.onChange = function () {
                if (!targetMenu.selection) return;
                chosenEntry = textEntries[targetMenu.selection.index];
                fillTextFields();
            };
        }

        /**
         * 対象のテキストを、［検索］と［置換］の両方に入れる
         * @returns {void}
         */
        function fillTextFields() {
            findField.text = replaceField.text = toFieldText(chosenEntry.contents);
            /* 書き換えるまでは、変わるものがない / nothing changes until one of them is edited */
            okButton.enabled = false;
        }

        /**
         * 置き換えで変わるときだけ、［OK］を使えるようにする。テキストが空になる置き換えはしない
         * @returns {void}
         */
        function updateOkButton() {
            var currentText = chosenEntry.contents;
            var newText = findField.text ? currentText.split(fromFieldText(findField.text)).join(fromFieldText(replaceField.text)) : "";
            okButton.enabled = newText !== "" && newText !== currentText;
        }
    }

    /**
     * シンボルの中のテキストを、入力欄での書き方にする。段落の改行はふつうの改行、強制改行は FORCED_BREAK_MARK になる
     * @param {string} contents - テキストフレームの内容
     * @returns {string} 入力欄に入れるテキスト
     */
    function toFieldText(contents) {
        return contents.split("\r").join("\n").split("\x03").join(FORCED_BREAK_MARK);
    }

    /**
     * 入力欄のテキストを、テキストフレームの内容での書き方に戻す（toFieldText() の逆）
     * @param {string} fieldText - 入力欄のテキスト
     * @returns {string} 段落の改行を \r、強制改行を \x03 にしたテキスト
     */
    function fromFieldText(fieldText) {
        return fieldText.replace(/\r\n|\n/g, "\r").split(FORCED_BREAK_MARK).join("\x03");
    }

    /**
     * テキストを入力欄に入れたときの行数を見積もる
     * @param {string} text - テキスト
     * @returns {number} 行数（1、または TEXT_FIELD_MIN_LINES から TEXT_FIELD_MAX_LINES まで）
     */
    function countFieldLines(text) {
        var paragraphs = toFieldText(text).split("\n");
        var lineCount = 0;
        for (var i = 0; i < paragraphs.length; i++) {
            var textWidth = 0;
            for (var j = 0; j < paragraphs[i].length; j++) textWidth += paragraphs[i].charCodeAt(j) > 0xFF ? 2 : 1;
            lineCount += Math.max(1, Math.ceil(textWidth / TEXT_FIELD_LINE_WIDTH));
        }
        return lineCount === 1 ? 1 : Math.min(Math.max(lineCount, TEXT_FIELD_MIN_LINES), TEXT_FIELD_MAX_LINES);
    }

    /**
     * 見本の画像を、フォルダーごと消す
     * @param {Folder|null} targetFolder - 見本のフォルダー
     * @returns {void}
     */
    function removeSampleFolder(targetFolder) {
        if (!targetFolder || !targetFolder.exists) return;
        var sampleFiles = targetFolder.getFiles("s*.png");
        for (var i = 0; i < sampleFiles.length; i++) sampleFiles[i].remove();
        targetFolder.remove();
    }

    // =========================================
    // 見本の一覧 / Sample grid
    // =========================================

    /**
     * シンボルの見本を格子状に並べる欄を追加する。見えている分のマスだけを表示ごとに作り、スクロールすると中身を差し替える
     * @param {Window} parent - 追加先
     * @param {function(number): void} onPick - 見本をクリックしたときに、シンボルの番号を渡して呼ぶ関数
     * @param {function(): void} onDoubleClick - 選んだ見本をダブルクリックしたときに呼ぶ関数
     * @returns {{setSamples: Function, setView: Function, setBackdrop: Function}} 見本を入れ替える関数、表示を切り替える関数、背景の色を変える関数
     */
    function addSampleGrid(parent, onPick, onDoubleClick) {
        var isDark = isDarkUI();
        var selectionColor = isDark ? [0.35, 0.62, 1, 1] : [0.08, 0.45, 0.9, 1];
        var frameColor = isDark ? [1, 1, 1, 0.25] : [0, 0, 0, 0.25];
        var emptyColor = isDark ? [1, 1, 1, 0.08] : [0, 0, 0, 0.06];
        var symbolNames = [];
        var sampleImages = [];
        var viewGrids = [];          /* 表示ごとの { view, group, cells } / one entry per view */
        var currentGrid = null;
        var backdropColor = SAMPLE_BACKDROPS[0].color;
        var firstRow = 0;
        var pickedIndex = -1;

        var gridRowGroup = parent.add("group");
        setupRow(gridRowGroup, ["left", "top"], SAMPLE_SCROLLBAR_SPACING);
        /* 表示ごとのマスを重ねて置き、1つだけを見せる / the grids are stacked and only one is visible */
        var stackGroup = gridRowGroup.add("group");
        stackGroup.orientation = "stack";
        stackGroup.alignChildren = ["left", "top"];
        for (var i = 0; i < SAMPLE_VIEWS.length; i++) viewGrids.push(addViewGrid(SAMPLE_VIEWS[i]));
        currentGrid = viewGrids[0];
        /* 縦向きになるのは、作るときに縦長の大きさを渡したときだけ / it is vertical only when created with tall bounds */
        var sampleScrollbar = gridRowGroup.add("scrollbar", [0, 0, SAMPLE_SCROLLBAR_WIDTH, SAMPLE_GRID_HEIGHT], 0, 0, 1);
        sampleScrollbar.preferredSize = [SAMPLE_SCROLLBAR_WIDTH, SAMPLE_GRID_HEIGHT];
        sampleScrollbar.enabled = false;

        /**
         * 1つの表示のマスをすべて作る
         * @param {{key: string, cellSize: number, columns: number, rows: number}} sampleView - SAMPLE_VIEWS の1つ
         * @returns {{view: Object, group: Group, cells: Group[]}} 表示、マスを入れたグループ、マス
         */
        function addViewGrid(sampleView) {
            var gridGroup = stackGroup.add("group");
            gridGroup.orientation = "column";
            gridGroup.spacing = SAMPLE_CELL_SPACING;
            gridGroup.visible = (viewGrids.length === 0);
            var cells = [];
            for (var rowIndex = 0; rowIndex < sampleView.rows; rowIndex++) {
                var cellRowGroup = gridGroup.add("group");
                cellRowGroup.spacing = SAMPLE_CELL_SPACING;
                for (var columnIndex = 0; columnIndex < sampleView.columns; columnIndex++) {
                    cells.push(addSampleCell(cellRowGroup, sampleView, rowIndex * sampleView.columns + columnIndex));
                }
            }
            return { view: sampleView, group: gridGroup, cells: cells };
        }

        /**
         * 見本のマスを1つ作る
         * @param {Group} rowGroup - 追加先の行
         * @param {{cellSize: number, columns: number}} sampleView - SAMPLE_VIEWS の1つ
         * @param {number} cellIndex - 見えているマスの中での番号
         * @returns {Group} マス
         */
        function addSampleCell(rowGroup, sampleView, cellIndex) {
            function getSymbolIndex() { return firstRow * sampleView.columns + cellIndex; }
            var sampleCell = addThumbnailCanvas(rowGroup, [sampleView.cellSize, sampleView.cellSize], function (canvasGraphics, canvasWidth, canvasHeight) {
                var symbolIndex = getSymbolIndex();
                if (symbolIndex >= symbolNames.length) return;
                var frameSide = canvasWidth - SAMPLE_CELL_INSET * 2;
                var imageOffset = SAMPLE_CELL_INSET + SYMBOL_SAMPLE_INSET;
                var imageSide = frameSide - SYMBOL_SAMPLE_INSET * 2;
                var sampleImage = sampleImages[symbolIndex];
                fillThumbnailRect(canvasGraphics, SAMPLE_CELL_INSET, SAMPLE_CELL_INSET, frameSide, frameSide, sampleImage ? backdropColor : emptyColor);
                if (sampleImage) canvasGraphics.drawImage(sampleImage, imageOffset, imageOffset, imageSide, imageSide);
                strokeThumbnailRect(canvasGraphics, SAMPLE_CELL_INSET, SAMPLE_CELL_INSET, frameSide, frameSide, frameColor);
                if (symbolIndex === pickedIndex) {
                    strokeThumbnailRect(canvasGraphics, 0, 0, canvasWidth, canvasHeight, selectionColor);
                    strokeThumbnailRect(canvasGraphics, 1, 1, canvasWidth - 2, canvasHeight - 2, selectionColor);
                }
            });
            sampleCell.addEventListener("mousedown", function (mouseEvent) {
                var symbolIndex = getSymbolIndex();
                if (symbolIndex >= symbolNames.length) return;
                if (mouseEvent.detail === 2 && symbolIndex === pickedIndex) {
                    onDoubleClick();
                    return;
                }
                var previousCell = currentGrid.cells[pickedIndex - firstRow * sampleView.columns];
                pickedIndex = symbolIndex;
                if (previousCell && previousCell !== sampleCell) redrawThumbnailCanvas(previousCell);
                redrawThumbnailCanvas(sampleCell);
                onPick(symbolIndex);
            });
            return sampleCell;
        }

        /**
         * 見えているマスをすべて描き直す
         * @returns {void}
         */
        function redrawCells() {
            for (var i = 0; i < currentGrid.cells.length; i++) {
                currentGrid.cells[i].helpTip = symbolNames[firstRow * currentGrid.view.columns + i] || "";
                redrawThumbnailCanvas(currentGrid.cells[i]);
            }
        }

        /**
         * 指定のシンボルが見えるところまでスクロールした状態にして、描き直す
         * @param {number} symbolIndex - 見せるシンボルの番号
         * @returns {void}
         */
        function scrollToSymbol(symbolIndex) {
            var hiddenRowCount = Math.max(0, Math.ceil(symbolNames.length / currentGrid.view.columns) - currentGrid.view.rows);
            firstRow = Math.min(hiddenRowCount, Math.floor(symbolIndex / currentGrid.view.columns));
            sampleScrollbar.minvalue = 0;
            sampleScrollbar.maxvalue = Math.max(1, hiddenRowCount);
            sampleScrollbar.stepdelta = 1;
            sampleScrollbar.jumpdelta = currentGrid.view.rows;
            sampleScrollbar.value = firstRow;
            sampleScrollbar.enabled = hiddenRowCount > 0;
            redrawCells();
        }

        sampleScrollbar.onChanging = sampleScrollbar.onChange = function () {
            var scrolledRow = Math.round(sampleScrollbar.value);
            if (scrolledRow === firstRow) return;
            firstRow = scrolledRow;
            redrawCells();
        };

        return {
            setSamples: function (newNames, newImages, newPickedIndex) {
                symbolNames = newNames;
                sampleImages = newImages;
                pickedIndex = newPickedIndex;
                scrollToSymbol(Math.max(0, newPickedIndex));
            },
            setView: function (viewKey) {
                /* 見えていた先頭のシンボルから続ける / keep showing from the symbol that was first */
                var firstSymbolIndex = firstRow * currentGrid.view.columns;
                for (var i = 0; i < viewGrids.length; i++) {
                    viewGrids[i].group.visible = (viewGrids[i].view.key === viewKey);
                    if (viewGrids[i].group.visible) currentGrid = viewGrids[i];
                }
                scrollToSymbol(firstSymbolIndex);
            },
            setBackdrop: function (newColor) {
                backdropColor = newColor;
                redrawCells();
            }
        };
    }

    // =========================================
    // BridgeTalk でメインエンジンへ処理を送る / Sending work to the main engine
    // =========================================

    /**
     * ワーカーをメインエンジンで実行し、結果を受け取る（常駐エンジンからはドキュメントに触れないため）
     * @param {Function} workerFunction - 実行する関数。「状態|項目|…」の文字列を返す
     * @param {string} endMarker - 関数の末尾に置いた目印のコメント
     * @param {Array<string|number|boolean>} workerArguments - 渡す値
     * @param {function(string, string[]): void} onFinish - 状態と残りの項目を受け取る関数。送信の失敗では "ERROR"
     * @returns {void}
     */
    function runInMainEngine(workerFunction, endMarker, workerArguments, onFinish) {
        var argumentTexts = [];
        for (var i = 0; i < workerArguments.length; i++) {
            /* 引用符や日本語が転送で化けないよう、エンコードして渡す / encoded so that quotes and non-ASCII text survive the transfer */
            argumentTexts.push(typeof workerArguments[i] !== "string" ? String(workerArguments[i])
                : 'decodeURIComponent("' + encodeURIComponent(workerArguments[i]) + '")');
        }
        var bridgeTalk = new BridgeTalk();
        bridgeTalk.target = BridgeTalk.appSpecifier;
        bridgeTalk.body = "(" + getWorkerSource(workerFunction, endMarker) + ")(" + argumentTexts.join(",") + ");";
        bridgeTalk.onResult = function (response) {
            forgetJob(bridgeTalk);
            var resultFields = String(response.body).split("|");
            onFinish(resultFields.shift(), resultFields);
        };
        bridgeTalk.onError = function (response) {
            forgetJob(bridgeTalk);
            onFinish("ERROR", [encodeURIComponent(String(response.body))]);
        };
        $.global[JOBS_GLOBAL_KEY].push(bridgeTalk);
        bridgeTalk.send();
    }

    /**
     * ワーカー関数のソースを返す（toString() が関数の後ろのコメントまで取り込むので、終わりの目印で切り詰める）
     * @param {Function} workerFunction - 送る関数
     * @param {string} endMarker - 関数の末尾に置いた目印のコメント
     * @returns {string} 送信する関数のソース
     */
    function getWorkerSource(workerFunction, endMarker) {
        var workerSource = workerFunction.toString();
        var endMarkerIndex = workerSource.indexOf(endMarker);
        return endMarkerIndex < 0 ? workerSource : workerSource.substring(0, endMarkerIndex) + "}";
    }

    /**
     * 返事の来た BridgeTalk を、残しておく一覧から外す
     * @param {BridgeTalk} bridgeTalk - 外すもの
     * @returns {void}
     */
    function forgetJob(bridgeTalk) {
        var pendingJobs = $.global[JOBS_GLOBAL_KEY];
        for (var i = pendingJobs.length - 1; i >= 0; i--) if (pendingJobs[i] === bridgeTalk) pendingJobs.splice(i, 1);
    }

    // =========================================
    // メインエンジンで実行する処理 / Workers run in the main engine
    // ※ toString() で文字列にして送るので、外側の変数を使わず、JSDoc・行コメント・日本語・バックスラッシュを書かない。末尾の目印は消さない
    //   Sent as text: no outer variables, JSDoc, line comments, non-ASCII text or backslashes inside; keep the end markers
    // =========================================

    // シンボルの名前を集め、見本の画像を、保存せずに閉じる新規ドキュメントで作る / Lists the symbols and captures samples in a throwaway document
    function symbolListWorker(folderPath, sampleSide, sampleResolution, maxSampleCount) {
        if (app.documents.length === 0) return "NODOC";
        var targetDocument = app.activeDocument;
        var symbolCount = targetDocument.symbols.length;
        if (symbolCount === 0) return "NOSYMBOL";
        var documentKey = encodeURIComponent(targetDocument.name);
        var wasSaved = targetDocument.saved;
        var previousLayer = targetDocument.activeLayer;
        var previousSelection = targetDocument.selection;
        var previousInteraction = app.userInteractionLevel;
        var previousCoordinates = app.coordinateSystem;
        var encodedNames = [];
        var copies = [];
        var workLayers = [];
        var sampleDocument = null;
        var artboardRect = null;
        var columns = 20;
        var pitch = sampleSide + 10;
        var failureText = "";

        function retryWhileBusy(work) {
            for (var attempt = 1; ; attempt++) {
                try {
                    return work(attempt);
                } catch (e) {
                    var message = String(e.message);
                    var isBusy = e.number === 8705 || message.indexOf("TNAC") >= 0 || message.indexOf("MRAP") >= 0 || message.indexOf("Target layer cannot be modified") >= 0;
                    if (attempt >= 20 || !isBusy) throw e;
                    $.sleep(50);
                }
            }
        }
        function addWorkLayer() {
            workLayers.push(retryWhileBusy(function () { return targetDocument.layers.add(); }));
        }
        function readSymbolName(symbolIndex) {
            for (var attempt = 0; attempt < 3; attempt++) {
                try {
                    return targetDocument.symbols[symbolIndex].name;
                } catch (e) {
                    $.sleep(50);
                }
            }
            return "";
        }
        function getLongerSide(item) {
            var bounds = item.geometricBounds;
            return Math.max(bounds[2] - bounds[0], bounds[1] - bounds[3]);
        }
        function copySymbol(symbolIndex, symbolName) {
            retryWhileBusy(function (attempt) {
                if (attempt > 1) addWorkLayer();
                var instance = workLayers[workLayers.length - 1].symbolItems.add(targetDocument.symbols[symbolIndex]);
                if (!(getLongerSide(instance) > 0)) return;
                if (copies.length < maxSampleCount) copies.push(instance.duplicate(sampleDocument.layers[0], ElementPlacement.PLACEATBEGINNING));
                encodedNames.push(encodeURIComponent(symbolName));
            });
        }
        function getCellLeft(copyIndex) { return artboardRect[0] + (copyIndex % columns) * pitch; }
        function getCellTop(copyIndex) { return artboardRect[1] - Math.floor(copyIndex / columns) * pitch; }
        function arrangeCopy(copyIndex) {
            var left = getCellLeft(copyIndex);
            var top = getCellTop(copyIndex);
            var copy = copies[copyIndex];
            var percentage = sampleSide / getLongerSide(copy) * 100;
            copy.resize(percentage, percentage, true, true, true, true, percentage, Transformation.CENTER);
            var bounds = copy.geometricBounds;
            copy.translate(left + sampleSide / 2 - (bounds[0] + bounds[2]) / 2, top - sampleSide / 2 - (bounds[1] + bounds[3]) / 2);
        }
        function captureSample(copyIndex) {
            var left = getCellLeft(copyIndex);
            var top = getCellTop(copyIndex);
            var captureOptions = new ImageCaptureOptions();
            captureOptions.resolution = sampleResolution;
            captureOptions.antiAliasing = true;
            captureOptions.transparency = true;
            sampleDocument.imageCapture(new File(folderPath + "/s" + copyIndex + ".png"), [left, top, left + sampleSide, top - sampleSide], captureOptions);
        }

        app.userInteractionLevel = UserInteractionLevel.DONTDISPLAYALERTS;
        try {
            app.coordinateSystem = CoordinateSystem.DOCUMENTCOORDINATESYSTEM;
            sampleDocument = app.documents.add(targetDocument.documentColorSpace, columns * pitch, Math.ceil(Math.min(symbolCount, maxSampleCount) / columns) * pitch);
            targetDocument.activate();
            addWorkLayer();
            for (var i = 0; i < symbolCount; i++) {
                var symbolName = readSymbolName(i);
                if (symbolName) copySymbol(i, symbolName);
            }
            sampleDocument.activate();
            artboardRect = sampleDocument.artboards[0].artboardRect;
            /* arrange every copy first, or the ones still waiting would show up in the captures */
            for (var m = 0; m < copies.length; m++) retryWhileBusy(function () { arrangeCopy(m); });
            for (var j = 0; j < copies.length; j++) {
                try {
                    captureSample(j);
                } catch (captureError) {
                    /* the palette shows an empty cell for a missing sample */
                }
            }
        } catch (e) {
            failureText = String(e.message);
        }
        try {
            if (sampleDocument) sampleDocument.close(SaveOptions.DONOTSAVECHANGES);
        } catch (closeError) {
            failureText = failureText || String(closeError.message);
        }
        targetDocument.activate();
        for (var k = workLayers.length - 1; k >= 0; k--) {
            try {
                workLayers[k].remove();
            } catch (removeError) {
                failureText = failureText || String(removeError.message);
            }
        }
        try {
            targetDocument.activeLayer = previousLayer;
            if (previousSelection && previousSelection.typename !== "TextRange") targetDocument.selection = previousSelection;
        } catch (restoreError) {
            /* the selection is a convenience only */
        }
        if (wasSaved) targetDocument.saved = true;
        app.coordinateSystem = previousCoordinates;
        app.userInteractionLevel = previousInteraction;
        if (failureText) return "ERROR|" + encodeURIComponent(failureText);
        return encodedNames.length === 0 ? "NOSYMBOL" : "OK|" + documentKey + "|" + encodedNames.join(";");
        /* @@symbol-list-worker-end@@ */
    }

    // 別のスクリプトを実行する / Runs another script file
    function scriptFileWorker(scriptPath, requiredSelection) {
        function hasInstance(items) {
            for (var i = 0; i < items.length; i++) {
                if (items[i].typename === "SymbolItem") return true;
                if (items[i].typename === "GroupItem" && hasInstance(items[i].pageItems)) return true;
            }
            return false;
        }
        if (requiredSelection) {
            if (app.documents.length === 0) return "NODOC";
            var selection = app.activeDocument.selection;
            if (!selection || selection.typename === "TextRange") selection = [];
            if (requiredSelection === "selection" && selection.length === 0) return "NOSELECTION";
            if (requiredSelection === "instance" && !hasInstance(selection)) return "NOINSTANCE";
        }
        try {
            $.evalFile(new File(scriptPath));
        } catch (e) {
            return "ERROR|" + encodeURIComponent(String(e.message));
        }
        return "OK";
        /* @@script-file-worker-end@@ */
    }

    // 作業中のドキュメントの名前と、シンボルの名前を返す（変わったかを調べるため）/ Returns the document name and symbol names, to detect changes
    function symbolCheckWorker() {
        if (app.documents.length === 0) return "OK||0|";
        var targetDocument = app.activeDocument;
        var encodedNames = [];
        for (var i = 0; i < targetDocument.symbols.length; i++) {
            try {
                encodedNames.push(encodeURIComponent(targetDocument.symbols[i].name));
            } catch (nameError) {
                encodedNames.push("");
            }
        }
        return "OK|" + encodeURIComponent(targetDocument.name) + "|" + encodedNames.length + "|" + encodedNames.join(";");
        /* @@symbol-check-worker-end@@ */
    }

    // 選択しているシンボル（なければ見本で選んだシンボル）と共通のインスタンスを、すべて選択する / Selects every instance of the selected symbols, or of the picked one
    function symbolSelectWorker(documentKey, encodedName) {
        if (app.documents.length === 0) return "NODOC";
        var targetDocument = app.activeDocument;
        var wantedNames = {};
        var wantedCount = 0;
        function getSymbolName(item) {
            try {
                return item.symbol.name;
            } catch (nameError) {
                return "";
            }
        }
        function addWantedNames(items) {
            for (var i = 0; i < items.length; i++) {
                if (items[i].typename === "GroupItem") addWantedNames(items[i].pageItems);
                else if (items[i].typename === "SymbolItem") {
                    wantedNames["#" + getSymbolName(items[i])] = true;
                    wantedCount++;
                }
            }
        }
        var selection = targetDocument.selection;
        if (selection && selection.typename !== "TextRange") addWantedNames(selection);
        if (wantedCount === 0) {
            if (!encodedName) return "NOINSTANCE";
            if (encodeURIComponent(targetDocument.name) !== documentKey) return "OTHERDOC";
            wantedNames["#" + decodeURIComponent(encodedName)] = true;
        }
        var matches = [];
        for (var j = 0; j < targetDocument.symbolItems.length; j++) {
            var instance = targetDocument.symbolItems[j];
            if (wantedNames["#" + getSymbolName(instance)] === true) matches.push(instance);
        }
        if (matches.length === 0) return "NOMATCH";
        targetDocument.selection = null;
        var selectedCount = 0;
        for (var k = 0; k < matches.length; k++) {
            try {
                matches[k].selected = true;
                if (matches[k].selected) selectedCount++;
            } catch (selectError) {
                /* locked or hidden items cannot be selected */
            }
        }
        app.redraw();
        return selectedCount > 0 ? "OK|" + selectedCount : "NOMATCH";
        /* @@symbol-select-worker-end@@ */
    }

    // 指定したシンボルのインスタンスを数える（ほかのシンボルの中のものは数えない）/ Counts the instances of a symbol, except those inside other symbols
    function symbolCountWorker(documentKey, encodedName) {
        if (app.documents.length === 0) return "NODOC";
        var targetDocument = app.activeDocument;
        if (encodeURIComponent(targetDocument.name) !== documentKey) return "OTHERDOC";
        var symbolName = decodeURIComponent(encodedName);
        var instanceCount = 0;
        for (var i = 0; i < targetDocument.symbolItems.length; i++) {
            try {
                if (targetDocument.symbolItems[i].symbol.name === symbolName) instanceCount++;
            } catch (nameError) {
                /* some names cannot be read until the document is reopened */
            }
        }
        return "OK|" + instanceCount;
        /* @@symbol-count-worker-end@@ */
    }

    // 選択したシンボルと共通のインスタンスを、変形を保ったまま、指定したシンボルにすべて差し替える。中心をそろえ、ロック・非表示のものは変えない
    // Switches every editable instance of the selected symbols to the given one, keeping the transformation and the center
    function symbolSwitchWorker(documentKey, encodedName) {
        if (app.documents.length === 0) return "NODOC";
        var targetDocument = app.activeDocument;
        if (encodeURIComponent(targetDocument.name) !== documentKey) return "OTHERDOC";
        var newName = decodeURIComponent(encodedName);
        var newSymbol = null;
        function getSymbolName(item) {
            try {
                return item.symbol.name;
            } catch (nameError) {
                return "";
            }
        }
        for (var i = 0; i < targetDocument.symbols.length && !newSymbol; i++) {
            try {
                if (targetDocument.symbols[i].name === newName) newSymbol = targetDocument.symbols[i];
            } catch (readError) {
                /* some names cannot be read until the document is reopened */
            }
        }
        if (!newSymbol) return "MISSING";
        var oldNames = {};
        var hasInstance = false;
        function addOldNames(items) {
            for (var j = 0; j < items.length; j++) {
                if (items[j].typename === "GroupItem") addOldNames(items[j].pageItems);
                else if (items[j].typename === "SymbolItem") {
                    var oldName = getSymbolName(items[j]);
                    hasInstance = true;
                    if (oldName && oldName !== newName) oldNames["#" + oldName] = true;
                }
            }
        }
        var selection = targetDocument.selection;
        if (selection && selection.typename !== "TextRange") addOldNames(selection);
        if (!hasInstance) return "NOINSTANCE";
        var targets = [];
        for (var k = 0; k < targetDocument.symbolItems.length; k++) {
            var instance = targetDocument.symbolItems[k];
            if (oldNames["#" + getSymbolName(instance)] === true && instance.editable) targets.push(instance);
        }
        if (targets.length === 0) return "NOSWITCH";
        var failureText = "";
        var switchedCount = 0;
        for (var m = 0; m < targets.length; m++) {
            try {
                var before = targets[m].geometricBounds;
                targets[m].symbol = newSymbol;
                var after = targets[m].geometricBounds;
                targets[m].translate((before[0] + before[2] - after[0] - after[2]) / 2, (before[1] + before[3] - after[1] - after[3]) / 2);
                switchedCount++;
            } catch (switchError) {
                failureText = String(switchError.message);
            }
        }
        try {
            targetDocument.selection = null;
            for (var n = 0; n < targets.length; n++) targets[n].selected = true;
        } catch (selectError) {
            /* the selection is a convenience only */
        }
        app.redraw();
        return switchedCount === 0 ? "ERROR|" + encodeURIComponent(failureText) : "OK|" + switchedCount;
        /* @@symbol-switch-worker-end@@ */
    }

    // 中身が同じシンボルを調べる。大きさが同じものだけを作業用のレイヤーに展開し、中身の特徴を比べる / Finds symbols with the same artwork: those of equal size are expanded on a work layer and compared
    // 返り値は「名前,組の番号,画像で比べる必要があれば1」を ; でつないだもの（2つ以上ある組だけ）/ Returns "name,class,1 when the samples must be compared too" joined with semicolons, for classes of two or more
    function symbolDuplicateWorker(documentKey) {
        if (app.documents.length === 0) return "NODOC";
        var targetDocument = app.activeDocument;
        if (encodeURIComponent(targetDocument.name) !== documentKey) return "OTHERDOC";
        var workLayers = [];
        var origin = null;
        var tokens = null;
        var isUnreadable = false;
        function getWorkLayer() { return workLayers[workLayers.length - 1]; }
        function addWorkLayer() {
            for (var attempt = 1; ; attempt++) {
                try {
                    workLayers.push(targetDocument.layers.add());
                    return;
                } catch (layerError) {
                    if (attempt >= 10) throw layerError;
                    $.sleep(50);
                }
            }
        }
        function addNumbers(numbers) {
            for (var i = 0; i < numbers.length; i++) tokens.push(Number(numbers[i]));
        }
        function addPoint(point) { addNumbers([point[0] - origin[0], point[1] - origin[1]]); }
        function addBounds(bounds) {
            addPoint([bounds[0], bounds[1]]);
            addPoint([bounds[2], bounds[3]]);
        }
        function addMatrix(matrix) { addNumbers([matrix.mValueA, matrix.mValueB, matrix.mValueC, matrix.mValueD]); }
        function addColor(color) {
            tokens.push(String(color.typename));
            switch (color.typename) {
            case "RGBColor":
                addNumbers([color.red, color.green, color.blue]);
                break;
            case "CMYKColor":
                addNumbers([color.cyan, color.magenta, color.yellow, color.black]);
                break;
            case "GrayColor":
                addNumbers([color.gray]);
                break;
            case "LabColor":
                addNumbers([color.l, color.a, color.b]);
                break;
            case "SpotColor":
                tokens.push(color.spot.name);
                addNumbers([color.tint]);
                break;
            case "PatternColor":
                tokens.push(color.pattern.name);
                addNumbers([color.rotation]);
                break;
            case "GradientColor":
                tokens.push(String(color.gradient.type));
                addNumbers([color.angle]);
                for (var i = 0; i < color.gradient.gradientStops.length; i++) {
                    var stop = color.gradient.gradientStops[i];
                    addNumbers([stop.rampPoint, stop.midPoint, stop.opacity]);
                    addColor(stop.color);
                }
                break;
            }
        }
        function addPath(path) {
            tokens.push([path.closed, path.filled, path.stroked, path.clipping, path.guides, path.evenodd].join());
            if (path.filled) {
                addColor(path.fillColor);
                tokens.push(String(path.fillOverprint));
            }
            if (path.stroked) {
                addColor(path.strokeColor);
                tokens.push([path.strokeOverprint, path.strokeCap, path.strokeJoin].join());
                addNumbers([path.strokeWidth, path.strokeMiterLimit, path.strokeDashOffset]);
                tokens.push("dashes");
                addNumbers(path.strokeDashes);
            }
            tokens.push("points");
            for (var i = 0; i < path.pathPoints.length; i++) {
                var pathPoint = path.pathPoints[i];
                addPoint(pathPoint.anchor);
                addPoint(pathPoint.leftDirection);
                addPoint(pathPoint.rightDirection);
            }
        }
        function addText(frame) {
            tokens.push(frame.contents, String(frame.kind), String(frame.orientation));
            addMatrix(frame.matrix);
            for (var i = 0; i < frame.characters.length; i++) {
                var attributes = frame.characters[i].characterAttributes;
                tokens.push(attributes.textFont.name);
                addNumbers([attributes.size, attributes.tracking, attributes.baselineShift, attributes.horizontalScale, attributes.verticalScale]);
                addColor(attributes.fillColor);
                addColor(attributes.strokeColor);
            }
        }
        function addItem(item) {
            tokens.push(item.typename);
            if (item.typename === "Layer") {
                addItems(item.layers);
                addItems(item.pageItems);
                return;
            }
            addNumbers([item.opacity]);
            tokens.push([item.blendingMode, item.isIsolated, item.artworkKnockout, item.hidden].join());
            addBounds(item.geometricBounds);
            addBounds(item.visibleBounds);
            switch (item.typename) {
            case "GroupItem":
                tokens.push(String(item.clipped));
                addItems(item.pageItems);
                break;
            case "CompoundPathItem":
                addItems(item.pathItems);
                break;
            case "PathItem":
                addPath(item);
                break;
            case "TextFrame":
                addText(item);
                break;
            case "SymbolItem":
                tokens.push(item.symbol.name);
                addMatrix(item.matrix);
                break;
            case "PlacedItem":
                tokens.push(item.file.fsName);
                addMatrix(item.matrix);
                break;
            default:
                /* embedded images, meshes and plug-in groups: only their appearance tells them apart */
                isUnreadable = true;
            }
        }
        function addItems(items) {
            tokens.push(String(items.length));
            for (var i = 0; i < items.length; i++) {
                var tokenCount = tokens.length;
                try {
                    addItem(items[i]);
                } catch (itemError) {
                    /* keep the count the same for equal artwork and leave the decision to the samples */
                    tokens.length = tokenCount;
                    tokens.push("unreadable");
                    isUnreadable = true;
                }
            }
        }
        function clearWorkLayer() {
            var workLayer = getWorkLayer();
            while (workLayer.layers.length > 0) workLayer.layers[0].remove();
            while (workLayer.pageItems.length > 0) workLayer.pageItems[0].remove();
        }
        function describeSymbol(entry) {
            for (var attempt = 1; ; attempt++) {
                try {
                    var workLayer = getWorkLayer();
                    clearWorkLayer();
                    targetDocument.activeLayer = workLayer;
                    targetDocument.selection = null;
                    workLayer.symbolItems.add(entry.symbol);
                    /* the returned reference can be invalid, so fetch it from the layer */
                    var instance = workLayer.pageItems[0];
                    var bounds = instance.geometricBounds;
                    origin = [bounds[0], bounds[1]];
                    instance.selected = true;
                    instance.breakLink();
                    tokens = [];
                    isUnreadable = false;
                    /* groups and layers that only wrap the artwork make no difference */
                    var container = workLayer;
                    while (true) {
                        if (container.typename === "Layer" && container.layers.length === 1 && container.pageItems.length === 0) container = container.layers[0];
                        else if (container.pageItems.length === 1 && (container.typename !== "Layer" || container.layers.length === 0) && container.pageItems[0].typename === "GroupItem"
                            && !container.pageItems[0].clipped && container.pageItems[0].opacity === 100 && container.pageItems[0].blendingMode === BlendModes.NORMAL) container = container.pageItems[0];
                        else break;
                    }
                    if (container.typename === "Layer") addItems(container.layers);
                    else tokens.push("0");
                    addItems(container.pageItems);
                    entry.tokens = tokens;
                    entry.isUnreadable = isUnreadable;
                    return;
                } catch (describeError) {
                    if (attempt >= 5) return;
                    $.sleep(50);
                    addWorkLayer();
                }
            }
        }
        function hasSameValues(valuesA, valuesB) {
            if (valuesA.length !== valuesB.length) return false;
            for (var i = 0; i < valuesA.length; i++) {
                if (valuesA[i] === valuesB[i]) continue;
                if (typeof valuesA[i] !== "number" || typeof valuesB[i] !== "number" || !(Math.abs(valuesA[i] - valuesB[i]) < 0.05)) return false;
            }
            return true;
        }
        function measureSymbols() {
            var measured = [];
            for (var i = 0; i < targetDocument.symbols.length; i++) {
                for (var attempt = 1; attempt <= 5; attempt++) {
                    try {
                        var symbol = targetDocument.symbols[i];
                        var encodedName = encodeURIComponent(symbol.name);
                        clearWorkLayer();
                        getWorkLayer().symbolItems.add(symbol);
                        var bounds = getWorkLayer().pageItems[0].geometricBounds;
                        measured.push({ symbol: symbol, name: encodedName, size: [bounds[2] - bounds[0], bounds[1] - bounds[3]], tokens: null, isUnreadable: false });
                        break;
                    } catch (measureError) {
                        /* skipped when it keeps failing; some symbols cannot be read until the document is reopened */
                        $.sleep(50);
                        addWorkLayer();
                    }
                }
            }
            return measured;
        }

        var wasSaved = targetDocument.saved;
        var savedLayer = targetDocument.activeLayer;
        var selection = targetDocument.selection;
        var savedSelection = [];
        if (selection && selection.typename !== "TextRange") for (var s = 0; s < selection.length; s++) savedSelection.push(selection[s]);
        var previousCoordinates = app.coordinateSystem;
        var previousInteraction = app.userInteractionLevel;
        var failureText = "";
        var results = [];
        try {
            app.coordinateSystem = CoordinateSystem.DOCUMENTCOORDINATESYSTEM;
            app.userInteractionLevel = UserInteractionLevel.DONTDISPLAYALERTS;
            addWorkLayer();
            var entries = measureSymbols();
            var classes = [];
            for (var a = 0; a < entries.length; a++) {
                var hasPartner = false;
                for (var b = 0; b < entries.length && !hasPartner; b++) hasPartner = b !== a && hasSameValues(entries[a].size, entries[b].size);
                if (!hasPartner) continue;
                describeSymbol(entries[a]);
                if (!entries[a].tokens) continue;
                var isPlaced = false;
                for (var c = 0; c < classes.length && !isPlaced; c++) {
                    isPlaced = hasSameValues(classes[c][0].tokens, entries[a].tokens);
                    if (isPlaced) classes[c].push(entries[a]);
                }
                if (!isPlaced) classes.push([entries[a]]);
            }
            for (var d = 0; d < classes.length; d++) {
                if (classes[d].length < 2) continue;
                for (var e = 0; e < classes[d].length; e++) results.push([classes[d][e].name, d, classes[d][0].isUnreadable ? 1 : 0].join());
            }
        } catch (findError) {
            failureText = String(findError.message);
        }
        for (var w = workLayers.length - 1; w >= 0; w--) {
            try {
                workLayers[w].remove();
            } catch (removeError) {
                failureText = failureText || String(removeError.message);
            }
        }
        try {
            targetDocument.activeLayer = savedLayer;
            targetDocument.selection = null;
            for (var t = 0; t < savedSelection.length; t++) savedSelection[t].selected = true;
        } catch (restoreError) {
            /* the selection is a convenience only */
        }
        app.coordinateSystem = previousCoordinates;
        app.userInteractionLevel = previousInteraction;
        if (wasSaved) targetDocument.saved = true;
        return failureText ? "ERROR|" + encodeURIComponent(failureText) : "OK|" + results.join(";");
        /* @@symbol-duplicate-worker-end@@ */
    }

    // 重複したシンボルを統合する。インスタンスを残すシンボルに差し替え（位置と変形は保つ）、すべて差し替えられたら、もとのシンボルを消す
    // Merges duplicates: switches their instances to the kept symbol in place, then removes each symbol whose instances were all switched
    // encodedPairs は「消す名前,残す名前」を ; でつないだもの / encodedPairs holds "removed,kept" pairs joined with semicolons
    function symbolMergeWorker(documentKey, encodedPairs) {
        if (app.documents.length === 0) return "NODOC";
        var targetDocument = app.activeDocument;
        if (encodeURIComponent(targetDocument.name) !== documentKey) return "OTHERDOC";
        function findSymbol(symbolName) {
            for (var i = 0; i < targetDocument.symbols.length; i++) {
                try {
                    if (targetDocument.symbols[i].name === symbolName) return targetDocument.symbols[i];
                } catch (nameError) {
                    /* some names cannot be read until the document is reopened */
                }
            }
            return null;
        }
        function getSymbolName(item) {
            try {
                return item.symbol.name;
            } catch (nameError) {
                return "";
            }
        }
        function unlock(item, records) {
            /* from the outermost layer inward; nothing inside a locked or hidden layer can be changed */
            var chain = [];
            for (var ancestor = item; ancestor && ancestor.typename !== "Document"; ancestor = ancestor.parent) chain.push(ancestor);
            while (chain.length > 0) {
                var node = chain.pop();
                if (node.locked) {
                    node.locked = false;
                    records.push([node, "locked", true]);
                }
                var visibilityKey = node.typename === "Layer" ? "visible" : "hidden";
                var editableValue = visibilityKey === "visible";
                if (node[visibilityKey] !== editableValue) {
                    node[visibilityKey] = editableValue;
                    records.push([node, visibilityKey, !editableValue]);
                }
            }
        }
        function relock(records) {
            for (var i = records.length - 1; i >= 0; i--) records[i][0][records[i][1]] = records[i][2];
        }
        function switchInstance(instance, keptSymbol) {
            var records = [];
            try {
                unlock(instance, records);
                var before = instance.geometricBounds;
                instance.symbol = keptSymbol;
                /* the registration points may differ, so move the artwork back to where it was */
                var after = instance.geometricBounds;
                instance.translate(before[0] - after[0], before[1] - after[1]);
            } finally {
                relock(records);
            }
        }
        function removeSymbol(symbol) {
            for (var attempt = 1; ; attempt++) {
                try {
                    symbol.remove();
                    return true;
                } catch (removeError) {
                    /* still used inside another symbol; leave it */
                    if (attempt >= 3) return false;
                    $.sleep(50);
                }
            }
        }
        function mergePair(removedName, keptName) {
            var keptSymbol = findSymbol(keptName);
            var removedSymbol = findSymbol(removedName);
            if (!keptSymbol || !removedSymbol) return false;
            var instances = [];
            for (var i = 0; i < targetDocument.symbolItems.length; i++) {
                if (getSymbolName(targetDocument.symbolItems[i]) === removedName) instances.push(targetDocument.symbolItems[i]);
            }
            for (var j = 0; j < instances.length; j++) {
                switchInstance(instances[j], keptSymbol);
                switchedCount++;
            }
            return removeSymbol(removedSymbol);
        }
        var pairs = encodedPairs.split(";");
        var mergedCount = 0;
        var switchedCount = 0;
        var failedCount = 0;
        var failureText = "";
        for (var p = 0; p < pairs.length; p++) {
            var names = pairs[p].split(",");
            try {
                if (mergePair(decodeURIComponent(names[0]), decodeURIComponent(names[1]))) mergedCount++;
                else failedCount++;
            } catch (mergeError) {
                failedCount++;
                failureText = String(mergeError.message);
            }
        }
        app.redraw();
        if (mergedCount + switchedCount === 0 && failureText) return "ERROR|" + encodeURIComponent(failureText);
        return "OK|" + mergedCount + "|" + switchedCount + "|" + failedCount;
        /* @@symbol-merge-worker-end@@ */
    }


    // シンボルの名前と、選択しているインスタンスのシンボルかどうか（1・0 の並び）を返す / Returns the symbol names and which of them are selected, as 1s and 0s
    function symbolNamesWorker() {
        if (app.documents.length === 0) return "NODOC";
        var targetDocument = app.activeDocument;
        if (targetDocument.symbols.length === 0) return "NOSYMBOL";
        var selectedNames = {};
        function collectNames(items) {
            for (var i = 0; i < items.length; i++) {
                if (items[i].typename === "GroupItem") collectNames(items[i].pageItems);
                else if (items[i].typename === "SymbolItem") {
                    try {
                        selectedNames["#" + items[i].symbol.name] = true;
                    } catch (selectedError) {
                        /* some names cannot be read until the document is reopened */
                    }
                }
            }
        }
        var selection = targetDocument.selection;
        if (selection && selection.typename !== "TextRange") collectNames(selection);
        var encodedNames = [];
        var flags = "";
        for (var j = 0; j < targetDocument.symbols.length; j++) {
            var symbolName = "";
            try {
                symbolName = targetDocument.symbols[j].name;
            } catch (nameError) {
                /* left blank, so it is not renamed */
            }
            encodedNames.push(encodeURIComponent(symbolName));
            flags += symbolName && selectedNames["#" + symbolName] === true ? "1" : "0";
        }
        return "OK|" + encodeURIComponent(targetDocument.name) + "|" + encodedNames.join(";") + "|" + flags;
        /* @@symbol-names-worker-end@@ */
    }

    // シンボルの名前を書き換える。入れ替えでぶつからないよう、いったん仮の名前にする / Renames symbols by way of temporary names, so swapped names do not clash
    function symbolRenameWorker(documentKey, encodedCurrent, encodedNew) {
        if (app.documents.length === 0) return "NODOC";
        var targetDocument = app.activeDocument;
        if (encodeURIComponent(targetDocument.name) !== documentKey) return "OTHERDOC";
        var currentNames = encodedCurrent.split(";");
        var newNames = encodedNew.split(";");
        var wantedNames = {};
        for (var i = 0; i < currentNames.length; i++) wantedNames["#" + decodeURIComponent(currentNames[i])] = decodeURIComponent(newNames[i]);
        var existingNames = {};
        var renames = [];
        for (var j = 0; j < targetDocument.symbols.length; j++) {
            try {
                var symbol = targetDocument.symbols[j];
                var nameKey = "#" + symbol.name;
                existingNames[nameKey] = true;
                if (wantedNames.hasOwnProperty(nameKey)) renames.push({ symbol: symbol, currentName: symbol.name, newName: wantedNames[nameKey] });
            } catch (nameError) {
                /* some names cannot be read until the document is reopened */
            }
        }
        if (renames.length < currentNames.length) return "MISSING";
        var doneCount = 0;
        try {
            for (var k = 0; k < renames.length; k++) {
                renames[k].isTemporary = existingNames["#" + renames[k].newName] === true;
                if (renames[k].isTemporary) renames[k].symbol.name = "__rename_" + new Date().getTime() + "_" + k;
            }
            for (var m = 0; m < renames.length; m++) {
                renames[m].symbol.name = renames[m].newName;
                renames[m].isTemporary = false;
                doneCount++;
            }
        } catch (renameError) {
            for (var n = 0; n < renames.length; n++) {
                try {
                    if (renames[n].isTemporary) renames[n].symbol.name = renames[n].currentName;
                } catch (restoreError) {
                    /* leave the temporary name */
                }
            }
            return "ERROR|" + encodeURIComponent(String(renameError.message));
        }
        return "OK|" + doneCount;
        /* @@symbol-rename-worker-end@@ */
    }

    // シンボル内のテキストを調べる（mode が "list"）、または置き換える（"replace"）。定義は直接書き換えられないので、新しいシンボルを作ってインスタンスを差し替える
    // Lists ("list") or replaces ("replace") the text in symbols. A definition cannot be edited, so a new symbol is made and every instance is switched to it
    // encodedSymbolName：list では、シンボルを選択していないときに使う名前。replace では、対象の名前。frameIndex は、replace で置き換えるテキストの番号
    function symbolTextWorker(mode, documentKey, encodedSymbolName, frameIndex, findText, replaceText, keptSuffix) {
        if (app.documents.length === 0) return "NODOC";
        var targetDocument = app.activeDocument;
        var currentKey = encodeURIComponent(targetDocument.name);
        if (mode === "replace" && currentKey !== documentKey) return "OTHERDOC";
        var wantedNames = {};
        var hasWanted = false;
        function want(symbolName) {
            wantedNames["#" + symbolName] = true;
            hasWanted = true;
        }
        function wantSelected(items) {
            for (var i = 0; i < items.length; i++) {
                if (items[i].typename === "GroupItem") wantSelected(items[i].pageItems);
                else if (items[i].typename === "SymbolItem") want(items[i].symbol.name);
            }
        }
        function collectFrames(items, frames) {
            for (var i = 0; i < items.length; i++) {
                if (items[i].typename === "GroupItem") collectFrames(items[i].pageItems, frames);
                else if (items[i].typename === "TextFrame") frames.push(items[i]);
            }
            return frames;
        }
        function unlock(item, records) {
            /* from the outermost layer inward; nothing inside a locked or hidden layer can be changed */
            var chain = [];
            for (var ancestor = item; ancestor && ancestor.typename !== "Document"; ancestor = ancestor.parent) chain.push(ancestor);
            while (chain.length > 0) {
                var node = chain.pop();
                if (node.locked) {
                    node.locked = false;
                    records.push([node, "locked", true]);
                }
                var visibilityKey = node.typename === "Layer" ? "visible" : "hidden";
                var editableValue = visibilityKey === "visible";
                if (node[visibilityKey] !== editableValue) {
                    node[visibilityKey] = editableValue;
                    records.push([node, visibilityKey, !editableValue]);
                }
            }
        }
        function relock(records) {
            for (var i = records.length - 1; i >= 0; i--) records[i][0][records[i][1]] = records[i][2];
        }
        function expandSymbol(symbol) {
            targetDocument.activeLayer = workLayer;
            targetDocument.selection = null;
            workLayer.symbolItems.add(symbol);
            /* the returned reference can be invalid, so fetch it from the layer */
            workLayer.pageItems[0].selected = true;
            workLayer.pageItems[0].breakLink();
            if (workLayer.layers.length === 0 && workLayer.pageItems.length === 1 && workLayer.pageItems[0].typename === "GroupItem") return workLayer.pageItems[0];
            /* breakLink can also yield loose items or a sublayer, so gather everything in one group */
            var contentGroup = workLayer.groupItems.add();
            for (var i = workLayer.pageItems.length - 1; i >= 0; i--) {
                if (workLayer.pageItems[i] !== contentGroup) workLayer.pageItems[i].move(contentGroup, ElementPlacement.PLACEATBEGINNING);
            }
            while (workLayer.layers.length > 0) {
                var subLayer = workLayer.layers[workLayer.layers.length - 1];
                while (subLayer.pageItems.length > 0) subLayer.pageItems[subLayer.pageItems.length - 1].move(contentGroup, ElementPlacement.PLACEATBEGINNING);
                subLayer.remove();
            }
            /* keep the artwork from gaining a group level every time */
            var isWrapped = contentGroup.pageItems.length === 1 && contentGroup.pageItems[0].typename === "GroupItem";
            return isWrapped ? contentGroup.pageItems[0] : contentGroup;
        }
        function clearWorkLayer() {
            while (workLayer.layers.length > 0) workLayer.layers[0].remove();
            while (workLayer.pageItems.length > 0) workLayer.pageItems[0].remove();
        }
        function replaceInFrame(frame) {
            /* from the right, so that the positions found stay valid; only the matched characters change, which keeps the formatting */
            var contents = frame.contents;
            var starts = [];
            for (var at = contents.indexOf(findText); at >= 0; at = contents.indexOf(findText, at + findText.length)) starts.push(at);
            for (var i = starts.length - 1; i >= 0; i--) {
                for (var j = starts[i] + findText.length - 1; j > starts[i]; j--) frame.characters[j].remove();
                if (replaceText) frame.characters[starts[i]].contents = replaceText;
                else frame.characters[starts[i]].remove();
            }
        }
        function findRegistrationPoint(symbol, centeredSymbol) {
            /* the point cannot be read, so derive it from the shift against the same artwork registered at its center */
            var points = SymbolRegistrationPoint;
            var table = [
                [points.SYMBOLTOPLEFTPOINT, points.SYMBOLTOPMIDDLEPOINT, points.SYMBOLTOPRIGHTPOINT],
                [points.SYMBOLMIDDLELEFTPOINT, points.SYMBOLCENTERPOINT, points.SYMBOLMIDDLERIGHTPOINT],
                [points.SYMBOLBOTTOMLEFTPOINT, points.SYMBOLBOTTOMMIDDLEPOINT, points.SYMBOLBOTTOMRIGHTPOINT]
            ];
            var probeCount = workLayer.pageItems.length;
            targetDocument.activeLayer = workLayer;
            workLayer.symbolItems.add(symbol);
            if (workLayer.pageItems.length !== probeCount + 1) throw new Error("cannot place the symbol");
            var probe = workLayer.pageItems[0];
            var before = probe.geometricBounds;
            probe.symbol = centeredSymbol;
            var after = probe.geometricBounds;
            probe.remove();
            var halfWidth = (before[2] - before[0]) / 2;
            var halfHeight = (before[1] - before[3]) / 2;
            var shiftX = after[0] - before[0];
            var shiftY = after[1] - before[1];
            var columnStep = halfWidth > 0 ? Math.round(shiftX / halfWidth) : 0;
            var rowStep = halfHeight > 0 ? Math.round(shiftY / halfHeight) : 0;
            if (Math.abs(columnStep) > 1 || Math.abs(rowStep) > 1) return null;
            if (Math.abs(shiftX - columnStep * halfWidth) > 0.1 || Math.abs(shiftY - rowStep * halfHeight) > 0.1) return null;
            return table[1 - rowStep][1 + columnStep];
        }
        function switchInstances(oldSymbol, newSymbol, centeredSymbol) {
            /* centeredSymbol is given when the old registration point is unknown; the shift it causes is moved back */
            var switched = [];
            try {
                for (var i = 0; i < targetDocument.symbolItems.length; i++) {
                    var instance = targetDocument.symbolItems[i];
                    if (instance.symbol !== oldSymbol) continue;
                    var records = [];
                    try {
                        unlock(instance, records);
                        var before = instance.geometricBounds;
                        switched.push([instance, instance.position]);
                        if (centeredSymbol) {
                            instance.symbol = centeredSymbol;
                            var after = instance.geometricBounds;
                            instance.translate(before[0] - after[0], before[1] - after[1]);
                        }
                        instance.symbol = newSymbol;
                    } finally {
                        relock(records);
                    }
                }
            } catch (switchError) {
                for (var j = 0; j < switched.length; j++) {
                    var undoRecords = [];
                    try {
                        unlock(switched[j][0], undoRecords);
                        switched[j][0].symbol = oldSymbol;
                        switched[j][0].position = switched[j][1];
                    } catch (undoError) {
                        /* it could not be edited, so it was not switched */
                    } finally {
                        relock(undoRecords);
                    }
                }
                throw switchError;
            }
        }
        function removeQuietly(symbol) {
            try {
                symbol.remove();
            } catch (removeError) {
                /* still used inside another symbol, or out of reach of scripts; leave it */
            }
        }
        function makeSymbol(artwork, registrationPoint) {
            /* now and then a new symbol cannot be read or changed by scripts at all, while another one made right after it can */
            for (var attempt = 1; ; attempt++) {
                var madeSymbol = targetDocument.symbols.add(artwork, registrationPoint);
                try {
                    madeSymbol.name = madeSymbol.name;
                    return madeSymbol;
                } catch (makeError) {
                    removeQuietly(madeSymbol);
                    if (attempt >= 5) throw makeError;
                }
            }
        }
        function renameToKept(symbol, symbolName) {
            for (var number = 1; ; number++) {
                try {
                    symbol.name = symbolName + keptSuffix + (number > 1 ? number : "");
                    return;
                } catch (renameError) {
                    /* the name may be taken */
                    if (number >= 5) throw renameError;
                }
            }
        }
        function rebuildSymbol(oldSymbol, contentGroup, frame) {
            var symbolName = oldSymbol.name;
            var newSymbol = null;
            var centeredSymbol = makeSymbol(contentGroup, SymbolRegistrationPoint.SYMBOLCENTERPOINT);
            try {
                var registrationPoint = findRegistrationPoint(oldSymbol, centeredSymbol);
                var records = [];
                unlock(frame, records);
                replaceInFrame(frame);
                relock(records);
                newSymbol = makeSymbol(contentGroup, registrationPoint || SymbolRegistrationPoint.SYMBOLCENTERPOINT);
                /* settle the names first, so that a failure leaves the instances untouched */
                renameToKept(oldSymbol, symbolName);
                newSymbol.name = symbolName;
                switchInstances(oldSymbol, newSymbol, registrationPoint ? null : centeredSymbol);
            } catch (rebuildError) {
                if (newSymbol) removeQuietly(newSymbol);
                try {
                    oldSymbol.name = symbolName;
                } catch (restoreError) {
                    /* keep the other name */
                }
                throw rebuildError;
            } finally {
                removeQuietly(centeredSymbol);
            }
            removeQuietly(oldSymbol);
        }

        var selection = targetDocument.selection;
        if (!selection || selection.typename === "TextRange") selection = [];
        if (mode === "replace") {
            want(decodeURIComponent(encodedSymbolName));
        } else {
            try {
                wantSelected(selection);
            } catch (nameError) {
                return "ERROR|" + encodeURIComponent(String(nameError.message));
            }
            if (!hasWanted && encodedSymbolName && currentKey === documentKey) want(decodeURIComponent(encodedSymbolName));
        }
        if (!hasWanted) return "NOINSTANCE";
        var targetSymbols = [];
        for (var s = 0; s < targetDocument.symbols.length; s++) {
            try {
                if (wantedNames["#" + targetDocument.symbols[s].name] === true) targetSymbols.push(targetDocument.symbols[s]);
            } catch (readError) {
                /* some names cannot be read until the document is reopened */
            }
        }
        if (targetSymbols.length === 0) return "MISSING";

        var savedSelection = [];
        for (var k = 0; k < selection.length; k++) savedSelection.push(selection[k]);
        var savedLayer = targetDocument.activeLayer;
        var workLayer = targetDocument.layers.add();
        var entries = [];
        var isReplaced = false;
        var failureText = "";
        for (var t = 0; t < targetSymbols.length; t++) {
            try {
                var encodedName = encodeURIComponent(targetSymbols[t].name);
                var contentGroup = expandSymbol(targetSymbols[t]);
                var frames = collectFrames([contentGroup], []);
                if (mode === "list") {
                    for (var f = 0; f < frames.length; f++) {
                        if (frames[f].contents) entries.push(encodedName + "," + f + "," + encodeURIComponent(frames[f].contents));
                    }
                } else if (frames[frameIndex] && frames[frameIndex].contents.indexOf(findText) >= 0) {
                    rebuildSymbol(targetSymbols[t], contentGroup, frames[frameIndex]);
                    isReplaced = true;
                }
            } catch (textError) {
                failureText = String(textError.message);
            }
            try {
                clearWorkLayer();
            } catch (clearError) {
                /* removed together with the layer */
            }
        }
        workLayer.remove();
        targetDocument.activeLayer = savedLayer;
        targetDocument.selection = null;
        for (var r = 0; r < savedSelection.length; r++) {
            try {
                savedSelection[r].selected = true;
            } catch (selectError) {
                /* the selection is a convenience only */
            }
        }
        app.redraw();
        if (entries.length > 0) return "OK|" + currentKey + "|" + entries.join(";");
        if (isReplaced) return "OK";
        return failureText ? "ERROR|" + encodeURIComponent(failureText) : "NOTEXT";
        /* @@symbol-text-worker-end@@ */
    }

    // 使っていないシンボルの名前を返す。使っているシンボルを作業用のドキュメントに写し、その中で使っているシンボルも調べる / Lists unused symbols; used ones are copied to a throwaway document to find the symbols nested in them
    function symbolUnusedWorker() {
        if (app.documents.length === 0) return "NODOC";
        var targetDocument = app.activeDocument;
        if (targetDocument.symbols.length === 0) return "NOSYMBOL";
        function getSymbolName(symbol) {
            try {
                return symbol.name;
            } catch (nameError) {
                return "";
            }
        }
        function retryWhileBusy(work) {
            for (var attempt = 1; ; attempt++) {
                try {
                    return work();
                } catch (busyError) {
                    if (attempt >= 5) throw busyError;
                    $.sleep(50);
                }
            }
        }
        var usedNames = {};
        var sources = [];
        for (var i = 0; i < targetDocument.symbolItems.length; i++) {
            var instance = targetDocument.symbolItems[i];
            var instanceName = getSymbolName(instance.symbol);
            if (!instanceName || usedNames["#" + instanceName] === true) continue;
            usedNames["#" + instanceName] = true;
            sources.push(instance);
        }
        function copySource(source) {
            retryWhileBusy(function () { source.duplicate(checkDocument.layers[0], ElementPlacement.PLACEATBEGINNING); });
        }
        function readCopiedName(symbolIndex) {
            return retryWhileBusy(function () { return checkDocument.symbols[symbolIndex].name; });
        }
        function findNestedSymbols() {
            checkDocument = app.documents.add(targetDocument.documentColorSpace, 200, 200);
            retryWhileBusy(function () {
                for (var j = checkDocument.symbols.length - 1; j >= 0; j--) checkDocument.symbols[j].remove();
            });
            for (var k = 0; k < sources.length; k++) copySource(sources[k]);
            for (var m = 0; m < checkDocument.symbols.length; m++) usedNames["#" + readCopiedName(m)] = true;
        }
        var previousInteraction = app.userInteractionLevel;
        var checkDocument = null;
        var failureText = "";
        var isDone = sources.length === 0 || sources.length === targetDocument.symbols.length;
        app.userInteractionLevel = UserInteractionLevel.DONTDISPLAYALERTS;
        /* copying an instance brings along the symbols used inside it; symbols sometimes stay unreadable in a new document, so start over with another one */
        for (var pass = 0; pass < 8 && !isDone; pass++) {
            try {
                findNestedSymbols();
                isDone = true;
            } catch (checkError) {
                failureText = String(checkError.message);
            }
            if (checkDocument) checkDocument.close(SaveOptions.DONOTSAVECHANGES);
            checkDocument = null;
            targetDocument.activate();
        }
        app.userInteractionLevel = previousInteraction;
        if (!isDone) return "ERROR|" + encodeURIComponent(failureText);
        var unusedNames = [];
        for (var n = 0; n < targetDocument.symbols.length; n++) {
            var symbolName = getSymbolName(targetDocument.symbols[n]);
            if (symbolName && usedNames["#" + symbolName] !== true) unusedNames.push(encodeURIComponent(symbolName));
        }
        return "OK|" + encodeURIComponent(targetDocument.name) + "|" + unusedNames.join(";");
        /* @@symbol-unused-worker-end@@ */
    }

    // 使っていないシンボルのうち、指定したものだけを、シンボルパネルの「未使用項目を選択」と「削除」のアクションで消す / Deletes the given unused symbols with the Symbols panel commands, played as an action
    function symbolPruneWorker(documentKey, encodedTargets, actionSource, setName, actionName) {
        if (app.documents.length === 0) return "NODOC";
        var targetDocument = app.activeDocument;
        if (encodeURIComponent(targetDocument.name) !== documentKey) return "OTHERDOC";
        var targetNames = {};
        var encodedNames = encodedTargets.split(";");
        for (var i = 0; i < encodedNames.length; i++) targetNames["#" + decodeURIComponent(encodedNames[i])] = true;
        function retryWhileBusy(work) {
            for (var attempt = 1; ; attempt++) {
                try {
                    return work();
                } catch (busyError) {
                    if (attempt >= 30) throw busyError;
                    $.sleep(50);
                }
            }
        }
        function isTarget(symbol) {
            try {
                return targetNames["#" + symbol.name] === true;
            } catch (nameError) {
                return false;
            }
        }
        function protectSymbol(symbol) {
            retryWhileBusy(function () { guardLayer.symbolItems.add(symbol); });
        }
        function unloadAction() {
            try {
                app.unloadAction(setName, "");
            } catch (unloadError) {
                /* not loaded */
            }
        }
        var symbolCount = targetDocument.symbols.length;
        var previousLayer = targetDocument.activeLayer;
        var previousSelection = targetDocument.selection;
        var guardLayer = null;
        var failureText = "";
        var actionFile = new File(Folder.temp + "/" + setName + new Date().getTime() + ".aia");
        try {
            /* the action deletes every unused symbol, so give the ones to keep a temporary instance */
            guardLayer = retryWhileBusy(function () { return targetDocument.layers.add(); });
            for (var j = 0; j < symbolCount; j++) {
                if (!isTarget(targetDocument.symbols[j])) protectSymbol(targetDocument.symbols[j]);
            }
            actionFile.encoding = "UTF-8";
            if (!actionFile.open("w")) throw new Error("cannot write the action file");
            actionFile.write(actionSource);
            actionFile.close();
            unloadAction();
            app.loadAction(actionFile);
            /* removing a symbol can leave the symbols inside it unused, so repeat until nothing changes */
            for (var pass = 0; pass < 20; pass++) {
                var countBefore = targetDocument.symbols.length;
                if (countBefore === 0) break;
                app.doScript(actionName, setName);
                if (targetDocument.symbols.length === countBefore) break;
            }
        } catch (pruneError) {
            failureText = String(pruneError.message);
        }
        unloadAction();
        actionFile.remove();
        try {
            if (guardLayer) retryWhileBusy(function () { guardLayer.remove(); });
        } catch (layerError) {
            failureText = failureText || String(layerError.message);
        }
        try {
            targetDocument.activeLayer = previousLayer;
            targetDocument.selection = previousSelection;
        } catch (restoreError) {
            /* the selection is a convenience only */
        }
        app.redraw();
        return failureText ? "ERROR|" + encodeURIComponent(failureText) : "OK|" + (symbolCount - targetDocument.symbols.length);
        /* @@symbol-prune-worker-end@@ */
    }

    // 選択したシンボルの変形を、シンボルパネルの「変形をリセット」のアクションで戻す。withOpacity なら、不透明度も100%にする / Resets the selected instances with the Symbols panel command, played as an action; withOpacity also sets the opacity to 100%
    function symbolResetWorker(actionSource, setName, actionName, withOpacity) {
        if (app.documents.length === 0) return "NODOC";
        var targetDocument = app.activeDocument;
        function countInstances(items) {
            var instanceCount = 0;
            for (var i = 0; i < items.length; i++) {
                if (items[i].typename === "SymbolItem") instanceCount++;
                else if (items[i].typename === "GroupItem") instanceCount += countInstances(items[i].pageItems);
            }
            return instanceCount;
        }
        function resetOpacity(items) {
            for (var i = 0; i < items.length; i++) {
                if (items[i].typename === "GroupItem") resetOpacity(items[i].pageItems);
                else if (items[i].typename === "SymbolItem" && !items[i].locked && items[i].opacity !== 100) items[i].opacity = 100;
            }
        }
        function unloadAction() {
            try {
                app.unloadAction(setName, "");
            } catch (unloadError) {
                /* not loaded */
            }
        }
        var selection = targetDocument.selection;
        var selectedCount = selection && selection.typename !== "TextRange" ? countInstances(selection) : 0;
        if (selectedCount === 0) return "NOINSTANCE";
        var actionFile = new File(Folder.temp + "/" + setName + new Date().getTime() + ".aia");
        try {
            actionFile.encoding = "UTF-8";
            if (!actionFile.open("w")) throw new Error("cannot write the action file");
            actionFile.write(actionSource);
            actionFile.close();
            unloadAction();
            app.loadAction(actionFile);
            /* before the action, while the references in the selection are still valid */
            if (withOpacity) resetOpacity(selection);
            app.doScript(actionName, setName);
        } catch (resetError) {
            return "ERROR|" + encodeURIComponent(String(resetError.message));
        } finally {
            unloadAction();
            actionFile.remove();
        }
        app.redraw();
        return "OK|" + selectedCount;
        /* @@symbol-reset-worker-end@@ */
    }

    // シンボルを mode に応じて配置・置換し、できたシンボルを選択する / Places or swaps instances depending on mode, and selects the result
    // place：ウィンドウの中央 / placeOnArtboard：現在のアートボードの中央 / replace・replaceToFit：選択したオブジェクトと置き換え / anchors：選択したアンカーポイント
    function symbolPlaceWorker(documentKey, encodedName, mode) {
        if (app.documents.length === 0) return "NODOC";
        var targetDocument = app.activeDocument;
        var symbol = null;
        if (encodeURIComponent(targetDocument.name) !== documentKey) return "OTHERDOC";
        var symbolName = decodeURIComponent(encodedName);
        for (var i = 0; i < targetDocument.symbols.length && !symbol; i++) {
            try {
                if (targetDocument.symbols[i].name === symbolName) symbol = targetDocument.symbols[i];
            } catch (nameError) {
                /* some names cannot be read until the document is reopened */
            }
        }
        if (!symbol) return "MISSING";

        function collectTargets() {
            var targets = [];
            var selection = targetDocument.selection;
            if (!selection || selection.typename === "TextRange") return targets;
            var seenIds = {};
            for (var j = 0; j < selection.length; j++) {
                var target = selection[j];
                /* a subpath stands for its whole compound path */
                while (target.parent && target.parent.typename === "CompoundPathItem") target = target.parent;
                /* replacing a mask would release the clipping group */
                if (target.clipping === true || seenIds[target.uuid]) continue;
                seenIds[target.uuid] = true;
                targets.push(target);
            }
            return targets;
        }
        function getSelectedAnchorPositions(items) {
            /* walk the containers with a to-do list; the next item is always at the end */
            var positions = [];
            var waiting = [];
            function putInLine(list) {
                for (var j = list.length - 1; j >= 0; j--) waiting.push(list[j]);
            }
            putInLine(items);
            while (waiting.length > 0) {
                var current = waiting.pop();
                switch (current.typename) {
                case "GroupItem":
                    putInLine(current.pageItems);
                    break;
                case "CompoundPathItem":
                    putInLine(current.pathItems);
                    break;
                case "PathItem":
                    if (current.guides || current.clipping) break;
                    /* selectedPathPoints also holds points of which only a handle is active */
                    var activePoints = current.selectedPathPoints;
                    for (var n = 0; n < activePoints.length; n++) {
                        if (activePoints[n].selected === PathPointSelection.ANCHORPOINT) positions.push(activePoints[n].anchor);
                    }
                    break;
                }
            }
            return positions;
        }
        function getCenter(bounds) {
            return [(bounds[0] + bounds[2]) / 2, (bounds[1] + bounds[3]) / 2];
        }
        function getVisibleBounds(item) {
            /* the bounds of a clipping group include the hidden parts, so use its mask, the frontmost item */
            while (item.typename === "GroupItem" && item.clipped && item.pageItems.length > 0) item = item.pageItems[0];
            return item.geometricBounds;
        }
        function fitInstance(instance, bounds) {
            /* keep the proportions; a side without length (a straight line) is left out of the comparison */
            var currentBounds = instance.geometricBounds;
            var currentSize = [currentBounds[2] - currentBounds[0], currentBounds[1] - currentBounds[3]];
            var fitSize = [bounds[2] - bounds[0], bounds[1] - bounds[3]];
            var ratio = 0;
            for (var side = 0; side < 2; side++) {
                if (currentSize[side] < 0.001 || fitSize[side] < 0.001) continue;
                var sideRatio = fitSize[side] / currentSize[side];
                if (ratio === 0 || sideRatio < ratio) ratio = sideRatio;
            }
            if (ratio > 0) instance.resize(ratio * 100, ratio * 100, true, true, true, true, ratio * 100);
        }
        function addInstance(targetLayer, center, replacedItem, fitBounds) {
            var countBefore = targetLayer.pageItems.length;
            for (var attempt = 1; ; attempt++) {
                try {
                    /* the returned reference can be invalid although the item exists, so fetch it again from the layer */
                    var instance = targetLayer.pageItems.length > countBefore ? targetLayer.pageItems[0] : targetLayer.symbolItems.add(symbol);
                    if (fitBounds) fitInstance(instance, fitBounds);
                    var instanceCenter = getCenter(instance.geometricBounds);
                    instance.translate(center[0] - instanceCenter[0], center[1] - instanceCenter[1]);
                    if (replacedItem) instance.move(replacedItem, ElementPlacement.PLACEBEFORE);
                    return instance;
                } catch (e) {
                    if (attempt >= 20) throw e;
                    $.sleep(50);
                }
            }
        }

        var selectedItems = targetDocument.selection;
        if (!selectedItems || selectedItems.typename === "TextRange") selectedItems = [];
        var targets = [];
        if (mode === "replace" || mode === "replaceToFit") {
            targets = collectTargets();
            if (targets.length === 0) return "NOSELECTION";
        } else {
            for (var container = targetDocument.activeLayer; container && container.typename === "Layer"; container = container.parent) {
                if (container.locked || !container.visible) return "LOCKED";
            }
        }
        var previousCoordinates = app.coordinateSystem;
        var instances = [];
        var failureText = "";
        try {
            app.coordinateSystem = CoordinateSystem.DOCUMENTCOORDINATESYSTEM;
            if (targets.length > 0) {
                for (var k = 0; k < targets.length; k++) {
                    var targetBounds = getVisibleBounds(targets[k]);
                    instances.push(addInstance(targets[k].layer, getCenter(targetBounds), targets[k], mode === "replaceToFit" ? targetBounds : null));
                    targets[k].remove();
                }
            } else {
                /* centerPoint, artboardRect and anchors follow app.coordinateSystem, set to document coordinates above */
                var centers;
                if (mode === "anchors") centers = getSelectedAnchorPositions(selectedItems);
                else if (mode === "placeOnArtboard") centers = [getCenter(targetDocument.artboards[targetDocument.artboards.getActiveArtboardIndex()].artboardRect)];
                else centers = [targetDocument.activeView.centerPoint];
                for (var c = 0; c < centers.length; c++) instances.push(addInstance(targetDocument.activeLayer, centers[c], null, null));
            }
        } catch (placeError) {
            failureText = String(placeError.message);
        }
        try {
            if (instances.length > 0) targetDocument.selection = null;
            for (var m = 0; m < instances.length; m++) instances[m].selected = true;
            app.redraw();
        } catch (selectError) {
            /* the selection is a convenience only */
        }
        app.coordinateSystem = previousCoordinates;
        if (!failureText && instances.length === 0) return "NOANCHOR";
        return failureText ? "ERROR|" + encodeURIComponent(failureText) : "OK|" + instances.length;
        /* @@symbol-place-worker-end@@ */
    }
})();
