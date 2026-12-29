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
Script-ID=com.swwwitch.illustrator.ArtboardDisplayPresetManagerPalette
Meta-Default-language=ja
Name=アートボード関連の環境設定マネージャー
Name[en]=Manage artboard display preferences
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.3.14
Release-Date=2026-03-23
Tags=preferences,環境設定
X-com.swwwitch-Script-Name=ArtboardDisplayPresetManagerPalette
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ArtboardDisplayPresetManagerPalette.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ArtboardDisplayPresetManagerPalette.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n9eba8ab03170
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/preference/ArtboardDisplayPresetManagerPalette.jsx
Description-BEGIN
[ja]
アートボード関連のIllustrator環境設定を、常駐パレットでまとめて切り替えます。
アートボードのサイズ確認とリサイズ、名前表示と枠線、プリセット、カンバスカラーの切り替えに対応します。
[en]
A persistent palette for switching the artboard-related Illustrator preferences.
It covers checking and resizing artboards, name and border display, presets, and the canvas color.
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
    "Version": "1.3.14",
    "Name": "アートボード関連の環境設定マネージャー",
    "X-com.swwwitch-Script-Name": "ArtboardDisplayPresetManagerPalette",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ArtboardDisplayPresetManagerPalette.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ArtboardDisplayPresetManagerPalette.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n9eba8ab03170",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/preference/ArtboardDisplayPresetManagerPalette.jsx"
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

    /* 枠線カラーの選択肢（ドロップダウンの並び順。colorKey は LABELS.dropdown.borderColor のキー）
       Border color choices (dropdown order; colorKey is a key of LABELS.dropdown.borderColor) */
    var BORDER_COLOR_PRESETS = [
        { colorKey: "lightBlue",  r: 0.29, g: 0.52, b: 1.0 },
        { colorKey: "lightRed",   r: 1.0,  g: 0.29, b: 0.29 },
        { colorKey: "green",      r: 0.0,  g: 0.65, b: 0.31 },
        { colorKey: "mediumBlue", r: 0.0,  g: 0.45, b: 0.78 },
        { colorKey: "magenta",    r: 1.0,  g: 0.0,  b: 1.0 },
        { colorKey: "cyan",       r: 0.0,  g: 1.0,  b: 1.0 },
        { colorKey: "lightGray",  r: 0.65, g: 0.65, b: 0.65 },
        { colorKey: "black",      r: 0.0,  g: 0.0,  b: 0.0 },
        { colorKey: "yellow",     r: 1.0,  g: 1.0,  b: 0.0 }
    ];

    /* 枠線の太さの選択肢（1〜4）/ Border width choices (1-4) */
    var BORDER_WIDTH_CHOICES = [1, 2, 3, 4];

    /* 表示プリセット（適用・判定の両方で使う単一の真実）/ Display presets (single source for both apply and detect) */
    /* "default" は ES3 予約語のため引用符付きキー / "default" is an ES3 reserved word, so quote the key */
    /* printBleed は現在未使用（PRINT_BLEED_WIDGET を参照）/ printBleed is currently unused (see the PRINT_BLEED_WIDGET note) */
    var PRESET_KEYS = ["default", "emphasis", "light"];
    var PRESETS = {
        "default": { showName: true,  colorKey: "black",     borderWidth: 1, printBleed: true,  moveLocked: false },
        emphasis:  { showName: false, colorKey: "lightRed",  borderWidth: 3, printBleed: false, moveLocked: true },
        light:     { showName: false, colorKey: "lightGray", borderWidth: 1, printBleed: false, moveLocked: true }
    };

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

    var SIZE_LABEL_WIDTH = 48;             /* 幅・高さラベルの幅（px）/ width of the width/height labels */

    /* 9軸ウィジェット / 9-axis anchor widget */
    var DEFAULT_ANCHOR_INDEX = 0;          /* 既定の基準点（0=左上〜8=右下の行優先）/ default anchor (row-major, 0=top-left..8=bottom-right) */

    /**
     * ↑↓キーを離したときに onChange を呼ぶ（押している間のキーリピートでは確定しない）
     * Illustrator にはタイマーが無いため、キーを離すまでを待ち時間の代わりにする
     * @param {EditText} editText - 対象の入力欄
     * @returns {void}
     */
    function commitOnArrowKeyUp(editText) {
        /* 押している間は目印を立て、∧∨の onStep で確定させない / flag the key as held so onStep does not commit */
        editText.addEventListener("keydown", function (event) {
            if (event.keyName == "Up" || event.keyName == "Down") editText.isArrowKeyDown = true;
        });
        editText.addEventListener("keyup", function (event) {
            if (event.keyName != "Up" && event.keyName != "Down") return;
            editText.isArrowKeyDown = false;
            if (typeof editText.onChange === "function") editText.onChange();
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

    // ステップボタン（再利用パーツ） / Stepper buttons (reusable)

    // -----------------------------------------
    // ステップボタンの寸法・増減量 / Stepper metrics and steps
    // -----------------------------------------
    var STEPPER_BUTTON_WIDTH   = 20;  /* ∧∨ボタンの幅 / button width */
    var STEPPER_BUTTON_HEIGHT  = 11;  /* ∧∨ボタン1つの高さ（2つ重ねた全体の高さは22） / button height (22 for the pair) */
    var STEPPER_CORNER_RADIUS  = 2;   /* 枠の角丸の半径（ScriptUIは円弧を描けないため短い線分で近似） / corner radius, approximated with segments */
    var STEPPER_FIELD_SPACING  = 3;   /* 項目名と∧∨の間隔 / spacing between the label and the stepper */
    var STEPPER_SIDE_MARGIN    = 3;   /* ∧∨の左に足す余白（右は入力欄に突き合わせる） / extra space left of the stepper */
    var STEPPER_SHIFT_MULTIPLE = 10;  /* shift＋クリックでそろえる倍数 / Shift-click snaps to multiples of this */
    var STEPPER_OPTION_STEP    = 0.1; /* option＋クリックの増減量 / Option-click step */

    /* 単位の換算は UnitValue に任せる（in / ft / yd / mm / cm / m / pt / pc / px ほか、単数形・複数形も可）。
       UnitValue に無い単位だけ、ここで UnitValue の単位に読み替える（値は「1単位＝何 unit か」）。
       「p」は「1p6」（1パイカ6ポイント）の形にも使う
       Units UnitValue lacks, mapped onto UnitValue units (how many of `unit` make one) */
    var STEPPER_UNIT_ALIASES = {
        "q": { unit: "mm", amount: 0.25 }, /* 級 / Q */
        "h": { unit: "mm", amount: 0.25 }, /* 歯 / H */
        "p": { unit: "pc", amount: 1 }     /* パイカ / pica */
    };

    // -----------------------------------------
    // ステップボタンの配色 / Stepper colors
    // -----------------------------------------
    var STEPPER_UI_DARK           = isDarkUI();
    /* UIの明るさは4段階あり、段階ごとに背景色が違う。どの段階でも背景に対する差で見せるよう、黒・白の半透明を重ねる。
       ダーク側は Illustrator 標準のスピナー（［グリッドに分割］）で実測、明るい側は最も明るい段階（背景 約0.94）から逆算
       UI brightness has four levels with different backgrounds, so colors are translucent overlays that follow the
       dialog background. Dark values are measured from Illustrator's own spinner; light values derived for the lightest level */
    var STEPPER_FILL_COLOR        = STEPPER_UI_DARK ? [0, 0, 0, 0.10]  : [1, 1, 1, 0.50];  /* 地 / background */
    var STEPPER_FRAME_COLOR       = STEPPER_UI_DARK ? [1, 1, 1, 0.07]  : [0, 0, 0, 0.10];  /* 枠線 / frame */
    var STEPPER_PRESSED_COLOR     = STEPPER_UI_DARK ? [1, 1, 1, 0.12]  : [0, 0, 0, 0.13];  /* 押下中 / pressed */
    var STEPPER_CHEVRON_COLOR     = STEPPER_UI_DARK ? [1, 1, 1, 1]     : [0, 0, 0, 0.70];  /* 山形の線 / chevron */
    var STEPPER_DIM_FILL_COLOR    = STEPPER_UI_DARK ? [1, 1, 1, 0.035] : [1, 1, 1, 0.30];  /* 無効時の地 / background when disabled */
    var STEPPER_DIM_FRAME_COLOR   = STEPPER_UI_DARK ? [1, 1, 1, 0.035] : [0, 0, 0, 0.05];  /* 無効時の枠線（ダークは地と同じで見せない） / frame when disabled */
    var STEPPER_DIM_CHEVRON_COLOR = STEPPER_UI_DARK ? [1, 1, 1, 0.20]  : [0, 0, 0, 0.25];  /* 無効時の山形 / chevron when disabled */

    // -----------------------------------------
    // 数値欄を作る（外から呼ぶ関数） / Public API
    // -----------------------------------------
    /**
     * 「項目名・∧∨・入力欄」をひと組にした数値欄を追加する。
     * ↑↓キーでも∧∨と同じように増減する。直接入力した値も、フォーカスが外れたときに
     * 整数化・下限・上限・単位（「20 mm」の形）へそろえ、数値でなければ直前の値に戻す。
     * 四則演算（+ - * / と括弧）を入れると、確定時に計算した値にする。欄と違う単位で入れた値は欄の単位へ換算する（mm の欄に「1 in」→「25.4 mm」）
     * @param {Group|Panel} parent - 追加先
     * @param {Object} fieldOptions - label（コロン込みの項目名）/ labelWidth / text / characters /
     *     step / min / max / integer（true で整数のみ）/ unit / onStep
     * @returns {EditText} 入力欄（項目名は .fieldLabel、∧∨は .stepperGroup で参照できる）
     */
    function addSteppedField(parent, fieldOptions) {
        var fieldRowGroup = parent.add("group");
        fieldRowGroup.orientation = "row";
        fieldRowGroup.alignChildren = ["left", "center"];
        fieldRowGroup.spacing = STEPPER_FIELD_SPACING;

        var fieldLabel = fieldRowGroup.add("statictext", undefined, fieldOptions.label || "");
        if (fieldOptions.labelWidth) {
            fieldLabel.preferredSize.width = fieldOptions.labelWidth;
            fieldLabel.justify = "right";
        }

        /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
        var stepperInputGroup = fieldRowGroup.add("group");
        stepperInputGroup.orientation = "row";
        stepperInputGroup.alignChildren = ["left", "center"];
        stepperInputGroup.spacing = 0;
        stepperInputGroup.margins = 0;

        var numberInput;
        var stepperGroup = addStepper(stepperInputGroup, function () { return numberInput; }, fieldOptions);
        numberInput = stepperInputGroup.add("edittext", undefined, fieldOptions.text || "");
        numberInput.characters = fieldOptions.characters || 6;
        numberInput.fieldLabel = fieldLabel;
        numberInput.stepperGroup = stepperGroup;

        /* ↑↓キーも∧∨と同じ処理で増減する（増減量・下限・上限・単位・修飾キーをそろえる） / arrow keys share the stepper's logic */
        bindSteppedArrowKeys(numberInput, stepperGroup);

        /* 項目名のクリックで入力欄にフォーカスを移す / clicking the label focuses the field */
        fieldLabel.addEventListener("click", function () { focusNumberInput(numberInput); });

        /* 直接入力をそろえる。計算式は計算し、数値でなければ直前の値に戻す / normalize typed values; evaluate arithmetic, revert non-numbers */
        numberInput.lastValidText = numberInput.text;
        numberInput.onChange = function () {
            var value = evaluateArithmetic(numberInput.text, fieldOptions.unit);
            if (isNaN(value)) {
                numberInput.text = numberInput.lastValidText;
                return;
            }
            writeSteppedValue(numberInput, value, fieldOptions);
        };
        return numberInput;
    }

    /**
     * 数値欄の有効／無効を、項目名・∧∨ごとまとめて切り替える
     * @param {EditText} numberInput - addSteppedField() で作った入力欄
     * @param {boolean} isEnabled - 有効にするなら true
     * @returns {void}
     */
    function setSteppedFieldEnabled(numberInput, isEnabled) {
        numberInput.enabled = isEnabled;
        numberInput.fieldLabel.enabled = isEnabled;
        numberInput.stepperGroup.enabled = isEnabled;
        /* ∧∨は自作描画なので、描き直してディム表示を切り替える / redraw the custom-drawn buttons to update the dimming */
        for (var i = 0; i < numberInput.stepperGroup.children.length; i++) {
            redrawStepperGroup(numberInput.stepperGroup.children[i]);
        }
    }

    /**
     * 入力欄の値を増減する∧∨ボタンを、隙間なく縦に積んで追加する
     * @param {Group|Panel} parent - 追加先
     * @param {Function} getNumberInput - 対象の入力欄を返す関数（入力欄を∧∨より後に作れるよう、クリック時に引く）
     * @param {Object} stepOptions - step（増減量）/ min / max / integer / unit（例 " mm"）/ onStep(numberInput)
     * @returns {Group} ∧∨をまとめた group（.stepBy(direction) で同じ増減を呼べる）
     */
    function addStepper(parent, getNumberInput, stepOptions) {
        var stepperGroup = parent.add("group");
        stepperGroup.orientation = "column";
        stepperGroup.spacing = 0; /* 2つのボタンをつなげて1つの枠に見せる / join the buttons into one frame */
        stepperGroup.margins = [STEPPER_SIDE_MARGIN, 0, 0, 0]; /* 右は入力欄に突き合わせる / butt against the field on the right */
        stepperGroup.alignment = ["left", "center"];

        /**
         * 入力欄の値を増減する（shift を押しながらなら STEPPER_SHIFT_MULTIPLE の倍数へ、option なら STEPPER_OPTION_STEP ずつ。下限・上限で止める）
         * @param {number} direction - 増やすなら 1、減らすなら -1
         * @returns {void}
         */
        function stepBy(direction) {
            var numberInput = getNumberInput();
            if (!isStepperEnabledInTree(numberInput)) return; /* 入力欄か親が無効の間は動かさない */
            var value = evaluateArithmetic(numberInput.text, stepOptions.unit); /* 確定前の計算式も計算してから増減 / evaluate an uncommitted expression first */
            if (isNaN(value)) value = parseFloat(numberInput.text); /* 計算できなければ従来どおり先頭の数値 / fall back to the leading number */
            if (isNaN(value)) value = 0;
            writeSteppedValue(numberInput, computeSteppedValue(value, direction, stepOptions), stepOptions);
            if (stepOptions.onStep) stepOptions.onStep(numberInput);
        }

        /**
         * ∧∨を離したときに入力欄へフォーカスを移す（mousedown で移しても、離したときに外れる）
         * @param {Group} chevronButton - makeStepperChevronButton() で作ったボタン
         * @returns {Group} 渡したボタン
         */
        function focusInputOnRelease(chevronButton) {
            chevronButton.addEventListener("mouseup", function () {
                var numberInput = getNumberInput();
                if (isStepperEnabledInTree(numberInput)) focusNumberInput(numberInput);
            });
            return chevronButton;
        }

        /* 整数の欄では option＋クリックの0.1刻みが効かないので、説明から外す / integer fields have no 0.1 step */
        var upTooltip = stepOptions.integer ? LABELS.tooltip.stepUpInteger : LABELS.tooltip.stepUp;
        var downTooltip = stepOptions.integer ? LABELS.tooltip.stepDownInteger : LABELS.tooltip.stepDown;
        focusInputOnRelease(makeStepperChevronButton(stepperGroup, "up", function () { stepBy(1); })).helpTip = getLabel(upTooltip);
        focusInputOnRelease(makeStepperChevronButton(stepperGroup, "down", function () { stepBy(-1); })).helpTip = getLabel(downTooltip);
        stepperGroup.stepBy = stepBy; /* ↑↓キーからも同じ処理で増減できるよう公開 / shared with the arrow keys */
        stepperGroup.stepOptions = stepOptions; /* 確定時の計算で欄の単位を引けるよう公開 / lets the commit-time evaluation find the unit */
        return stepperGroup;
    }

    /**
     * 入力欄の↑↓キーを、∧∨と同じ処理で増減させる。ほかのキーは素通し。
     * あわせて、確定時に計算式・単位付きの値を計算して書き戻す（各スクリプトの onChange より先に呼ばれるので、onChange は計算後の値を読む）
     * @param {EditText} numberInput - 対象の入力欄
     * @param {Group} stepperGroup - addStepper() で作った∧∨
     * @returns {void}
     */
    function bindSteppedArrowKeys(numberInput, stepperGroup) {
        numberInput.addEventListener("keydown", function (event) {
            if (event.keyName !== "Up" && event.keyName !== "Down") return;
            stepperGroup.stepBy(event.keyName === "Up" ? 1 : -1);
            event.preventDefault(); /* カーソル移動を止める / keep the caret from moving */
        });
        numberInput.addEventListener("change", function () {
            var fieldUnit = stepperGroup.stepOptions ? stepperGroup.stepOptions.unit : undefined;
            var value = evaluateArithmetic(numberInput.text, fieldUnit);
            if (isNaN(value)) return; /* 計算できなければ各スクリプトの処理に任せる / leave it to the script's own handler */
            /* 式か、換算で値が変わったときだけ書き戻す（ただの数値は書式を崩さない） / rewrite only expressions and converted values */
            var hasOperator = /[*\/()\u00D7\u00F7\uFF0A\uFF0F\uFF08\uFF09]|[\d.\uFF10-\uFF19][^\d.\uFF10-\uFF19]*[+\-\u2212\uFF0B\uFF0D]/.test(numberInput.text);
            if (!hasOperator && value === parseFloat(numberInput.text)) return;
            numberInput.text = formatStepperNumber(value) + (fieldUnit || "");
        });
    }

    // -----------------------------------------
    // 値の計算 / Value helpers
    // -----------------------------------------
    /**
     * 押された修飾キーに応じて、1回分増減した値を返す
     * （shift なら STEPPER_SHIFT_MULTIPLE の倍数へ、option なら STEPPER_OPTION_STEP ずつ、それ以外は step の倍数へ（1.5→2、1.5→1）。
     * 整数の欄では option を無視して step の倍数へ）
     * @param {number} value - 元の値
     * @param {number} direction - 増やすなら 1、減らすなら -1
     * @param {Object} stepOptions - step（通常の増減量。省略時は 1）/ integer
     * @returns {number} 増減した値（下限・上限は未適用）
     */
    function computeSteppedValue(value, direction, stepOptions) {
        var keyState = ScriptUI.environment.keyboardState;
        if (keyState.shiftKey) return snapStepperToNextMultiple(value, STEPPER_SHIFT_MULTIPLE, direction);
        if (keyState.altKey && !stepOptions.integer) return value + direction * STEPPER_OPTION_STEP;
        return snapStepperToNextMultiple(value, stepOptions.step || 1, direction);
    }

    /**
     * 値を、指定した方向にある次の倍数へ移す（230→240、232→240、下げるときは 232→230、230→220）
     * @param {number} value - 元の値
     * @param {number} multiple - 倍数の単位（例 10）
     * @param {number} direction - 上げるなら 1、下げるなら -1
     * @returns {number} 移した値
     */
    function snapStepperToNextMultiple(value, multiple, direction) {
        /* 0.29 / 0.01 = 28.999… のような浮動小数の誤差で同じ値に戻らないよう、商を丸めてから切り捨て・切り上げる
           round the quotient first so float error (0.29 / 0.01 = 28.999…) does not step back to the same value */
        var quotient = Math.round(value / multiple * 1e6) / 1e6;
        if (direction > 0) return Math.round((Math.floor(quotient) + 1) * multiple * 1e6) / 1e6;
        return Math.round((Math.ceil(quotient) - 1) * multiple * 1e6) / 1e6;
    }

    /**
     * 値を下限・上限の範囲に収める
     * @param {number} value - 数値
     * @param {Object} rangeOptions - min / max（どちらも省略可）
     * @returns {number} 範囲に収めた値
     */
    function clampSteppedValue(value, rangeOptions) {
        if (rangeOptions.min !== undefined && value < rangeOptions.min) return rangeOptions.min;
        if (rangeOptions.max !== undefined && value > rangeOptions.max) return rangeOptions.max;
        return value;
    }

    /**
     * 入力欄の文字列を四則演算（+ - * / と括弧）として計算する。eval は使わない。
     * 数値の後ろの単位は UnitValue で欄の単位へ換算する（mm の欄に「1in」→ 25.4、「1p6」は1パイカ6ポイント）。単位のない数値は欄の単位とみなす。
     * 全角の数字・記号と × ÷ は半角に直す
     * @param {string} text - 入力欄の文字列
     * @param {string} [fieldUnit] - 欄の単位（例 " mm"。前後の空白は無視）
     * @returns {number} 欄の単位での計算結果（式として読めない・換算できない単位・0で割ったときは NaN）
     */
    function evaluateArithmetic(text, fieldUnit) {
        var source = String(text)
            .replace(/[！-～]/g, function (ch) { return String.fromCharCode(ch.charCodeAt(0) - 0xFEE0); })
            .replace(/×/g, "*")
            .replace(/÷/g, "/")
            .replace(/[−–—]/g, "-")
            .replace(/\s/g, "");
        if (source === "") return NaN;
        var fieldUnitKey = String(fieldUnit || "").replace(/^\s+|\s+$/g, "").toLowerCase();
        var fieldUnitValue = createStepperUnitValue(1, fieldUnitKey); /* 欄の単位の1単位（換算できない欄は null） / one field unit */
        var position = 0;

        /**
         * 加減算の並び（項 ± 項 …）を読む
         * @returns {number} 値（読めなければ NaN）
         */
        function readSum() {
            var total = readProduct();
            while (position < source.length && (source.charAt(position) === "+" || source.charAt(position) === "-")) {
                var operator = source.charAt(position++);
                var operand = readProduct();
                total = (operator === "+") ? total + operand : total - operand;
            }
            return total;
        }

        /**
         * 乗除算の並び（因子 × 因子 …）を読む
         * @returns {number} 値（読めなければ NaN）
         */
        function readProduct() {
            var total = readFactor();
            while (position < source.length && (source.charAt(position) === "*" || source.charAt(position) === "/")) {
                var operator = source.charAt(position++);
                var operand = readFactor();
                if (operator === "/" && operand === 0) return NaN;
                total = (operator === "*") ? total * operand : total / operand;
            }
            return total;
        }

        /**
         * 符号付きの数値（単位付きなら欄の単位へ換算）か、括弧で囲んだ式を読む
         * @returns {number} 値（読めなければ NaN）
         */
        function readFactor() {
            var ch = source.charAt(position);
            if (ch === "+" || ch === "-") {
                position++;
                var signedValue = readFactor();
                return (ch === "-") ? -signedValue : signedValue;
            }
            if (ch === "(") {
                position++;
                var innerValue = readSum();
                if (source.charAt(position) !== ")") return NaN;
                position++;
                return innerValue;
            }
            var numberMatch = /^(\d+\.?\d*|\.\d+)/.exec(source.substring(position));
            if (!numberMatch) return NaN;
            position += numberMatch[0].length;
            return readUnitSuffix(parseFloat(numberMatch[0]));
        }

        /**
         * 数値の直後の単位を読み、欄の単位へ換算する
         * @param {number} value - 単位の前の数値
         * @returns {number} 欄の単位での値（換算できない単位なら NaN）
         */
        function readUnitSuffix(value) {
            var unitMatch = /^([A-Za-z]+|%|°)/.exec(source.substring(position));
            if (!unitMatch) return value; /* 単位なしは欄の単位 / no unit means the field's unit */
            position += unitMatch[0].length;
            var unitKey = unitMatch[0].toLowerCase();
            if (unitKey === fieldUnitKey) return value;
            var typedValue = createStepperUnitValue(value, unitKey);
            if (!typedValue || !fieldUnitValue) return NaN; /* 知らない単位・単位のない欄 / unknown unit or unitless field */
            var points = typedValue.as("pt");
            /* 「1p6」＝1パイカ6ポイント / pica-point notation */
            if (unitKey === "p") {
                var pointMatch = /^(\d+\.?\d*|\.\d+)/.exec(source.substring(position));
                if (pointMatch) {
                    position += pointMatch[0].length;
                    points += parseFloat(pointMatch[0]);
                }
            }
            return points / fieldUnitValue.as("pt");
        }

        var result = readSum();
        if (position !== source.length || !isFinite(result)) return NaN; /* 読み残しがあれば式として不正 / leftovers mean a malformed expression */
        return result;
    }

    /**
     * 数値と単位から UnitValue を作る。Q・H・p は STEPPER_UNIT_ALIASES で UnitValue の単位に読み替える。
     * %（percent）は基準の長さが無いと換算できないので扱わない
     * @param {number} value - 数値
     * @param {string} unitKey - 単位（小文字。例 "mm"、"inches"、"q"）
     * @returns {UnitValue|null} UnitValue（UnitValue が知らない単位・空・% なら null）
     */
    function createStepperUnitValue(value, unitKey) {
        if (unitKey === "" || unitKey === "%") return null;
        var alias = STEPPER_UNIT_ALIASES[unitKey];
        var unitValue = alias ? new UnitValue(value * alias.amount, alias.unit) : new UnitValue(value, unitKey);
        if (unitValue.type === "?" || unitValue.type === "%") return null; /* 知らない単位は例外にならず "?" になる。"percent" も除く / unknown units become "?" */
        return unitValue;
    }

    /**
     * 値を整数化・下限・上限でそろえ、単位を付けて入力欄に書き込む（直前の正しい値としても控える）
     * @param {EditText} numberInput - 書き込む入力欄
     * @param {number} value - 数値
     * @param {Object} valueOptions - integer / min / max / unit（どれも省略可）
     * @returns {void}
     */
    function writeSteppedValue(numberInput, value, valueOptions) {
        numberInput.text = formatSteppedValue(value, valueOptions);
        numberInput.lastValidText = numberInput.text;
    }

    /**
     * 値を整数化・下限・上限でそろえ、丸めて単位を付けた表示用の文字列にする。
     * 整数化してから下限で止めるので、「整数・下限1」の欄に 0.4 が入っても 1 になる
     * @param {number} value - 数値
     * @param {Object} valueOptions - integer / min / max / unit（どれも省略可）
     * @returns {string} 入力欄に入れる文字列（例 "20 mm"）
     */
    function formatSteppedValue(value, valueOptions) {
        if (valueOptions.integer) value = Math.round(value);
        return formatStepperNumber(clampSteppedValue(value, valueOptions)) + (valueOptions.unit || "");
    }

    /**
     * 小数第2位で丸めた数値を文字列で返す
     * @param {number} value - 数値
     * @returns {string} 表示用の数値文字列
     */
    function formatStepperNumber(value) {
        return String(Math.round(value * 100) / 100);
    }

    // -----------------------------------------
    // ∧∨ボタンの描画 / Drawing
    // -----------------------------------------
    /**
     * 山形（∧／∨）の極小ボタンを作成する。
     * 上下2つを隙間なく積んで1つの枠に見えるよう、枠線は外側の辺だけ描き（上ボタンは上側、下ボタンは下側）、
     * 継ぎ目に線は引かない
     * @param {Group|Panel} parent - 追加先
     * @param {string} direction - "up" または "down"
     * @param {Function} onClickFn - クリック時の処理
     * @returns {Group} ボタンとして使う group
     */
    function makeStepperChevronButton(parent, direction, onClickFn) {
        var buttonWidth = STEPPER_BUTTON_WIDTH;
        var buttonHeight = STEPPER_BUTTON_HEIGHT;
        var isUp = (direction === "up");
        var chevronBox = parent.add("group");
        chevronBox.margins = 0;
        chevronBox.spacing = 0;
        chevronBox.preferredSize = [buttonWidth, buttonHeight];
        chevronBox.minimumSize = [buttonWidth, buttonHeight];
        chevronBox.maximumSize = [buttonWidth, buttonHeight];
        chevronBox.isPressed = false;
        chevronBox.isStepperButton = true; /* redrawSteppersIn() の目印 / marker for redrawSteppersIn() */

        chevronBox.onDraw = function () {
            var boxGraphics = chevronBox.graphics;
            /* 自作描画は自動でディムにならないため、無効なら薄い色で描く。親の無効化は子の enabled に出ないので親も見る
               Custom drawing is not dimmed automatically; the parent's state does not reach the child's enabled */
            var isDimmed = !isStepperEnabledInTree(chevronBox);

            /* 枠線の内側の地（押下中は押下色） / background inside the frame, pressed color while pressed */
            var fillColor = isDimmed ? STEPPER_DIM_FILL_COLOR : (chevronBox.isPressed ? STEPPER_PRESSED_COLOR : STEPPER_FILL_COLOR);
            boxGraphics.newPath();
            boxGraphics.rectPath(1, isUp ? 1 : 0, buttonWidth - 2, buttonHeight - 1);
            boxGraphics.fillPath(boxGraphics.newBrush(boxGraphics.BrushType.SOLID_COLOR, fillColor));

            drawStepperFrame(boxGraphics, buttonWidth, buttonHeight, isUp, isDimmed ? STEPPER_DIM_FRAME_COLOR : STEPPER_FRAME_COLOR);
            drawStepperChevron(boxGraphics, buttonWidth, buttonHeight, isUp, isDimmed ? STEPPER_DIM_CHEVRON_COLOR : STEPPER_CHEVRON_COLOR);
        };

        /**
         * 押下状態を変えて描き直す
         * @param {boolean} isPressed - 押下中なら true
         * @returns {void}
         */
        function repaint(isPressed) {
            if (chevronBox.isPressed === isPressed) return;
            chevronBox.isPressed = isPressed;
            redrawStepperGroup(chevronBox);
        }
        chevronBox.addEventListener("mousedown", function () {
            if (!isStepperEnabledInTree(chevronBox)) return;
            repaint(true);
            if (onClickFn) onClickFn();
        });
        chevronBox.addEventListener("mouseup", function () { repaint(false); });
        /* 押したまま外へ出たときも押下色を残さない / reset when the pointer leaves while pressed */
        chevronBox.addEventListener("mouseout", function () { repaint(false); });
        return chevronBox;
    }

    /**
     * 外側の辺だけの枠を描く（角は丸める）。継ぎ目側は開けておき、上下2つで1つの枠に見せる。
     * ScriptUI は円弧を描けないため、角丸は短い線分で近似する
     * @param {ScriptUIGraphics} boxGraphics - 描画先
     * @param {number} boxWidth - ボタンの幅
     * @param {number} boxHeight - ボタンの高さ
     * @param {boolean} isUp - 上のボタンなら true（上側に枠を描く）
     * @param {number[]} frameColor - [r, g, b, a]
     * @returns {void}
     */
    function drawStepperFrame(boxGraphics, boxWidth, boxHeight, isUp, frameColor) {
        var frameLeft = 0.5;
        var frameRight = boxWidth - 0.5;
        var outerY = isUp ? 0.5 : boxHeight - 0.5;
        var seamY = isUp ? boxHeight : 0;
        var towardSeam = isUp ? 1 : -1; /* 外側の辺から継ぎ目へ向かう向き / direction from the outer edge to the seam */
        var radius = STEPPER_CORNER_RADIUS;
        var arcSteps = 4; /* 角丸1つを何本の線分で近似するか / segments per corner */
        var angle, k;

        boxGraphics.newPath();
        boxGraphics.moveTo(frameLeft, seamY);
        /* 左の角丸 / left corner */
        for (k = 0; k <= arcSteps; k++) {
            angle = (Math.PI / 2) * k / arcSteps;
            boxGraphics.lineTo(frameLeft + radius - radius * Math.cos(angle), outerY + towardSeam * (radius - radius * Math.sin(angle)));
        }
        /* 右の角丸 / right corner */
        for (k = 0; k <= arcSteps; k++) {
            angle = (Math.PI / 2) * k / arcSteps;
            boxGraphics.lineTo(frameRight - radius + radius * Math.sin(angle), outerY + towardSeam * (radius - radius * Math.cos(angle)));
        }
        boxGraphics.lineTo(frameRight, seamY);
        boxGraphics.strokePath(boxGraphics.newPen(boxGraphics.PenType.SOLID_COLOR, frameColor, 1));
    }

    /**
     * 山形（∧／∨）を描く。文字グリフの▲▼は上下で大きさやベースラインが揃わないため、線で描く
     * @param {ScriptUIGraphics} boxGraphics - 描画先
     * @param {number} boxWidth - ボタンの幅
     * @param {number} boxHeight - ボタンの高さ
     * @param {boolean} isUp - ∧なら true、∨なら false
     * @param {number[]} chevronColor - [r, g, b, a]
     * @returns {void}
     */
    function drawStepperChevron(boxGraphics, boxWidth, boxHeight, isUp, chevronColor) {
        var centerX = boxWidth / 2;
        var centerY = isUp ? boxHeight / 2 + 0.5 : boxHeight / 2 - 0.5; /* 継ぎ目から少し離す / nudged away from the seam */
        var halfWidth = 3.6; /* 山形の半幅（高さ1.8に対して開き約127°） / half width of the chevron */
        var tipOffsetY = isUp ? -1.8 : 1.8; /* 頂点の中心からのずれ（上向きは上、下向きは下） */
        boxGraphics.newPath();
        boxGraphics.moveTo(centerX - halfWidth, centerY - tipOffsetY);
        boxGraphics.lineTo(centerX, centerY + tipOffsetY);
        boxGraphics.lineTo(centerX + halfWidth, centerY - tipOffsetY);
        boxGraphics.strokePath(boxGraphics.newPen(boxGraphics.PenType.SOLID_COLOR, chevronColor, 1.2));
    }

    /**
     * 入力欄にフォーカスを移す
     * @param {EditText} numberInput - 対象の入力欄
     * @returns {void}
     */
    function focusNumberInput(numberInput) {
        numberInput.active = false; /* 一度外さないとフォーカスが移らないことがある / reset first or focus may not move */
        numberInput.active = true;
    }

    /**
     * コントロールと、その親をたどってすべて有効かを返す（親の無効化は子の enabled に出ない）
     * @param {Object} control - 対象のコントロール
     * @returns {boolean} すべて有効なら true
     */
    function isStepperEnabledInTree(control) {
        for (var node = control; node; node = node.parent) {
            if (!node.enabled) return false;
        }
        return true;
    }

    /**
     * コンテナ以下にある∧∨ボタンをすべて描き直す。行やパネルの enabled を切り替えたあとに呼ぶ
     * @param {Object} container - 行・グループ・パネルなど
     * @returns {void}
     */
    function redrawSteppersIn(container) {
        if (!container.children) return;
        /* 表示前は show() のときに描かれるので、木をたどらない / before the window is shown, show() draws them anyway */
        if (!isStepperWindowVisible(container)) return;
        for (var i = 0; i < container.children.length; i++) {
            var child = container.children[i];
            if (child.isStepperButton) redrawStepperGroup(child);
            else redrawSteppersIn(child);
        }
    }

    /**
     * group の onDraw を呼び直す。group には notify() が無いため、隠して再表示して描き直させる
     * @param {Group} targetGroup - 描き直す group
     * @returns {void}
     */
    function redrawStepperGroup(targetGroup) {
        /* 表示前の hide/show は1回ごとにレイアウトし直して遅い / before show, each hide/show relayouts the window and is slow */
        if (!isStepperWindowVisible(targetGroup)) return;
        targetGroup.hide();
        targetGroup.show();
    }

    /**
     * コントロールのあるウィンドウが表示中かを返す（表示前の描き直しを省くため）
     * @param {Object} control - コントロール・グループ・ウィンドウ
     * @returns {boolean} 表示中なら true（判定できなければ true）
     */
    function isStepperWindowVisible(control) {
        var ownerWindow = control.window || control;
        return ownerWindow.visible !== false;
    }

    // ステップボタン（再利用パーツ）ここまで / End of the reusable stepper

    // 基準点ウィジェット（再利用パーツ） / Anchor widget (reusable)

    // -----------------------------------------
    // 基準点ウィジェットの寸法 / Anchor widget metrics
    // -----------------------------------------
    var ANCHOR_WIDGET_SIZE      = 66;   /* ウィジェット全体の一辺 / overall size of the widget */
    var ANCHOR_WIDGET_CELL_SIZE = 9;    /* □1個の一辺 / size of one square */
    var ANCHOR_WIDGET_CELL_GAP  = 7.5;  /* □どうしの間隔 / gap between squares */
    var ANCHOR_WIDGET_NONE      = -1;   /* 未選択のインデックス / index while nothing is selected */

    /* セルの名前（行優先：上 → 中 → 下、列：左 → 中 → 右）。Transformation の列挙名にそろえる
       Cell names in row-major order, matching the Transformation enumeration */
    var ANCHOR_WIDGET_NAMES = ["topLeft", "top", "topRight", "left", "center", "right", "bottomLeft", "bottom", "bottomRight"];

    /* 中央(4)を除く外周の□どうしをつなぐケイ線 / Rules joining the outer squares (the center stands alone) */
    var ANCHOR_WIDGET_CONNECTIONS = [[0, 1], [1, 2], [6, 7], [7, 8], [0, 3], [3, 6], [2, 5], [5, 8]];

    // -----------------------------------------
    // 基準点ウィジェットの配色 / Anchor widget colors
    // -----------------------------------------
    var ANCHOR_WIDGET_UI_DARK = isDarkUI();
    /* 枠線・ケイ線はグレー、選択セルの塗りはライトで濃いグレー・ダークで明るいグレー（既存スクリプトの配色を踏襲）。
       無効時は同じ色を半透明にして背景へ沈める（不透明の薄いグレーだとダークUIで逆に明るく浮くため）
       Gray rules; the selected fill is dark gray on light UI and light gray on dark UI (as in the existing scripts).
       Disabled colors are translucent versions so they sink into any background */
    var ANCHOR_WIDGET_LINE_COLOR     = ANCHOR_WIDGET_UI_DARK ? [0.7, 0.7, 0.7, 1]     : [0.42, 0.42, 0.42, 1];  /* 枠線・ケイ線 / rules */
    var ANCHOR_WIDGET_FILL_COLOR     = ANCHOR_WIDGET_UI_DARK ? [0.9, 0.9, 0.9, 1]     : [0.27, 0.27, 0.27, 1];  /* 選択セルの塗り / selected fill */
    var ANCHOR_WIDGET_DIM_LINE_COLOR = ANCHOR_WIDGET_UI_DARK ? [0.7, 0.7, 0.7, 0.4]   : [0.42, 0.42, 0.42, 0.4];  /* 無効時の枠線 / rules when disabled */
    var ANCHOR_WIDGET_DIM_FILL_COLOR = ANCHOR_WIDGET_UI_DARK ? [0.9, 0.9, 0.9, 0.3]   : [0.27, 0.27, 0.27, 0.3];  /* 無効時の塗り / fill when disabled */

    // -----------------------------------------
    // ウィジェットを作る・読み書きする（外から呼ぶ関数） / Public API
    // -----------------------------------------
    /**
     * 基準点（3×3）を選ぶウィジェットを追加する。クリックしたセルを選び、onChange を呼ぶ
     * @param {Group|Panel} parent - 追加先
     * @param {number|string} initialValue - 最初に選ぶセル（0〜8 か "topLeft" などの名前。allowNone なら -1 も可）
     * @param {Function} [onChange] - クリックで選んだときに呼ぶ関数（引数はセルのインデックスとウィジェット）
     * @param {Object} [widgetOptions] - allowNone（true で未選択 -1 を許す）/ disabledCells（選べないセルの配列）/ size（一辺。既定 66）
     * @returns {Button} ウィジェット（値は getAnchorWidgetIndex() / getAnchorWidgetName() で読む）
     */
    function addAnchorWidget(parent, initialValue, onChange, widgetOptions) {
        var anchorOptions = widgetOptions || {};
        var widgetSize = anchorOptions.size || ANCHOR_WIDGET_SIZE;
        var anchorWidget = parent.add("button", undefined, "");
        anchorWidget.minimumSize = [widgetSize, widgetSize];
        anchorWidget.preferredSize = [widgetSize, widgetSize];
        anchorWidget.maximumSize = [widgetSize, widgetSize];
        anchorWidget.isAnchorWidget = true; /* redrawAnchorWidgetsIn() の目印 / marker for redrawAnchorWidgetsIn() */
        anchorWidget.anchorAllowNone = !!anchorOptions.allowNone;
        anchorWidget.anchorDisabledCells = toAnchorCellFlags(anchorOptions.disabledCells);
        anchorWidget.anchorWidgetIndex = resolveAnchorWidgetIndex(initialValue, anchorWidget.anchorAllowNone);
        anchorWidget.onDraw = function () { drawAnchorWidget(anchorWidget); };
        anchorWidget.onClick = function () {}; /* セルの判定は mousedown で行う / hit-testing happens in mousedown */

        /* クリック座標（コントロール基準）を3分割してセルを判定する / split the control-relative click into thirds */
        anchorWidget.addEventListener("mousedown", function (event) {
            if (!isAnchorWidgetEnabledInTree(anchorWidget)) return;
            var cellIndex = getAnchorCellAt(event.clientX, event.clientY, anchorWidget.size[0], anchorWidget.size[1]);
            if (anchorWidget.anchorDisabledCells[cellIndex]) return;
            anchorWidget.anchorWidgetIndex = cellIndex;
            redrawAnchorWidget(anchorWidget);
            if (onChange) onChange(cellIndex, anchorWidget);
        });
        return anchorWidget;
    }

    /**
     * 選択中のセルのインデックスを返す
     * @param {Button} anchorWidget - addAnchorWidget() で作ったウィジェット
     * @returns {number} 0〜8（行優先）。未選択なら -1
     */
    function getAnchorWidgetIndex(anchorWidget) {
        return anchorWidget.anchorWidgetIndex;
    }

    /**
     * 選択中のセルの名前を返す
     * @param {Button} anchorWidget - addAnchorWidget() で作ったウィジェット
     * @returns {string} "topLeft" など。未選択なら ""
     */
    function getAnchorWidgetName(anchorWidget) {
        return ANCHOR_WIDGET_NAMES[anchorWidget.anchorWidgetIndex] || "";
    }

    /**
     * 選択するセルを変えて描き直す（onChange は呼ばない）
     * @param {Button} anchorWidget - addAnchorWidget() で作ったウィジェット
     * @param {number|string} anchorValue - 0〜8 か名前（allowNone なら -1 も可）
     * @returns {void}
     */
    function setAnchorWidgetValue(anchorWidget, anchorValue) {
        anchorWidget.anchorWidgetIndex = resolveAnchorWidgetIndex(anchorValue, anchorWidget.anchorAllowNone);
        redrawAnchorWidget(anchorWidget);
    }

    /**
     * ウィジェットの有効／無効を切り替えて描き直す（無効の間は薄く描き、クリックも無視する）
     * @param {Button} anchorWidget - addAnchorWidget() で作ったウィジェット
     * @param {boolean} isEnabled - 有効にするなら true
     * @returns {void}
     */
    function setAnchorWidgetEnabled(anchorWidget, isEnabled) {
        anchorWidget.enabled = isEnabled;
        redrawAnchorWidget(anchorWidget);
    }

    /**
     * 選べないセルを指定し直して描き直す（選択中のセルは変えない）
     * @param {Button} anchorWidget - addAnchorWidget() で作ったウィジェット
     * @param {number[]} disabledCells - 選べないセルのインデックス（空配列ですべて選べる）
     * @returns {void}
     */
    function setAnchorWidgetCellsDisabled(anchorWidget, disabledCells) {
        anchorWidget.anchorDisabledCells = toAnchorCellFlags(disabledCells);
        redrawAnchorWidget(anchorWidget);
    }

    /**
     * コンテナ以下にある基準点ウィジェットをすべて描き直す。パネルや行の enabled を切り替えたあとに呼ぶ
     * @param {Object} container - パネル・グループ・ウィンドウなど
     * @returns {void}
     */
    function redrawAnchorWidgetsIn(container) {
        if (container.isAnchorWidget) {
            redrawAnchorWidget(container);
            return;
        }
        if (!container.children) return;
        for (var i = 0; i < container.children.length; i++) {
            redrawAnchorWidgetsIn(container.children[i]);
        }
    }

    // -----------------------------------------
    // 値の変換 / Value helpers
    // -----------------------------------------
    /**
     * セルのインデックスか名前を 0〜8 のインデックスにする。解釈できない値は中央（4）
     * @param {number|string} anchorValue - 0〜8 / -1 / "topLeft" などの名前
     * @param {boolean} [allowNone] - true なら -1（未選択）をそのまま返す
     * @returns {number} 0〜8。allowNone で -1 を渡したときだけ -1
     */
    function resolveAnchorWidgetIndex(anchorValue, allowNone) {
        if (typeof anchorValue === "string") {
            for (var i = 0; i < ANCHOR_WIDGET_NAMES.length; i++) {
                if (ANCHOR_WIDGET_NAMES[i] === anchorValue) return i;
            }
            return 4;
        }
        if (anchorValue === ANCHOR_WIDGET_NONE && allowNone) return ANCHOR_WIDGET_NONE;
        if (typeof anchorValue === "number" && anchorValue >= 0 && anchorValue <= 8 && anchorValue === Math.floor(anchorValue)) {
            return anchorValue;
        }
        return 4;
    }

    /**
     * セルの位置を割合で返す（左・上が 0、中央が 0.5、右・下が 1）
     * @param {number|string} anchorValue - 0〜8 か名前
     * @returns {number[]} [横の割合, 縦の割合]
     */
    function getAnchorRatio(anchorValue) {
        var anchorIndex = resolveAnchorWidgetIndex(anchorValue);
        return [(anchorIndex % 3) / 2, Math.floor(anchorIndex / 3) / 2];
    }

    /**
     * 境界ボックス上の基準点の座標を返す（Illustrator の [左, 上, 右, 下] でも、y 下向きの座標でもそのまま使える）
     * @param {number[]} bounds - [左, 上, 右, 下]（geometricBounds・visibleBounds・artboardRect など）
     * @param {number|string} anchorValue - 0〜8 か名前
     * @returns {number[]} [x, y]
     */
    function getAnchorPointOnBounds(bounds, anchorValue) {
        var anchorRatio = getAnchorRatio(anchorValue);
        return [
            bounds[0] + (bounds[2] - bounds[0]) * anchorRatio[0],
            bounds[1] + (bounds[3] - bounds[1]) * anchorRatio[1]
        ];
    }

    /**
     * resize()・rotate()・transform() に渡す基準点を返す（Illustrator 専用）。
     * 基準は効果を含まない境界（geometricBounds）
     * @param {number|string} anchorValue - 0〜8 か名前
     * @returns {Transformation} Transformation.TOPLEFT など
     */
    function getAnchorTransformation(anchorValue) {
        var transformations = [
            Transformation.TOPLEFT, Transformation.TOP, Transformation.TOPRIGHT,
            Transformation.LEFT, Transformation.CENTER, Transformation.RIGHT,
            Transformation.BOTTOMLEFT, Transformation.BOTTOM, Transformation.BOTTOMRIGHT
        ];
        return transformations[resolveAnchorWidgetIndex(anchorValue)];
    }

    /**
     * symbols.add() に渡す登録点を返す（Illustrator 専用）
     * @param {number|string} anchorValue - 0〜8 か名前
     * @returns {SymbolRegistrationPoint} SymbolRegistrationPoint.SYMBOLTOPLEFTPOINT など
     */
    function getAnchorSymbolRegistrationPoint(anchorValue) {
        var registrationPoints = [
            SymbolRegistrationPoint.SYMBOLTOPLEFTPOINT, SymbolRegistrationPoint.SYMBOLTOPMIDDLEPOINT, SymbolRegistrationPoint.SYMBOLTOPRIGHTPOINT,
            SymbolRegistrationPoint.SYMBOLMIDDLELEFTPOINT, SymbolRegistrationPoint.SYMBOLCENTERPOINT, SymbolRegistrationPoint.SYMBOLMIDDLERIGHTPOINT,
            SymbolRegistrationPoint.SYMBOLBOTTOMLEFTPOINT, SymbolRegistrationPoint.SYMBOLBOTTOMMIDDLEPOINT, SymbolRegistrationPoint.SYMBOLBOTTOMRIGHTPOINT
        ];
        return registrationPoints[resolveAnchorWidgetIndex(anchorValue)];
    }

    /**
     * クリック位置からセルのインデックスを求める（ウィジェットを縦横3等分し、外にはみ出した座標は端のセルに寄せる）
     * @param {number} clickX - コントロール基準の x
     * @param {number} clickY - コントロール基準の y
     * @param {number} widgetWidth - ウィジェットの幅
     * @param {number} widgetHeight - ウィジェットの高さ
     * @returns {number} 0〜8
     */
    function getAnchorCellAt(clickX, clickY, widgetWidth, widgetHeight) {
        var column = Math.min(2, Math.max(0, Math.floor(clickX / (widgetWidth / 3))));
        var row = Math.min(2, Math.max(0, Math.floor(clickY / (widgetHeight / 3))));
        return row * 3 + column;
    }

    /**
     * セルのインデックスの配列を、9個の真偽値に直す
     * @param {number[]} [cellIndexes] - セルのインデックスの配列
     * @returns {boolean[]} 含まれるセルだけ true
     */
    function toAnchorCellFlags(cellIndexes) {
        var cellFlags = [false, false, false, false, false, false, false, false, false];
        if (!cellIndexes) return cellFlags;
        for (var i = 0; i < cellIndexes.length; i++) {
            if (cellIndexes[i] >= 0 && cellIndexes[i] <= 8) cellFlags[cellIndexes[i]] = true;
        }
        return cellFlags;
    }

    // -----------------------------------------
    // 描画 / Drawing
    // -----------------------------------------
    /**
     * ウィジェットを描く（外周の□をケイ線でつなぎ、中央は独立。選択セルだけ塗る）
     * @param {Button} anchorWidget - 描くウィジェット
     * @returns {void}
     */
    function drawAnchorWidget(anchorWidget) {
        var graphics = anchorWidget.graphics;
        var widgetWidth = anchorWidget.size[0];
        var widgetHeight = anchorWidget.size[1];
        var cellSize = ANCHOR_WIDGET_CELL_SIZE;
        var halfCell = cellSize / 2;
        /* 自作描画は自動でディムにならないので、親までたどって判定する / custom drawing is not dimmed automatically */
        var isEnabled = isAnchorWidgetEnabledInTree(anchorWidget);

        /* ボタンの地をコントロールの地色で塗り、パネルに溶け込ませる（backgroundColor が無い環境では例外）
           Paint the control's own background so the widget blends into the panel; throws where backgroundColor is missing */
        try {
            graphics.newPath();
            graphics.rectPath(0, 0, widgetWidth, widgetHeight);
            graphics.fillPath(graphics.backgroundColor);
        } catch (e) {}

        var cellStep = cellSize + ANCHOR_WIDGET_CELL_GAP;
        var gridSize = cellSize * 3 + ANCHOR_WIDGET_CELL_GAP * 2;
        var originX = Math.round((widgetWidth - gridSize) / 2);
        var originY = Math.round((widgetHeight - gridSize) / 2);
        var cellPositions = [];
        var i;
        for (i = 0; i < 9; i++) {
            cellPositions.push([originX + (i % 3) * cellStep, originY + Math.floor(i / 3) * cellStep]);
        }

        var linePen = graphics.newPen(graphics.PenType.SOLID_COLOR, isEnabled ? ANCHOR_WIDGET_LINE_COLOR : ANCHOR_WIDGET_DIM_LINE_COLOR, 1);
        for (i = 0; i < ANCHOR_WIDGET_CONNECTIONS.length; i++) {
            var cellA = cellPositions[ANCHOR_WIDGET_CONNECTIONS[i][0]];
            var cellB = cellPositions[ANCHOR_WIDGET_CONNECTIONS[i][1]];
            graphics.newPath();
            if (ANCHOR_WIDGET_CONNECTIONS[i][1] - ANCHOR_WIDGET_CONNECTIONS[i][0] === 1) {
                /* 横方向：右隣の□へ / horizontal: to the square on the right */
                graphics.moveTo(cellA[0] + cellSize, cellA[1] + halfCell);
                graphics.lineTo(cellB[0], cellB[1] + halfCell);
            } else {
                /* 縦方向：下の□へ / vertical: to the square below */
                graphics.moveTo(cellA[0] + halfCell, cellA[1] + cellSize);
                graphics.lineTo(cellB[0] + halfCell, cellB[1]);
            }
            graphics.strokePath(linePen);
        }

        for (i = 0; i < 9; i++) {
            var isCellEnabled = isEnabled && !anchorWidget.anchorDisabledCells[i];
            drawAnchorWidgetCell(graphics, cellPositions[i][0], cellPositions[i][1], i === anchorWidget.anchorWidgetIndex, isCellEnabled);
        }
    }

    /**
     * □を1つ描く（選択中だけ塗り、枠は塗りの上に重ねる）
     * @param {ScriptUIGraphics} graphics - 描画先
     * @param {number} cellX - 左端
     * @param {number} cellY - 上端
     * @param {boolean} isSelected - 選択中なら true
     * @param {boolean} isEnabled - 選べるセルなら true（false なら薄く描く）
     * @returns {void}
     */
    function drawAnchorWidgetCell(graphics, cellX, cellY, isSelected, isEnabled) {
        var cellSize = ANCHOR_WIDGET_CELL_SIZE;
        /* rectPath の前には毎回 newPath()（呼ばないとパスが累積して塗りが線画になる）
           Always call newPath() before rectPath(), or paths accumulate and fills turn into outlines */
        if (isSelected) {
            graphics.newPath();
            graphics.rectPath(cellX, cellY, cellSize, cellSize);
            graphics.fillPath(graphics.newBrush(graphics.BrushType.SOLID_COLOR, isEnabled ? ANCHOR_WIDGET_FILL_COLOR : ANCHOR_WIDGET_DIM_FILL_COLOR));
        }
        graphics.newPath();
        graphics.rectPath(cellX, cellY, cellSize, cellSize);
        graphics.strokePath(graphics.newPen(graphics.PenType.SOLID_COLOR, isEnabled ? ANCHOR_WIDGET_LINE_COLOR : ANCHOR_WIDGET_DIM_LINE_COLOR, 1));
    }

    /**
     * コントロールと、その親をたどってすべて有効かを返す（親の無効化は子の enabled に出ない）
     * @param {Object} control - 対象のコントロール
     * @returns {boolean} すべて有効なら true
     */
    function isAnchorWidgetEnabledInTree(control) {
        for (var node = control; node; node = node.parent) {
            if (node.enabled === false) return false;
        }
        return true;
    }

    /**
     * ウィジェットの onDraw を呼び直す。notify("onDraw") は環境によって例外や空振りになるため、隠して再表示して描き直させる
     * @param {Button} anchorWidget - 描き直すウィジェット
     * @returns {void}
     */
    function redrawAnchorWidget(anchorWidget) {
        anchorWidget.hide();
        anchorWidget.show();
    }

    // 基準点ウィジェット（再利用パーツ）ここまで / End of the reusable anchor widget

    // =========================================
    // 常駐エンジン / Persistent engine
    // =========================================

    /* 常駐エンジンにパレット参照を保持するキー / Key holding the palette reference in the persistent engine */
    var PALETTE_GLOBAL_KEY = "__artboardDisplayPresetPalette";

    // =========================================
    // 単位 / Units
    // =========================================

    /* 単位コードに対応する表示ラベルと、1単位あたりのポイント数
       Unit code -> display label and points per unit */
    var UNITS = [
        { label: "in",    pointsPerUnit: 72 },                /* 0 */
        { label: "mm",    pointsPerUnit: 72 / 25.4 },         /* 1 */
        { label: "pt",    pointsPerUnit: 1 },                 /* 2 */
        { label: "pica",  pointsPerUnit: 12 },                /* 3 */
        { label: "cm",    pointsPerUnit: 72 / 2.54 },         /* 4 */
        { label: "Q",     pointsPerUnit: 72 / 25.4 * 0.25 },  /* 5 */
        { label: "px",    pointsPerUnit: 1 },                 /* 6 */
        { label: "ft/in", pointsPerUnit: 72 * 12 },           /* 7 */
        { label: "m",     pointsPerUnit: 72 / 25.4 * 1000 },  /* 8 */
        { label: "yd",    pointsPerUnit: 72 * 36 },           /* 9 */
        { label: "ft",    pointsPerUnit: 72 * 12 }            /* 10 */
    ];

    /* 単位コード5を「歯（H）」と表示する環境設定キー。文字サイズ（text/units）だけ「級（Q）」
       Preference keys that show unit code 5 as H; only the type size (text/units) shows Q */
    var HA_UNIT_PREF_KEYS = { "rulerType": true, "strokeUnits": true, "text/asianunits": true };

    /**
     * 単位コードから単位の情報を返す（コードはメインエンジンから受け取ったものを渡す）
     * Return the unit info for a unit code (pass a code received from the main engine)
     * @param {number} unitCode - 環境設定の単位コード
     * @param {string} prefKey - "rulerType" / "strokeUnits" / "text/units" / "text/asianunits"
     * @returns {{code: number, label: string, pointsPerUnit: number}} 単位の情報
     */
    function getUnitInfoFromCode(unitCode, prefKey) {
        /* 未知のコードは pt に寄せる / unknown codes fall back to points */
        var unit = UNITS[unitCode] || UNITS[2];
        /* 級（Q）と歯（H）は同じ長さだが、文字サイズは「Q」、距離は「H」と呼び分ける */
        var label = (unitCode === 5 && HA_UNIT_PREF_KEYS[prefKey]) ? "H" : unit.label;
        return { code: unitCode, label: label, pointsPerUnit: unit.pointsPerUnit };
    }

    /**
     * 起動したときの定規の単位コードを読む（起動時だけ。パレットのハンドラーからは呼ばない）
     * Read the ruler unit code at launch only (never from palette handlers)
     * @returns {number} 単位コード（読めなければ pt の 2）
     */
    function readLaunchRulerUnitCode() {
        try { return app.preferences.getIntegerPreference("rulerType"); } catch (e) { return 2; }
    }

    /* 幅・高さの欄を表示している単位（メインエンジンから読んだ値で更新する）/ The unit the width and height fields are shown in (updated from main-engine reads) */
    var displayedRulerUnit = null;

    /**
     * 単位の値を pt に換算する
     * @param {number} value - 単位の値
     * @param {{pointsPerUnit: number}} unit - getUnitInfoFromCode() の戻り値か UNITS[i]
     * @returns {number} pt の値
     */
    function unitToPt(value, unit) {
        return value * unit.pointsPerUnit;
    }

    /**
     * pt の値を単位の値に換算する
     * @param {number} ptValue - pt の値
     * @param {{pointsPerUnit: number}} unit - getUnitInfoFromCode() の戻り値か UNITS[i]
     * @returns {number} 単位の値
     */
    function ptToUnit(ptValue, unit) {
        return ptValue / unit.pointsPerUnit;
    }

    /**
     * pt 値を指定単位の表示文字列へ変換する（小数2桁で丸め）
     * @param {number} pointValue - pt 値
     * @param {{pointsPerUnit: number}} unit - getUnitInfoFromCode() の戻り値
     * @returns {string} 表示用文字列（数値でない場合は空文字）
     */
    function pointToUnitText(pointValue, unit) {
        if (isNaN(pointValue)) return "";
        return String(Math.round(ptToUnit(pointValue, unit) * 100) / 100);
    }

    // =========================================
    // 環境設定アクセス / Preferences access
    // =========================================

    /* -----------------------------------------
       PRINT_BLEED_WIDGET：「裁ち落としを印刷」生成AIボタンの表示切り替えについて

       enablePrintBleedWidget は setBooleanPreference で確実に書き換えられ、環境設定ダイアログの
       表示にも反映されるが、カンバス上のウィジェットは再評価されない。app.redraw()、ズーム、
       ツール切り替え、プレビュー／アウトライン切り替え、アートボード再設定、ドキュメント切り替えの
       いずれでも反映せず、スクリプトから即時反映させる手段が見つからなかった（Illustrator が
       起動時か環境設定ダイアログの適用時にしか読まないと思われる）。

       将来のバージョンで挙動が戻る可能性があるため、関連コードは削除せずコメントアウトで保留する。
       復活させるときは、この定数・LABELS の checkbox.showPrintBleedAI・buildOptionsPanel・
       applyPrintBleedWidgetSetting・applyOptionSettings・applyPresetToUI・findMatchingPresetKey・
       READ_PREFERENCES_CODE・applyPreferenceValues・wirePaletteEvents のコメントアウトを戻すこと。

       The preference is written reliably, but Illustrator never re-evaluates the canvas widget,
       and no scripted refresh triggers it. The item is parked (commented out) rather than removed.
       ----------------------------------------- */
    // var PRINT_BLEED_WIDGET_KEY = "enablePrintBleedWidget";

    /* パレットに映す環境設定をメインエンジンで読むコード。未登録のキーや型の食い違いは既定値にする
       結果は「名前の表示,枠線の赤,緑,青,枠線の幅,ロック・非表示も移動」のカンマ区切り（真偽は 1／0）
       Code that reads the shown preferences in the main engine; unknown keys or type mismatches fall back to defaults.
       The result is comma-separated: label shown, border red, green, blue, border width, move locked/hidden (booleans as 1/0) */
    var READ_PREFERENCES_CODE = "(function(){var p=app.preferences;" +
        "function r(t,k,f){try{return p[\"get\"+t+\"Preference\"](k);}catch(e){return f;}}" +
        "return [r(\"Boolean\",\"showArtboardLabelOnCanvas\",false)?1:0," +
        "r(\"Real\",\"ArtboardBBColorRed\",0),r(\"Real\",\"ArtboardBBColorGreen\",0),r(\"Real\",\"ArtboardBBColorBlue\",0)," +
        "r(\"Real\",\"ArtboardBBWidth\",1)," +
        "r(\"Boolean\",\"moveLockedAndHiddenArt\",false)?1:0].join(\",\");})();";

    /* アートボード表示を強制的に再描画するコード（環境設定の変更は自動では反映されないため）。ドキュメントが無いときの例外は無視する
       Code that forces the artboard display to repaint (preference changes do not repaint by themselves); errors with no document are ignored */
    var REFRESH_ARTBOARD_DISPLAY_CODE = "try{app.executeMenuCommand(\"zoomout\");app.executeMenuCommand(\"zoomin\");}catch(e){}";

    /**
     * 環境設定の書き込み・メニューコマンドをメインエンジンへ送る（パレットのハンドラーからは直接呼ばない）
     * 書き込みに失敗したら知らせて、パレットの表示を今の環境設定に戻す
     * Send preference writes and menu commands to the main engine (never call them from palette handlers).
     * On failure, tell the user and bring the palette back in line with the current preferences
     * @param {object} paletteUI - パレットのコントロール一式
     * @param {string} statementsCode - メインエンジンで実行する文（return を含まない）
     * @returns {void}
     */
    function runPreferenceCode(paletteUI, statementsCode) {
        var bodyCode = "(function(){try{" + statementsCode + "return \"OK\";}catch(e){return \"ERR:\"+e;}})();";
        delegateToMainEngine(bodyCode, function (result) {
            if (result.indexOf("ERR:") !== 0) return;
            alert(getLabel("alert.preferenceFailed") + "\n" + result.substring(4));
            reflectPreferences(paletteUI);
        });
    }

    // =========================================
    // アートボード枠線カラー / Artboard border color
    // =========================================

    /* colorKey が見つからないときに使うブラックの index / Black index used when a colorKey is not found */
    var BORDER_COLOR_BLACK_INDEX = 7;

    /**
     * ドロップダウン用のカラー名配列を生成する
     * @returns {string[]} 現在言語のカラー名の配列
     */
    function buildBorderColorNames() {
        var colorNames = [];
        for (var i = 0; i < BORDER_COLOR_PRESETS.length; i++) {
            colorNames.push(getLabel("dropdown.borderColor." + BORDER_COLOR_PRESETS[i].colorKey));
        }
        return colorNames;
    }

    /**
     * 指定 RGB にもっとも近いカラープリセットの index を返す
     * @param {number} red - 赤成分（0〜1）
     * @param {number} green - 緑成分（0〜1）
     * @param {number} blue - 青成分（0〜1）
     * @returns {number} もっとも近いプリセットの index
     */
    function findClosestBorderColorIndex(red, green, blue) {
        var closestIndex = 0;
        var closestDistance = Infinity;
        for (var i = 0; i < BORDER_COLOR_PRESETS.length; i++) {
            var colorPreset = BORDER_COLOR_PRESETS[i];
            var distance = Math.abs(colorPreset.r - red) + Math.abs(colorPreset.g - green) + Math.abs(colorPreset.b - blue);
            if (distance < closestDistance) {
                closestDistance = distance;
                closestIndex = i;
            }
        }
        return closestIndex;
    }

    /**
     * colorKey からカラープリセットの index を取得する
     * @param {string} colorKey - BORDER_COLOR_PRESETS の colorKey（例: "lightRed"）
     * @returns {number} プリセットの index（見つからない場合はブラック）
     */
    function findBorderColorIndexByKey(colorKey) {
        for (var i = 0; i < BORDER_COLOR_PRESETS.length; i++) {
            if (BORDER_COLOR_PRESETS[i].colorKey === colorKey) return i;
        }
        return BORDER_COLOR_BLACK_INDEX;
    }

    // =========================================
    // アートボード情報（BridgeTalk 委譲）/ Artboard info (BridgeTalk delegation)
    // 常駐パレットのイベントハンドラ内では DOM 接続を失うため、DOM の読み書きはメインエンジンへ委譲する
    // Inside persistent-palette event handlers the DOM connection is lost, so all DOM access is delegated to the main engine
    // =========================================

    /* フィールド区切り（アートボード名に現れにくい ASCII 文字列／エスケープ不要）/ Field separator (ASCII, unlikely in names, no escaping) */
    var ARTBOARD_FIELD_SEPARATOR = "<|>";

    /* 表示中の値を読んだドキュメント・アートボードの目印（名前・アートボード数・番号・アートボード名）。
       書き換えるときに送り、メインエンジンで今の状態と合わなければ STALE で止める
       Signature of the document and artboard the shown values were read from (name, artboard count, index, artboard name).
       Sent with every change; the main engine returns STALE instead of changing anything when it no longer matches */
    var loadedArtboardSig = "";

    /* STALE を受けて読み込み直しを送ったあと、その結果が届くまで true（続けて届いた STALE で何度も知らせない）
       True from a STALE reload request until its result arrives, so a burst of STALE results is reported once */
    var isStaleReloadPending = false;

    /* 表示中の幅・高さの元の pt 値と、そのときの表示文字列・単位コード。変えていない側は丸めた表示ではなく元の値を送る
       The original pt values behind the shown width and height, with the shown text and unit code; an unchanged side is sent as the original value, not the rounded text */
    var loadedArtboardSize = null;

    /**
     * メインエンジンへコードを委譲し、結果文字列をコールバックへ渡す
     * @param {string} bodyCode - メインエンジンで実行するコード
     * @param {function} [onResult] - 結果文字列を受け取るコールバック（送信の失敗は "ERR:" と詳細）
     * @returns {void}
     */
    function delegateToMainEngine(bodyCode, onResult) {
        if (typeof onResult !== "function") onResult = function () {};
        var bridge = new BridgeTalk();
        bridge.target = BridgeTalk.appSpecifier; /* #targetengine 指定なし＝メインエンジン / no engine = main engine */
        bridge.body = bodyCode;
        bridge.onResult = function (response) { onResult(String(response.body)); };
        bridge.onError = function (errorResponse) { onResult("ERR:" + ((errorResponse && errorResponse.body) ? errorResponse.body : "BridgeTalk")); };
        bridge.send();
    }

    /**
     * メインエンジンで実行するコード本体を組み立てる（read／丸め／リサイズ後に最新情報を返す）
     * 丸め・リサイズは guardSig と今のドキュメント・アートボードを照合し、合わなければ何も変えずに "STALE" を返す
     * Round and resize check guardSig against the current document and artboard, and return "STALE" without changing anything when it differs
     * @param {string} operation - "read" | "round" | "resize"
     * @param {number} [widthPoint] - resize 時の幅（pt）
     * @param {number} [heightPoint] - resize 時の高さ（pt）
     * @param {number} [anchorIndex] - resize 時の基準点（0=左上〜8=右下の行優先）
     * @param {string|null} [guardSig] - 照合する目印（read では null）
     * @returns {string} メインエンジンへ送るコード（結果は 番号<|>名前<|>幅pt<|>高さpt<|>目印、"STALE"、ドキュメントなしは空文字、例外は "ERR:" と詳細）
     */
    function buildArtboardBridgeCode(operation, widthPoint, heightPoint, anchorIndex, guardSig) {
        var mutationCode = "";
        if (operation === "round") {
            mutationCode = "artboard.artboardRect=[Math.round(rect[0]),Math.round(rect[1]),Math.round(rect[2]),Math.round(rect[3])];rect=artboard.artboardRect;";
        } else if (operation === "resize") {
            /* 負数連結による '--' 構文エラーを避けるため括弧で囲む / Wrap in parens to avoid '--' from negative numbers */
            /* 基準点の側に寄せる：増減分に 0／0.5／1 を掛けて左上をずらす / Shift the top-left by 0, 0.5 or 1 of the size change toward the anchor */
            var anchorColumnRatio = (anchorIndex % 3) / 2;
            var anchorRowRatio = Math.floor(anchorIndex / 3) / 2;
            mutationCode = "var w=" + Number(widthPoint) + ",h=" + Number(heightPoint) + ";" +
                "var left=rect[0]+(rect[2]-rect[0]-w)*" + anchorColumnRatio + ";" +
                "var top=rect[1]-(rect[1]-rect[3]-h)*" + anchorRowRatio + ";" +
                "artboard.artboardRect=[left,top,left+w,top-h];rect=artboard.artboardRect;";
        }
        /* 書き換える前に、読んだときと同じドキュメント・アートボードかを確かめる / Check the document and artboard before changing anything */
        var guardCode = "";
        if (operation !== "read" && typeof guardSig === "string") {
            guardCode = "if(artboardSig!==\"" + guardSig.replace(/\\/g, "\\\\").replace(/"/g, "\\\"") + "\")return \"STALE\";";
        }
        var separatorCode = "+\"" + ARTBOARD_FIELD_SEPARATOR + "\"+";
        return "" +
            "(function(){try{" +
            "if(app.documents.length===0)return \"\";" +
            "var doc=app.activeDocument;" +
            "var artboardIndex=doc.artboards.getActiveArtboardIndex();" +
            "var artboard=doc.artboards[artboardIndex];var rect=artboard.artboardRect;" +
            "var artboardSig=encodeURIComponent(doc.name)+\"|\"+doc.artboards.length+\"|\"+artboardIndex+\"|\"+encodeURIComponent(artboard.name);" +
            guardCode +
            mutationCode +
            "return (artboardIndex+1)" + separatorCode + "artboard.name" + separatorCode + "(rect[2]-rect[0])" + separatorCode + "(rect[1]-rect[3])" + separatorCode + "app.preferences.getIntegerPreference(\"rulerType\")" + separatorCode + "artboardSig;" +
            "}catch(e){return \"ERR:\"+e;}})();";
    }

    // =========================================
    // UI構築 / UI construction
    // =========================================

    /**
     * ラベル・入力欄・単位表示を並べたサイズ入力欄を作る
     * @param {Group} parentRow - 追加先の行グループ
     * @param {string} labelPath - ラベルの LABELS キー
     * @param {string} unitLabel - 単位ラベル（例: "mm"）
     * @returns {object} { input: EditText, unitText: StaticText }
     */
    function addSizeField(parentRow, labelPath, unitLabel) {
        var sizeFieldGroup = parentRow.add("group");
        setupRow(sizeFieldGroup, "left", 4);
        var sizeLabel = sizeFieldGroup.add("statictext", undefined, labelText(labelPath));
        sizeLabel.preferredSize.width = SIZE_LABEL_WIDTH;
        sizeLabel.justify = "right";
        /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
        var stepperInputGroup = sizeFieldGroup.add("group");
        stepperInputGroup.orientation = "row";
        stepperInputGroup.alignChildren = ["left", "center"];
        stepperInputGroup.spacing = 0;
        stepperInputGroup.margins = 0;
        var sizeInput;
        var sizeStepper = addStepper(stepperInputGroup, function () { return sizeInput; }, {
            min: 0,
            /* ∧∨のクリックはその場でリサイズ。↑↓キーは離したときに確定（commitOnArrowKeyUp）
               A click resizes at once; the arrow keys commit on key-up (commitOnArrowKeyUp) */
            onStep: function (numberInput) {
                if (!numberInput.isArrowKeyDown && typeof numberInput.onChange === "function") numberInput.onChange();
            }
        });
        sizeInput = stepperInputGroup.add("edittext", undefined, "");
        sizeInput.helpTip = getLabel("tooltip.sizeField");
        sizeInput.characters = 5;
        commitOnArrowKeyUp(sizeInput);
        bindSteppedArrowKeys(sizeInput, sizeStepper);
        var unitText = sizeFieldGroup.add("statictext", undefined, unitLabel);
        return { input: sizeInput, unitText: unitText };
    }

    /**
     * ヘルプ付きのボタンを追加する
     * @param {Group} parentRow - 追加先の行グループ
     * @param {string} labelKey - LABELS.button / LABELS.tooltip 共通のキー
     * @param {Array|string} alignment - ボタンの整列
     * @returns {Button} 追加したボタン
     */
    function addButtonWithTip(parentRow, labelKey, alignment) {
        var button = parentRow.add("button", undefined, getLabel("button." + labelKey));
        button.helpTip = getLabel("tooltip." + labelKey);
        button.alignment = alignment;
        return button;
    }

    /**
     * 「現在のアートボード」パネルを構築する
     * @param {Window} parentWindow - 追加先のウィンドウ
     * @returns {object} パネル内のコントロール
     */
    function buildCurrentArtboardPanel(parentWindow) {
        var currentArtboardPanel = parentWindow.add("panel", undefined, getLabel("panel.currentArtboard"));
        setupPanel(currentArtboardPanel, 6);

        /* 番号・名前（左右中央）/ Number and name (centered) */
        var artboardInfoRow = currentArtboardPanel.add("group");
        setupRow(artboardInfoRow, "fill");
        artboardInfoRow.alignChildren = ["center", "center"];
        var artboardInfoText = artboardInfoRow.add("statictext", undefined, "—");
        artboardInfoText.characters = 28;
        artboardInfoText.justify = "center";

        /* 幅・高さ（縦並び）＋基準点の9軸 / Width and height (stacked) + 9-axis anchor */
        var sizeRow = currentArtboardPanel.add("group");
        setupRow(sizeRow, "left", 16);
        var sizeColumn = sizeRow.add("group");
        sizeColumn.orientation = "column";
        sizeColumn.alignChildren = ["left", "center"];
        sizeColumn.alignment = "left";
        sizeColumn.spacing = 6;
        displayedRulerUnit = getUnitInfoFromCode(readLaunchRulerUnitCode(), "rulerType");
        var rulerUnitLabel = displayedRulerUnit.label;
        var widthField = addSizeField(sizeColumn, "fieldLabel.width", rulerUnitLabel);
        var heightField = addSizeField(sizeColumn, "fieldLabel.height", rulerUnitLabel);
        var anchorWidget = addAnchorWidget(sizeRow, DEFAULT_ANCHOR_INDEX);
        anchorWidget.helpTip = getLabel("tooltip.anchor");

        /* ボタン行（パネル幅いっぱいには広げない）/ Button row (do not stretch to the panel width) */
        var artboardButtonRow = currentArtboardPanel.add("group");
        setupRow(artboardButtonRow, "left");

        return {
            artboardInfoText: artboardInfoText,
            widthInput: widthField.input,
            heightInput: heightField.input,
            widthUnitText: widthField.unitText,
            heightUnitText: heightField.unitText,
            anchorWidget: anchorWidget,
            optimizePixelGridButton: addButtonWithTip(artboardButtonRow, "optimizePixelGrid", "left")
        };
    }

    /**
     * 同じヘルプを付けたラジオボタンを並べる
     * @param {Group} parentRow - 追加先の行グループ
     * @param {string[]} radioTexts - ラジオボタンの文言
     * @param {string} tooltipText - 共通のヘルプ
     * @returns {RadioButton[]} 追加したラジオボタン
     */
    function addRadioRow(parentRow, radioTexts, tooltipText) {
        var radios = [];
        for (var i = 0; i < radioTexts.length; i++) {
            var radio = parentRow.add("radiobutton", undefined, radioTexts[i]);
            radio.helpTip = tooltipText;
            radios.push(radio);
        }
        return radios;
    }

    /**
     * 「アートボード名と枠線」パネルを構築する
     * @param {Window} parentWindow - 追加先のウィンドウ
     * @returns {object} パネル内のコントロール
     */
    function buildArtboardDisplayPanel(parentWindow) {
        var artboardDisplayPanel = parentWindow.add("panel", undefined, getLabel("panel.artboardDisplay"));
        setupPanel(artboardDisplayPanel);

        var showNameCheckbox = artboardDisplayPanel.add("checkbox", undefined, getLabel("checkbox.showArtboardName"));
        showNameCheckbox.helpTip = getLabel("tooltip.showArtboardName");

        /* 枠線サブパネル / Border sub-panel */
        var borderPanel = artboardDisplayPanel.add("panel", undefined, getLabel("panel.artboardBorder"));
        setupPanel(borderPanel, 6);

        var borderColorRow = borderPanel.add("group");
        setupRow(borderColorRow, "left");
        borderColorRow.add("statictext", undefined, labelText("fieldLabel.borderColor"));
        var borderColorList = borderColorRow.add("dropdownlist", undefined, buildBorderColorNames());
        borderColorList.helpTip = getLabel("tooltip.borderColor");

        var borderWidthRow = borderPanel.add("group");
        setupRow(borderWidthRow, "left");
        borderWidthRow.add("statictext", undefined, labelText("fieldLabel.borderWidth"));
        var borderWidthTexts = [];
        for (var i = 0; i < BORDER_WIDTH_CHOICES.length; i++) {
            borderWidthTexts.push(String(BORDER_WIDTH_CHOICES[i]));
        }

        /* プリセット（パネル最下部・左右中央）/ Presets (bottom of panel, centered) */
        var presetRow = artboardDisplayPanel.add("group");
        setupRow(presetRow, "center");
        var presetTexts = [];
        for (var j = 0; j < PRESET_KEYS.length; j++) {
            presetTexts.push(getLabel("radio.preset." + PRESET_KEYS[j]));
        }

        return {
            showNameCheckbox: showNameCheckbox,
            borderColorList: borderColorList,
            borderWidthRadios: addRadioRow(borderWidthRow, borderWidthTexts, getLabel("tooltip.borderWidth")),
            presetRadios: addRadioRow(presetRow, presetTexts, getLabel("tooltip.preset"))
        };
    }

    /**
     * 「オプション」パネルを構築する
     * @param {Window} parentWindow - 追加先のウィンドウ
     * @returns {object} パネル内のコントロール
     */
    function buildOptionsPanel(parentWindow) {
        var optionsPanel = parentWindow.add("panel", undefined, getLabel("panel.options"));
        setupPanel(optionsPanel, 6);

        /* PRINT_BLEED_WIDGET を参照 / See the PRINT_BLEED_WIDGET note */
        // var printBleedCheckbox = optionsPanel.add("checkbox", undefined, getLabel("checkbox.showPrintBleedAI"));

        var moveLockedHiddenCheckbox = optionsPanel.add("checkbox", undefined, getLabel("checkbox.moveLockedHidden"));
        moveLockedHiddenCheckbox.helpTip = getLabel("tooltip.moveLockedHidden");

        return {
            // printBleedCheckbox: printBleedCheckbox,
            moveLockedHiddenCheckbox: moveLockedHiddenCheckbox
        };
    }

    /**
     * 下部のボタン行（カンバスカラー／ビデオ定規）を構築する
     * @param {Window} parentWindow - 追加先のウィンドウ
     * @returns {object} 行内のボタン
     */
    function buildFooterRow(parentWindow) {
        var footerRow = parentWindow.add("group");
        setupRow(footerRow, "fill");

        var canvasColorButton = addButtonWithTip(footerRow, "canvasColor", ["left", "center"]);
        var footerSpacer = footerRow.add("group");
        footerSpacer.alignment = ["fill", "fill"];
        var videoRulerButton = addButtonWithTip(footerRow, "videoRuler", ["right", "center"]);

        return { canvasColorButton: canvasColorButton, videoRulerButton: videoRulerButton };
    }

    /**
     * パレット全体を構築する
     * @returns {object} ウィンドウと全コントロールをまとめたオブジェクト
     */
    function buildPalette() {
        var paletteWindow = new Window("palette", getLabel("dialog.title"));
        setupWindow(paletteWindow);

        var paletteUI = { paletteWindow: paletteWindow };
        var sectionControls = [
            buildCurrentArtboardPanel(paletteWindow),
            buildArtboardDisplayPanel(paletteWindow),
            buildOptionsPanel(paletteWindow),
            buildFooterRow(paletteWindow)
        ];
        for (var i = 0; i < sectionControls.length; i++) {
            for (var controlName in sectionControls[i]) {
                if (sectionControls[i].hasOwnProperty(controlName)) paletteUI[controlName] = sectionControls[i][controlName];
            }
        }
        return paletteUI;
    }

    // =========================================
    // 即時反映：UI → 環境設定 / Immediate apply: UI to preferences
    // =========================================

    /**
     * 選択中の枠線の太さ（1〜4）を取得する
     * @param {object} paletteUI - パレットのコントロール一式
     * @returns {number} 選択中の太さ
     */
    function getSelectedBorderWidth(paletteUI) {
        for (var i = 0; i < paletteUI.borderWidthRadios.length; i++) {
            if (paletteUI.borderWidthRadios[i].value) return BORDER_WIDTH_CHOICES[i];
        }
        return BORDER_WIDTH_CHOICES[0];
    }

    /**
     * アートボード名・枠線カラー・枠線の太さを環境設定へ反映する
     * @param {object} paletteUI - パレットのコントロール一式
     * @returns {void}
     */
    function applyArtboardDisplaySettings(paletteUI) {
        var colorIndex = paletteUI.borderColorList.selection ? paletteUI.borderColorList.selection.index : BORDER_COLOR_BLACK_INDEX;
        var borderColor = BORDER_COLOR_PRESETS[colorIndex];
        /* 書き込みと再描画はメインエンジンで続けて行う / Write and repaint in the main engine, in one message */
        runPreferenceCode(paletteUI, "var p=app.preferences;" +
            "p.setBooleanPreference(\"showArtboardLabelOnCanvas\"," + (paletteUI.showNameCheckbox.value ? "true" : "false") + ");" +
            "p.setRealPreference(\"ArtboardBBColorRed\"," + Number(borderColor.r) + ");" +
            "p.setRealPreference(\"ArtboardBBColorGreen\"," + Number(borderColor.g) + ");" +
            "p.setRealPreference(\"ArtboardBBColorBlue\"," + Number(borderColor.b) + ");" +
            "p.setRealPreference(\"ArtboardBBWidth\"," + Number(getSelectedBorderWidth(paletteUI)) + ");" +
            REFRESH_ARTBOARD_DISPLAY_CODE);
    }

    // PRINT_BLEED_WIDGET を参照 / See the PRINT_BLEED_WIDGET note
    // 「裁ち落としを印刷」生成AIボタンの表示設定を、書き込み・再描画・読み戻しまで
    // メインエンジンへ委譲する（書き込めなかった場合はチェックを実際の値へ戻す）
    // function applyPrintBleedWidgetSetting(paletteUI) {
    //     var enabled = paletteUI.printBleedCheckbox.value;
    //     delegateToMainEngine("" +
    //         "(function(){" +
    //         "app.preferences.setBooleanPreference('" + PRINT_BLEED_WIDGET_KEY + "'," + (enabled ? "true" : "false") + ");" +
    //         "try{if(app.documents.length){app.activeDocument.activate();app.redraw();" +
    //         "app.executeMenuCommand('zoomout');app.executeMenuCommand('zoomin');}}catch(e){}" +
    //         "return String(app.preferences.getBooleanPreference('" + PRINT_BLEED_WIDGET_KEY + "'));" +
    //         "})();",
    //         function (result) {
    //             if (result === "true" || result === "false") {
    //                 paletteUI.printBleedCheckbox.value = (result === "true");
    //             }
    //         });
    // }

    /**
     * オプション（ロックまたは非表示オブジェクトを一緒に移動）を環境設定へ反映する
     * @param {object} paletteUI - パレットのコントロール一式
     * @returns {void}
     */
    function applyOptionSettings(paletteUI) {
        // applyPrintBleedWidgetSetting(paletteUI); /* PRINT_BLEED_WIDGET を参照 / See the PRINT_BLEED_WIDGET note */
        runPreferenceCode(paletteUI, "app.preferences.setBooleanPreference(\"moveLockedAndHiddenArt\"," +
            (paletteUI.moveLockedHiddenCheckbox.value ? "true" : "false") + ");");
    }

    // =========================================
    // 値反映：環境設定 → UI / Reflect preferences into the UI
    // =========================================

    /**
     * 枠線の太さのラジオボタンを選択する
     * @param {object} paletteUI - パレットのコントロール一式
     * @param {number} borderWidth - 選択する太さ（1〜4）
     * @returns {void}
     */
    function selectBorderWidthRadio(paletteUI, borderWidth) {
        for (var i = 0; i < paletteUI.borderWidthRadios.length; i++) {
            paletteUI.borderWidthRadios[i].value = (BORDER_WIDTH_CHOICES[i] === borderWidth);
        }
    }

    /**
     * プリセットの内容を UI へ適用する
     * @param {object} paletteUI - パレットのコントロール一式
     * @param {string} presetKey - PRESETS のキー
     * @returns {void}
     */
    function applyPresetToUI(paletteUI, presetKey) {
        var preset = PRESETS[presetKey];
        if (!preset) return;
        paletteUI.showNameCheckbox.value = preset.showName;
        paletteUI.borderColorList.selection = findBorderColorIndexByKey(preset.colorKey);
        selectBorderWidthRadio(paletteUI, preset.borderWidth);
        // paletteUI.printBleedCheckbox.value = preset.printBleed; /* PRINT_BLEED_WIDGET を参照 / See the PRINT_BLEED_WIDGET note */
        paletteUI.moveLockedHiddenCheckbox.value = preset.moveLocked;
    }

    /**
     * 現在の UI 状態に一致するプリセットキーを返す
     * @param {object} paletteUI - パレットのコントロール一式
     * @param {number} colorIndex - 現在のカラープリセット index
     * @param {number} borderWidth - 現在の枠線の太さ
     * @returns {string|null} 一致するプリセットキー（なければ null）
     */
    function findMatchingPresetKey(paletteUI, colorIndex, borderWidth) {
        for (var i = 0; i < PRESET_KEYS.length; i++) {
            var preset = PRESETS[PRESET_KEYS[i]];
            if (paletteUI.showNameCheckbox.value === preset.showName &&
                colorIndex === findBorderColorIndexByKey(preset.colorKey) &&
                borderWidth === preset.borderWidth &&
                /* paletteUI.printBleedCheckbox.value === preset.printBleed && */ /* PRINT_BLEED_WIDGET を参照 / See the PRINT_BLEED_WIDGET note */
                paletteUI.moveLockedHiddenCheckbox.value === preset.moveLocked) {
                return PRESET_KEYS[i];
            }
        }
        return null;
    }

    /**
     * 今の環境設定をメインエンジンで読み、届いたら UI へ反映する（パレット側では app.preferences を読まない）
     * Read the current preferences in the main engine and reflect them when they arrive (the palette never reads app.preferences)
     * @param {object} paletteUI - パレットのコントロール一式
     * @returns {void}
     */
    function reflectPreferences(paletteUI) {
        delegateToMainEngine(READ_PREFERENCES_CODE, function (result) {
            if (result.indexOf("ERR:") === 0) return;
            var values = result.split(",");
            if (values.length !== 6) return;
            for (var i = 0; i < values.length; i++) {
                values[i] = Number(values[i]);
                if (isNaN(values[i])) return;
            }
            /* 閉じたあとに届いた結果では何もしない / Ignore a result that arrives after the palette closed */
            try { applyPreferenceValues(paletteUI, values); } catch (e) {}
        });
    }

    /**
     * メインエンジンから届いた環境設定を UI へ反映し、一致するプリセットのラジオボタンを選択する
     * Reflect the preferences from the main engine and select the matching preset radio button
     * @param {object} paletteUI - パレットのコントロール一式
     * @param {number[]} values - 名前の表示（1／0）, 枠線の赤, 緑, 青, 枠線の幅, ロック・非表示も移動（1／0）
     * @returns {void}
     */
    function applyPreferenceValues(paletteUI, values) {
        paletteUI.showNameCheckbox.value = (values[0] === 1);

        var colorIndex = findClosestBorderColorIndex(values[1], values[2], values[3]);
        paletteUI.borderColorList.selection = colorIndex;

        /* 1〜4 の範囲に収める / Clamp to 1-4 */
        var borderWidth = Math.max(1, Math.min(BORDER_WIDTH_CHOICES.length, Math.round(values[4])));
        selectBorderWidthRadio(paletteUI, borderWidth);

        /* 裁ち落としを印刷の表示は PRINT_BLEED_WIDGET を参照（保留中）/ The print-bleed widget is parked: see the PRINT_BLEED_WIDGET note */
        paletteUI.moveLockedHiddenCheckbox.value = (values[5] === 1);

        var matchedPresetKey = findMatchingPresetKey(paletteUI, colorIndex, borderWidth);
        for (var i = 0; i < PRESET_KEYS.length; i++) {
            paletteUI.presetRadios[i].value = (PRESET_KEYS[i] === matchedPresetKey);
        }
    }

    // =========================================
    // 現在のアートボード / Current artboard
    // =========================================

    /**
     * 委譲結果（番号<|>名前<|>幅pt<|>高さpt<|>目印）を UI へ反映し、読んだドキュメント・アートボードの目印を控える
     * @param {object} paletteUI - パレットのコントロール一式
     * @param {string} result - メインエンジンからの結果文字列
     * @param {boolean} alertOnEmpty - 空結果（ドキュメントなし）でアラートを出すか
     * @returns {void}
     */
    function applyArtboardResult(paletteUI, result, alertOnEmpty) {
        isStaleReloadPending = false;
        var resultFields = result ? result.split(ARTBOARD_FIELD_SEPARATOR) : [];
        var hasArtboard = (resultFields.length >= 6);
        /* 目印は最後、定規の単位コードはその前のフィールド（名前に区切りが入っていてもずれない）
           The signature is the last field and the ruler unit code the one before it */
        loadedArtboardSig = hasArtboard ? resultFields[resultFields.length - 1] : "";
        loadedArtboardSize = null;
        if (hasArtboard) {
            var rulerCode = Number(resultFields[resultFields.length - 2]);
            if (!isNaN(rulerCode)) displayedRulerUnit = getUnitInfoFromCode(rulerCode, "rulerType");
        }
        var rulerUnit = displayedRulerUnit;
        paletteUI.widthUnitText.text = rulerUnit.label;
        paletteUI.heightUnitText.text = rulerUnit.label;
        if (!hasArtboard) {
            paletteUI.artboardInfoText.text = "—";
            paletteUI.widthInput.text = "";
            paletteUI.heightInput.text = "";
            if (alertOnEmpty) alert(getLabel("alert.noDocument"));
            return;
        }
        /* 幅・高さは後ろから数える（名前に区切りが入っていてもずれない）/ Count width and height from the end, so a name containing the separator cannot shift them */
        var fieldCount = resultFields.length;
        var artboardName = resultFields.slice(1, fieldCount - 4).join(ARTBOARD_FIELD_SEPARATOR);
        var widthPoint = parseFloat(resultFields[fieldCount - 4]);
        var heightPoint = parseFloat(resultFields[fieldCount - 3]);
        var infoSeparator = (uiLang === "ja") ? " : " : ": ";
        paletteUI.artboardInfoText.text = "#" + resultFields[0] + infoSeparator + artboardName;
        paletteUI.widthInput.text = pointToUnitText(widthPoint, rulerUnit);
        paletteUI.heightInput.text = pointToUnitText(heightPoint, rulerUnit);
        loadedArtboardSize = {
            unitCode: rulerUnit.code,
            widthPoint: widthPoint,
            heightPoint: heightPoint,
            widthText: paletteUI.widthInput.text,
            heightText: paletteUI.heightInput.text
        };
    }

    /**
     * アートボード操作をメインエンジンへ委譲し、結果を UI へ反映する
     * @param {object} paletteUI - パレットのコントロール一式
     * @param {string} operation - "read" | "round" | "resize"
     * @param {number} widthPoint - resize 時の幅（pt）
     * @param {number} heightPoint - resize 時の高さ（pt）
     * @param {boolean} alertOnEmpty - 空結果でアラートを出すか
     * @returns {void}
     */
    function runArtboardOperation(paletteUI, operation, widthPoint, heightPoint, alertOnEmpty) {
        var anchorIndex = getAnchorWidgetIndex(paletteUI.anchorWidget);
        /* 丸め・リサイズには、表示中の値を読んだドキュメント・アートボードの目印を添える / Changes carry the signature of the shown values */
        var guardSig = (operation === "read") ? null : loadedArtboardSig;
        delegateToMainEngine(buildArtboardBridgeCode(operation, widthPoint, heightPoint, anchorIndex, guardSig), function (result) {
            if (result === "STALE") {
                handleStaleArtboardResult(paletteUI);
                return;
            }
            /* メインエンジンの例外は「ドキュメントなし」と分けて知らせ、表示を読み込み直す / Report main-engine errors apart from "no document" and reload the values */
            if (result.indexOf("ERR:") === 0) {
                if (alertOnEmpty) alert(getLabel("alert.operationFailed") + "\n" + result.substring(4));
                if (operation !== "read") refreshArtboardInfo(paletteUI);
                return;
            }
            applyArtboardResult(paletteUI, result, alertOnEmpty);
        });
    }

    /**
     * 読んだときとドキュメントかアートボードが変わっていた（何も変えていない）：表示を読み込み直して知らせる
     * The document or artboard had changed (nothing was changed): reload the values and tell the user
     * @param {object} paletteUI - パレットのコントロール一式
     * @returns {void}
     */
    function handleStaleArtboardResult(paletteUI) {
        /* 続けて届いた STALE は、読み込み直しの結果が届くまで知らせ直さない / Report a burst of STALE results once */
        if (isStaleReloadPending) return;
        isStaleReloadPending = true;
        /* 知らせる前に読み込み直しを送る（アラートを閉じる間に結果が届く）/ Send the reload before the alert */
        refreshArtboardInfo(paletteUI);
        alert(getLabel("alert.staleReloaded"));
    }

    /**
     * 現在のアートボード情報を取得して UI へ反映する
     * @param {object} paletteUI - パレットのコントロール一式
     * @returns {void}
     */
    function refreshArtboardInfo(paletteUI) {
        runArtboardOperation(paletteUI, "read", 0, 0, false);
    }

    /**
     * 幅・高さの入力値でアクティブアートボードをリサイズする（不正値は現在値へ戻す）
     * @param {object} paletteUI - パレットのコントロール一式
     * @returns {void}
     */
    function resizeArtboardFromFields(paletteUI) {
        /* 欄を表示した単位で読む（パレット側では環境設定を読まない）/ Read the fields in the unit they were shown in */
        var rulerUnit = displayedRulerUnit;
        var widthValue = parseFloat(paletteUI.widthInput.text);
        var heightValue = parseFloat(paletteUI.heightInput.text);
        if (isNaN(widthValue) || isNaN(heightValue) || widthValue <= 0 || heightValue <= 0) {
            refreshArtboardInfo(paletteUI);
            return;
        }
        /* 表示を変えていない側は、丸めた表示からではなく元の pt 値を送る（黙って縮まないように）/ Send the original pt value for an unchanged side, not the rounded text */
        var widthPoint = unitToPt(widthValue, rulerUnit);
        var heightPoint = unitToPt(heightValue, rulerUnit);
        if (loadedArtboardSize && loadedArtboardSize.unitCode === rulerUnit.code) {
            if (paletteUI.widthInput.text === loadedArtboardSize.widthText) widthPoint = loadedArtboardSize.widthPoint;
            if (paletteUI.heightInput.text === loadedArtboardSize.heightText) heightPoint = loadedArtboardSize.heightPoint;
        }
        runArtboardOperation(paletteUI, "resize", widthPoint, heightPoint, true);
    }

    // =========================================
    // イベント設定 / Event wiring
    // =========================================

    /**
     * 表示設定（プリセット・アートボード名・枠線・オプション）のイベントを設定する
     * @param {object} paletteUI - パレットのコントロール一式
     * @returns {void}
     */
    function wireDisplaySettingEvents(paletteUI) {
        var i;
        var applyDisplaySettings = function () { applyArtboardDisplaySettings(paletteUI); };

        /* プリセット：UI へ展開してから環境設定へ反映 / Presets: expand into the UI, then write */
        for (i = 0; i < PRESET_KEYS.length; i++) {
            paletteUI.presetRadios[i].presetKey = PRESET_KEYS[i];
            paletteUI.presetRadios[i].onClick = function () {
                applyPresetToUI(paletteUI, this.presetKey);
                applyArtboardDisplaySettings(paletteUI);
                applyOptionSettings(paletteUI);
            };
        }

        paletteUI.showNameCheckbox.onClick = applyDisplaySettings;
        paletteUI.borderColorList.onChange = applyDisplaySettings;
        for (i = 0; i < paletteUI.borderWidthRadios.length; i++) {
            paletteUI.borderWidthRadios[i].onClick = applyDisplaySettings;
        }

        // paletteUI.printBleedCheckbox.onClick = function () { applyOptionSettings(paletteUI); }; /* PRINT_BLEED_WIDGET を参照 / See the PRINT_BLEED_WIDGET note */
        paletteUI.moveLockedHiddenCheckbox.onClick = function () { applyOptionSettings(paletteUI); };
    }

    /**
     * アートボード操作・下部ボタン・ウィンドウのイベントを設定する
     * @param {object} paletteUI - パレットのコントロール一式
     * @returns {void}
     */
    function wireArtboardAndWindowEvents(paletteUI) {
        /* ピクセルグリッドに最適化：XYWH を整数値へ丸める / Optimize: round XYWH to integers */
        paletteUI.optimizePixelGridButton.onClick = function () { runArtboardOperation(paletteUI, "round", 0, 0, true); };

        /* 幅・高さの確定でアートボードをリサイズ / Resize the artboard when width/height are committed */
        paletteUI.widthInput.onChange = function () { resizeArtboardFromFields(paletteUI); };
        paletteUI.heightInput.onChange = function () { resizeArtboardFromFields(paletteUI); };

        /* カンバスカラーの変更（uiCanvasIsWhite: 1=白 / 0=グレー）/ Toggle the canvas color */
        /* 読み取り・書き込み・再描画はメインエンジンで行う / Read, write and repaint in the main engine */
        paletteUI.canvasColorButton.onClick = function () {
            runPreferenceCode(paletteUI, "var p=app.preferences;" +
                "p.setIntegerPreference(\"uiCanvasIsWhite\",p.getIntegerPreference(\"uiCanvasIsWhite\")===1?0:1);" +
                REFRESH_ARTBOARD_DISPLAY_CODE);
        };
        /* ドキュメントが無いときなど、実行できない状況の例外は無視する / Errors such as no document are ignored */
        paletteUI.videoRulerButton.onClick = function () {
            delegateToMainEngine("try{app.executeMenuCommand(\"videoruler\");}catch(e){}");
        };

        /* アクティブ時に Esc で閉じる / Close on Esc while active */
        paletteUI.paletteWindow.addEventListener("keydown", function (event) {
            if (event.keyName === "Escape") paletteUI.paletteWindow.close();
        });

        /* 再アクティブ時：外部変更とアートボードの切り替えに追従 / On re-activate: follow external changes */
        paletteUI.paletteWindow.onActivate = function () {
            reflectPreferences(paletteUI);
            refreshArtboardInfo(paletteUI);
        };

        /* 常駐エンジンの参照は閉じたらクリア / Clear the persistent-engine reference on close */
        paletteUI.paletteWindow.onClose = function () {
            $.global[PALETTE_GLOBAL_KEY] = null;
        };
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

    /* 日英ラベル定義（カテゴリ分け）/ Japanese-English label definitions (categorized) */
    var LABELS = {
        dialog: {
            title: { ja: "アートボード関連の環境設定", en: "Artboard-Related Preferences" }
        },
        panel: {
            currentArtboard: { ja: "現在のアートボード", en: "Current Artboard" },
            artboardDisplay: { ja: "アートボード名と枠線", en: "Artboard Name & Border" },
            artboardBorder: { ja: "アートボードの枠線", en: "Artboard Border" },
            options: { ja: "オプション", en: "Options" }
        },
        fieldLabel: {
            width: { ja: "幅", en: "Width" },
            height: { ja: "高さ", en: "Height" },
            borderColor: { ja: "ハイライトのカラー", en: "Highlight Color" },
            borderWidth: { ja: "ストロークの幅", en: "Stroke Width" }
        },
        checkbox: {
            showArtboardName: { ja: "アートボード名を表示", en: "Show Artboard Name" },
            /* showPrintBleedAI は現在未使用（PRINT_BLEED_WIDGET を参照）/ showPrintBleedAI is currently unused (see the PRINT_BLEED_WIDGET note) */
            showPrintBleedAI: {
                ja: "「裁ち落としを印刷」生成AIボタンを表示",
                en: "Show the \"Print Bleed\" Generative AI Button"
            },
            moveLockedHidden: {
                ja: "ロックまたは非表示オブジェクトを一緒に移動",
                en: "Move Locked or Hidden Objects Together"
            }
        },
        radio: {
            preset: {
                /* "default" は ES3 予約語のため引用符付きキーにする / "default" is an ES3 reserved word, so quote the key */
                "default": { ja: "デフォルト", en: "Default" },
                emphasis: { ja: "強調", en: "Emphasis" },
                light: { ja: "ライト", en: "Light" }
            }
        },
        dropdown: {
            borderColor: {
                lightBlue: { ja: "ライトブルー", en: "Light Blue" },
                lightRed: { ja: "サーモンピンク", en: "Light Red" },
                green: { ja: "グリーン", en: "Green" },
                mediumBlue: { ja: "ミディアムブルー", en: "Medium Blue" },
                magenta: { ja: "マゼンタ", en: "Magenta" },
                cyan: { ja: "シアン", en: "Cyan" },
                lightGray: { ja: "ライトグレー", en: "Light Gray" },
                black: { ja: "ブラック", en: "Black" },
                yellow: { ja: "イエロー", en: "Yellow" }
            }
        },
        button: {
            optimizePixelGrid: { ja: "ピクセルグリッドに最適化", en: "Optimize to Pixel Grid" },
            canvasColor: { ja: "カンバスカラーの変更", en: "Change Canvas Color" },
            videoRuler: { ja: "ビデオ定規", en: "Video Ruler" }
        },
        tooltip: {
            stepUp: {
                ja: "値を増やす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
                en: "Increase (Shift-click to snap to 10s, Option-click by 0.1)"
            },
            stepDown: {
                ja: "値を減らす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
                en: "Decrease (Shift-click to snap to 10s, Option-click by 0.1)"
            },
            stepUpInteger: { ja: "値を増やす（shift＋クリックで10の倍数へ）", en: "Increase (Shift-click to snap to 10s)" },
            stepDownInteger: { ja: "値を減らす（shift＋クリックで10の倍数へ）", en: "Decrease (Shift-click to snap to 10s)" },
            sizeField: {
                ja: "値を確定すると、アクティブなアートボードを右の基準点を基準にリサイズします。↑↓で±1、shift併用で±10、option併用で±0.1。",
                en: "Commit a value to resize the active artboard around the reference point on the right. Arrow keys: ±1, Shift ±10, Option ±0.1."
            },
            anchor: { ja: "リサイズの基準点です。", en: "Reference point for resizing." },
            showArtboardName: { ja: "カンバス上にアートボード名を表示します。", en: "Shows the artboard names on the canvas." },
            borderColor: { ja: "アートボードの境界線の色です。", en: "Color of the artboard borders." },
            borderWidth: { ja: "アートボードの境界線の太さです。", en: "Width of the artboard borders." },
            preset: { ja: "まとめて切り替える表示設定の組み合わせです。", en: "A set of display settings applied together." },
            moveLockedHidden: {
                ja: "ロックや非表示のオブジェクトも、アートボードと一緒に動かします。",
                en: "Moves locked and hidden objects along with the artboard."
            },
            optimizePixelGrid: {
                ja: "アクティブなアートボードの位置とサイズを整数値に丸めます。",
                en: "Rounds the active artboard's position and size to whole numbers."
            },
            canvasColor: {
                ja: "アートボード外のカンバスを、白とグレーで切り替えます。",
                en: "Toggles the canvas outside the artboards between white and gray."
            },
            videoRuler: { ja: "ビデオ定規の表示／非表示を切り替えます。", en: "Shows or hides the video ruler." }
        },
        alert: {
            noDocument: { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            operationFailed: { ja: "アートボードを変更できませんでした。", en: "Could not change the artboard." },
            preferenceFailed: { ja: "環境設定を変更できませんでした。", en: "Could not change the preferences." },
            staleReloaded: {
                ja: "ドキュメントかアートボードが変更されていたため、表示を読み込み直しました。もう一度操作してください。",
                en: "The document or artboard had changed, so the values were reloaded. Please try again."
            }
        }
    };

    // =========================================
    // メイン処理 / Main process
    // =========================================

    /**
     * すでに開いているパレットを返す（無効な参照・表示前の残骸は null）
     * 表示中のものだけを有効と見なす。構築途中でエラーになったウィンドウを掴むと、
     * イベント未配線のパレットを開き続けることになるため
     * 閉じて破棄されたウィンドウは visible の参照で例外になるため try で受ける
     * @returns {Window|null} 既存のパレット
     */
    function getExistingPalette() {
        try {
            var palette = $.global[PALETTE_GLOBAL_KEY];
            return (palette && palette.visible === true) ? palette : null;
        } catch (e) {
            return null;
        }
    }

    /**
     * パレットを構築して表示する（重複起動時は既存のパレットを前面に出す）
     * @returns {void}
     */
    function main() {
        var existingPalette = getExistingPalette();
        if (existingPalette) {
            existingPalette.show();
            return;
        }

        var paletteUI = buildPalette();
        wireDisplaySettingEvents(paletteUI);
        wireArtboardAndWindowEvents(paletteUI);
        reflectPreferences(paletteUI);
        refreshArtboardInfo(paletteUI);

        paletteUI.paletteWindow.center();
        addVersionFooter(paletteUI.paletteWindow);
        paletteUI.paletteWindow.show();

        /* 構築と表示がすべて通ってから参照を保持する（途中で失敗した窓を残さない）
           Store the reference only after everything succeeded, so a half-built window is never kept */
        $.global[PALETTE_GLOBAL_KEY] = paletteUI.paletteWindow;

        /* レイアウト確定後にボタン高さを 2px 詰める / Trim the button heights by 2px after layout */
        trimButtonHeight(paletteUI.optimizePixelGridButton, 2);
    }

    main();

}());
