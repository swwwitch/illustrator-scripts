#targetengine "SwwwitchPalettes"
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
Script-ID=com.swwwitch.illustrator.FontPresetPickerPalette
Meta-Default-language=ja
Name=文字設定を「定番」として登録し、選択テキストへ一括適用
Name[en]=Save type settings as presets and apply them to the selected text in one click
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.2.6
Release-Date=2026-09-17
Tags=font,フォント
X-com.swwwitch-Script-Name=FontPresetPickerPalette
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/FontPresetPickerPalette.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/FontPresetPickerPalette.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n3d7f8b58ef88
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fonts/FontPresetPickerPalette.jsx
Description-BEGIN
[ja]
よく使うフォントを、サイズ・行送り・段落前後のアキ・字間・日本語の文字組みとセットで「定番」として登録し、
一覧から選ぶだけで選択中のテキストへまとめて適用する常駐パレットです。
適用する設定を絞り込んだり、比率やアキを標準の状態へ戻したりもできます。
[en]
A persistent palette that keeps your go-to fonts together with their size, leading, paragraph spacing,
letter spacing and Japanese typesetting, and applies the whole set to the selected text with a single click in the list.
You can narrow down what gets applied, and reset scaling and aki back to their default state.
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
    "Version": "1.2.6",
    "Name": "文字設定を「定番」として登録し、選択テキストへ一括適用",
    "X-com.swwwitch-Script-Name": "FontPresetPickerPalette",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/FontPresetPickerPalette.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/FontPresetPickerPalette.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n3d7f8b58ef88",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fonts/FontPresetPickerPalette.jsx"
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

    /* プリセットの保存先ファイル名（Folder.userData 直下）/ Preset file name (directly under Folder.userData) */
    var PRESET_FILE_NAME = "FontPresetPicker_presets.json";

    /* パレット位置の保存先ファイル名 / File name that remembers the palette location */
    var LOCATION_FILE_NAME = "FontPresetPicker_location.txt";

    /* 保存ファイルが無いときの初期プリセット / Initial presets used when no file exists yet */
    var DEFAULT_PRESETS = [
        {
            psName: "HiraginoSans-W3", size: 12, leadingPercent: 175, leadingType: "top",
            spaceBefore: 0, spaceAfter: 0, kern: "metrics", tsume: 0, tracking: 0, align: "roman",
            justify: "left", kinsoku: "Soft_v2", mojikumi: 5
        }
    ];

    /* 行送りが読み取れないときに使う自動行送り量（％）/ Auto-leading amount (%) used when none can be read */
    var DEFAULT_AUTO_LEADING_PERCENT = 175;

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

    var BUTTON_ROW_TOP_MARGIN = 5;                  /* ボタン行の上余白 / Top margin above the button row */
    var BUTTON_ROW_BOTTOM_MARGIN = 14; /* ボタン行の下の余白。ダイアログの下余白と合わせて約30px（Illustrator 標準のダイアログに合わせる） / bottom margin; with the dialog margin about 30px, like Illustrator's own dialogs */
    var LIST_WIDTH = 360;                           /* 一覧の幅（上下で共通）/ Width shared by both lists */
    var LIST_ROW_HEIGHT = 22;                       /* 一覧1行の高さの目安 / Estimated height of one list row */
    var LIST_FRAME_PADDING = 4;                     /* 一覧の枠ぶんの余白 / Padding for the list frame */
    var FONT_LIST_ROW_COUNT = 5;                    /* 上段に出す行数 / Rows shown in the top list */
    var DETAIL_ROW_COUNT = 14;                      /* 下段の項目数（fillDetailList の行数）/ Detail rows (as many as fillDetailList adds) */
    var DETAIL_VISIBLE_ROWS = DETAIL_ROW_COUNT - 1; /* 下段の高さは1行ぶん詰める / The lower list is one row shorter than its contents */
    var FONT_LIST_SIZE = [LIST_WIDTH, LIST_ROW_HEIGHT * FONT_LIST_ROW_COUNT + LIST_FRAME_PADDING];
    var DETAIL_LIST_SIZE = [LIST_WIDTH, LIST_ROW_HEIGHT * DETAIL_VISIBLE_ROWS + LIST_FRAME_PADDING];
    var DETAIL_COLUMN_WIDTHS = [200, 150];          /* 下段の列幅（項目名／値）。「プロポーショナルメトリクス：」が入る幅 / Bottom columns (label / value), wide enough for the longest label */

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

    /* ラベル定義 / Label definitions */
    var LABELS = {
        dialog: {
            title: { ja: "文字設定の定番", en: "Type Presets" }
        },
        panel: {
            applySettings: { ja: "適用する設定", en: "Settings to Apply" },
            clear: { ja: "クリア", en: "Clear" }
        },
        applyGroup: {
            font: { ja: "フォント", en: "Font" },
            size: { ja: "フォントサイズ", en: "Font Size" },
            leading: { ja: "行送り", en: "Leading" },
            spacing: { ja: "カーニング・ツメ・トラッキング", en: "Kerning, Tsume & Tracking" },
            japanese: { ja: "揃え・禁則・文字組み", en: "Alignment, Kinsoku & Mojikumi" },
            paragraphSpace: { ja: "段落前後のアキ", en: "Paragraph Spacing" }
        },
        clearGroup: {
            scale: { ja: "水平比率・垂直比率", en: "Horizontal & Vertical Scale" },
            aki: { ja: "文字前後のアキ", en: "Aki Before & After" },
            baselineShift: { ja: "ベースラインシフト", en: "Baseline Shift" }
        },
        field: {
            size: { ja: "フォントサイズ", en: "Font Size" },
            leading: { ja: "行送り", en: "Leading" },
            leadingPercent: { ja: "行送り（%）", en: "Leading (%)" },
            leadingType: { ja: "行送りの基準位置", en: "Leading Basis" },
            spaceBefore: { ja: "段落前のアキ", en: "Space Before" },
            spaceAfter: { ja: "段落後のアキ", en: "Space After" },
            kern: { ja: "自動カーニング", en: "Auto Kerning" },
            tsume: { ja: "文字ツメ", en: "Tsume" },
            propMetrics: { ja: "プロポーショナルメトリクス", en: "Proportional Metrics" },
            tracking: { ja: "トラッキング", en: "Tracking" },
            align: { ja: "文字揃え", en: "Character Alignment" },
            justify: { ja: "行揃え", en: "Justification" },
            kinsoku: { ja: "禁則", en: "Kinsoku" },
            mojikumi: { ja: "文字組みアキ量設定", en: "Mojikumi" }
        },
        leadingType: {
            top: { ja: "仮想ボディの上", en: "Top-to-top (virtual body)" },
            baseline: { ja: "欧文ベースライン", en: "Baseline-to-baseline" }
        },
        align: {
            roman: { ja: "欧文ベースライン", en: "Roman Baseline" },
            top: { ja: "仮想ボディの上/右", en: "Embox Top/Right" },
            center: { ja: "中央", en: "Embox Centre" },
            bottom: { ja: "仮想ボディの下/左", en: "Embox Bottom/Left" },
            icftop: { ja: "平均字面の上/右", en: "ICF Box Top/Right" },
            icfbottom: { ja: "平均字面の下/左", en: "ICF Box Bottom/Left" }
        },
        justify: {
            left: { ja: "左揃え", en: "Left" },
            center: { ja: "中央揃え", en: "Center" },
            right: { ja: "右揃え", en: "Right" },
            justifyLeft: { ja: "均等配置（最終行左）", en: "Justify (last left)" },
            justifyCenter: { ja: "均等配置（最終行中央）", en: "Justify (last center)" },
            justifyRight: { ja: "均等配置（最終行右）", en: "Justify (last right)" },
            justifyAll: { ja: "両端揃え", en: "Justify all" }
        },
        kinsoku: {
            none: { ja: "なし", en: "None" },
            hard: { ja: "強い禁則", en: "Strict" },
            soft: { ja: "弱い禁則", en: "Loose" },
            softV2: { ja: "弱い禁則 v2", en: "Loose v2" }
        },
        /* 設定の名前は日本語組版の機能なので、英語UIでも日本語名のまま出す（「なし」だけは一般語）
           The set names are Japanese typesetting features, so they stay in Japanese even in English */
        mojikumi: {
            none: { ja: "なし", en: "None" },
            lineEndFullHalf: { ja: "行末約物全角/半角", en: "行末約物全角/半角" },
            punctHalf: { ja: "約物半角", en: "約物半角" },
            lineEndHalf: { ja: "行末約物半角", en: "行末約物半角" },
            lineEndFull: { ja: "行末約物全角", en: "行末約物全角" },
            punctFull: { ja: "約物全角", en: "約物全角" },
            tight: { ja: "ツメ組み", en: "ツメ組み" },
            solid: { ja: "ベタ組み", en: "ベタ組み" }
        },
        autoKern: {
            mono: { ja: "和文等幅", en: "Metrics - Roman Only" },
            zero: { ja: "0", en: "0" },
            metrics: { ja: "メトリクス", en: "Metrics" },
            optical: { ja: "オプティカル", en: "Optical" }
        },
        button: {
            addPreset: { ja: "追加", en: "Add" },
            overwritePreset: { ja: "上書き", en: "Overwrite" },
            deletePreset: { ja: "削除", en: "Delete" }
        },
        tip: {
            presets: { ja: "登録した定番フォント。選ぶと、選択中のテキストへ設定一式をまとめて適用します。", en: "Saved font presets. Click one to apply the whole set to the selected text." },
            detail: { ja: "一覧で選択中の定番の内訳。［適用する設定］で外したグループはディム表示になります。", en: "What the preset selected in the list holds. Rows left out by \"Settings to Apply\" are dimmed." },
            applyPanel: { ja: "チェックした項目だけを適用します。option（alt）＋クリックで、その項目だけオンと、すべてオンを切り替えます。", en: "Only the ticked items are applied. Option (Alt)-click a box to switch between just that one and all of them." },
            applyFont: { ja: "定番のフォントを適用します。", en: "Apply the preset's font." },
            applySize: { ja: "定番のフォントサイズを適用します。", en: "Apply the preset's font size." },
            applyLeading: { ja: "定番の行送り（自動行送り量）と行送りの基準位置を適用します。", en: "Apply the preset's leading (auto-leading amount) and leading basis." },
            applySpacing: { ja: "定番の自動カーニング・文字ツメ・トラッキングを適用します。", en: "Apply the preset's auto-kerning, Tsume and tracking." },
            applyJapanese: { ja: "定番の文字揃え・行揃え・禁則・文字組みアキ量設定を適用します。", en: "Apply the preset's character alignment, justification, kinsoku and mojikumi." },
            applyParagraphSpace: { ja: "定番の段落前のアキ・段落後のアキを適用します。", en: "Apply the preset's space before and after paragraphs." },
            clearPanel: { ja: "チェックした項目を、定番の適用と同時に標準の状態へ戻します。option（alt）＋クリックで、その項目だけオンと、すべてオンを切り替えます。", en: "The ticked items are reset to their defaults as the preset is applied. Option (Alt)-click a box to switch between just that one and all of them." },
            clearScale: { ja: "水平比率・垂直比率を 100% に戻します。", en: "Reset the horizontal and vertical scale to 100%." },
            clearAki: { ja: "文字前のアキ・文字後のアキを「自動」に戻します。", en: "Reset the aki before and after each character to Auto." },
            clearBaselineShift: { ja: "ベースラインシフトを 0 に戻します。", en: "Reset the baseline shift to 0." },
            addPreset: { ja: "選択中のテキストの設定を定番として追加します（同じフォントは上書き）。", en: "Add the selected text's settings as a preset (same font overwrites)." },
            overwritePreset: { ja: "一覧で選択中の定番を、選択中のテキストの設定で上書きします。", en: "Overwrite the preset selected in the list with the selected text's settings." },
            deletePreset: { ja: "一覧で選択中の定番を削除します。", en: "Delete the preset selected in the list." }
        },
        alert: {
            readFailed: { ja: "選択中のテキストから設定を読み取れませんでした。", en: "Could not read the settings from the selected text." },
            applyFailed: { ja: "適用に失敗しました。", en: "Apply failed." },
            fontNotInstalled: {
                ja: "フォントが見つからないため、フォント以外の設定だけを適用しました。",
                en: "The font was not found, so only the other settings were applied."
            },
            saveFailed: {
                ja: "定番を保存できませんでした。設定ファイルを読めなかった場合は、登録した定番を守るため保存していません。",
                en: "Could not save the presets. If the preset file could not be read, nothing is saved so your presets are kept."
            }
        }
    };

    /* 禁則 id と表示ラベルの対応（id は paragraphAttributes.kinsoku に渡す値）
       Kinsoku ids paired with their labels (the id is what goes to paragraphAttributes.kinsoku) */
    var KINSOKU_OPTIONS = [
        { id: "None", label: LABELS.kinsoku.none },
        { id: "Hard", label: LABELS.kinsoku.hard },
        { id: "Soft", label: LABELS.kinsoku.soft },
        { id: "Soft_v2", label: LABELS.kinsoku.softV2 }
    ];

    /* 文字組みアキ量設定の対応表
       index は適用に使う doc.mojikumiSet のインデックス（-1＝なし）、
       id は paragraphAttributes.mojikumi が読み取りで返す内部 ID。
       doc.mojikumiSet[i].name は undefined で名前では引けないため、この表が唯一の橋渡しになる。
       「行末約物半角」は読み取ると「約物半角」と同じ ID になり区別できないので id は持たせない。
       カスタムの設定（インデックス 7 以降）は要素の文字列が名前なので、表に載せず名前（mojikumiName）で扱う。
       index applies via doc.mojikumiSet (-1 = None); id is what the paragraph attribute returns.
       mojikumiSet[i].name is undefined, so this table is the only way across; "line-end punct half"
       reads back as "half-width punctuation", so it carries no id. Custom sets (index 7 and up)
       stringify to their names, so they are handled by name (mojikumiName) instead of this table. */
    var MOJIKUMI_OPTIONS = [
        { index: -1, id: "None", label: LABELS.mojikumi.none },
        { index: 0, id: "GyomatsuYakumonoZenkakuOrHankaku", label: LABELS.mojikumi.lineEndFullHalf },
        { index: 1, id: "YakumonoHankaku", label: LABELS.mojikumi.punctHalf },
        { index: 2, id: null, label: LABELS.mojikumi.lineEndHalf },
        { index: 3, id: "GyomatsuYakumonoZenkaku", label: LABELS.mojikumi.lineEndFull },
        { index: 4, id: "YakumonoZenkaku", label: LABELS.mojikumi.punctFull },
        { index: 5, id: "TsumeGumi", label: LABELS.mojikumi.tight },
        { index: 6, id: "BetaGumi", label: LABELS.mojikumi.solid }
    ];

    // =========================================
    // メインエンジンで実行する DOM 処理 / DOM helpers run on the main engine
    //
    // toString() で連結して BridgeTalk 本文に同梱し、メインエンジンで eval される。
    // 注意: ここの関数には JSDoc を付けない（toString() の結果が壊れる）。
    // Shipped via toString(); never attach JSDoc — it corrupts the output.
    // =========================================

    /* グループは中を再帰 / Descend into groups */
    function collectTextRangesFromItem(item, selectedRanges) {
        if (!item) return;
        if (item.typename === "TextFrame") {
            selectedRanges.push(item.textRange);
        } else if (item.typename === "TextRange") {
            selectedRanges.push(item);
        } else if (item.typename === "GroupItem" && item.pageItems) {
            for (var i = 0; i < item.pageItems.length; i++) {
                collectTextRangesFromItem(item.pageItems[i], selectedRanges);
            }
        }
    }

    /* 選択中のテキスト範囲を集める / Collect the selected text ranges */
    function getSelectedTextRanges() {
        var currentSelection = app.activeDocument.selection;
        var selectedRanges = [];
        if (!currentSelection) return selectedRanges;
        /* テキスト編集モードでは selection が配列でなく TextRange / In text-edit mode the selection is a TextRange, not an array */
        if (currentSelection.typename === "TextRange") {
            selectedRanges.push(currentSelection);
            return selectedRanges;
        }
        for (var i = 0; i < currentSelection.length; i++) {
            collectTextRangesFromItem(currentSelection[i], selectedRanges);
        }
        return selectedRanges;
    }

    /* 和文等幅＝欧文のみメトリクス / Japanese equal width = metrics for Roman only */
    function resolveAutoKernType(methodId) {
        if (methodId === "mono") return AutoKernType.METRICSROMANONLY;
        if (methodId === "metrics") return AutoKernType.AUTO;
        if (methodId === "optical") return AutoKernType.OPTICAL;
        return AutoKernType.NOAUTOKERN;
    }

    /* AutoKernType を方式 ID へ / AutoKernType to a method id */
    function kernMethodToId(value) {
        var valueText = String(value);
        if (valueText === String(AutoKernType.AUTO)) return "metrics";
        if (valueText === String(AutoKernType.OPTICAL)) return "optical";
        if (valueText === String(AutoKernType.METRICSROMANONLY)) return "mono";
        if (valueText === String(AutoKernType.NOAUTOKERN)) return "zero";
        return "";
    }

    /* 文字揃え ID を StyleRunAlignmentType へ / Resolve a character-alignment id to StyleRunAlignmentType */
    function resolveAlignment(alignId) {
        if (alignId === "top") return StyleRunAlignmentType.top;
        if (alignId === "center") return StyleRunAlignmentType.center;
        if (alignId === "bottom") return StyleRunAlignmentType.bottom;
        if (alignId === "icftop") return StyleRunAlignmentType.icfTop;
        if (alignId === "icfbottom") return StyleRunAlignmentType.icfBottom;
        return StyleRunAlignmentType.ROMANBASELINE;
    }

    /* StyleRunAlignmentType を ID 文字列へ / StyleRunAlignmentType to an id string */
    function alignmentToId(value) {
        var valueText = String(value);
        if (valueText === String(StyleRunAlignmentType.top)) return "top";
        if (valueText === String(StyleRunAlignmentType.center)) return "center";
        if (valueText === String(StyleRunAlignmentType.bottom)) return "bottom";
        if (valueText === String(StyleRunAlignmentType.icfTop)) return "icftop";
        if (valueText === String(StyleRunAlignmentType.icfBottom)) return "icfbottom";
        if (valueText === String(StyleRunAlignmentType.ROMANBASELINE)) return "roman";
        return "";
    }

    /* 行送りの基準 ID を AutoLeadingType へ / Resolve a leading-basis id to AutoLeadingType */
    function resolveLeadingType(typeId) {
        if (typeId === "baseline") return AutoLeadingType.BOTTOMTOBOTTOM;
        return AutoLeadingType.TOPTOTOP;
    }

    /* AutoLeadingType を ID 文字列へ / AutoLeadingType to an id string */
    function leadingTypeToId(value) {
        return (String(value) === String(AutoLeadingType.BOTTOMTOBOTTOM)) ? "baseline" : "top";
    }

    /* 行揃え ID を Justification へ / Resolve a justification id to Justification */
    function resolveJustification(justifyId) {
        if (justifyId === "center") return Justification.CENTER;
        if (justifyId === "right") return Justification.RIGHT;
        if (justifyId === "justifyLeft") return Justification.FULLJUSTIFYLASTLINELEFT;
        if (justifyId === "justifyCenter") return Justification.FULLJUSTIFYLASTLINECENTER;
        if (justifyId === "justifyRight") return Justification.FULLJUSTIFYLASTLINERIGHT;
        if (justifyId === "justifyAll") return Justification.FULLJUSTIFY;
        return Justification.LEFT;
    }

    /* Justification を ID 文字列へ / Justification to an id string */
    function justificationToId(value) {
        var valueText = String(value);
        if (valueText === String(Justification.LEFT)) return "left";
        if (valueText === String(Justification.CENTER)) return "center";
        if (valueText === String(Justification.RIGHT)) return "right";
        if (valueText === String(Justification.FULLJUSTIFYLASTLINELEFT)) return "justifyLeft";
        if (valueText === String(Justification.FULLJUSTIFYLASTLINECENTER)) return "justifyCenter";
        if (valueText === String(Justification.FULLJUSTIFYLASTLINERIGHT)) return "justifyRight";
        if (valueText === String(Justification.FULLJUSTIFY)) return "justifyAll";
        return "";
    }

    /* 文字属性は範囲へ直接入れる。適用できない範囲は飛ばす（属性ごとに try を書かないための受け皿）
       Character attributes go straight on the range; ranges that can't take them are skipped */
    function forEachRange(ranges, applyToRange) {
        for (var i = 0; i < ranges.length; i++) {
            try { applyToRange(ranges[i]); } catch (e) { }
        }
    }

    /* 段落属性は選択が触れた段落へ入れる（自動行送り量・行揃え・禁則・文字組みが該当）
       Paragraph attributes go on the paragraphs the selection touches */
    function forEachParagraph(ranges, applyToParagraph) {
        for (var i = 0; i < ranges.length; i++) {
            try {
                var paragraphs = ranges[i].paragraphs;
                for (var p = 0; p < paragraphs.length; p++) {
                    try { applyToParagraph(paragraphs[p]); } catch (eParagraph) { }
                }
            } catch (e) { }
        }
    }

    /* 小数第2位まで（10.5pt のような端数は残す）/ Two decimals, so 10.5 pt survives */
    function roundToHundredths(value) {
        return Math.round(value * 100) / 100;
    }

    /* 未インストールのフォントは何もせず false を返す（getByName は見つからないと例外）
       Skip fonts that are not installed and return false; getByName throws when there is no match */
    function applyFontToRanges(ranges, psName) {
        var font = null;
        try { font = app.textFonts.getByName(psName); } catch (e) { return false; }
        if (!font) return false;
        forEachRange(ranges, function (range) { range.characterAttributes.textFont = font; });
        return true;
    }

    /* フォントサイズ（pt）/ Font size in points */
    function applySizeToRanges(ranges, sizeValue) {
        forEachRange(ranges, function (range) { range.characterAttributes.size = sizeValue; });
    }

    /* 行送りは常に「自動」で入れる。pt は焼き込まず、自動行送り量（％）を段落属性に置いて
       各文字を autoLeading=true にするので、Illustrator 上は常に「自動」表示でサイズに追従する
       Leading always goes in as "Auto": the amount (%) lives on the paragraph and every character
       stays on autoLeading, so Illustrator shows "Auto" and the leading follows the font size */
    function applyLeadingToRanges(ranges, leadingPercent) {
        if (isNaN(leadingPercent) || leadingPercent <= 0) return;
        forEachRange(ranges, function (range) { range.characterAttributes.autoLeading = true; });
        forEachParagraph(ranges, function (paragraph) {
            paragraph.characterAttributes.autoLeading = true;
            paragraph.paragraphAttributes.autoLeadingAmount = leadingPercent;
        });
    }

    /* 行送りの基準（仮想ボディの上／欧文ベースライン）/ Leading basis (virtual body top / Roman baseline) */
    function applyLeadingTypeToRanges(ranges, leadingType) {
        forEachRange(ranges, function (range) { range.leadingType = leadingType; });
    }

    /* 段落前後のアキ（段落属性、pt）/ Space before and after paragraphs (a paragraph attribute, in points) */
    function applyParagraphSpaceToRanges(ranges, spaceBefore, spaceAfter) {
        forEachParagraph(ranges, function (paragraph) {
            if (spaceBefore !== undefined && spaceBefore !== null) paragraph.paragraphAttributes.spaceBefore = spaceBefore;
            if (spaceAfter !== undefined && spaceAfter !== null) paragraph.paragraphAttributes.spaceAfter = spaceAfter;
        });
    }

    /* メトリクスのときだけプロポーショナルメトリクスを ON / Proportional metrics ON only for Metrics */
    function applyKerningToRanges(ranges, kerningMethod) {
        var useProportionalMetrics = (kerningMethod === AutoKernType.AUTO);
        forEachRange(ranges, function (range) {
            range.characterAttributes.kerningMethod = kerningMethod;
            range.characterAttributes.proportionalMetrics = useProportionalMetrics;
        });
    }

    /* 文字ツメ（0〜100 の百分率）/ Tsume as a percentage from 0 to 100 */
    function applyTsumeToRanges(ranges, tsumePercent) {
        forEachRange(ranges, function (range) { range.characterAttributes.Tsume = tsumePercent; });
    }

    /* トラッキング（1/1000em）/ Tracking in 1/1000 em */
    function applyTrackingToRanges(ranges, trackingValue) {
        forEachRange(ranges, function (range) { range.characterAttributes.tracking = trackingValue; });
    }

    /* 文字揃え（縦方向の揃え）/ Character alignment (vertical) */
    function applyAlignmentToRanges(ranges, alignValue) {
        forEachRange(ranges, function (range) { range.characterAttributes.alignment = alignValue; });
    }

    /* 行揃え（段落属性）/ Justification (a paragraph attribute) */
    function applyJustificationToRanges(ranges, justifyValue) {
        forEachParagraph(ranges, function (paragraph) { paragraph.paragraphAttributes.justification = justifyValue; });
    }

    /* 禁則（段落属性）。「なし」は scripting から設定できず例外になるが forEachParagraph が握る
       Kinsoku; "None" can't be set via scripting and throws, which forEachParagraph swallows */
    function applyKinsokuToRanges(ranges, kinsokuId) {
        forEachParagraph(ranges, function (paragraph) { paragraph.paragraphAttributes.kinsoku = kinsokuId; });
    }

    /* 文字組みアキ量設定（段落属性）。-1＝なし、0以上はドキュメントの mojikumiSet のインデックス
       Mojikumi; -1 means "None", 0 and up index the document's mojikumiSet */
    function applyMojikumiToRanges(ranges, mojikumiIndex) {
        var mojikumiValue;
        try {
            mojikumiValue = (mojikumiIndex === -1) ? "なし" : app.activeDocument.mojikumiSet[mojikumiIndex];
        } catch (eSet) {
            return;
        }
        forEachParagraph(ranges, function (paragraph) { paragraph.paragraphAttributes.mojikumi = mojikumiValue; });
    }

    /* カスタムの文字組みアキ量設定は名前で引く。mojikumiSet の 7 以降はユーザー定義で、要素の文字列がそのまま名前。
       適用先のドキュメントに同名の設定が無ければ何もしない（文字組みはそのまま残る）
       Custom mojikumi sets are looked up by name: entries from index 7 on are user-defined and their
       string is the name itself. If the document has no set by that name, mojikumi is left unchanged */
    function applyCustomMojikumiToRanges(ranges, mojikumiName) {
        var mojikumiSets;
        try {
            mojikumiSets = app.activeDocument.mojikumiSet;
        } catch (eSet) {
            return;
        }
        for (var i = 7; i < mojikumiSets.length; i++) {
            if (String(mojikumiSets[i]) === mojikumiName) {
                applyMojikumiToRanges(ranges, i);
                return;
            }
        }
    }

    /* ［クリア］でチェックされた文字属性を標準値へ戻す。定番には持たせず、適用のたびに初期化する
       文字前後のアキの「自動」は -1（2026-09-17 実測。0 は「アキなし」で別物）。
       左右を1回の取得でまとめて書くと片方が効かないことがあるため、別々に流す
       Reset the character attributes ticked under "Clear"; aki "auto" is -1 (0 means no aki),
       and the left and right values go in separate passes because one can otherwise be dropped */
    function clearRangeAttributes(ranges, clearOptions) {
        if (!clearOptions) return;
        if (clearOptions.scale) {
            forEachRange(ranges, function (range) {
                range.characterAttributes.horizontalScale = 100;
                range.characterAttributes.verticalScale = 100;
            });
        }
        if (clearOptions.aki) {
            forEachRange(ranges, function (range) { range.characterAttributes.akiLeft = -1; });
            forEachRange(ranges, function (range) { range.characterAttributes.akiRight = -1; });
        }
        if (clearOptions.baselineShift) {
            forEachRange(ranges, function (range) { range.characterAttributes.baselineShift = 0; });
        }
    }

    /* 自動行送りはサイズから算出されるので、サイズ→行送りの順に流す
       持っていないプロパティは飛ばすので、「適用する設定」で絞ったプリセットもそのまま渡せる
       Auto leading follows the size, so apply size first; absent properties are skipped,
       so a preset narrowed by the "properties to apply" panel can be passed as is
       戻り値: 入っていなかったフォントの PostScript 名（すべて入っていれば空文字）
       Returns the PostScript name of a font that is not installed ("" when it is) */
    function applyPresetToRanges(ranges, preset) {
        var missingFont = "";
        if (!ranges.length || !preset) return missingFont;
        if (preset.psName && !applyFontToRanges(ranges, preset.psName)) missingFont = preset.psName;
        if (preset.size !== undefined && preset.size !== null) applySizeToRanges(ranges, preset.size);
        if (preset.leadingType) applyLeadingTypeToRanges(ranges, resolveLeadingType(preset.leadingType));
        if (preset.leadingPercent !== undefined && preset.leadingPercent !== null) applyLeadingToRanges(ranges, preset.leadingPercent);
        applyParagraphSpaceToRanges(ranges, preset.spaceBefore, preset.spaceAfter);
        if (preset.kern) applyKerningToRanges(ranges, resolveAutoKernType(preset.kern));
        if (preset.tsume !== undefined && preset.tsume !== null) applyTsumeToRanges(ranges, preset.tsume);
        if (preset.tracking !== undefined && preset.tracking !== null) applyTrackingToRanges(ranges, preset.tracking);
        if (preset.align) applyAlignmentToRanges(ranges, resolveAlignment(preset.align));
        if (preset.justify) applyJustificationToRanges(ranges, resolveJustification(preset.justify));
        if (preset.kinsoku) applyKinsokuToRanges(ranges, preset.kinsoku);
        if (preset.mojikumiName) {
            applyCustomMojikumiToRanges(ranges, preset.mojikumiName);
        } else if (preset.mojikumi !== undefined && preset.mojikumi !== null) {
            applyMojikumiToRanges(ranges, preset.mojikumi);
        }
        return missingFont;
    }

    /* 行送りは「自動」前提で％として読む。自動なら段落の自動行送り量、固定値なら
       フォントサイズとの比から逆算する。どちらも読めなければ NaN（パレット側で既定に寄せる）
       Leading is read as an auto-leading percentage: the paragraph amount when it is auto,
       otherwise back-calculated against the font size; NaN when neither can be read */
    function readLeadingPercent(range, fontSize) {
        var charAttrs = range.characterAttributes;
        if (charAttrs.autoLeading === true) {
            try {
                var paragraphs = range.paragraphs;
                if (paragraphs.length) {
                    var amount = paragraphs[0].paragraphAttributes.autoLeadingAmount;
                    if (!isNaN(amount) && amount > 0) return roundToHundredths(amount);
                }
            } catch (eParagraph) { }
            return NaN;
        }
        if (!isNaN(charAttrs.leading) && fontSize > 0) return roundToHundredths(charAttrs.leading / fontSize * 100);
        return NaN;
    }

    /* 行送りの基準。読めなければ既定の「仮想ボディの上」/ Leading basis; falls back to top-to-top */
    function readLeadingTypeId(range) {
        try { return leadingTypeToId(range.leadingType); } catch (e) { return "top"; }
    }

    /* 先頭の段落の段落前後のアキ（pt）。読めなければ NaN / Space before and after of the first paragraph; NaN when unreadable */
    function readParagraphSpace(range) {
        try {
            var paragraphs = range.paragraphs;
            if (!paragraphs.length) return { before: NaN, after: NaN };
            var paragraphAttrs = paragraphs[0].paragraphAttributes;
            return { before: roundToHundredths(paragraphAttrs.spaceBefore), after: roundToHundredths(paragraphAttrs.spaceAfter) };
        } catch (e) {
            return { before: NaN, after: NaN };
        }
    }

    /* 行揃えを id 文字列へ / Justification to an id string */
    function readJustifyId(range) {
        try {
            var paragraphs = range.paragraphs;
            if (!paragraphs.length) return "";
            return justificationToId(paragraphs[0].paragraphAttributes.justification);
        } catch (e) {
            return "";
        }
    }

    /* 禁則を id 文字列へ。禁則「なし」の段落は getter が例外（Error 9563）を投げるので "None"
       Kinsoku to an id string; a no-kinsoku paragraph throws on read (Error 9563), so "None" */
    function readKinsokuId(range) {
        try {
            var paragraphs = range.paragraphs;
            if (!paragraphs.length) return "None";
            var kinsokuValue = paragraphs[0].paragraphAttributes.kinsoku;
            if (kinsokuValue === undefined || kinsokuValue === null || kinsokuValue === "") return "None";
            return String(kinsokuValue);
        } catch (e) {
            return "None";
        }
    }

    /* 文字組みアキ量設定を内部 ID へ。getter は "TsumeGumi" のような ID 文字列を返し、
       「なし」の段落は例外（the requested attribute is undefined）になるので "None" を返す。
       カスタムの設定は名前が返るので、mojikumiSet の 7 以降と一致したら "Custom:" を前に付けて区別する
       （0〜6 は要素の文字列が内部 ID なので、組み込みの ID はそちらに先に当たる）
       Mojikumi to its internal id; the getter returns a string like "TsumeGumi", and a paragraph set
       to None throws, which we report as "None". A custom set reads back as its name, so a match at
       index 7 or later is prefixed with "Custom:" (built-in ids match indexes 0-6 first) */
    function readMojikumiId(range) {
        var mojikumiText;
        try {
            var paragraphs = range.paragraphs;
            if (!paragraphs.length) return "None";
            var mojikumiAttr = paragraphs[0].paragraphAttributes.mojikumi;
            if (mojikumiAttr === undefined || mojikumiAttr === null || mojikumiAttr === "") return "None";
            mojikumiText = String(mojikumiAttr);
        } catch (e) {
            return "None";
        }
        try {
            var mojikumiSets = app.activeDocument.mojikumiSet;
            for (var i = 0; i < mojikumiSets.length; i++) {
                if (String(mojikumiSets[i]) !== mojikumiText) continue;
                if (i >= 7) return "Custom:" + mojikumiText;
                return mojikumiText;
            }
        } catch (eSet) { }
        return mojikumiText;
    }

    /* 先頭の範囲を代表値として現在の設定を読む / The first range represents the current settings */
    function readPresetFromRanges(ranges) {
        if (!ranges.length) return null;
        try {
            var charAttrs = ranges[0].characterAttributes;
            var currentFont = charAttrs.textFont;
            if (!currentFont || !currentFont.name) return null;
            var fontSize = roundToHundredths(charAttrs.size);
            var paragraphSpace = readParagraphSpace(ranges[0]);
            return {
                psName: currentFont.name,
                size: fontSize,
                leadingPercent: readLeadingPercent(ranges[0], fontSize),
                leadingType: readLeadingTypeId(ranges[0]),
                kern: kernMethodToId(charAttrs.kerningMethod),
                tsume: Math.round(charAttrs.Tsume),
                tracking: Math.round(charAttrs.tracking),
                align: alignmentToId(charAttrs.alignment),
                justify: readJustifyId(ranges[0]),
                kinsoku: readKinsokuId(ranges[0]),
                mojikumiId: readMojikumiId(ranges[0]),
                spaceBefore: paragraphSpace.before,
                spaceAfter: paragraphSpace.after
            };
        } catch (e) {
            return null;
        }
    }

    /* 戻り値は "OK:<payload>" / "ERR:<msg>"。readPreset の payload はタブ区切りを URL エンコードしたもの
       Returns "OK:<payload>" / "ERR:<msg>"; readPreset's payload is URL-encoded tab-separated fields */
    function dispatch(actionId, params) {
        var TAB = String.fromCharCode(9), LF = String.fromCharCode(10);

        /* フォント名の解決だけはドキュメント不要 / Resolving font names is the one action that needs no document */
        if (actionId === "resolveFontNames") {
            var names = params.psList ? params.psList.split(LF) : [];
            var resolved = [];
            for (var nameIndex = 0; nameIndex < names.length; nameIndex++) {
                var displayName = names[nameIndex];
                try {
                    var resolvedFont = app.textFonts.getByName(names[nameIndex]);
                    if (resolvedFont) displayName = resolvedFont.family + (resolvedFont.style ? " " + resolvedFont.style : "");
                } catch (eResolve) { }
                resolved.push(names[nameIndex] + TAB + displayName);
            }
            return "OK:" + encodeURIComponent(resolved.join(LF));
        }

        /* ドキュメントが無いのは異常ではないので「選択ゼロ」として返す / No document is a normal state, reported as zero selection */
        if (app.documents.length === 0) return "OK:0";

        var ranges = getSelectedTextRanges();

        if (actionId === "getState") return "OK:" + ranges.length;

        if (actionId === "readPreset") {
            var currentPreset = readPresetFromRanges(ranges);
            if (!currentPreset) return "OK:";
            var leadingField = isNaN(currentPreset.leadingPercent) ? "" : String(currentPreset.leadingPercent);
            return "OK:" + encodeURIComponent([
                currentPreset.psName,
                currentPreset.size,
                leadingField,
                currentPreset.leadingType,
                currentPreset.kern,
                currentPreset.tsume,
                currentPreset.tracking,
                currentPreset.align,
                currentPreset.justify,
                currentPreset.kinsoku,
                currentPreset.mojikumiId,
                isNaN(currentPreset.spaceBefore) ? "" : String(currentPreset.spaceBefore),
                isNaN(currentPreset.spaceAfter) ? "" : String(currentPreset.spaceAfter)
            ].join(TAB));
        }

        if (actionId === "applyPreset") {
            clearRangeAttributes(ranges, params.clear);
            var missingFont = applyPresetToRanges(ranges, params.preset);
            app.redraw();
            /* A font that is not installed is reported after a tab: "count<TAB>encoded PostScript name" */
            return "OK:" + ranges.length + (missingFont ? TAB + encodeURIComponent(missingFont) : "");
        }

        return "OK:0";
    }

    // =========================================
    // メインエンジン委譲 / Main-engine delegation (BridgeTalk)
    // =========================================

    var WORKER_FUNCS = [
        collectTextRangesFromItem, getSelectedTextRanges, resolveAutoKernType, kernMethodToId,
        resolveAlignment, alignmentToId, resolveLeadingType, leadingTypeToId, resolveJustification, justificationToId,
        forEachRange, forEachParagraph, roundToHundredths,
        applyFontToRanges, applySizeToRanges, applyLeadingToRanges, applyLeadingTypeToRanges, applyParagraphSpaceToRanges,
        applyKerningToRanges,
        applyTsumeToRanges, applyTrackingToRanges, applyAlignmentToRanges, applyJustificationToRanges,
        applyKinsokuToRanges, applyMojikumiToRanges, applyCustomMojikumiToRanges, clearRangeAttributes, applyPresetToRanges,
        readLeadingPercent, readLeadingTypeId, readParagraphSpace, readJustifyId, readKinsokuId, readMojikumiId, readPresetFromRanges,
        dispatch
    ];
    var WORKER_LIB_SRC = "";
    for (var workerFuncIndex = 0; workerFuncIndex < WORKER_FUNCS.length; workerFuncIndex++) {
        WORKER_LIB_SRC += WORKER_FUNCS[workerFuncIndex].toString() + "\n";
    }

    /**
     * 委譲する引数をソース文字列へ変換する
     * @param {Object} params - 委譲したい引数（preset / clear / psList）
     * @returns {string} オブジェクトリテラルのソース
     */
    function paramsToSource(params) {
        if (!params) return "{}";
        var parts = [];
        if (params.preset) parts.push("preset:" + presetToJsonText(params.preset));
        if (params.clear) parts.push("clear:" + clearOptionsToSource(params.clear));
        if (params.psList !== undefined) parts.push("psList:" + jsonQuote(params.psList));
        return "{" + parts.join(",") + "}";
    }

    /**
     * ［クリア］のチェック状態をソース文字列へ変換する
     * @param {Object} clearOptions - 項目名をキーにした真偽値
     * @returns {string} オブジェクトリテラルのソース
     */
    function clearOptionsToSource(clearOptions) {
        var parts = [];
        for (var i = 0; i < CLEAR_OPTION_DEFINITIONS.length; i++) {
            var key = CLEAR_OPTION_DEFINITIONS[i].key;
            parts.push(key + ":" + (clearOptions[key] ? "true" : "false"));
        }
        return "{" + parts.join(",") + "}";
    }

    /**
     * メインエンジンへ処理を委譲する（非同期）
     * BridgeTalk は本文のバックスラッシュをエスケープするため、コード全体を
     * encodeURIComponent で包んで送り、ターゲットで復元する
     * @param {string} actionId - dispatch に渡すアクション名
     * @param {Object} params - dispatch に渡す引数
     * @param {Function} onDone - 成功時に payload を受け取るコールバック
     * @returns {void}
     */
    function runWorker(actionId, params, onDone) {
        var code = WORKER_LIB_SRC + '\nvar __r=dispatch("' + actionId + '",' + paramsToSource(params) + ");__r;";

        var bridge = new BridgeTalk();
        bridge.target = BridgeTalk.appSpecifier;
        bridge.body = "eval(decodeURIComponent(\"" + encodeURIComponent(code) + "\"));";
        bridge.onResult = function (response) {
            var payload = response.body || "";
            var colonIndex = payload.indexOf(":");
            if (payload.substring(0, colonIndex) === "OK") {
                if (onDone) onDone(payload.substring(colonIndex + 1));
                return;
            }
            /* 失敗は握りつぶさず可視化。1行目を文、2行目に内訳 / Surface failures: a sentence, then the details */
            alert(getLabel(LABELS.alert.applyFailed) + "\n[" + actionId + "] " + payload);
        };
        bridge.onError = function (response) {
            alert(getLabel(LABELS.alert.applyFailed) + "\n[" + actionId + "] " + (response && response.body ? response.body : "BridgeTalk error"));
        };
        bridge.send();
    }

    /**
     * 文字組みアキ量設定の内部 ID を doc.mojikumiSet のインデックスへ変換する
     * @param {string} mojikumiId - 段落属性が返す内部 ID（"None" は「なし」）
     * @returns {number} mojikumiSet のインデックス（-1＝なし）。対応が無ければ NaN
     */
    function mojikumiIndexOfId(mojikumiId) {
        for (var i = 0; i < MOJIKUMI_OPTIONS.length; i++) {
            if (MOJIKUMI_OPTIONS[i].id === mojikumiId) return MOJIKUMI_OPTIONS[i].index;
        }
        return NaN;
    }

    /**
     * readMojikumiId が返した値からカスタムの文字組みアキ量設定の名前を取り出す
     * @param {string} mojikumiId - "Custom:" で始まればカスタムの設定
     * @returns {string} カスタムの設定の名前。組み込み・なしは空文字
     */
    function customMojikumiNameOfId(mojikumiId) {
        var prefix = "Custom:";
        if (!mojikumiId || mojikumiId.indexOf(prefix) !== 0) return "";
        return mojikumiId.substring(prefix.length);
    }

    /**
     * readPreset の payload をプリセットへ復元する
     * @param {string} payload - dispatch が返したタブ区切りの payload
     * @returns {Object|null} プリセット。読み取れていない場合は null
     */
    function parsePresetPayload(payload) {
        if (!payload) return null;
        var fields = decodeURIComponent(payload).split(String.fromCharCode(9));
        if (fields.length < 13 || fields[0] === "") return null;
        var leadingPercent = parseFloat(fields[2]);
        var restored = {
            psName: fields[0],
            size: parseFloat(fields[1]),
            /* 読み取れなければ既定の自動行送り量に寄せる / Fall back to the default auto-leading amount */
            leadingPercent: isNaN(leadingPercent) ? DEFAULT_AUTO_LEADING_PERCENT : leadingPercent,
            leadingType: fields[3] || "top",
            kern: fields[4],
            tsume: parseInt(fields[5], 10),
            tracking: parseInt(fields[6], 10),
            align: fields[7],
            justify: fields[8],
            kinsoku: fields[9] || "None"
        };
        /* 文字組みは内部 ID で返るので、適用に使うインデックスへ直す。カスタムの設定は
           ドキュメントごとに番号が変わるので、インデックスではなく名前で持たせる
           Mojikumi comes back as an internal id; map it to the index used to apply it.
           Custom sets are numbered per document, so they are kept by name instead */
        var customName = customMojikumiNameOfId(fields[10]);
        if (customName) {
            restored.mojikumiName = customName;
        } else {
            var mojikumiIndex = mojikumiIndexOfId(fields[10]);
            if (!isNaN(mojikumiIndex)) restored.mojikumi = mojikumiIndex;
        }
        /* 段落前後のアキは読めなかったほうだけ持たせない / Leave out whichever paragraph space could not be read */
        var spaceBefore = parseFloat(fields[11]), spaceAfter = parseFloat(fields[12]);
        if (!isNaN(spaceBefore)) restored.spaceBefore = spaceBefore;
        if (!isNaN(spaceAfter)) restored.spaceAfter = spaceAfter;
        return restored;
    }

    // =========================================
    // プリセットの保存・読み込み（JSON）/ Preset persistence (JSON)
    // ExtendScript には JSON が無いため、保存は手動シリアライズ、
    // 読み込みは自前ファイルなので eval で復元する（ES3 安全）。
    // ExtendScript has no JSON, so we serialize by hand and restore our own
    // file via eval (ES3-safe).
    // =========================================

    /**
     * プリセットの保存先ファイルを返す
     * @returns {File} プリセット保存用の JSON ファイル
     */
    function getPresetFile() {
        return File(Folder.userData.fsName + "/" + PRESET_FILE_NAME);
    }

    /**
     * 文字列を JSON の文字列リテラルへ変換する
     * @param {string} str - 変換したい文字列
     * @returns {string} 引用符とエスケープを施した文字列
     */
    function jsonQuote(str) {
        var escaped = String(str);
        escaped = escaped.replace(/\\/g, "\\\\").replace(/"/g, '\\"');
        escaped = escaped.replace(/\r/g, "\\r").replace(/\n/g, "\\n").replace(/\t/g, "\\t");
        return '"' + escaped + '"';
    }

    /**
     * 文字列のフィールドを JSON へ追加する（未設定・空文字は書かない）
     * @param {Array<string>} fields - 追加先のフィールド配列
     * @param {string} key - JSON のキー
     * @param {string} value - 書き出したい値
     * @returns {void}
     */
    function pushStringField(fields, key, value) {
        if (value === undefined || value === null || value === "") return;
        fields.push(jsonQuote(key) + ":" + jsonQuote(value));
    }

    /**
     * 数値のフィールドを JSON へ追加する（未設定・NaN は書かない）
     * @param {Array<string>} fields - 追加先のフィールド配列
     * @param {string} key - JSON のキー
     * @param {number} value - 書き出したい値
     * @returns {void}
     */
    function pushNumberField(fields, key, value) {
        if (value === undefined || value === null || isNaN(value)) return;
        fields.push(jsonQuote(key) + ":" + String(parseFloat(value)));
    }

    /**
     * プリセット1件を JSON テキスト（1行）へ変換する
     * 持っていないプロパティは書かない（「適用する設定」で絞ったプリセットもそのまま通せる）
     * @param {Object} preset - 変換したいプリセット
     * @returns {string} JSON テキスト
     */
    function presetToJsonText(preset) {
        var fields = [];
        pushStringField(fields, "psName", preset.psName);
        pushNumberField(fields, "size", preset.size);
        pushNumberField(fields, "leadingPercent", preset.leadingPercent);
        pushStringField(fields, "leadingType", preset.leadingType);
        pushNumberField(fields, "spaceBefore", preset.spaceBefore);
        pushNumberField(fields, "spaceAfter", preset.spaceAfter);
        pushStringField(fields, "kern", preset.kern);
        pushNumberField(fields, "tsume", preset.tsume);
        pushNumberField(fields, "tracking", preset.tracking);
        pushStringField(fields, "align", preset.align);
        pushStringField(fields, "justify", preset.justify);
        pushStringField(fields, "kinsoku", preset.kinsoku);
        /* カスタムの設定は名前、組み込みはインデックスで保存 / Custom sets are saved by name, built-ins by index */
        if (preset.mojikumiName) {
            pushStringField(fields, "mojikumiName", preset.mojikumiName);
        } else {
            pushNumberField(fields, "mojikumi", preset.mojikumi);
        }
        return "{" + fields.join(", ") + "}";
    }

    /**
     * プリセット配列を JSON テキストへ変換する
     * @param {Array<Object>} presets - 変換したいプリセット配列
     * @returns {string} JSON テキスト
     */
    function presetsToJsonText(presets) {
        var jsonLines = [];
        for (var i = 0; i < presets.length; i++) {
            jsonLines.push("  " + presetToJsonText(presets[i]));
        }
        return "[\n" + jsonLines.join(",\n") + "\n]\n";
    }

    /**
     * プリセットを保存先ファイルへ保存する
     * @param {Array<Object>} presets - 保存するプリセット配列
     * @returns {boolean} 保存できたら true
     */
    function savePresets(presets) {
        if (isPresetSaveBlocked) return false;
        var file = getPresetFile();
        try {
            file.encoding = "UTF-8";
            if (!file.open("w")) return false;
            file.write(presetsToJsonText(presets));
            file.close();
            return true;
        } catch (e) {
            try { file.close(); } catch (eClose) { }
            return false;
        }
    }

    /**
     * 既定プリセットの複製を返す（元の配列を書き換えないように）
     * @returns {Array<Object>} 既定プリセットの複製
     */
    function defaultPresets() {
        return DEFAULT_PRESETS.slice(0);
    }

    /**
     * パース結果がプリセット配列として妥当かを判定する
     * 各要素が psName（空でない文字列）を持つ配列であることを要求する
     * すべて削除した結果の空配列は妥当として扱う（破損ではない）
     * @param {Object} parsed - eval で復元した値
     * @returns {boolean} プリセット配列として使えるなら true
     */
    function isValidPresetArray(parsed) {
        if (!parsed || typeof parsed.length !== "number") return false;
        for (var i = 0; i < parsed.length; i++) {
            var entry = parsed[i];
            if (!entry || typeof entry.psName !== "string" || entry.psName === "") return false;
        }
        return true;
    }

    /* 設定ファイルを読めず退避もできなかったとき true。保存すると登録した定番が既定値で消えるので、保存しない
       true when the preset file could not be read or backed up; saving would replace the user's presets with the defaults */
    var isPresetSaveBlocked = false;

    /**
     * 読めない・壊れた設定ファイルを .bak に退避する（前の .bak は残し、日時を付けた名前にする）
     * @param {File} file - 退避したいファイル
     * @returns {boolean} 退避できたら true
     */
    function backupCorruptPresetFile(file) {
        try {
            var backup = new File(file.fsName + ".bak");
            if (backup.exists) {
                var now = new Date();
                var stamp = String(now.getFullYear()) + ("0" + (now.getMonth() + 1)).slice(-2) + ("0" + now.getDate()).slice(-2)
                    + "-" + ("0" + now.getHours()).slice(-2) + ("0" + now.getMinutes()).slice(-2) + ("0" + now.getSeconds()).slice(-2);
                backup = new File(file.fsName + "-" + stamp + ".bak");
            }
            return file.copy(backup.fsName) === true;
        } catch (e) {
            return false;
        }
    }

    /**
     * 読めなかった設定ファイルを退避する。退避できなければ、このセッションでは保存しない
     * @param {File} file - 読めなかったファイル
     * @returns {void}
     */
    function protectUnreadablePresetFile(file) {
        if (!backupCorruptPresetFile(file)) isPresetSaveBlocked = true;
    }

    /**
     * 旧形式（leading / autoLeading）の保存ファイルを行送り％へ寄せる
     * 行送りは常に「自動」で扱うため、pt 値はフォントサイズとの比から % に直す
     * @param {Array<Object>} presets - 読み込んだプリセット配列
     * @returns {Array<Object>} 行送り％を持たせたプリセット配列
     */
    function migrateLeadingPercent(presets) {
        for (var i = 0; i < presets.length; i++) {
            var preset = presets[i];
            if (preset.leadingPercent !== undefined && preset.leadingPercent !== null) continue;
            if (preset.autoLeading !== true && preset.leading > 0 && preset.size > 0) {
                preset.leadingPercent = roundToHundredths(preset.leading / preset.size * 100);
            } else {
                preset.leadingPercent = DEFAULT_AUTO_LEADING_PERCENT;
            }
        }
        return presets;
    }

    /**
     * プリセットをファイルから読み込む（無ければ既定値）
     * 復旧方針: (1) 読み込み失敗 → .bak へ退避してから既定 / (2) 空ファイル → 既定 /
     * (3) パース失敗・内容不正 → 破損ファイルを .bak へ退避してから既定
     * 退避できなかったときは、このセッションでは保存しない（isPresetSaveBlocked）
     * @returns {Array<Object>} プリセット配列
     */
    function loadPresets() {
        var file = getPresetFile();
        if (!file.exists) return defaultPresets();

        /* 読み込み / Read */
        var fileText = "";
        try {
            file.encoding = "UTF-8";
            if (!file.open("r")) {
                /* 読めないまま既定値を返すと、次の保存で登録した定番が消えるので退避する / back up first; the next save would wipe the presets */
                protectUnreadablePresetFile(file);
                return defaultPresets();
            }
            fileText = file.read();
            file.close();
        } catch (eRead) {
            try { file.close(); } catch (eClose) { }
            protectUnreadablePresetFile(file);
            return defaultPresets();
        }

        /* 空ファイルは既定へ（破損扱いにしない）/ Empty file → defaults (not treated as corrupt) */
        if (!fileText || fileText.replace(/^\s+|\s+$/g, "") === "") return defaultPresets();

        /* パース（自前ファイルなので eval を許容）/ Parse (eval is acceptable for our own file) */
        var parsed = null;
        try {
            parsed = eval("(" + fileText + ")");
        } catch (eParse) {
            parsed = null;
        }

        /* パース失敗・内容不正は破損として .bak 退避のうえ既定へ / Parse failure or invalid shape → back up, then defaults */
        if (!isValidPresetArray(parsed)) {
            protectUnreadablePresetFile(file);
            return defaultPresets();
        }
        return migrateLeadingPercent(parsed);
    }

    // =========================================
    // パレット位置の保存・復元 / Palette position persistence
    // 移動のたびの位置を userData に "x,y" で保存し、次回起動時に同じ位置で開く。
    // The location is stored as "x,y" so the palette reopens where it was left.
    // =========================================

    /**
     * パレット位置の保存先ファイルを返す
     * @returns {File} 位置保存用のテキストファイル
     */
    function getPaletteLocationFile() {
        return File(Folder.userData.fsName + "/" + LOCATION_FILE_NAME);
    }

    /**
     * 指定した位置がいずれかのモニタ内かを判定する（構成変更で画面外に復元しないように）
     * @param {number} x - 復元したい横位置
     * @param {number} y - 復元したい縦位置
     * @returns {boolean} 画面内なら true
     */
    function isLocationOnScreen(x, y) {
        var screens;
        try { screens = $.screens; } catch (e) { return true; }
        if (!screens || !screens.length) return true;
        var margin = 40; /* タイトルバーを掴める余白 / Keep the title bar reachable */
        for (var i = 0; i < screens.length; i++) {
            var screen = screens[i];
            if (x >= screen.left - margin && x <= screen.right - margin &&
                y >= screen.top && y <= screen.bottom - margin) return true;
        }
        return false;
    }

    /**
     * 現在のパレット位置を保存する
     * @param {Window} paletteWindow - 対象のパレット
     * @returns {void}
     */
    function savePaletteLocation(paletteWindow) {
        var file = getPaletteLocationFile();
        file.encoding = "UTF-8";
        if (!file.open("w")) return;
        file.write(Math.round(paletteWindow.location[0]) + "," + Math.round(paletteWindow.location[1]));
        file.close();
    }

    /**
     * 保存しておいたパレット位置を適用する
     * @param {Window} paletteWindow - 対象のパレット
     * @returns {void}
     */
    function applySavedPaletteLocation(paletteWindow) {
        var file = getPaletteLocationFile();
        if (!file.exists) return;
        file.encoding = "UTF-8";
        if (!file.open("r")) return;
        var fields = file.read().split(",");
        file.close();
        var x = parseInt(fields[0], 10), y = parseInt(fields[1], 10);
        if (isNaN(x) || isNaN(y) || !isLocationOnScreen(x, y)) return;
        paletteWindow.location = [x, y];
    }

    // =========================================
    // 一覧の表示 / Populating the list
    // =========================================

    /* psName → 表示名（ファミリー＋スタイル）。メインエンジンで解決した結果をためる
       psName → display name (family + style), cached from the main engine */
    var fontDisplayNames = {};

    /**
     * PostScript 名の表示名を返す（未解決なら PostScript 名のまま）
     * @param {string} psName - フォントの PostScript 名
     * @returns {string} 表示名
     */
    function fontDisplayName(psName) {
        return fontDisplayNames[psName] ? fontDisplayNames[psName] : psName;
    }

    /**
     * ID に対応する表示ラベルを返す
     * @param {Object} labelGroup - ID をキーに持つラベル定義のまとまり
     * @param {string} id - 引きたい ID
     * @returns {string} 表示ラベル。未設定・判定不能は "—"
     */
    function optionLabel(labelGroup, id) {
        var labelSet = id ? labelGroup[id] : null;
        return labelSet ? getLabel(labelSet) : "—";
    }

    /**
     * 禁則 ID を表示ラベルへ変換する
     * @param {string} kinsokuId - "None" / "Hard" / "Soft" / "Soft_v2"
     * @returns {string} 表示ラベル。未設定・判定不能は "—"
     */
    function kinsokuLabel(kinsokuId) {
        for (var i = 0; i < KINSOKU_OPTIONS.length; i++) {
            if (KINSOKU_OPTIONS[i].id === kinsokuId) return getLabel(KINSOKU_OPTIONS[i].label);
        }
        return "—";
    }

    /**
     * 文字組みアキ量設定を表示ラベルへ変換する（カスタムの設定は名前をそのまま出す）
     * @param {number} mojikumiIndex - -1＝なし、0以上は mojikumiSet のインデックス
     * @param {string} [mojikumiName] - カスタムの設定の名前（あればインデックスより優先）
     * @returns {string} 表示ラベル。未設定・判定不能は "—"
     */
    function mojikumiLabel(mojikumiIndex, mojikumiName) {
        if (mojikumiName) return mojikumiName;
        for (var i = 0; i < MOJIKUMI_OPTIONS.length; i++) {
            if (MOJIKUMI_OPTIONS[i].index === mojikumiIndex) return getLabel(MOJIKUMI_OPTIONS[i].label);
        }
        return "—";
    }

    /**
     * 数値をそのまま文字列にする（未設定は空文字）
     * @param {number} value - 変換したい値
     * @returns {string} 表示用の文字列
     */
    function formatNumber(value) {
        return (value !== undefined && value !== null) ? String(value) : "";
    }

    /**
     * フォントサイズの表示文字列を返す（pt 付き）
     * @param {Object} preset - 表示するプリセット
     * @returns {string} 表示用の文字列
     */
    function formatFontSize(preset) {
        if (preset.size === undefined || preset.size === null) return "";
        return String(preset.size) + " pt";
    }

    /**
     * pt 単位の値の表示文字列を返す（未設定は空文字）
     * @param {number} value - 表示したい値（pt）
     * @returns {string} 表示用の文字列
     */
    function formatPoints(value) {
        if (value === undefined || value === null) return "";
        return String(value) + " pt";
    }

    /**
     * 実質の行送りの表示文字列を返す（フォントサイズ×自動行送り量）
     * @param {Object} preset - 表示するプリセット
     * @returns {string} 表示用の文字列
     */
    function formatLeading(preset) {
        if (preset.size === undefined || preset.size === null) return "";
        if (preset.leadingPercent === undefined || preset.leadingPercent === null) return "";
        return String(roundToHundredths(preset.size * preset.leadingPercent / 100)) + " pt";
    }

    /**
     * 自動行送り量の表示文字列を返す（% 付き）
     * @param {Object} preset - 表示するプリセット
     * @returns {string} 表示用の文字列
     */
    function formatLeadingPercent(preset) {
        if (preset.leadingPercent === undefined || preset.leadingPercent === null) return "";
        return String(preset.leadingPercent) + "%";
    }

    /**
     * 上段のフォント一覧へプリセットを流し込む
     * @param {ListBox} fontList - フォント一覧の listbox
     * @param {Array<Object>} presets - 表示するプリセット配列
     * @returns {void}
     */
    function fillFontList(fontList, presets) {
        fontList.removeAll();
        for (var i = 0; i < presets.length; i++) {
            fontList.add("item", fontDisplayName(presets[i].psName));
        }
    }

    /**
     * 詳細一覧へ「項目名／値」の1行を追加する
     * 「適用する設定」で外したグループの行はディム表示にする
     * @param {ListBox} detailList - 詳細一覧の listbox
     * @param {Object} labelSet - 項目名のラベル定義
     * @param {string} value - 表示する値
     * @param {boolean} isApplied - 適用対象なら true。false ならディム表示
     * @returns {void}
     */
    function addDetailRow(detailList, labelSet, value, isApplied) {
        var row = detailList.add("item", labelText(labelSet));
        row.subItems[0].text = value;
        row.enabled = isApplied ? true : false;
    }

    /**
     * 下段の詳細一覧へ、選択中のプリセットの内訳を並べる（左＝項目名／右＝値）
     * 「適用する設定」で外したグループの行はディム表示にする
     * プロポーショナルは自動カーニングに連動する値なので、kern から導いて表示する
     * 行数を変えたら DETAIL_ROW_COUNT も合わせる
     * @param {ListBox} detailList - 詳細一覧の listbox
     * @param {Object} preset - 表示するプリセット（未選択なら null）
     * @param {Object} appliedGroups - 適用する設定のチェック状態（size / leading / paragraphSpace / spacing / japanese）
     * @returns {void}
     */
    function fillDetailList(detailList, preset, appliedGroups) {
        detailList.removeAll();
        if (!preset) return;
        addDetailRow(detailList, LABELS.field.size, formatFontSize(preset), appliedGroups.size);
        addDetailRow(detailList, LABELS.field.leading, formatLeading(preset), appliedGroups.leading);
        addDetailRow(detailList, LABELS.field.leadingPercent, formatLeadingPercent(preset), appliedGroups.leading);
        addDetailRow(detailList, LABELS.field.leadingType, optionLabel(LABELS.leadingType, preset.leadingType), appliedGroups.leading);
        addDetailRow(detailList, LABELS.field.spaceBefore, formatPoints(preset.spaceBefore), appliedGroups.paragraphSpace);
        addDetailRow(detailList, LABELS.field.spaceAfter, formatPoints(preset.spaceAfter), appliedGroups.paragraphSpace);
        addDetailRow(detailList, LABELS.field.kern, optionLabel(LABELS.autoKern, preset.kern), appliedGroups.spacing);
        addDetailRow(detailList, LABELS.field.tsume, formatNumber(preset.tsume), appliedGroups.spacing);
        addDetailRow(detailList, LABELS.field.propMetrics, (preset.kern === "metrics") ? "ON" : "OFF", appliedGroups.spacing);
        addDetailRow(detailList, LABELS.field.tracking, formatNumber(preset.tracking), appliedGroups.spacing);
        addDetailRow(detailList, LABELS.field.align, optionLabel(LABELS.align, preset.align), appliedGroups.japanese);
        addDetailRow(detailList, LABELS.field.justify, optionLabel(LABELS.justify, preset.justify), appliedGroups.japanese);
        addDetailRow(detailList, LABELS.field.kinsoku, kinsokuLabel(preset.kinsoku), appliedGroups.japanese);
        addDetailRow(detailList, LABELS.field.mojikumi, mojikumiLabel(preset.mojikumi, preset.mojikumiName), appliedGroups.japanese);
    }

    // =========================================
    // パレット / Palette
    // =========================================

    /* ［適用する設定］のチェックボックス定義。並び順＝表示順で、row は何行目に置くか（0 始まり）
       The "settings to apply" checkboxes; array order is display order and row is the line to put it on */
    var APPLY_GROUP_DEFINITIONS = [
        { key: "font", row: 0, label: LABELS.applyGroup.font, tip: LABELS.tip.applyFont },
        { key: "size", row: 0, label: LABELS.applyGroup.size, tip: LABELS.tip.applySize },
        { key: "leading", row: 0, label: LABELS.applyGroup.leading, tip: LABELS.tip.applyLeading },
        { key: "spacing", row: 1, label: LABELS.applyGroup.spacing, tip: LABELS.tip.applySpacing },
        { key: "japanese", row: 2, label: LABELS.applyGroup.japanese, tip: LABELS.tip.applyJapanese },
        { key: "paragraphSpace", row: 2, label: LABELS.applyGroup.paragraphSpace, tip: LABELS.tip.applyParagraphSpace }
    ];

    /* ［クリア］のチェックボックス定義。定番には持たせず、適用のたびに標準値へ戻す項目
       The "clear" checkboxes; these are not stored in a preset, they are reset on every apply */
    var CLEAR_OPTION_DEFINITIONS = [
        { key: "scale", row: 0, label: LABELS.clearGroup.scale, tip: LABELS.tip.clearScale },
        { key: "aki", row: 0, label: LABELS.clearGroup.aki, tip: LABELS.tip.clearAki },
        { key: "baselineShift", row: 1, label: LABELS.clearGroup.baselineShift, tip: LABELS.tip.clearBaselineShift }
    ];

    /**
     * チェックボックスを並べたパネルを組み立てる（［適用する設定］と［クリア］で共用）
     * @param {Window} paletteWindow - 追加先のパレット
     * @param {Object} titleLabel - パネル見出しのラベル定義
     * @param {Object} panelTip - パネルのツールチップのラベル定義
     * @param {Array<Object>} definitions - チェックボックス定義（key / row / label / tip）
     * @returns {Object} byGroup（キー別のチェックボックス）と all（並び順の配列）
     */
    function buildCheckboxPanel(paletteWindow, titleLabel, panelTip, definitions) {
        var panel = paletteWindow.add("panel", undefined, getLabel(titleLabel));
        panel.helpTip = getLabel(panelTip);
        setupPanel(panel, 6);

        /* 行は定義の順に必要な数だけ作る / Rows are created in definition order, as many as are asked for */
        var rowGroups = [], byGroup = {}, allChecks = [];
        for (var i = 0; i < definitions.length; i++) {
            var definition = definitions[i];
            if (!rowGroups[definition.row]) {
                rowGroups[definition.row] = panel.add("group");
                setupRow(rowGroups[definition.row], "left");
            }
            var checkbox = rowGroups[definition.row].add("checkbox", undefined, getLabel(definition.label));
            checkbox.helpTip = getLabel(definition.tip);
            checkbox.value = true; /* 既定はすべてオン / Everything is on by default */
            byGroup[definition.key] = checkbox;
            allChecks.push(checkbox);
        }
        return { byGroup: byGroup, all: allChecks };
    }

    /**
     * 上段のフォント一覧と下段の詳細一覧を組み立てる
     * @param {Window} paletteWindow - 追加先のパレット
     * @returns {Object} fontList（上段）と detailList（下段）
     */
    function buildPresetLists(paletteWindow) {
        var fontList = paletteWindow.add("listbox", undefined, [], { multiselect: false });
        fontList.preferredSize = FONT_LIST_SIZE;
        fontList.helpTip = getLabel(LABELS.tip.presets);

        var detailList = paletteWindow.add("listbox", undefined, [], {
            multiselect: false,
            numberOfColumns: 2,
            columnWidths: DETAIL_COLUMN_WIDTHS
        });
        detailList.preferredSize = DETAIL_LIST_SIZE;
        detailList.helpTip = getLabel(LABELS.tip.detail);

        return { fontList: fontList, detailList: detailList };
    }

    /**
     * プリセット操作のボタン行を組み立てる
     * @param {Window} paletteWindow - 追加先のパレット
     * @returns {Object} remove / overwrite / add のボタン
     */
    function buildActionButtons(paletteWindow) {
        var btnRowGroup = paletteWindow.add("group");
        setupRow(btnRowGroup, "right");
        btnRowGroup.margins = [0, BUTTON_ROW_TOP_MARGIN, 0, BUTTON_ROW_BOTTOM_MARGIN];
        var btnRemove = btnRowGroup.add("button", undefined, getLabel(LABELS.button.deletePreset));
        btnRemove.helpTip = getLabel(LABELS.tip.deletePreset);
        var btnOverwrite = btnRowGroup.add("button", undefined, getLabel(LABELS.button.overwritePreset));
        btnOverwrite.helpTip = getLabel(LABELS.tip.overwritePreset);
        var btnAdd = btnRowGroup.add("button", undefined, getLabel(LABELS.button.addPreset));
        btnAdd.helpTip = getLabel(LABELS.tip.addPreset);
        return { remove: btnRemove, overwrite: btnOverwrite, add: btnAdd };
    }

    /**
     * 定番フォントのパレットを組み立てる
     * @returns {Window} 組み立てたパレット
     */
    function createPalette() {
        var presets = loadPresets();

        var palette = new Window("palette", getLabel(LABELS.dialog.title));
        setupWindow(palette);

        /* 追加する順＝上からの並び順 / The order they are added is the order they stack */
        var applyChecks = buildCheckboxPanel(palette, LABELS.panel.applySettings, LABELS.tip.applyPanel, APPLY_GROUP_DEFINITIONS);
        var presetLists = buildPresetLists(palette);
        var fontList = presetLists.fontList;
        var detailList = presetLists.detailList;
        var clearChecks = buildCheckboxPanel(palette, LABELS.panel.clear, LABELS.tip.clearPanel, CLEAR_OPTION_DEFINITIONS);
        var actionButtons = buildActionButtons(palette);
        var btnDelete = actionButtons.remove;
        var btnOverwrite = actionButtons.overwrite;
        var btnAdd = actionButtons.add;

        /* 一覧を組み直す間・選択位置を揃える間は onChange（＝適用）を止める
           Suppress onChange (i.e. apply) while the list is rebuilt or the selection is mirrored */
        var suppressListEvents = false;

        /* 選択中のテキストの有無。onShow / onActivate のたびに取り直す
           Whether text is selected; re-read on every show and activation */
        var hasTextSelection = false;

        /**
         * 委譲の戻り値（テキスト範囲の数）を、現在値を取り込むボタンの可否へ反映する
         * @param {string} payload - dispatch が返したテキスト範囲の数
         * @returns {void}
         */
        function reflectTextSelectionCount(payload) {
            hasTextSelection = (parseInt(payload, 10) > 0);
            btnAdd.enabled = hasTextSelection;
            btnOverwrite.enabled = hasTextSelection;
        }

        /**
         * 適用の戻り値（"範囲の数" か "範囲の数<TAB>入っていなかったフォント名"）を反映し、フォントが無ければ知らせる
         * Reflect the apply result ("count" or "count<TAB>missing font") and report a font that is not installed
         * @param {string} payload - dispatch が返した文字列
         * @returns {void}
         */
        function reflectApplyResult(payload) {
            var resultFields = String(payload).split(String.fromCharCode(9));
            reflectTextSelectionCount(resultFields[0]);
            if (resultFields.length > 1 && resultFields[1] !== "") {
                alert(getLabel(LABELS.alert.fontNotInstalled) + "\n" + fontDisplayName(decodeURIComponent(resultFields[1])));
            }
        }

        /**
         * フォント一覧の選択位置を返す
         * @returns {number} 選択中のインデックス。未選択は -1
         */
        function selectedPresetIndex() {
            var selection = fontList.selection;
            return selection ? selection.index : -1;
        }

        /**
         * パネルのチェック状態を、定義のキー別の真偽値にして返す
         * @param {Object} checkboxPanel - buildCheckboxPanel が返したまとまり
         * @param {Array<Object>} definitions - 対応するチェックボックス定義
         * @returns {Object} キー別の真偽値
         */
        function checkedStates(checkboxPanel, definitions) {
            var states = {};
            for (var i = 0; i < definitions.length; i++) {
                states[definitions[i].key] = checkboxPanel.byGroup[definitions[i].key].value;
            }
            return states;
        }

        /**
         * ［適用する設定］のチェック状態をまとめて返す
         * @returns {Object} グループ名をキーにした真偽値
         */
        function appliedPropertyGroups() {
            return checkedStates(applyChecks, APPLY_GROUP_DEFINITIONS);
        }

        /**
         * ［クリア］のチェック状態をまとめて返す
         * @returns {Object} 項目名をキーにした真偽値
         */
        function clearedAttributes() {
            return checkedStates(clearChecks, CLEAR_OPTION_DEFINITIONS);
        }

        /**
         * フォント一覧の選択位置を決め、下段の詳細一覧をその内訳に差し替える
         * @param {number} index - 選択したいインデックス（範囲外なら選択解除）
         * @returns {void}
         */
        function selectPreset(index) {
            var target = (index >= 0 && index < presets.length) ? index : null;
            suppressListEvents = true;
            fontList.selection = target;
            suppressListEvents = false;
            fillDetailList(detailList, (target === null) ? null : presets[target], appliedPropertyGroups());
        }

        /**
         * クリックした項目だけをオンにする。すでにその状態ならすべてオンへ戻す
         * @param {Array<Checkbox>} checkboxes - 同じパネルのチェックボックス一覧
         * @param {Checkbox} clickedCheck - 基準にするチェックボックス
         * @returns {void}
         */
        function soloCheckbox(checkboxes, clickedCheck) {
            /* onClick はチェックが切り替わったあとに来るので、
               「押した項目以外がすべてオフ」ならソロ状態だったとみなす
               onClick fires after the box has toggled, so "every other one is off" means it was soloed */
            var wasSoloed = true;
            for (var i = 0; i < checkboxes.length; i++) {
                if (checkboxes[i] !== clickedCheck && checkboxes[i].value) { wasSoloed = false; break; }
            }
            for (var j = 0; j < checkboxes.length; j++) {
                checkboxes[j].value = wasSoloed ? true : (checkboxes[j] === clickedCheck);
            }
        }

        /**
         * チェックボックス1つにクリック時の処理を割り当てる
         * option（alt）併用のときだけ、その項目だけオンと、すべてオンを切り替える
         * @param {Array<Checkbox>} checkboxes - 同じパネルのチェックボックス一覧
         * @param {Checkbox} targetCheck - 対象のチェックボックス
         * @param {Function} onChanged - 切り替えたあとに呼ぶ処理（省略可）
         * @returns {void}
         */
        function setupSoloCheckbox(checkboxes, targetCheck, onChanged) {
            targetCheck.onClick = function () {
                if (ScriptUI.environment.keyboardState.altKey) soloCheckbox(checkboxes, targetCheck);
                if (onChanged) onChanged();
            };
        }

        /**
         * 「適用する設定」を変えたら、詳細一覧のディム表示を合わせる
         * @returns {void}
         */
        function refreshDetailDimming() {
            var index = selectedPresetIndex();
            fillDetailList(detailList, (index >= 0) ? presets[index] : null, appliedPropertyGroups());
        }

        /**
         * 未解決のフォント名をメインエンジンで解決し、一覧のフォント名だけを差し替える
         * @returns {void}
         */
        function refreshFontLabels() {
            var pending = [];
            for (var i = 0; i < presets.length; i++) {
                if (!fontDisplayNames[presets[i].psName]) pending.push(presets[i].psName);
            }
            if (!pending.length) return;
            runWorker("resolveFontNames", { psList: pending.join(String.fromCharCode(10)) }, function (payload) {
                var rows = decodeURIComponent(payload).split(String.fromCharCode(10));
                for (var rowIndex = 0; rowIndex < rows.length; rowIndex++) {
                    var tabIndex = rows[rowIndex].indexOf(String.fromCharCode(9));
                    if (tabIndex >= 0) fontDisplayNames[rows[rowIndex].substring(0, tabIndex)] = rows[rowIndex].substring(tabIndex + 1);
                }
                /* 行は作り直さず、フォント名だけ差し替える / Patch the font names instead of rebuilding rows */
                var fontItems = fontList.items;
                for (var presetIndex = 0; presetIndex < presets.length; presetIndex++) {
                    if (fontItems[presetIndex]) fontItems[presetIndex].text = fontDisplayName(presets[presetIndex].psName);
                }
            });
        }

        /**
         * 選択中のテキストの有無を取り直し、ボタンへ反映する
         * @returns {void}
         */
        function refreshTextSelectionState() {
            runWorker("getState", null, reflectTextSelectionCount);
        }

        /**
         * プリセットを保存し、一覧を組み直して選択位置を戻す
         * @param {number} index - 保存後に選択しておきたいインデックス
         * @returns {void}
         */
        function commitPresets(index) {
            if (!savePresets(presets)) alert(getLabel(LABELS.alert.saveFailed) + "\n" + getPresetFile().fsName);
            suppressListEvents = true;
            fillFontList(fontList, presets);
            suppressListEvents = false;
            selectPreset(index);
            refreshFontLabels();
        }

        /**
         * 選択中のテキストの現在値を読み取り、コールバックへ渡す
         * @param {Function} onRead - 読み取れたプリセットを受け取るコールバック
         * @returns {void}
         */
        function readCurrentPreset(onRead) {
            runWorker("readPreset", null, function (payload) {
                var currentPreset = parsePresetPayload(payload);
                if (!currentPreset) { alert(getLabel(LABELS.alert.readFailed)); return; }
                onRead(currentPreset);
            });
        }

        /**
         * 「適用する設定」でチェックされている項目だけを残したプリセットを返す
         * 残さなかったプロパティは適用時に飛ばされ、適用先の設定はそのまま残る
         * @param {Object} preset - もとのプリセット
         * @returns {Object} 適用用に絞り込んだプリセット
         */
        function presetForApply(preset) {
            var groups = appliedPropertyGroups();
            var picked = {};
            if (groups.font) picked.psName = preset.psName;
            if (groups.size) picked.size = preset.size;
            if (groups.leading) {
                picked.leadingPercent = preset.leadingPercent;
                picked.leadingType = preset.leadingType;
            }
            if (groups.paragraphSpace) {
                picked.spaceBefore = preset.spaceBefore;
                picked.spaceAfter = preset.spaceAfter;
            }
            if (groups.spacing) {
                picked.kern = preset.kern;
                picked.tsume = preset.tsume;
                picked.tracking = preset.tracking;
            }
            if (groups.japanese) {
                picked.align = preset.align;
                picked.justify = preset.justify;
                picked.kinsoku = preset.kinsoku;
                picked.mojikumi = preset.mojikumi;
                picked.mojikumiName = preset.mojikumiName;
            }
            return picked;
        }

        /**
         * 一覧のクリックで選択位置と詳細一覧を反映し、プリセットを一括適用する
         * @param {ListBox} list - クリックされた listbox
         * @returns {void}
         */
        function onPresetClick() {
            if (suppressListEvents || !fontList.selection) return;
            var index = fontList.selection.index;
            selectPreset(index);
            /* 適用の戻り値が選択できたテキスト範囲の数なので、状態の更新も兼ねる
               The apply result is how many text ranges were reached, so it doubles as a state refresh */
            runWorker("applyPreset", {
                preset: presetForApply(presets[index]),
                clear: clearedAttributes()
            }, reflectApplyResult);
        }

        /* フォント一覧のクリックで内訳を出し、そのまま一括適用 / A click shows the settings and applies them */
        fontList.onChange = onPresetClick;

        /* 適用しないグループは詳細一覧でもディム表示にする / Groups left out are dimmed in the detail list too */
        for (var applyIndex = 0; applyIndex < applyChecks.all.length; applyIndex++) {
            setupSoloCheckbox(applyChecks.all, applyChecks.all[applyIndex], refreshDetailDimming);
        }
        for (var clearIndex = 0; clearIndex < clearChecks.all.length; clearIndex++) {
            setupSoloCheckbox(clearChecks.all, clearChecks.all[clearIndex]);
        }

        /* 追加：選択中のテキストの設定を登録（同じフォントは上書き）/ Add: capture the selection (same font overwrites) */
        btnAdd.onClick = function () {
            readCurrentPreset(function (newPreset) {
                var index = -1;
                for (var i = 0; i < presets.length; i++) {
                    if (presets[i].psName === newPreset.psName) { index = i; break; }
                }
                if (index >= 0) presets[index] = newPreset;
                else index = presets.push(newPreset) - 1;
                commitPresets(index);
            });
        };

        /* 上書き：一覧で選択中の項目を現在の設定で更新 / Overwrite: update the selected item with the current settings */
        btnOverwrite.onClick = function () {
            var index = selectedPresetIndex();
            if (index < 0) return;
            /* 返事を待つ間に［削除］されても別の定番を上書きしないよう、番号ではなく定番そのものを控える
               Remember the preset itself, not its index, so a Delete while waiting cannot redirect the overwrite */
            var targetPreset = presets[index];
            readCurrentPreset(function (newPreset) {
                var currentIndex = -1;
                for (var i = 0; i < presets.length; i++) {
                    if (presets[i] === targetPreset) { currentIndex = i; break; }
                }
                if (currentIndex < 0) return;
                presets[currentIndex] = newPreset;
                commitPresets(currentIndex);
            });
        };

        /* 削除：一覧で選択中の項目を削除 / Delete: remove the selected item */
        btnDelete.onClick = function () {
            var index = selectedPresetIndex();
            if (index < 0) return;
            presets.splice(index, 1);
            commitPresets(index < presets.length ? index : presets.length - 1);
        };

        fillFontList(fontList, presets);

        /* 表示・フォーカス復帰のたびに選択状況とフォント名を反映 / Reflect the selection and font names on show and on regaining focus */
        palette.onShow = function () { refreshFontLabels(); refreshTextSelectionState(); };
        palette.onActivate = refreshTextSelectionState;

        /* Esc でパレットを閉じる / Close on Esc */
        palette.addEventListener("keydown", function (event) {
            if (event.keyName === "Escape") palette.close();
        });

        return palette;
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * 常駐パレットを開く（二重起動は既存のパレットを前面化）
     * @returns {void}
     */
    function main() {
        /* 二重起動ガード：既存パレットがあれば前面化 / Single-instance guard */
        if ($.global.__FontPresetPicker && $.global.__FontPresetPicker.window) {
            try {
                var existingPalette = $.global.__FontPresetPicker.window;
                existingPalette.show();
                existingPalette.active = true;
                return;
            } catch (existingError) {
                /* 参照が死んでいたら作り直す / Stale reference, rebuild */
                $.global.__FontPresetPicker = null;
            }
        }

        var palette = createPalette();
        $.global.__FontPresetPicker = { window: palette };

        /* 閉じた位置がそのまま次回の初期位置になる / Wherever it was closed becomes next launch's spot */
        palette.onMove = function () { savePaletteLocation(palette); };
        palette.addEventListener("close", function () {
            savePaletteLocation(palette);
            $.global.__FontPresetPicker = null;
        });

        applySavedPaletteLocation(palette);
        addVersionFooter(palette);
        palette.show();
        /* show 後にレイアウトが確定するため当て直す / Re-apply once the layout is final */
        applySavedPaletteLocation(palette);
    }

    main();

})();
