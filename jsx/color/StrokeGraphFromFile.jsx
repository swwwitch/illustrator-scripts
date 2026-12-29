#target illustrator
#targetengine "StrokeGraphFromFileEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.StrokeGraphFromFile
Meta-Default-language=ja
Name=線を2色の破線グラフにする（AI ファイル読み込み版）
Name[en]=Turn strokes into two-color dashed graphs (loads an AI file)
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.0.3
Release-Date=2026-11-22
Tags=color,カラー
X-com.swwwitch-Script-Name=StrokeGraphFromFile
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/StrokeGraphFromFile.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/StrokeGraphFromFile.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/ne78abaa5610e
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/StrokeGraphFromFile.jsx
Description-BEGIN
[ja]
StrokeGraph と同じく、選択したパスの線をベースとアクセントの2色で塗り分けた丸型の破線にして、線のグラフを作ります。
［パスに沿ってグラデーションを適用］のグラフィックスタイルは、スクリプトと同じフォルダーの strokegradient.ai から取り込みます。
[en]
Like StrokeGraph, turns the strokes of the selected paths into round dashes split into a base color and an accent color, making stroke graphs.
The Apply Gradient Along Stroke graphic style is imported from strokegradient.ai in the same folder as the script.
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
    "Name": "線を2色の破線グラフにする（AI ファイル読み込み版）",
    "X-com.swwwitch-Script-Name": "StrokeGraphFromFile",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/StrokeGraphFromFile.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/StrokeGraphFromFile.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/ne78abaa5610e",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/StrokeGraphFromFile.jsx"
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

    /* 楕円のライブシェイプに入れる角度（度。変形パネルの［楕円形のプロパティ］の角度） / Angle set on live ellipses (degrees) */
    var ELLIPSE_ANGLE = 90;

    /* ［キャンセル］で入れ直す楕円の角度（元の角度は読めないため、作成時の 0° に戻す） / Angle restored on Cancel (the original cannot be read) */
    var ELLIPSE_ANGLE_ON_CANCEL = 0;

    /* 楕円の角度がこの差（度）以内なら、すでに ELLIPSE_ANGLE になっているとみなす / Angle difference treated as already at ELLIPSE_ANGLE */
    var ELLIPSE_ANGLE_TOLERANCE = 0.01;

    /* アクセントの割合の初期値（線がまだ2色に分かれていないとき） / Default accent ratio when the stroke is not split yet */
    var DEFAULT_ACCENT_PERCENT = 20;

    /* 線幅の初期値（pt。線がまだグラデーションでないとき） / Default weight in pt when the stroke has no gradient yet */
    var DEFAULT_STROKE_WIDTH = 10;

    /* アクセントの割合の欄の増減量・範囲・単位 / Step, range and unit of the accent ratio field */
    var ACCENT_FIELD_OPTIONS = { step: 1, min: 0, max: 100, unit: "%" };

    /* 線幅の欄の増減量・範囲（線の単位） / Step and range of the weight field (stroke units) */
    var WEIGHT_FIELD_OPTIONS = { step: 1, min: 0, max: 1000 };

    /* 入れる破線（pt）。[線分] だけなら間隔は空白（線分と同じ間隔） / Dash pattern (pt); a single value leaves the gap blank */
    var STROKE_DASH_PATTERN = [1];

    /* 色の切り替わりの幅がこれ以内（%）なら2色に分かれているとみなし、今の境界からアクセントの割合を出す / Max transition width (%) treated as already split */
    var SEPARATE_EDGE_MAX_GAP = 1;

    /* 線にグラデーションが無いパスで使うベース・アクセントの初期値（ドキュメントのカラーモードで使い分け）
       Default base and accent colors for paths without a gradient stroke, per document color mode */
    var DEFAULT_BASE_COLOR   = { cmyk: [0, 0, 0, 10], rgb: [230, 230, 230] };
    var DEFAULT_ACCENT_COLOR = { cmyk: [0, 90, 85, 0], rgb: [230, 62, 50] };

    /* パスごとに作るグラデーションの名前 / Name of the gradient made for each path */
    var GRAPH_GRADIENT_BASE_NAME = "Stroke Graph";

    /* 線にグラデーションが無いパスに先に適用するグラフィックスタイル（［パスに沿ってグラデーションを適用］の線）。
       スクリプトと同じフォルダーの STYLE_SOURCE_FILE_NAME から取り込む
       Graphic style applied first to paths without a gradient stroke (a gradient applied along the stroke).
       It is imported from STYLE_SOURCE_FILE_NAME in the same folder as this script */
    var STROKE_GRADIENT_STYLE_NAME = "stroke-gradient";

    /* グラフィックスタイルを取り込む AI ファイル（スクリプトと同じフォルダーに置く） / AI file the style is imported from, placed next to this script */
    var STYLE_SOURCE_FILE_NAME = "strokegradient.ai";

    /* グラフィックスタイルを取り込むときに一時的に貼り付けるレイヤー / Temporary layer the style is pasted onto while importing */
    var IMPORT_LAYER_NAME = "// _imported";

    // =========================================
    // レイアウト / Layout
    // =========================================

    var FIELD_LABEL_WIDTH = 115;     /* 項目名の幅（「アクセントの割合 :」が収まる幅） / label width */
    var FIELD_CHARACTERS  = 6;       /* 入力欄の文字数 / characters of the fields */
    var COLOR_CHIP_SIZE   = 16;      /* カラーの見本の大きさ / color chip size */
    var COLOR_PANEL_SPACING = 10;    /* ［カラー］パネルの行の間隔 / row spacing of the Color panel */
    var COLOR_CHIP_TEXT_GAP = 8;     /* カラーの見本と値の間隔 / gap between the color chip and its value */
    var REVERSE_ROW_TOP_GAP = 4;     /* 線幅と［方向反転］の間に足すアキ / extra space between the weight and Reverse Direction */
    var COLOR_LABEL_CHIP_GAP = 8;    /* カラーの項目名（「ベース :」など）と見本の間隔 / gap between the color label and the chip */
    var COLOR_TEXT_WIDTH  = 150;     /* カラーの値の欄の幅（「C100 M100 Y100 K100」が収まる幅） / width of the color value text */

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
        "q": { unit: "mm", amount: 0.25 },    /* 級 / Q */
        "h": { unit: "mm", amount: 0.25 },    /* 歯 / H */
        "p": { unit: "pc", amount: 1 },       /* パイカ / pica */
        "ft/in": { unit: "ft", amount: 1 },   /* Illustrator の単位コード7の表示 / Illustrator unit code 7 */
        "c": { unit: "ci", amount: 1 },       /* シセロ（InDesign の表示） / ciceros as InDesign shows them */
        "ag": { unit: "in", amount: 1 / 14 }, /* アゲート / agates */
        "ap": { unit: "tpt", amount: 1 }      /* アメリカンポイント / American points */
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
     * 数値欄の単位を差し替える（単位の設定やドロップダウンを切り替えたとき用）。
     * shouldConvert が true なら値を新しい単位へ換算し（10 mm → 28.35 pt）、false なら数値はそのままで単位だけ付け替える
     * @param {EditText} numberInput - addSteppedField() で作った入力欄、または bindSteppedArrowKeys() を呼んだ入力欄
     * @param {string} unit - 新しい単位（例 " pt"。単位なしは ""）
     * @param {boolean} [shouldConvert] - 値も換算するなら true
     * @returns {void}
     */
    function setSteppedFieldUnit(numberInput, unit, shouldConvert) {
        var stepOptions = numberInput.stepperGroup.stepOptions;
        var oldUnit = stepOptions.unit || "";
        var value = parseFloat(numberInput.text);
        stepOptions.unit = unit;
        if (isNaN(value)) return;
        if (shouldConvert) {
            var converted = evaluateArithmetic(String(value) + oldUnit, unit);
            if (!isNaN(converted)) value = converted;
        }
        numberInput.text = formatStepperNumber(value) + unit;
        numberInput.lastValidText = numberInput.text;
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
            if (!hasOperator && value === parseFloat(numberInput.text)) {
                /* 単位を省いて入れた数値には、欄の単位だけ付け足す（桁は丸めない） / append the field unit to a bare number */
                var trimmedText = numberInput.text.replace(/^\s+|\s+$/g, "");
                if (fieldUnit && /[\d.]$/.test(trimmedText)) numberInput.text = trimmedText + fieldUnit;
                return;
            }
            numberInput.text = formatStepperNumber(value) + (fieldUnit || "");
        });
        numberInput.stepperGroup = stepperGroup; /* setSteppedFieldUnit() から∧∨の設定を引けるようにする / lets setSteppedFieldUnit() find the options */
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
            var unitMatch = /^(ft\/in|[A-Za-z]+|%|°)/i.exec(source.substring(position));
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

    /* 日英ラベル定義 / Japanese-English label definitions */
    var LABELS = {
        dialog: {
            title: { ja: "線のグラフ", en: "Stroke Graph" }
        },
        panel: {
            color: { ja: "カラー", en: "Color" },
            stroke: { ja: "線", en: "Stroke" }
        },
        fieldLabel: {
            baseColor: { ja: "ベース", en: "Base" },
            accentColor: { ja: "アクセント", en: "Accent" },
            accentPercent: { ja: "アクセントの割合", en: "Accent Ratio" },
            strokeWidth: { ja: "線幅", en: "Weight" }
        },
        colorText: {
            none: { ja: "なし", en: "None" },
            unknown: { ja: "（不明）", en: "(Unknown)" }
        },
        checkbox: {
            reverse: { ja: "方向反転", en: "Reverse Direction" }
        },
        button: {
            cancel: { ja: "キャンセル", en: "Cancel" },
            ok: { ja: "OK", en: "OK" }
        },
        tooltip: {
            reverse: {
                ja: "パスの方向を反転して、ベースとアクセントの位置を入れ替えます",
                en: "Reverses the path direction, swapping where the base and accent go"
            },
            colorChip: { ja: "クリックしてカラーを変更", en: "Click to change the color" },
            accentPercent: {
                ja: "線の終点側からアクセントにする長さ（20% なら境界は 80%）",
                en: "Length colored with the accent, from the end of the stroke (20% puts the boundary at 80%)"
            },
            stepUp: {
                ja: "値を増やす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
                en: "Increase (Shift-click to snap to 10s, Option-click by 0.1)"
            },
            stepDown: {
                ja: "値を減らす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
                en: "Decrease (Shift-click to snap to 10s, Option-click by 0.1)"
            },
            stepUpInteger: { ja: "値を増やす（shift＋クリックで10の倍数へ）", en: "Increase (Shift-click to snap to 10s)" },
            stepDownInteger: { ja: "値を減らす（shift＋クリックで10の倍数へ）", en: "Decrease (Shift-click to snap to 10s)" }
        },
        alert: {
            noDocument: { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            noSelection: { ja: "オブジェクトを選択してください。", en: "Please select an object." },
            noPath: { ja: "パスを選択してください。", en: "Please select a path." },
            invalidValues: {
                ja: "アクセントの割合は 0% より大きく 100% より小さい値を、線幅は 0 より大きい値を入力してください。",
                en: "Enter an accent ratio greater than 0% and less than 100%, and a weight greater than 0."
            },
            dashAlignFailed: {
                ja: "［コーナーやパス先端に破線の先端を整列］を設定できませんでした。破線と丸型線端だけ設定しました。",
                en: "Could not set Align Dashes to Corners and Path Ends. Only the dashes and round caps were set."
            },
            fileNotFound: {
                ja: "グラフィックスタイルを読み込むファイルが見つかりません。スクリプトと同じフォルダーに置いてください。\n{filePath}",
                en: "The file to load the graphic style from was not found. Place it in the same folder as the script.\n{filePath}"
            },
            openFailed: {
                ja: "グラフィックスタイルを読み込むファイルを開けませんでした。\n{filePath}",
                en: "Could not open the file to load the graphic style from.\n{filePath}"
            },
            styleNotFound: {
                ja: "グラフィックスタイル「{styleName}」が見つかりません。",
                en: "The graphic style \"{styleName}\" was not found."
            }
        }
    };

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

    // 一時アクション（再利用パーツ） / Temporary action (reusable)

    /**
     * 文字列を UTF-8 のバイト列の16進にする（アクション定義の /name・/localizedName 用）
     * @param {string} sourceText - 変換する文字列
     * @returns {string} 16進の文字列（2文字で1バイト）
     */
    function toActionHex(sourceText) {
        var utf8Text = unescape(encodeURIComponent(String(sourceText)));
        var hexText = "";
        for (var i = 0; i < utf8Text.length; i++) {
            var hexByte = utf8Text.charCodeAt(i).toString(16);
            hexText += (hexByte.length < 2 ? "0" : "") + hexByte;
        }
        return hexText;
    }

    /**
     * アクション定義の「/name [ バイト数 16進 ]」の3行を返す
     * @param {string} indent - 行頭の字下げ（"\t" など）
     * @param {string} nameText - 名前
     * @param {string} [fieldName] - 項目名（既定は "name"。"localizedName" など）
     * @returns {string[]} 3行ぶんの配列
     */
    function buildActionNameLines(indent, nameText, fieldName) {
        var nameHex = toActionHex(nameText);
        return [
            indent + "/" + (fieldName || "name") + " [ " + (nameHex.length / 2),
            indent + "\t" + nameHex,
            indent + "]"
        ];
    }

    /**
     * アクション定義を一時ファイルに書き出してセットを読み込む。読み込んだら一時ファイルは消す
     * （読み込んだ時点で解釈済みなので、以降の失敗でファイルが残らない）
     * @param {string} actionSource - アクション定義のテキスト
     * @param {string} setName - アクションセット名
     * @returns {boolean} 読み込めたら true
     */
    function loadTemporaryActionSet(actionSource, setName) {
        var actionFile = new File(Folder.temp + "/" + setName + "_" + new Date().getTime() + ".aia");
        try {
            actionFile.encoding = "UTF-8";
            if (!actionFile.open("w")) throw new Error("cannot open " + actionFile.fsName);
            actionFile.write(actionSource);
            actionFile.close();
            /* 前回の失敗で同じ名前のセットが残っていれば外す / Remove a same-name set left by an earlier failure */
            unloadTemporaryActionSet(setName);
            app.loadAction(actionFile);
            return true;
        } catch (e) {
            $.writeln("loadTemporaryActionSet: " + e);
            return false;
        } finally {
            try { actionFile.close(); } catch (closeError) { /* 閉じ済み / already closed */ }
            try { actionFile.remove(); } catch (removeError) { /* 消せなくても続ける / keep going */ }
        }
    }

    /**
     * 一時アクションのセットを解除する（読み込まれていなくてもエラーにしない）
     * @param {string} setName - アクションセット名
     * @returns {void}
     */
    function unloadTemporaryActionSet(setName) {
        try {
            app.unloadAction(setName, "");
        } catch (e) {
            /* 読み込まれていない / not loaded */
        }
    }

    /**
     * アクション定義を読み込んで1回実行し、解除する。途中で失敗しても解除は必ず試みる
     * @param {string} actionSource - アクション定義のテキスト
     * @param {string} setName - アクションセット名
     * @param {string} actionName - 実行するアクション名
     * @returns {boolean} 実行できたら true
     */
    function runTemporaryAction(actionSource, setName, actionName) {
        if (!loadTemporaryActionSet(actionSource, setName)) return false;
        try {
            app.doScript(actionName, setName);
            return true;
        } catch (e) {
            $.writeln("runTemporaryAction: " + e);
            return false;
        } finally {
            unloadTemporaryActionSet(setName);
        }
    }

    // 一時アクション（再利用パーツ）ここまで / End of the reusable temporary action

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
     * 環境設定キーの単位を返す
     * @param {string} [prefKey] - "rulerType"（既定）/ "strokeUnits" / "text/units" / "text/asianunits"
     * @returns {{code: number, label: string, pointsPerUnit: number}} 単位の情報
     */
    function getUnitInfo(prefKey) {
        var unitKey = prefKey || "rulerType";
        var unitCode = app.preferences.getIntegerPreference(unitKey);
        /* 未知のコードは pt に寄せる / unknown codes fall back to points */
        var unit = UNITS[unitCode] || UNITS[2];
        /* 級（Q）と歯（H）は同じ長さだが、文字サイズは「Q」、距離は「H」と呼び分ける */
        var label = (unitCode === 5 && HA_UNIT_PREF_KEYS[unitKey]) ? "H" : unit.label;
        return { code: unitCode, label: label, pointsPerUnit: unit.pointsPerUnit };
    }

    /**
     * 単位の値を pt に換算する
     * @param {number} value - 単位の値
     * @param {{pointsPerUnit: number}} unit - getUnitInfo() の戻り値か UNITS[i]
     * @returns {number} pt の値
     */
    function unitToPt(value, unit) {
        return value * unit.pointsPerUnit;
    }

    /**
     * pt の値を単位の値に換算する
     * @param {number} ptValue - pt の値
     * @param {{pointsPerUnit: number}} unit - getUnitInfo() の戻り値か UNITS[i]
     * @returns {number} 単位の値
     */
    function ptToUnit(ptValue, unit) {
        return ptValue / unit.pointsPerUnit;
    }

    // =========================================
    // 破線の一時アクション / Dash temporary action
    // =========================================

    var DASH_ACTION_SET_NAME = "SwwwitchTempDashSet";
    var DASH_ACTION_NAME     = "SwwwitchTempDash";
    var ELLIPSE_ACTION_SET_NAME = "SwwwitchTempEllipseSet";
    var ELLIPSE_ACTION_NAME     = "SwwwitchTempEllipseAngle";
    var ACTION_UNIT_POINT    = 592476268;  /* ポイント / point（parameter /unit） */

    /* 線の設定（ai_plugin_setStroke）のパラメーターキー。記録した .aia から採取 / Parameter keys of ai_plugin_setStroke, taken from a recorded .aia */
    var STROKE_KEY_WIDTH      = 2003072104; /* wdth: 線幅 / stroke width */
    var STROKE_KEY_CAP        = 1667330094; /* cap : 線端 / cap */
    var STROKE_KEY_MITER      = 1836344690; /* mitr: 比率 / miter limit */
    var STROKE_KEY_JOIN       = 1785686382; /* join: 角の形状 / join */
    var STROKE_KEY_DASH_COUNT = 1684825454; /* dlen: 破線の値の数 / number of dash values */
    var STROKE_KEY_DASH_1     = 1685284913; /* dsh1: 線分 / first dash */
    var STROKE_KEY_DASH_ADJUST = 1684104298; /* dadj: コーナーやパス先端に破線の先端を整列 / align dashes to corners and path ends */
    var STROKE_KEY_ARROW_1    = 1634231345; /* ahd1: 始点の矢印 / start arrowhead */
    var STROKE_KEY_ARROW_2    = 1634231346; /* ahd2: 終点の矢印 / end arrowhead */
    var STROKE_KEY_TIP_ALIGN  = 1634230636; /* ahal: 矢印の配置 / arrow tip alignment */
    var STROKE_KEY_ALIGN      = 1634494318; /* algn: 線の位置 / stroke alignment */

    // =========================================
    // メイン処理 / Main
    // =========================================

    if (app.documents.length === 0) {
        alert(getLabel("alert.noDocument"));
        return;
    }
    var activeDoc = app.activeDocument;
    if (!activeDoc.selection || activeDoc.selection.length === 0) {
        alert(getLabel("alert.noSelection"));
        return;
    }
    var graphPaths = collectGraphPaths(activeDoc.selection);
    if (graphPaths.length === 0) {
        alert(getLabel("alert.noPath"));
        return;
    }
    runStrokeGraph(activeDoc, graphPaths);

    // =========================================
    // 線のグラフ / Stroke graph
    // =========================================

    /**
     * 選択からパスを集める（グループ・複合パスの中も。ガイドとクリッピングパスは外す）
     * @param {*} selectionSource - doc.selection
     * @returns {PathItem[]} パス
     */
    function collectGraphPaths(selectionSource) {
        return collectSelectionItems(selectionSource, {
            accept: function (item) { return item.typename === "PathItem"; },
            enterCompoundPaths: true,
            skipGuides: true,
            skipClipMasks: true
        });
    }

    /**
     * パスの線がグラデーションかを返す
     * @param {PathItem} pathItem - パス
     * @returns {boolean} 線がグラデーションなら true
     */
    function hasGradientStroke(pathItem) {
        try {
            return pathItem.stroked && pathItem.strokeColor.typename === "GradientColor";
        } catch (e) {
            return false;
        }
    }

    /**
     * ベース・アクセント・線幅の初期値を返す。線がグラデーションなら始点側の色をベース、終点側の色をアクセント、今の線幅にし、
     * そうでなければ DEFAULT_BASE_COLOR をベース、パスの色（線、無ければ塗りの単色。どちらも無ければ DEFAULT_ACCENT_COLOR）をアクセント、
     * DEFAULT_STROKE_WIDTH を線幅にする
     * @param {Document} doc - 対象ドキュメント
     * @param {PathItem} pathItem - 最初のパス
     * @returns {{baseColor: Color, accentColor: Color, accentPercent: number, strokeWidth: number}} 初期値（線幅は pt）
     */
    function getInitialGraphValues(doc, pathItem) {
        if (hasGradientStroke(pathItem)) {
            var bands = extractColorBands(readGradientStops(pathItem.strokeColor.gradient));
            return {
                baseColor: bands[0].color,
                accentColor: bands[bands.length - 1].color,
                accentPercent: getInitialAccent(bands),
                strokeWidth: pathItem.strokeWidth
            };
        }
        return {
            baseColor: createDocumentColor(doc, DEFAULT_BASE_COLOR),
            accentColor: readSolidPathColor(pathItem) || createDocumentColor(doc, DEFAULT_ACCENT_COLOR),
            accentPercent: DEFAULT_ACCENT_PERCENT,
            strokeWidth: DEFAULT_STROKE_WIDTH
        };
    }

    /**
     * パスの単色を返す。線の色を優先し、線が無ければ塗りの色（パターン・グラデーション・なしは使わない）
     * @param {PathItem} pathItem - パス
     * @returns {Color|null} 色。使える色が無ければ null
     */
    function readSolidPathColor(pathItem) {
        if (pathItem.stroked && isSolidColor(pathItem.strokeColor)) return pathItem.strokeColor;
        if (pathItem.filled && isSolidColor(pathItem.fillColor)) return pathItem.fillColor;
        return null;
    }

    /**
     * ベース・アクセントに使える単色かを返す
     * @param {Color} color - 色
     * @returns {boolean} 単色なら true
     */
    function isSolidColor(color) {
        var colorType = color.typename;
        return colorType !== "NoColor" && colorType !== "PatternColor" && colorType !== "GradientColor";
    }

    /**
     * ドキュメントのカラーモードに合わせた色を作る
     * @param {Document} doc - 対象ドキュメント
     * @param {{cmyk: number[], rgb: number[]}} colorValues - CMYK と RGB の値
     * @returns {Color} CMYKColor か RGBColor
     */
    function createDocumentColor(doc, colorValues) {
        if (doc.documentColorSpace === DocumentColorSpace.RGB) {
            var rgbColor = new RGBColor();
            rgbColor.red = colorValues.rgb[0];
            rgbColor.green = colorValues.rgb[1];
            rgbColor.blue = colorValues.rgb[2];
            return rgbColor;
        }
        var cmykColor = new CMYKColor();
        cmykColor.cyan = colorValues.cmyk[0];
        cmykColor.magenta = colorValues.cmyk[1];
        cmykColor.yellow = colorValues.cmyk[2];
        cmykColor.black = colorValues.cmyk[3];
        return cmykColor;
    }

    /**
     * 線のグラフにする。先にパスを線のグラフの形にそろえ（prepareGraphPaths）、
     * ダイアログボックスの入力に合わせてストップと線幅を書き込み、［キャンセル］ではすべて元に戻す（revertGraphPaths）
     * @param {Document} doc - 対象ドキュメント
     * @param {PathItem[]} graphPaths - collectGraphPaths() の戻り値
     * @returns {void}
     */
    function runStrokeGraph(doc, graphPaths) {
        /* 初期値は、そろえる前の最初のパスから / defaults from the first path, before it is changed */
        var initialValues = getInitialGraphValues(doc, graphPaths[0]);
        var baseChoice = { label: labelText("fieldLabel.baseColor"), color: initialValues.baseColor };
        var accentChoice = { label: labelText("fieldLabel.accentColor"), color: initialValues.accentColor };
        var graphState = prepareGraphPaths(doc, graphPaths);

        /**
         * ベース・アクセントの2色のストップと線幅を書き込む
         * @param {{accentPercent: number, strokeWidth: number}} graphValues - アクセントの割合と線幅（pt）
         * @returns {void}
         */
        function applyGraphValues(graphValues) {
            writeGraphValues(graphState.gradientSwaps, [baseChoice.color, accentChoice.color], graphValues);
        }

        var graphValues = showStrokeGraphDialog({
            colorChoices: [baseChoice, accentChoice],
            initialAccent: initialValues.accentPercent,
            initialStrokeWidth: initialValues.strokeWidth,
            initialReverse: graphState.isReversed,
            onPreview: applyGraphValues,
            onReverseChange: function (shouldReverse) { setPathsReversed(graphState, shouldReverse); }
        });
        if (graphValues) applyGraphValues(graphValues);
        else revertGraphPaths(graphState);
    }

    /**
     * パスを線のグラフの形にそろえる：塗りをなしにし、パスごとの専用のグラデーションへ付け替え、破線・丸型線端を入れ、
     * 方向を反転して楕円の角度を入れる。［キャンセル］で戻すための控えを返す
     * @param {Document} doc - 対象ドキュメント
     * @param {PathItem[]} graphPaths - collectGraphPaths() の戻り値
     * @returns {{graphPaths: PathItem[], strokeSnapshots: Object[], anglePaths: PathItem[], fillSnapshots: Object[], gradientSwaps: Object[], isReversed: boolean}} 控え
     */
    function prepareGraphPaths(doc, graphPaths) {
        var graphState = { graphPaths: graphPaths, isReversed: false };
        graphState.strokeSnapshots = saveStrokeSnapshots(graphPaths);
        /* 楕円の角度がすでに ELLIPSE_ANGLE のパスは角度を変えない（［キャンセル］でも戻さない） / leave paths already at ELLIPSE_ANGLE alone */
        graphState.anglePaths = collectPathsNotAtAngle(graphPaths, ELLIPSE_ANGLE);
        /* 塗りはなしにする（［キャンセル］で戻す） / remove fills; Cancel brings them back */
        graphState.fillSnapshots = removeFills(graphPaths);
        /* 線にグラデーションが無いパスがあるときだけ、［パスに沿って…］のスタイルを用意する / prepare the along-stroke style only when needed */
        var strokeGradientStyle = hasPathWithoutGradientStroke(graphPaths) ? getStrokeGradientStyle(doc) : null;
        graphState.gradientSwaps = attachOwnGradients(doc, graphPaths, strokeGradientStyle);
        if (!applyDashSettings(graphPaths)) alert(getLabel("alert.dashAlignFailed"));
        setPathsReversed(graphState, true);
        setEllipseAngle(graphState.anglePaths, ELLIPSE_ANGLE);
        return graphState;
    }

    /**
     * prepareGraphPaths() でそろえたパスを元に戻す（掛けた順の逆）
     * @param {Object} graphState - prepareGraphPaths() の戻り値
     * @returns {void}
     */
    function revertGraphPaths(graphState) {
        setEllipseAngle(graphState.anglePaths, ELLIPSE_ANGLE_ON_CANCEL);
        setPathsReversed(graphState, false);
        restoreStrokeSnapshots(graphState.strokeSnapshots, true);
        detachOwnGradients(graphState.gradientSwaps);
        restoreFills(graphState.fillSnapshots);
    }

    /**
     * ［方向反転］に合わせてパスの方向を反転する（今の状態と同じなら何もしない）
     * @param {Object} graphState - prepareGraphPaths() の控え（isReversed を書き換える）
     * @param {boolean} shouldReverse - 反転するなら true
     * @returns {void}
     */
    function setPathsReversed(graphState, shouldReverse) {
        if (shouldReverse === graphState.isReversed) return;
        reversePathDirections(graphState.graphPaths);
        graphState.isReversed = shouldReverse;
    }

    /**
     * パスごとの専用のグラデーションに2色のストップを、パスに線幅を書き込む
     * @param {Object[]} gradientSwaps - attachOwnGradients() の戻り値
     * @param {Color[]} bandColors - [ベース, アクセント]
     * @param {{accentPercent: number, strokeWidth: number}} graphValues - アクセントの割合と線幅（pt）
     * @returns {void}
     */
    function writeGraphValues(gradientSwaps, bandColors, graphValues) {
        var bands = [{ color: bandColors[0], opacity: 100 }, { color: bandColors[1], opacity: 100 }];
        var graphStops = buildSeparateStops(bands, [100 - graphValues.accentPercent]);
        for (var i = 0; i < gradientSwaps.length; i++) {
            var gradientSwap = gradientSwaps[i];
            /* ロック中などで書けなくても、残りは続ける / keep going when one path refuses */
            try {
                writeGradientStops(gradientSwap.ownGradient.gradientStops, graphStops);
                /* 入れ直して、パスに反映させる / reassign so the path picks up the change */
                var strokeGradient = gradientSwap.item.strokeColor;
                gradientSwap.item.strokeColor = strokeGradient;
                gradientSwap.item.strokeWidth = graphValues.strokeWidth;
            } catch (e) { $.writeln("writeGraphValues: " + e); }
        }
        app.redraw();
    }

    /**
     * パスの塗りをなしにする。塗りのあったパスだけ、元の塗りを控えて返す
     * @param {PathItem[]} graphPaths - パス
     * @returns {{item: PathItem, fillColor: Color}[]} 塗りをなしにしたパスと元の塗り
     */
    function removeFills(graphPaths) {
        var fillSnapshots = [];
        for (var i = 0; i < graphPaths.length; i++) {
            var graphPath = graphPaths[i];
            /* ロック中などで変えられなくても、残りは続ける / keep going when one path refuses */
            try {
                if (!graphPath.filled) continue;
                fillSnapshots.push({ item: graphPath, fillColor: graphPath.fillColor });
                graphPath.filled = false;
            } catch (e) { $.writeln("removeFills: " + e); }
        }
        return fillSnapshots;
    }

    /**
     * removeFills() で消した塗りを戻す
     * @param {{item: PathItem, fillColor: Color}[]} fillSnapshots - removeFills() の戻り値
     * @returns {void}
     */
    function restoreFills(fillSnapshots) {
        for (var i = 0; i < fillSnapshots.length; i++) {
            try {
                fillSnapshots[i].item.fillColor = fillSnapshots[i].fillColor;
                fillSnapshots[i].item.filled = true;
            } catch (e) { $.writeln("restoreFills: " + e); }
        }
        app.redraw();
    }

    /**
     * アクセントの割合の初期値を返す。すでに2色に分かれていれば、今の境界から出す
     * @param {Object[]} bands - extractColorBands() の戻り値
     * @returns {number} アクセントの割合
     */
    function getInitialAccent(bands) {
        if (bands.length !== 2 || bands[1].start - bands[0].end > SEPARATE_EDGE_MAX_GAP) return DEFAULT_ACCENT_PERCENT;
        var boundary = (bands[0].end + bands[1].start) / 2;
        return Math.round((100 - boundary) * 100) / 100;
    }

    /**
     * グラデーションのストップを位置の順に読む
     * @param {Gradient} gradient - グラデーション
     * @returns {Object[]} {color, rampPoint, opacity, midPoint} の配列（位置の昇順）
     */
    function readGradientStops(gradient) {
        var orderedStops = getStopsByPosition(gradient.gradientStops);
        var stops = [];
        for (var i = 0; i < orderedStops.length; i++) {
            stops.push({
                color: orderedStops[i].color,
                rampPoint: orderedStops[i].rampPoint,
                opacity: orderedStops[i].opacity,
                midPoint: orderedStops[i].midPoint
            });
        }
        return stops;
    }

    /**
     * パスごとに専用のグラデーションを作って線に付ける。
     * 線がグラデーションなら今のストップを写して差し替える（複製したオブジェクトどうしは同じグラデーションを共有しており、
     * そのままストップを書き換えると選択していない方も変わるため）。
     * グラデーションでなければ、［パスに沿ってグラデーションを適用］の線のグラフィックスタイルを先に適用し、その線を同じように差し替える
     * （線のグラデーションの種類は DOM で設定できないため）。スタイルが無いか適用できなければ、線をオンにして新しく塗る
     * @param {Document} doc - 対象ドキュメント
     * @param {PathItem[]} graphPaths - パス
     * @param {GraphicStyle|null} strokeGradientStyle - getStrokeGradientStyle() の戻り値（用意できなければ null）
     * @returns {Object[]} {item, ownGradient, originalGradient, originalStroked, originalStrokeColor} の配列
     *     （originalGradient はもとからグラデーションだった線だけ。付けられなかったパスは入らない）
     */
    function attachOwnGradients(doc, graphPaths, strokeGradientStyle) {
        var gradientSwaps = [];
        for (var i = 0; i < graphPaths.length; i++) {
            var graphPath = graphPaths[i];
            try {
                var gradientSwap = { item: graphPath, ownGradient: null, originalGradient: null, originalStroked: graphPath.stroked, originalStrokeColor: graphPath.strokeColor };
                var hadGradientStroke = hasGradientStroke(graphPath);
                if (!hadGradientStroke && strokeGradientStyle) applyStyleKeepingOpacity(strokeGradientStyle, graphPath);
                var ownGradient = doc.gradients.add();
                ownGradient.type = GradientType.LINEAR;
                if (hasGradientStroke(graphPath)) {
                    var strokeGradient = graphPath.strokeColor;
                    /* スタイルで付けたグラデーションは、［キャンセル］で元の単色・線なしに戻す / a gradient from the style goes back to the original stroke on Cancel */
                    if (hadGradientStroke) gradientSwap.originalGradient = strokeGradient.gradient;
                    ownGradient.type = strokeGradient.gradient.type;
                    writeGradientStops(ownGradient.gradientStops, readGradientStops(strokeGradient.gradient));
                    /* 角度などの設定は GradientColor に残るので、グラデーションだけ差し替える / swap only the gradient; angle and the rest stay on the GradientColor */
                    strokeGradient.gradient = ownGradient;
                    graphPath.strokeColor = strokeGradient;
                } else {
                    var newGradientColor = new GradientColor();
                    newGradientColor.gradient = ownGradient;
                    graphPath.stroked = true;
                    graphPath.strokeColor = newGradientColor;
                }
                ownGradient.name = uniqueName(GRAPH_GRADIENT_BASE_NAME, doc.gradients);
                gradientSwap.ownGradient = ownGradient;
                gradientSwaps.push(gradientSwap);
            } catch (e) {
                $.writeln("attachOwnGradients: " + e);
            }
        }
        return gradientSwaps;
    }

    /**
     * attachOwnGradients() で付けたパスを元の線（グラデーションか単色・線なし）に戻し、専用のグラデーションを削除する
     * @param {Object[]} gradientSwaps - attachOwnGradients() の戻り値
     * @returns {void}
     */
    function detachOwnGradients(gradientSwaps) {
        for (var i = 0; i < gradientSwaps.length; i++) {
            var gradientSwap = gradientSwaps[i];
            try {
                if (gradientSwap.originalGradient) {
                    var strokeGradient = gradientSwap.item.strokeColor;
                    strokeGradient.gradient = gradientSwap.originalGradient;
                    gradientSwap.item.strokeColor = strokeGradient;
                } else {
                    gradientSwap.item.strokeColor = gradientSwap.originalStrokeColor;
                    gradientSwap.item.stroked = gradientSwap.originalStroked;
                }
                gradientSwap.ownGradient.remove();
            } catch (e) {
                $.writeln("detachOwnGradients: " + e);
            }
        }
        app.redraw();
    }

    // =========================================
    // セパレートのストップ / Segmented stops
    // =========================================

    /**
     * 境界の位置が使えるか調べる（0〜100% の内側で、昇順に並び、同じ位置が無い）
     * @param {number[]} boundaries - 境界の位置（%）
     * @returns {boolean} 使えるなら true
     */
    function areBoundariesValid(boundaries) {
        var previousEdge = 0;
        for (var i = 0; i < boundaries.length; i++) {
            var boundary = boundaries[i];
            if (typeof boundary !== "number" || isNaN(boundary)) return false;
            if (boundary <= previousEdge) return false;
            previousEdge = boundary;
        }
        return previousEdge < 100;
    }

    /**
     * 色の帯の並びと境界の位置から、セパレートグラデーションのストップ列を作る。
     * 両端に1つずつ、境界ごとに前の色と次の色を同じ位置に置く（間に中間色が出ないように）
     * @param {Object[]} bands - {color, opacity} の配列（始点側から順）
     * @param {number[]} boundaries - 境界の位置（%、bands.length - 1 個、昇順）
     * @returns {Object[]} {color, rampPoint, opacity, midPoint} の配列（位置の昇順）
     */
    function buildSeparateStops(bands, boundaries) {
        var stops = [{ color: bands[0].color, rampPoint: 0, opacity: bands[0].opacity, midPoint: 50 }];
        for (var i = 0; i < boundaries.length; i++) {
            stops.push({ color: bands[i].color, rampPoint: boundaries[i], opacity: bands[i].opacity, midPoint: 50 });
            stops.push({ color: bands[i + 1].color, rampPoint: boundaries[i], opacity: bands[i + 1].opacity, midPoint: 50 });
        }
        var lastBand = bands[bands.length - 1];
        stops.push({ color: lastBand.color, rampPoint: 100, opacity: lastBand.opacity, midPoint: 50 });
        return stops;
    }

    /**
     * ストップ列を、同じ色・不透明度が続く「色の帯」にまとめる。
     * なめらかなグラデーションはストップ1つが1帯、セパレートは同じ色の2つのストップが1帯になる
     * @param {Object[]} stops - readGradientStops() か buildSeparateStops() の戻り値（位置の昇順）
     * @returns {Object[]} {color, opacity, start, end} の配列（始点側から順）
     */
    function extractColorBands(stops) {
        var bands = [];
        var lastKey = null;
        for (var i = 0; i < stops.length; i++) {
            var bandKey = describeColor(stops[i].color) + "@" + stops[i].opacity;
            if (bandKey === lastKey) {
                bands[bands.length - 1].end = stops[i].rampPoint;
                continue;
            }
            lastKey = bandKey;
            bands.push({ color: stops[i].color, opacity: stops[i].opacity, start: stops[i].rampPoint, end: stops[i].rampPoint });
        }
        return bands;
    }

    /**
     * ストップに変更後の値を書き込む（数をそろえ、位置を隣を追い越さない順で動かしてから、位置の順に色・不透明度・中間点を書く）
     * @param {GradientStops} gradientStops - 書き込む先のストップ
     * @param {Object[]} stopsToWrite - readGradientStops() か buildSeparateStops() の戻り値（位置の昇順）
     * @returns {void}
     */
    function writeGradientStops(gradientStops, stopsToWrite) {
        /* 複製・セパレートで増えた分を足し、元に戻すときは減らす / add stops for duplicates and segments, remove them when rolling back */
        while (gradientStops.length < stopsToWrite.length) gradientStops.add();
        while (gradientStops.length > stopsToWrite.length) gradientStops[gradientStops.length - 1].remove();
        var orderedStops = getStopsByPosition(gradientStops);
        moveStopsWithoutOverlap(orderedStops, stopsToWrite);
        var stopCount = orderedStops.length;
        for (var i = 0; i < stopCount; i++) {
            orderedStops[i].color = stopsToWrite[i].color;
            orderedStops[i].opacity = stopsToWrite[i].opacity;
            /* 最後のストップの中間点は使われないので、書けなくても続ける / the last stop's midpoint is unused */
            try { orderedStops[i].midPoint = stopsToWrite[i].midPoint; } catch (e) { }
        }
    }

    /**
     * グラデーションのストップを今の位置の昇順に並べた配列を返す（同じ位置は元の順のまま）
     * @param {GradientStops} gradientStops - グラデーションのストップ
     * @returns {GradientStop[]} 位置の昇順のストップ
     */
    function getStopsByPosition(gradientStops) {
        var orderedStops = [];
        for (var i = 0; i < gradientStops.length; i++) {
            var gradientStop = gradientStops[i];
            var insertAt = orderedStops.length;
            while (insertAt > 0 && orderedStops[insertAt - 1].rampPoint > gradientStop.rampPoint) insertAt--;
            orderedStops.splice(insertAt, 0, gradientStop);
        }
        return orderedStops;
    }

    /**
     * ストップを、隣のストップを追い越さない順で目標の位置へ動かす。
     * Illustrator は前後のストップを越える位置を入れると例外になるので、
     * 始点側へ動くものは始点側から、終点側へ動くものは終点側から順に動かす
     * @param {GradientStop[]} orderedStops - 位置の昇順のストップ
     * @param {Object[]} targetStops - 目標の {rampPoint} の配列（位置の昇順、orderedStops と同じ数）
     * @returns {void}
     */
    function moveStopsWithoutOverlap(orderedStops, targetStops) {
        var i;
        for (i = 0; i < orderedStops.length; i++) {
            if (targetStops[i].rampPoint < orderedStops[i].rampPoint) orderedStops[i].rampPoint = targetStops[i].rampPoint;
        }
        for (i = orderedStops.length - 1; i >= 0; i--) {
            if (targetStops[i].rampPoint > orderedStops[i].rampPoint) orderedStops[i].rampPoint = targetStops[i].rampPoint;
        }
    }

    // =========================================
    // 破線と線の向き / Dashes and path direction
    // =========================================

    /**
     * 線の設定を控える（アクションで変わる線幅・角の形状・比率と、［キャンセル］で戻す破線・線端）
     * @param {PathItem[]} strokeItems - collectGraphPaths() の戻り値
     * @returns {Object[]} {item, strokeWidth, strokeJoin, strokeMiterLimit, strokeDashes, strokeCap} の配列
     */
    function saveStrokeSnapshots(strokeItems) {
        var strokeSnapshots = [];
        for (var i = 0; i < strokeItems.length; i++) {
            var strokeItem = strokeItems[i];
            strokeSnapshots.push({
                item: strokeItem,
                strokeWidth: strokeItem.strokeWidth,
                strokeJoin: strokeItem.strokeJoin,
                strokeMiterLimit: strokeItem.strokeMiterLimit,
                strokeDashes: strokeItem.strokeDashes,
                strokeCap: strokeItem.strokeCap
            });
        }
        return strokeSnapshots;
    }

    /**
     * 控えた線の設定に戻す
     * @param {Object[]} strokeSnapshots - saveStrokeSnapshots() の戻り値
     * @param {boolean} includeDashes - 破線と線端も戻すなら true（線幅・角の形状・比率だけなら false）
     * @returns {void}
     */
    function restoreStrokeSnapshots(strokeSnapshots, includeDashes) {
        for (var i = 0; i < strokeSnapshots.length; i++) {
            var snapshot = strokeSnapshots[i];
            /* ロック中などで戻せなくても、残りは続ける / keep going when one item refuses */
            try {
                snapshot.item.strokeWidth = snapshot.strokeWidth;
                snapshot.item.strokeJoin = snapshot.strokeJoin;
                snapshot.item.strokeMiterLimit = snapshot.strokeMiterLimit;
                if (includeDashes) {
                    snapshot.item.strokeDashes = snapshot.strokeDashes;
                    snapshot.item.strokeCap = snapshot.strokeCap;
                }
            } catch (e) { $.writeln("restoreStrokeSnapshots: " + e); }
        }
        app.redraw();
    }

    /**
     * パスに、破線（STROKE_DASH_PATTERN）・丸型線端・［コーナーやパス先端に破線の先端を整列］を設定する。
     * 整列は DOM に無いので線の設定のアクションで入れ、アクションが既定値に戻す線幅・角の形状・比率は控えた値に戻す。
     * 破線と線端は DOM でも確かめて入れ直す
     * @param {PathItem[]} strokeItems - collectGraphPaths() の戻り値
     * @returns {boolean} 整列まで設定できたら true
     */
    function applyDashSettings(strokeItems) {
        var strokeSnapshots = saveStrokeSnapshots(strokeItems); /* アクションの前の線幅・角の形状・比率 / weight, join and miter before the action */
        var isAligned = runOnItems(strokeItems, function () {
            return runTemporaryAction(buildDashActionSource(strokeSnapshots[0].strokeWidth), DASH_ACTION_SET_NAME, DASH_ACTION_NAME);
        }) === true;
        restoreStrokeSnapshots(strokeSnapshots, false);
        for (var i = 0; i < strokeItems.length; i++) {
            try {
                if (String(strokeItems[i].strokeDashes) !== String(STROKE_DASH_PATTERN)) strokeItems[i].strokeDashes = STROKE_DASH_PATTERN;
                if (strokeItems[i].strokeCap !== StrokeCap.ROUNDENDCAP) strokeItems[i].strokeCap = StrokeCap.ROUNDENDCAP;
            } catch (e) { $.writeln("applyDashSettings: " + e); }
        }
        app.redraw();
        return isAligned;
    }

    /**
     * 破線・丸型線端・［コーナーやパス先端に破線の先端を整列］を設定する、線の設定（ai_plugin_setStroke）の一時アクションを作る。
     * 省いたパラメーターは既定値に戻るので、すべて書く（線幅・角の形状・比率はあとで DOM で戻す。矢印はなし、線の位置は中央になる）
     * @param {number} strokeWidth - 線幅（pt）
     * @returns {string} アクション定義のテキスト
     */
    function buildDashActionSource(strokeWidth) {
        var actionLines = ["/version 3"]
            .concat(buildActionNameLines("", DASH_ACTION_SET_NAME))
            .concat(["/isOpen 1", "/actionCount 1", "/action-1 {"])
            .concat(buildActionNameLines("\t", DASH_ACTION_NAME))
            .concat(["\t/keyIndex 0", "\t/colorIndex 0", "\t/isOpen 1", "\t/eventCount 1", "\t/event-1 {",
                "\t\t/useRulersIn1stQuadrant 0", "\t\t/internalName (ai_plugin_setStroke)"])
            .concat(buildActionNameLines("\t\t", "線を設定", "localizedName"))
            .concat(["\t\t/isOpen 0", "\t\t/isOn 1", "\t\t/hasDialog 0", "\t\t/parameterCount " + (10 + STROKE_DASH_PATTERN.length)]);
        var paramIndex = 0;

        /**
         * パラメーターを1つ足す
         * @param {number} paramKey - パラメーターキー
         * @param {string[]} bodyLines - /type から後の行（字下げなし）
         * @returns {void}
         */
        function addParam(paramKey, bodyLines) {
            paramIndex++;
            actionLines.push("\t\t/parameter-" + paramIndex + " {", "\t\t\t/key " + paramKey, "\t\t\t/showInPalette 4294967295");
            for (var i = 0; i < bodyLines.length; i++) actionLines.push("\t\t\t" + bodyLines[i]);
            actionLines.push("\t\t}");
        }

        /**
         * 列挙パラメーターの本文を作る
         * @param {string} displayName - 表示名
         * @param {number} enumValue - 値
         * @returns {string[]} 本文の行
         */
        function enumBody(displayName, enumValue) {
            return ["/type (enumerated)"].concat(buildActionNameLines("", displayName), ["/value " + enumValue]);
        }

        addParam(STROKE_KEY_WIDTH, ["/type (unit real)", "/value " + formatActionReal(strokeWidth), "/unit " + ACTION_UNIT_POINT]);
        addParam(STROKE_KEY_CAP, enumBody("丸型線端", 1));
        addParam(STROKE_KEY_MITER, ["/type (real)", "/value 10.0"]);
        addParam(STROKE_KEY_JOIN, enumBody("マイター結合", 0));
        addParam(STROKE_KEY_DASH_COUNT, ["/type (integer)", "/value " + STROKE_DASH_PATTERN.length]);
        for (var d = 0; d < STROKE_DASH_PATTERN.length; d++) {
            addParam(STROKE_KEY_DASH_1 + d, ["/type (unit real)", "/value " + formatActionReal(STROKE_DASH_PATTERN[d]), "/unit " + ACTION_UNIT_POINT]);
        }
        addParam(STROKE_KEY_DASH_ADJUST, ["/type (boolean)", "/value 1"]);
        /* 矢印は「[なし]」 / no arrowheads */
        addParam(STROKE_KEY_ARROW_1, ["/type (ustring)"].concat(buildActionNameLines("", "[なし]", "value")));
        addParam(STROKE_KEY_ARROW_2, ["/type (ustring)"].concat(buildActionNameLines("", "[なし]", "value")));
        addParam(STROKE_KEY_TIP_ALIGN, enumBody("パスの終点に配置", 0));
        addParam(STROKE_KEY_ALIGN, enumBody("中央", 0));
        actionLines.push("\t}", "}", "");
        return actionLines.join(String.fromCharCode(13));
    }

    /**
     * アクション定義の実数の書き方にする（整数でも「.0」を付ける）
     * @param {number} value - 数値
     * @returns {string} 「1.0」「0.5」の形の文字列
     */
    function formatActionReal(value) {
        var realText = String(Math.round(value * 10000) / 10000);
        return (realText.indexOf(".") < 0) ? realText + ".0" : realText;
    }

    /**
     * パスを選択して、楕円のライブシェイプの角度を入れる一時アクション（楕円形のシェイププロパティ）を実行し、選択を戻す。
     * 楕円でないパスには効かない
     * @param {PathItem[]} ellipsePaths - パス
     * @param {number} angle - 角度（度）
     * @returns {void}
     */
    function setEllipseAngle(ellipsePaths, angle) {
        if (ellipsePaths.length === 0) return; /* 選択が空のままアクションを流さない / do not run the action on an empty selection */
        runOnItems(ellipsePaths, function () {
            runTemporaryAction(buildEllipseAngleActionSource(angle), ELLIPSE_ACTION_SET_NAME, ELLIPSE_ACTION_NAME);
        });
    }

    /**
     * 楕円のライブシェイプの角度を BBAccumRotation タグから読む。
     * 角度は DOM に無いが、パネルの角度がこのタグ（ラジアン）に入る。0° の楕円にはタグが付かない
     * @param {PathItem} pathItem - パス
     * @returns {number} 角度（度）。タグが無ければ 0
     */
    function readEllipseAngle(pathItem) {
        var rotationTag = findItemByName(pathItem.tags, "BBAccumRotation");
        return rotationTag ? Number(rotationTag.value) * 180 / Math.PI : 0;
    }

    /**
     * 楕円の角度がまだ指定の角度になっていないパスを集める
     * @param {PathItem[]} graphPaths - パス
     * @param {number} angle - 角度（度）
     * @returns {PathItem[]} 角度を入れるパス
     */
    function collectPathsNotAtAngle(graphPaths, angle) {
        var anglePaths = [];
        for (var i = 0; i < graphPaths.length; i++) {
            if (Math.abs(readEllipseAngle(graphPaths[i]) - angle) > ELLIPSE_ANGLE_TOLERANCE) anglePaths.push(graphPaths[i]);
        }
        return anglePaths;
    }

    /**
     * 楕円のライブシェイプの角度を入れる一時アクション（ai_liveshape_ellipse）を作る
     * @param {number} angle - 角度（度）
     * @returns {string} アクション定義のテキスト
     */
    function buildEllipseAngleActionSource(angle) {
        return ["/version 3"]
            .concat(buildActionNameLines("", ELLIPSE_ACTION_SET_NAME))
            .concat(["/isOpen 1", "/actionCount 1", "/action-1 {"])
            .concat(buildActionNameLines("\t", ELLIPSE_ACTION_NAME))
            .concat(["\t/keyIndex 0", "\t/colorIndex 0", "\t/isOpen 1", "\t/eventCount 1", "\t/event-1 {",
                "\t\t/useRulersIn1stQuadrant 0", "\t\t/internalName (ai_liveshape_ellipse)"])
            .concat(buildActionNameLines("\t\t", "楕円形のシェイププロパティ", "localizedName"))
            .concat(["\t\t/isOpen 1", "\t\t/isOn 1", "\t\t/hasDialog 0", "\t\t/parameterCount 3",
                /* shap / type：角度の項目 / which ellipse property to set (the angle) */
                "\t\t/parameter-1 {", "\t\t\t/key 1936220528", "\t\t\t/showInPalette 4294967295", "\t\t\t/type (enumerated)",
                "\t\t\t/name [ 0", "", "\t\t\t]", "\t\t\t/value 9", "\t\t}",
                "\t\t/parameter-2 {", "\t\t\t/key 1954115685", "\t\t\t/showInPalette 4294967295", "\t\t\t/type (enumerated)",
                "\t\t\t/name [ 0", "", "\t\t\t]", "\t\t\t/value 6", "\t\t}",
                /* angl：角度 / angle */
                "\t\t/parameter-3 {", "\t\t\t/key 1634625388", "\t\t\t/showInPalette 4294967295", "\t\t\t/type (unit real)",
                "\t\t\t/value " + formatActionReal(angle), "\t\t\t/unit 591490663", "\t\t}",
                "\t}", "}", ""])
            .join(String.fromCharCode(13));
    }

    /**
     * パスを選択して［パスの方向反転］を実行し、選択を戻す
     * @param {PathItem[]} targetPaths - パス
     * @returns {void}
     */
    function reversePathDirections(targetPaths) {
        runOnItems(targetPaths, function () {
            app.executeMenuCommand("Reverse Path Direction");
        });
    }

    /**
     * 項目を選択してから処理を実行し、選択を戻して再描画する（アクション・メニューコマンドは選択に掛かるため）
     * @param {PageItem[]} targetItems - 選択する項目
     * @param {Function} selectionOperation - 実行する処理
     * @returns {*} 処理の戻り値（失敗したら undefined）
     */
    function runOnItems(targetItems, selectionOperation) {
        var doc = app.activeDocument;
        var savedSelection = doc.selection;
        var operationResult;
        /* ロック中の項目は選択に代入すると例外になる / assigning locked items to the selection throws */
        try {
            doc.selection = targetItems;
            operationResult = selectionOperation();
        } catch (e) {
            $.writeln("runOnItems: " + e);
        }
        restoreSelection(doc, savedSelection);
        app.redraw();
        return operationResult;
    }

    /**
     * 控えた選択に戻す（戻せなくても続ける）
     * @param {Document} doc - ドキュメント
     * @param {*} savedSelection - 控えた doc.selection
     * @returns {void}
     */
    function restoreSelection(doc, savedSelection) {
        try {
            if (savedSelection instanceof Array) doc.selection = savedSelection;
            else if (savedSelection && savedSelection.select) savedSelection.select();
        } catch (e) { /* 選択を戻せなくても処理は済んでいる / the work is already done */ }
    }

    /**
     * 名前の衝突を避けた一意な名前を作る（"名前", "名前 1", "名前 2" …）
     * @param {string} baseName - 元の名前
     * @param {Object} namedCollection - 名前の重複を調べるコレクション（getByName を持つ）
     * @returns {string} 使われていない名前
     */
    function uniqueName(baseName, namedCollection) {
        var candidateName = baseName;
        for (var suffix = 1; findItemByName(namedCollection, candidateName); suffix++) {
            candidateName = baseName + " " + suffix;
        }
        return candidateName;
    }

    /**
     * コレクションから名前で項目を探す（グラデーション・グラフィックスタイル・レイヤー・タグ）
     * @param {Object} namedCollection - getByName を持つコレクション
     * @param {string} itemName - 探す名前
     * @returns {Object|null} 見つかった項目。無ければ null
     */
    function findItemByName(namedCollection, itemName) {
        /* getByName は見つからないと例外 / getByName throws when the name is missing */
        try {
            return namedCollection.getByName(itemName);
        } catch (e) {
            return null;
        }
    }

    // =========================================
    // ［パスに沿って…］の線のスタイル / Along-stroke gradient style
    // =========================================

    /**
     * 線にグラデーションが無いパスがあるかを返す
     * @param {PathItem[]} graphPaths - パス
     * @returns {boolean} 1つでもあれば true
     */
    function hasPathWithoutGradientStroke(graphPaths) {
        for (var i = 0; i < graphPaths.length; i++) {
            if (!hasGradientStroke(graphPaths[i])) return true;
        }
        return false;
    }

    /**
     * ［パスに沿ってグラデーションを適用］の線のグラフィックスタイルを返す。
     * ドキュメントにあればそれを使い（AI ファイルは開かない）、無ければスクリプトと同じフォルダーの AI ファイルから取り込む
     * @param {Document} doc - 対象ドキュメント
     * @returns {GraphicStyle|null} グラフィックスタイル。用意できなければ警告して null
     */
    function getStrokeGradientStyle(doc) {
        var strokeGradientStyle = findItemByName(doc.graphicStyles, STROKE_GRADIENT_STYLE_NAME);
        if (strokeGradientStyle) return strokeGradientStyle;
        if (!importStylesFromFile(doc)) return null; /* importStylesFromFile が警告済み / already warned */
        strokeGradientStyle = findItemByName(doc.graphicStyles, STROKE_GRADIENT_STYLE_NAME);
        if (!strokeGradientStyle) alert(getLabel("alert.styleNotFound", { styleName: STROKE_GRADIENT_STYLE_NAME }));
        return strokeGradientStyle;
    }

    /**
     * グラフィックスタイルを適用し、スタイルで変わる不透明度・描画モードを元に戻す（塗りはスタイルどおりなし）。
     * 適用できなくても例外にしない（呼び出し元は線がグラデーションになったかで判断する）
     * @param {GraphicStyle} graphicStyle - 適用するグラフィックスタイル
     * @param {PathItem} pathItem - パス
     * @returns {void}
     */
    function applyStyleKeepingOpacity(graphicStyle, pathItem) {
        var originalOpacity = pathItem.opacity;
        var originalBlendingMode = pathItem.blendingMode;
        try {
            graphicStyle.applyTo(pathItem);
            pathItem.opacity = originalOpacity;
            pathItem.blendingMode = originalBlendingMode;
        } catch (e) {
            $.writeln("applyStyleKeepingOpacity: " + e);
        }
    }

    // =========================================
    // スタイルの取り込み / Import styles
    // =========================================

    /**
     * グラフィックスタイルを読み込む AI ファイルを返す（スクリプトと同じフォルダーの STYLE_SOURCE_FILE_NAME）
     * @returns {File} AI ファイル（無いこともある）
     */
    function getStyleSourceFile() {
        return new File(new File($.fileName).parent.fsName + "/" + STYLE_SOURCE_FILE_NAME);
    }

    /**
     * スクリプトと同じフォルダーの AI ファイルからグラフィックスタイルを取り込む。
     * ファイルを開いてアートボード内をコピーし、取り込み先に貼り付けてすぐ消す（グラフィックスタイルだけが残る）
     * @param {Document} destinationDoc - 取り込み先のドキュメント
     * @returns {boolean} 取り込めたら true。ファイルが無いか開けなければ警告して false
     */
    function importStylesFromFile(destinationDoc) {
        var styleFile = getStyleSourceFile();
        if (!styleFile.exists) {
            alert(getLabel("alert.fileNotFound", { filePath: styleFile.fsName }));
            return false;
        }
        /* 開けないファイルは Illustrator の例外になる / app.open throws when the file cannot be opened */
        try {
            copyArtboardFromStyleFile(styleFile);
        } catch (e) {
            app.activeDocument = destinationDoc;
            alert(getLabel("alert.openFailed", { filePath: styleFile.fsName }) + "\n" + e);
            return false;
        }
        app.activeDocument = destinationDoc;
        pasteAndDiscard(destinationDoc);
        return true;
    }

    /**
     * スタイルの AI ファイルを開き、作業アートボード内をコピーする。
     * スクリプトが開いたときだけ保存せずに閉じる（すでに開いていたものは閉じない）
     * @param {File} styleFile - スタイルの AI ファイル
     * @returns {void}
     */
    function copyArtboardFromStyleFile(styleFile) {
        /* 開いているファイルを app.open しても手前に出るだけで、ドキュメントの数は変わらない
           Opening a file that is already open only brings it to the front, so the document count stays the same */
        var documentCountBefore = app.documents.length;
        var styleSourceDoc = app.open(styleFile);
        var wasAlreadyOpen = (app.documents.length === documentCountBefore);

        var selectionBeforeCopy = styleSourceDoc.selection;
        app.executeMenuCommand("selectallinartboard");
        app.executeMenuCommand("copy");
        if (wasAlreadyOpen) restoreSelection(styleSourceDoc, selectionBeforeCopy);
        else styleSourceDoc.close(SaveOptions.DONOTSAVECHANGES);
    }

    /**
     * 取り込み用の一時レイヤーを返す（無ければ作る）。ロックと非表示は外す
     * @param {Document} destinationDoc - 取り込み先のドキュメント
     * @returns {Layer} 一時レイヤー
     */
    function getOrCreateImportLayer(destinationDoc) {
        var importLayer = findItemByName(destinationDoc.layers, IMPORT_LAYER_NAME);
        if (!importLayer) {
            importLayer = destinationDoc.layers.add();
            importLayer.name = IMPORT_LAYER_NAME;
        }
        importLayer.locked = false;
        importLayer.visible = true;
        return importLayer;
    }

    /**
     * 配列に同じ DOM の参照が入っているか
     * @param {Array} referenceList - 調べる配列
     * @param {Object} targetReference - 探す参照
     * @returns {boolean} 入っていれば true
     */
    function containsReference(referenceList, targetReference) {
        for (var i = 0; i < referenceList.length; i++) {
            if (referenceList[i] === targetReference) return true;
        }
        return false;
    }

    /**
     * レイヤーとサブレイヤーをすべて集める（親が先、子が後）
     * @param {Document|Layer} layerContainer - 集めるレイヤーの親
     * @param {Layer[]} layerList - 追加先の配列
     * @returns {Layer[]} layerList
     */
    function collectLayersDeep(layerContainer, layerList) {
        for (var i = 0; i < layerContainer.layers.length; i++) {
            layerList.push(layerContainer.layers[i]);
            collectLayersDeep(layerContainer.layers[i], layerList);
        }
        return layerList;
    }

    /**
     * クリップボードの中身を取り込み先に貼り付け、すぐに消す（グラフィックスタイルだけがドキュメントに残る）。
     * ［コピー元のレイヤーにペースト］がオンだと一時レイヤー以外にも入るので、一時レイヤーの外に貼り付いたものと、
     * 貼り付けで増えたレイヤー・サブレイヤーも消す。最後に貼り付ける前の選択に戻す
     * @param {Document} destinationDoc - 取り込み先のドキュメント
     * @returns {void}
     */
    function pasteAndDiscard(destinationDoc) {
        var selectionBeforePaste = destinationDoc.selection;
        var activeLayerBeforePaste = destinationDoc.activeLayer;
        var layersBeforePaste = collectLayersDeep(destinationDoc, []);

        var importLayer = getOrCreateImportLayer(destinationDoc);
        destinationDoc.activeLayer = importLayer;
        /* 選択を残したまま貼り付けると、選択中のものや文字が置き換わることがある / Pasting over a selection can replace the selected items or text */
        destinationDoc.selection = null;
        app.executeMenuCommand("paste");

        /* 一時レイヤーのものはレイヤーごと消えるので、外に貼り付いたものだけ消す / Items on the temporary layer go with it; remove only the ones pasted elsewhere */
        var pastedItems = destinationDoc.selection;
        if (pastedItems && pastedItems.typename !== "TextRange") {
            for (var i = pastedItems.length - 1; i >= 0; i--) {
                if (pastedItems[i].layer !== importLayer) pastedItems[i].remove();
            }
        }

        /* 子から先に消す。最後の1枚のレイヤーは消せない / Remove children first; the last top-level layer cannot be removed */
        var layersAfterPaste = collectLayersDeep(destinationDoc, []);
        for (var j = layersAfterPaste.length - 1; j >= 0; j--) {
            var candidateLayer = layersAfterPaste[j];
            if (candidateLayer !== importLayer && containsReference(layersBeforePaste, candidateLayer)) continue;
            if (candidateLayer.parent === destinationDoc && destinationDoc.layers.length <= 1) continue;
            candidateLayer.locked = false;
            candidateLayer.remove();
        }

        /* 作業中のレイヤーと選択を戻す（このあとの破線・方向反転は選択に掛ける）
           Restore the active layer and the selection; the dash and reverse steps work on the selection */
        try { destinationDoc.activeLayer = activeLayerBeforePaste; } catch (e) { /* 消えたレイヤーなら戻さない / the layer is gone */ }
        destinationDoc.selection = null;
        restoreSelection(destinationDoc, selectionBeforePaste);
    }

    // =========================================
    // カラーの表示 / Color display
    // =========================================

    /**
     * 数値を小数第1位で丸めた文字列にする（.0 は付けない）
     * @param {number} value - 数値
     * @returns {string} 表示用の文字列
     */
    function formatNumber(value) {
        return String(Math.round(value * 10) / 10);
    }

    /**
     * カラーの値を文字列にする（例「C0 M50 Y100 K0」「R255 G0 B0」「K50」、スウォッチは名前と濃度）
     * @param {Color} color - カラー
     * @returns {string} 表示用の文字列
     */
    function describeColor(color) {
        try {
            switch (color.typename) {
                case "CMYKColor":
                    return "C" + formatNumber(color.cyan) + " M" + formatNumber(color.magenta) +
                        " Y" + formatNumber(color.yellow) + " K" + formatNumber(color.black);
                case "RGBColor":
                    return "R" + formatNumber(color.red) + " G" + formatNumber(color.green) + " B" + formatNumber(color.blue);
                case "GrayColor":
                    return "K" + formatNumber(color.gray);
                case "LabColor":
                    return "L" + formatNumber(color.l) + " a" + formatNumber(color.a) + " b" + formatNumber(color.b);
                case "SpotColor":
                    /* グローバルプロセスカラーも SpotColor で返る / global process colors also come back as SpotColor */
                    return color.spot.name + (color.tint < 100 ? " " + formatNumber(color.tint) + "%" : "");
                case "NoColor":
                    return getLabel("colorText.none");
            }
        } catch (e) { /* 値を読めない / values are unreadable */ }
        return getLabel("colorText.unknown");
    }

    /**
     * カラーを画面表示用の RGB（0〜255）にする
     * @param {Color} color - カラー
     * @returns {number[]|null} [R, G, B]（変換できなければ null）
     */
    function toScreenRgb(color) {
        try {
            switch (color.typename) {
                case "RGBColor":
                    return [color.red, color.green, color.blue];
                case "CMYKColor":
                    return app.convertSampleColor(ImageColorSpace.CMYK, [color.cyan, color.magenta, color.yellow, color.black],
                        ImageColorSpace.RGB, ColorConvertPurpose.defaultpurpose);
                case "GrayColor":
                    return app.convertSampleColor(ImageColorSpace.GrayScale, [color.gray],
                        ImageColorSpace.RGB, ColorConvertPurpose.defaultpurpose);
                case "LabColor":
                    return app.convertSampleColor(ImageColorSpace.LAB, [color.l, color.a, color.b],
                        ImageColorSpace.RGB, ColorConvertPurpose.defaultpurpose);
                case "SpotColor":
                    var baseRgb = toScreenRgb(color.spot.color);
                    if (!baseRgb) return null;
                    /* 濃度の分だけ白に寄せる / lighten toward white by the tint */
                    var tintRatio = color.tint / 100;
                    return [
                        255 - (255 - baseRgb[0]) * tintRatio,
                        255 - (255 - baseRgb[1]) * tintRatio,
                        255 - (255 - baseRgb[2]) * tintRatio
                    ];
            }
        } catch (e) { /* 変換できない / cannot convert */ }
        return null;
    }

    /**
     * 標準のカラーピッカーでカラーを選び直す
     * @param {Color} currentColor - 今のカラー
     * @returns {Color|null} 選んだカラー（キャンセル・同じ色・ピッカーが受け付けない色なら null）
     */
    function pickColor(currentColor) {
        var pickedColor;
        /* スウォッチのカラーなど、ピッカーが受け付けない色では例外になることがある / the picker may refuse some colors, such as swatch colors */
        try {
            pickedColor = app.showColorPicker(currentColor);
        } catch (e) {
            return null;
        }
        /* キャンセルでは渡した色がそのまま返る / Cancel returns the color that was passed in */
        if (!pickedColor || describeColor(pickedColor) === describeColor(currentColor)) return null;
        return pickedColor;
    }

    /**
     * 見本とカラーの文字を、カラーに合わせて描き直す
     * @param {Group} colorChip - addColorChip() の見本
     * @param {StaticText} colorText - カラーの値の文字
     * @param {Color} color - カラー
     * @returns {void}
     */
    function showChipColor(colorChip, colorText, color) {
        colorText.text = describeColor(color);
        colorChip.rgbValues = toScreenRgb(color);
        /* group には notify() が無いので、隠して再表示して描き直す / groups have no notify(), so hide and show to redraw */
        colorChip.hide();
        colorChip.show();
    }

    /**
     * カラーの見本を足す（変換できない色は斜線）。色は .rgbValues を書き換えて描き直す
     * @param {Group} chipRow - 追加先の行
     * @param {number[]|null} rgbValues - [R, G, B]（0〜255）
     * @returns {Group} 見本
     */
    function addColorChip(chipRow, rgbValues) {
        var colorChip = chipRow.add("group");
        colorChip.preferredSize = [COLOR_CHIP_SIZE, COLOR_CHIP_SIZE];
        colorChip.minimumSize = [COLOR_CHIP_SIZE, COLOR_CHIP_SIZE];
        colorChip.maximumSize = [COLOR_CHIP_SIZE, COLOR_CHIP_SIZE];
        colorChip.rgbValues = rgbValues;
        var frameColor = isDarkUI() ? [1, 1, 1, 0.35] : [0, 0, 0, 0.35];
        colorChip.onDraw = function () {
            var chipGraphics = colorChip.graphics;
            var chipWidth = colorChip.size.width;
            var chipHeight = colorChip.size.height;
            var chipRgb = colorChip.rgbValues;
            var framePen = chipGraphics.newPen(chipGraphics.PenType.SOLID_COLOR, frameColor, 1);
            if (chipRgb) {
                chipGraphics.newPath();
                chipGraphics.rectPath(0, 0, chipWidth, chipHeight);
                chipGraphics.fillPath(chipGraphics.newBrush(chipGraphics.BrushType.SOLID_COLOR,
                    [chipRgb[0] / 255, chipRgb[1] / 255, chipRgb[2] / 255, 1]));
            } else {
                chipGraphics.newPath();
                chipGraphics.moveTo(chipWidth, 0);
                chipGraphics.lineTo(0, chipHeight);
                chipGraphics.strokePath(framePen);
            }
            chipGraphics.newPath();
            chipGraphics.rectPath(0.5, 0.5, chipWidth - 1, chipHeight - 1);
            chipGraphics.strokePath(framePen);
        };
        return colorChip;
    }

    // =========================================
    // ダイアログUI / Dialog UI
    // =========================================

    /**
     * ［線のグラフ］のダイアログを表示する（ベース・アクセントのカラー、アクセントの割合、線幅）。入力に合わせて onPreview で反映する
     * @param {Object} dialogSetup - 表示の設定
     * @param {{label: string, color: Color}[]} dialogSetup.colorChoices - カラーの行（見本のクリックで選び直すと .color を書き換える）
     * @param {number} dialogSetup.initialAccent - アクセントの割合の初期値
     * @param {number} dialogSetup.initialStrokeWidth - 線幅の初期値（pt）
     * @param {boolean} dialogSetup.initialReverse - ［方向反転］の初期値
     * @param {function(Object): void} dialogSetup.onPreview - 使える値が入力されるたびに {accentPercent, strokeWidth} で呼ぶ
     * @param {function(boolean): void} dialogSetup.onReverseChange - ［方向反転］を切り替えるたびにチェックの状態で呼ぶ
     * @returns {{accentPercent: number, strokeWidth: number}|null} アクセントの割合と線幅（pt）。キャンセルなら null
     */
    function showStrokeGraphDialog(dialogSetup) {
        var graphDialog = new Window("dialog", getLabel("dialog.title"));
        setupWindow(graphDialog);

        var accentInput = addColorPanel(graphDialog, dialogSetup, refreshPreview);
        /* 線幅は環境設定の線の単位で表示する / show the weight in the stroke unit preference */
        var strokeUnit = getUnitInfo("strokeUnits");
        var strokeWidthInput = addStrokePanel(graphDialog, dialogSetup, strokeUnit, refreshPreview);

        var buttonRow = addButtonRow(graphDialog);
        buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var okButton = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });

        /**
         * 入力欄の値を読む（使えない値なら null）
         * @returns {{accentPercent: number, strokeWidth: number}|null} アクセントの割合と線幅（pt）
         */
        function readGraphValues() {
            var accentPercent = parseFloat(accentInput.text);
            var strokeWidth = unitToPt(parseFloat(strokeWidthInput.text), strokeUnit);
            if (!areBoundariesValid([100 - accentPercent])) return null;
            if (isNaN(strokeWidth) || strokeWidth <= 0) return null;
            return { accentPercent: accentPercent, strokeWidth: strokeWidth };
        }

        /**
         * 入力した値をプレビューに反映する（使えない値のあいだは前の表示のまま）
         * @returns {void}
         */
        function refreshPreview() {
            var graphValues = readGraphValues();
            if (graphValues) dialogSetup.onPreview(graphValues);
        }

        okButton.onClick = function () {
            if (!readGraphValues()) {
                alert(getLabel("alert.invalidValues"));
                return;
            }
            graphDialog.close(1);
        };

        refreshPreview();
        alignRightOnlyButtonRow(buttonRow);
        addVersionFooter(graphDialog);
        prepareDialogWindow(graphDialog, SCRIPT_NAME);
        if (graphDialog.show() !== 1) return null;
        return readGraphValues();
    }

    /**
     * ［カラー］パネル（ベース・アクセントの行とアクセントの割合）を足す
     * @param {Window} graphDialog - ダイアログボックス
     * @param {Object} dialogSetup - showStrokeGraphDialog() の表示の設定
     * @param {Function} onInput - 値やカラーが変わったときに呼ぶ関数
     * @returns {EditText} アクセントの割合の入力欄
     */
    function addColorPanel(graphDialog, dialogSetup, onInput) {
        var colorPanel = graphDialog.add("panel", undefined, getLabel("panel.color"));
        setupPanel(colorPanel, COLOR_PANEL_SPACING);
        for (var i = 0; i < dialogSetup.colorChoices.length; i++) {
            addColorChoiceRow(colorPanel, dialogSetup.colorChoices[i], FIELD_LABEL_WIDTH, onInput);
        }
        var accentInput = addSteppedField(colorPanel, {
            label: labelText("fieldLabel.accentPercent"),
            labelWidth: FIELD_LABEL_WIDTH,
            text: formatStepperNumber(dialogSetup.initialAccent) + ACCENT_FIELD_OPTIONS.unit,
            characters: FIELD_CHARACTERS,
            step: ACCENT_FIELD_OPTIONS.step,
            min: ACCENT_FIELD_OPTIONS.min,
            max: ACCENT_FIELD_OPTIONS.max,
            unit: ACCENT_FIELD_OPTIONS.unit,
            onStep: onInput
        });
        accentInput.helpTip = getLabel("tooltip.accentPercent");
        appendOnChange(accentInput, onInput);
        return accentInput;
    }

    /**
     * ［線］パネル（線幅と［方向反転］）を足す
     * @param {Window} graphDialog - ダイアログボックス
     * @param {Object} dialogSetup - showStrokeGraphDialog() の表示の設定
     * @param {{label: string, pointsPerUnit: number}} strokeUnit - 線の単位（getUnitInfo("strokeUnits")）
     * @param {Function} onInput - 線幅が変わったときに呼ぶ関数
     * @returns {EditText} 線幅の入力欄
     */
    function addStrokePanel(graphDialog, dialogSetup, strokeUnit, onInput) {
        var strokePanel = graphDialog.add("panel", undefined, getLabel("panel.stroke"));
        setupPanel(strokePanel, 6);
        var strokeWidthInput = addSteppedField(strokePanel, {
            label: labelText("fieldLabel.strokeWidth"),
            labelWidth: FIELD_LABEL_WIDTH,
            text: formatStepperNumber(ptToUnit(dialogSetup.initialStrokeWidth, strokeUnit)) + " " + strokeUnit.label,
            characters: FIELD_CHARACTERS,
            step: WEIGHT_FIELD_OPTIONS.step,
            min: WEIGHT_FIELD_OPTIONS.min,
            max: WEIGHT_FIELD_OPTIONS.max,
            unit: " " + strokeUnit.label,
            onStep: onInput
        });
        appendOnChange(strokeWidthInput, onInput);

        /* 方向反転（切り替えるとその場で反転する）。左端を線幅の入力欄にそろえる（項目名・間隔・∧∨の幅だけ空ける）
           Reverse direction, applied right away; its left edge lines up with the weight field */
        var reverseRow = strokePanel.add("group");
        setupRow(reverseRow, "left", 0);
        reverseRow.margins = [FIELD_LABEL_WIDTH + STEPPER_FIELD_SPACING + STEPPER_SIDE_MARGIN + STEPPER_BUTTON_WIDTH, REVERSE_ROW_TOP_GAP, 0, 0];
        var reverseCheckbox = reverseRow.add("checkbox", undefined, getLabel("checkbox.reverse"));
        reverseCheckbox.value = dialogSetup.initialReverse;
        reverseCheckbox.helpTip = getLabel("tooltip.reverse");
        reverseCheckbox.onClick = function () {
            dialogSetup.onReverseChange(reverseCheckbox.value);
        };
        return strokeWidthInput;
    }

    /**
     * カラーの行（項目名・見本・カラーの値）を足す。見本のクリックでカラーを選び直す
     * @param {Panel} colorPanel - 追加先のパネル
     * @param {{label: string, color: Color}} colorChoice - 項目名（コロン込み）とカラー（選び直すと .color を書き換える）
     * @param {number} labelWidth - 項目名の幅
     * @param {Function} onColorChanged - カラーを選び直したときに呼ぶ関数
     * @returns {void}
     */
    function addColorChoiceRow(colorPanel, colorChoice, labelWidth, onColorChanged) {
        var choiceRow = colorPanel.add("group");
        setupRow(choiceRow, "left", COLOR_LABEL_CHIP_GAP); /* コロンのあとに半角ほど空ける / about a half-width space after the colon */
        var choiceLabel = choiceRow.add("statictext", undefined, colorChoice.label);
        choiceLabel.preferredSize.width = labelWidth;
        choiceLabel.justify = "right";
        /* 見本と値も少し離す / keep a gap between the chip and its value */
        var chipGroup = choiceRow.add("group");
        setupRow(chipGroup, "left", COLOR_CHIP_TEXT_GAP);
        var colorChip = addColorChip(chipGroup, toScreenRgb(colorChoice.color));
        colorChip.helpTip = getLabel("tooltip.colorChip");
        var colorText = chipGroup.add("statictext", undefined, describeColor(colorChoice.color));
        colorText.preferredSize.width = COLOR_TEXT_WIDTH;
        colorChip.addEventListener("click", function () {
            var pickedColor = pickColor(colorChoice.color);
            if (!pickedColor) return;
            colorChoice.color = pickedColor;
            showChipColor(colorChip, colorText, pickedColor);
            onColorChanged();
        });
    }

    /**
     * 入力欄の確定時の処理に、あとから処理を足す（StepperButtons の onChange で値をそろえたあとに呼ぶ）
     * @param {EditText} numberInput - addSteppedField() で作った入力欄
     * @param {Function} afterChange - 足す処理
     * @returns {void}
     */
    function appendOnChange(numberInput, afterChange) {
        var baseOnChange = numberInput.onChange;
        numberInput.onChange = function () {
            if (baseOnChange) baseOnChange();
            afterChange();
        };
    }

})();
