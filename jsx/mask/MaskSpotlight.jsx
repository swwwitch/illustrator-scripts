#target illustrator
#targetengine "MaskSpotlightEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.MaskSpotlight
Meta-Default-language=ja
Name=マスクした複製で、ぼかし・スポットライト・ルーペ・部分拡大をつくる
Name[en]=Build a blur, a spotlight, a loupe or a detail callout from a masked copy
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.1.13
Release-Date=2026-09-20
Tags=mask,マスク
X-com.swwwitch-Script-Name=MaskSpotlight
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/MaskSpotlight.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/MaskSpotlight.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/nfc777dda965d
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/mask/MaskSpotlight.jsx
Description-BEGIN
[ja]
画像またはベクターオブジェクトのグループと、パスを選択して実行すると、アートワークの複製をパスでマスクして、すりガラス風のぼかし、スポットライト、ルーペ、部分拡大をプレビューしながら作ります。
[en]
With an image or a group of vector objects and a path selected, masks a copy of the artwork with the path and builds a frosted-glass blur, a spotlight, a loupe or a detail callout against a live preview.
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
    "Version": "1.1.13",
    "Name": "マスクした複製で、ぼかし・スポットライト・ルーペ・部分拡大をつくる",
    "X-com.swwwitch-Script-Name": "MaskSpotlight",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/MaskSpotlight.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/MaskSpotlight.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/nfc777dda965d",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/mask/MaskSpotlight.jsx"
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

(function() {
    if (!IS_TARGET_APP) return;

    // =========================================
    // 既定値 / Defaults
    // =========================================
    var DEFAULT_BLUR_RADIUS = 10;   /* ぼかし（ガウス）の半径（px） / Gaussian blur radius in px */
    var MAX_BLUR_RADIUS     = 1000; /* ぼかし（ガウス）の上限（px） / maximum blur radius in px */
    var EFFECT_RESOLUTION   = 300;  /* 効果のプレビュー解像度（ppi） / effect preview resolution */

    /* 効果の種類 / Effect modes */
    var EFFECT_NONE         = "none";      /* 何もしない（マスクだけ） / mask only */
    var EFFECT_BLUR_INSIDE  = "inside";    /* マスク内をぼかす / blur inside the mask */
    var EFFECT_BLUR_OUTSIDE = "outside";   /* マスク外をぼかす / blur outside the mask */
    var EFFECT_SPOTLIGHT    = "spotlight"; /* マスク外を暗くする / darken outside the mask */

    /* スポットライトの設定 / Spotlight settings */
    var DEFAULT_SPOTLIGHT_DARKNESS = 50; /* 暗さ（重ねる黒の不透明度）の初期値（%） / default darkness in percent */

    /* ドロップシャドウの設定 / Drop shadow settings */
    var SHADOW_BLEND_MODE       = 1;    /* 描画モード（1＝乗算）。ダイアログでは変更しない / blend mode (1 = Multiply), not exposed in the dialog */
    var DEFAULT_SHADOW_OPACITY  = 50;   /* 不透明度の初期値（%） / default opacity in percent */
    var DEFAULT_SHADOW_OFFSET_X = 5;    /* X軸オフセットの初期値（pt） / default horizontal offset in points */
    var DEFAULT_SHADOW_OFFSET_Y = 5;    /* Y軸オフセットの初期値（pt） / default vertical offset in points */
    var DEFAULT_SHADOW_BLUR     = 8;    /* ぼかしの初期値（pt） / default blur in points */
    var DEFAULT_SHADOW_DARKNESS = 100;  /* 濃さの初期値（%） / default darkness in percent */
    var MAX_SHADOW_OFFSET       = 1000; /* X/Yオフセットの上限（pt） / offset limit in points */
    var MAX_SHADOW_BLUR         = 1000; /* ぼかしの上限（pt） / blur limit in points */

    /* パスファインダー（効果）の「分割」。グループ全体に適用する
       XMLの書式は AiSmartPathfinderPalette.jsx の buildPathfinderXML() と同じ（Command 5 ＝ 分割）
       The Divide option of the Pathfinder effect, in the same XML form as AiSmartPathfinderPalette.jsx */
    var PATHFINDER_DIVIDE_EFFECT =
        '<LiveEffect name="Adobe Pathfinder" isPre="1"><Dict data="I Command 5' +
        ' B ConvertCustom 1 B ExtractUnpainted 0 R Mix 0.5 R Precision 10 B RemovePoints 0' +
        ' R TrapAspect 1 B TrapConvertCustom 1 R TrapMaxTint 1 B TrapReverse 0' +
        ' R TrapThickness 0.25 R TrapTint 0.4 R TrapTintTolerance 0.05">' +
        '<Entry name="DisplayString" value="Divide" valueType="S"/></Dict></LiveEffect>';

    /* 変形（効果）の基準点。3×3グリッドの中央 / The Transform effect's pin point, centre of the 3x3 grid */
    var TRANSFORM_PIN_CENTER = 4;

    /* ルーペの設定 / Loupe settings */
    var DEFAULT_LOUPE_SCALE = 120;  /* 拡大率の初期値（%） / default scale in percent */
    var MIN_LOUPE_SCALE     = 100;  /* 拡大率の下限（%） / minimum scale in percent */
    var MAX_LOUPE_SCALE     = 1000; /* 拡大率の上限（%） / maximum scale in percent */
    var MAX_LOUPE_OFFSET    = 200;  /* X/Yの移動量の上限（マスクサイズ比 %） / offset limit as a share of the mask size */

    /* 「拡大表示のコネクター」の設定。ライブラリーが見つからないときはチェックボックスを出さない
       Zoom connector settings; the checkbox is left out when the library cannot be found */
    var CONNECTOR_LIBRARY_NAME = "graphiclibraryzoomin.ai";   /* グラフィックスタイルのライブラリー（このスクリプトと同じ場所に置く） / graphic style library, kept beside this script */
    var CONNECTOR_STYLE_NAME   = "zoomineffect";              /* 適用するグラフィックスタイルの名前 / name of the graphic style to apply */
    var CONNECTOR_IMPORT_LAYER = "__import_graphic_styles__"; /* 取り込みに使う一時レイヤーの名前 / name of the temporary layer used for the import */

    /* 旧版（v1.1.1 まで）の設定ファイル。最初の1回だけ読み継ぐ / Settings file of v1.1.1 and earlier, read once to carry values over */
    var LEGACY_SETTINGS_FILE_PATH = Folder.userData + "/MaskSpotlight/settings.txt";

    /* プリセット。ドロップダウンに並べる順。ダイアログの全項目をここで決める
       Presets, in the order they appear in the dropdown; each one sets every control */
    var PRESETS = [
        {
            labelKey: "preset.foreground",
            effectMode: EFFECT_BLUR_INSIDE, blurRadius: 10, spotlightDarkness: DEFAULT_SPOTLIGHT_DARKNESS,
            addsStroke: false, addsDropShadow: false, addsConnector: false,
            shadowOpacity: DEFAULT_SHADOW_OPACITY, shadowOffsetX: DEFAULT_SHADOW_OFFSET_X, shadowOffsetY: DEFAULT_SHADOW_OFFSET_Y,
            shadowBlur: DEFAULT_SHADOW_BLUR, shadowDarkness: DEFAULT_SHADOW_DARKNESS,
            addsLoupe: false, duplicatesLoupe: false, scalesLoupeByEffect: false,
            loupeScale: 120, loupeOffsetX: 0, loupeOffsetY: 0
        },
        {
            labelKey: "preset.background",
            effectMode: EFFECT_BLUR_OUTSIDE, blurRadius: 15, spotlightDarkness: DEFAULT_SPOTLIGHT_DARKNESS,
            addsStroke: false, addsDropShadow: false, addsConnector: false,
            shadowOpacity: DEFAULT_SHADOW_OPACITY, shadowOffsetX: DEFAULT_SHADOW_OFFSET_X, shadowOffsetY: DEFAULT_SHADOW_OFFSET_Y,
            shadowBlur: DEFAULT_SHADOW_BLUR, shadowDarkness: DEFAULT_SHADOW_DARKNESS,
            addsLoupe: false, duplicatesLoupe: false, scalesLoupeByEffect: false,
            loupeScale: 120, loupeOffsetX: 0, loupeOffsetY: 0
        },
        {
            labelKey: "preset.spotlight",
            effectMode: EFFECT_SPOTLIGHT, blurRadius: 15, spotlightDarkness: DEFAULT_SPOTLIGHT_DARKNESS,
            addsStroke: false, addsDropShadow: false, addsConnector: false,
            shadowOpacity: DEFAULT_SHADOW_OPACITY, shadowOffsetX: DEFAULT_SHADOW_OFFSET_X, shadowOffsetY: DEFAULT_SHADOW_OFFSET_Y,
            shadowBlur: DEFAULT_SHADOW_BLUR, shadowDarkness: DEFAULT_SHADOW_DARKNESS,
            addsLoupe: false, duplicatesLoupe: false, scalesLoupeByEffect: false,
            loupeScale: 120, loupeOffsetX: 0, loupeOffsetY: 0
        },
        {
            labelKey: "preset.maskWithShadow",
            effectMode: EFFECT_NONE, blurRadius: 10, spotlightDarkness: DEFAULT_SPOTLIGHT_DARKNESS,
            addsStroke: false, addsDropShadow: true, addsConnector: false,
            shadowOpacity: DEFAULT_SHADOW_OPACITY, shadowOffsetX: DEFAULT_SHADOW_OFFSET_X, shadowOffsetY: DEFAULT_SHADOW_OFFSET_Y,
            shadowBlur: DEFAULT_SHADOW_BLUR, shadowDarkness: DEFAULT_SHADOW_DARKNESS,
            addsLoupe: false, duplicatesLoupe: false, scalesLoupeByEffect: false,
            loupeScale: 120, loupeOffsetX: 0, loupeOffsetY: 0
        },
        {
            labelKey: "preset.loupe",
            effectMode: EFFECT_BLUR_OUTSIDE, blurRadius: 15, spotlightDarkness: DEFAULT_SPOTLIGHT_DARKNESS,
            addsStroke: false, addsDropShadow: true, addsConnector: false,
            shadowOpacity: DEFAULT_SHADOW_OPACITY, shadowOffsetX: DEFAULT_SHADOW_OFFSET_X, shadowOffsetY: DEFAULT_SHADOW_OFFSET_Y,
            shadowBlur: DEFAULT_SHADOW_BLUR, shadowDarkness: DEFAULT_SHADOW_DARKNESS,
            addsLoupe: true, duplicatesLoupe: false, scalesLoupeByEffect: true,
            loupeScale: 120, loupeOffsetX: 0, loupeOffsetY: 0
        },
        {
            /* 拡大コピーをすぐ右下へ置く（100%＝マスク1つ分。少し外へ逃がして重なりを避ける）
               A magnified copy set just to the lower right, a little past one mask size to clear the original */
            labelKey: "preset.callout",
            effectMode: EFFECT_NONE, blurRadius: 15, spotlightDarkness: DEFAULT_SPOTLIGHT_DARKNESS,
            addsStroke: true, addsDropShadow: true, addsConnector: true,
            shadowOpacity: DEFAULT_SHADOW_OPACITY, shadowOffsetX: DEFAULT_SHADOW_OFFSET_X, shadowOffsetY: DEFAULT_SHADOW_OFFSET_Y,
            shadowBlur: DEFAULT_SHADOW_BLUR, shadowDarkness: DEFAULT_SHADOW_DARKNESS,
            addsLoupe: true, duplicatesLoupe: true, scalesLoupeByEffect: true,
            loupeScale: 160, loupeOffsetX: 110, loupeOffsetY: 110
        },
        {
            /* 上と同じ並べ方で、背景をぼかす / the same layout, with the background blurred */
            labelKey: "preset.calloutBlurred",
            effectMode: EFFECT_BLUR_OUTSIDE, blurRadius: 15, spotlightDarkness: DEFAULT_SPOTLIGHT_DARKNESS,
            addsStroke: true, addsDropShadow: true, addsConnector: true,
            shadowOpacity: DEFAULT_SHADOW_OPACITY, shadowOffsetX: DEFAULT_SHADOW_OFFSET_X, shadowOffsetY: DEFAULT_SHADOW_OFFSET_Y,
            shadowBlur: DEFAULT_SHADOW_BLUR, shadowDarkness: DEFAULT_SHADOW_DARKNESS,
            addsLoupe: true, duplicatesLoupe: true, scalesLoupeByEffect: true,
            loupeScale: 160, loupeOffsetX: 110, loupeOffsetY: 110
        }
    ];

    /* ダイアログを開いたときに選ぶプリセット。保存した設定があればそちらが優先される
       The preset selected when the dialog opens, unless there are saved settings */
    var DEFAULT_PRESET_KEY = "preset.background";

    // =========================================
    // ダイアログの寸法 / Dialog metrics
    // =========================================
    var NUMBER_LABEL_WIDTH = 74;  /* 数値欄のラベル幅（px）。「不透明度：」が切れない幅 / label width of a number row, wide enough for the longest label */
    var SLIDER_LABEL_WIDTH = 30;  /* スライダー行のラベル幅（px）。日本語の全角コロンが切れない幅 / label width of a slider row, wide enough for the Japanese colon */
    var SLIDER_WIDTH       = 130; /* スライダーの幅（px） / slider width */
    var SAVE_BUTTON_WIDTH  = 60;  /* ［保存］ボタンの幅（px） / width of the Save button */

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

    /* カテゴリ分けした日英ラベル定義 / Categorized Japanese-English label definitions */
    var LABELS = {
        dialog: {
            title: { ja: "すりガラス・スポットライト・ルーペ", en: "Frosted Glass, Spotlight and Loupe" }
        },
        panel: {
            effect:     { ja: "効果", en: "Effect" },
            option:     { ja: "オプション", en: "Options" },
            loupe:      { ja: "ルーペ", en: "Loupe" },
            dropShadow: { ja: "ドロップシャドウ", en: "Drop shadow" }
        },
        label: {
            preset:            { ja: "プリセット", en: "Preset" },
            blurRadius:        { ja: "半径", en: "Radius" },
            spotlightDarkness: { ja: "暗さ", en: "Darkness" },
            loupeScale:        { ja: "拡大率", en: "Scale" },
            offsetX:           { ja: "X", en: "X" },
            offsetY:           { ja: "Y", en: "Y" },
            shadowOpacity:     { ja: "不透明度", en: "Opacity" },
            shadowBlur:        { ja: "ぼかし", en: "Blur" },
            shadowDarkness:    { ja: "濃さ", en: "Darkness" }
        },
        preset: {
            foreground:     { ja: "すりガラス", en: "Frosted glass" },
            background:     { ja: "背景をぼかす", en: "Blurred background" },
            spotlight:      { ja: "スポットライト", en: "Spotlight" },
            loupe:          { ja: "ルーペ", en: "Loupe" },
            callout:        { ja: "部分拡大", en: "Detail callout" },
            calloutBlurred: { ja: "部分拡大（背景をぼかす）", en: "Detail callout, blurred background" },
            maskWithShadow: { ja: "マスク＋ドロップシャドウ", en: "Mask with drop shadow" },
            custom:         { ja: "カスタム", en: "Custom" },
            saved:          { ja: "保存した設定", en: "Saved settings" }
        },
        radio: {
            effectNone:  { ja: "なし", en: "None" },
            blurInside:  { ja: "ぼかし（内）", en: "Blur (inside)" },
            blurOutside: { ja: "ぼかし（外）", en: "Blur (outside)" },
            spotlight:   { ja: "スポットライト", en: "Spotlight" }
        },
        checkbox: {
            addStroke:      { ja: "線を追加", en: "Add stroke" },
            addConnector:   { ja: "引き出し線でつなぐ", en: "Link with callout lines" },
            dropShadow:     { ja: "ドロップシャドウを追加", en: "Add drop shadow" },
            addLoupe:       { ja: "ルーペを追加", en: "Add loupe" },
            duplicateLoupe: { ja: "元を残して複製", en: "Duplicate (keep original)" },
            scaleByEffect:  { ja: "変形効果で拡大", en: "Scale with Transform effect" },
            preview:        { ja: "プレビュー", en: "Preview" }
        },
        tooltip: {
            preset:            { ja: "よく使う設定をまとめて呼び出します。設定を変えると「カスタム」になります。", en: "Loads a set of settings at once. Changing anything switches it to Custom." },
            save:              { ja: "今の設定を保存します。次に開いたときは「保存した設定」として選べます。", en: "Saves the current settings. They appear as Saved settings the next time this dialog opens." },
            blurRadius:        { ja: "ぼかし（ガウス）の半径（px）です。「ぼかし（内）」「ぼかし（外）」のときだけ使えます。", en: "Radius of the Gaussian blur, in pixels. Available only for Blur (inside) and Blur (outside)." },
            effectNone:        { ja: "ぼかしも暗くする処理もしません。マスクを作るだけで、線やドロップシャドウは使えます。", en: "Applies neither blur nor darkening. It only makes the mask; the stroke and drop shadow still apply." },
            blurInside:        { ja: "マスクの内側をぼかします。背景はそのまま残ります。このときルーペは使えません。", en: "Blurs the inside of the mask and leaves the background sharp. The loupe cannot be used with it." },
            blurOutside:       { ja: "背景側をぼかし、マスクの内側をくっきり残します。", en: "Blurs the background and keeps the inside of the mask sharp." },
            spotlight:         { ja: "マスクの外側に黒を重ねて暗くし、マスクの内側だけを明るく残します。ぼかしは使いません。", en: "Lays black over the area outside the mask so only the inside stays bright. No blur is applied." },
            spotlightDarkness: { ja: "マスク外に重ねる黒の不透明度（%）です。", en: "Opacity of the black laid over the area outside the mask, in percent." },
            addStroke:         { ja: "できあがったクリップグループに線を追加します。", en: "Adds a stroke to the clipping group." },
            addConnector:      { ja: "元の位置と拡大したコピーを線でつなぐグラフィックスタイルを適用します。ルーペを「元を残して複製」するときだけ使えます。", en: "Applies a graphic style that links the artwork and the magnified copy with lines. Available only where the loupe keeps the original and duplicates it, as in the Detail callout presets." },
            dropShadow:        { ja: "できあがったクリップグループにドロップシャドウを適用します。", en: "Applies a drop shadow to the clipping group." },
            shadowOpacity:     { ja: "影の不透明度（%）です。", en: "Opacity of the shadow, in percent." },
            shadowOffsetX:     { ja: "影を左右にずらす量（pt）です。正の値で右へ動きます。", en: "How far the shadow shifts sideways, in points. Positive values move it right." },
            shadowOffsetY:     { ja: "影を上下にずらす量（pt）です。正の値で下へ動きます。", en: "How far the shadow shifts vertically, in points. Positive values move it down." },
            shadowBlur:        { ja: "影のぼかし（pt）です。", en: "Blur of the shadow, in points." },
            shadowDarkness:    { ja: "影の濃さ（%）です。カラー指定ではなく「濃さ」で描きます。", en: "Darkness of the shadow, in percent. The shadow uses darkness rather than a color." },
            addLoupe:          { ja: "マスクを拡大して、拡大鏡のように重ねます。効果が「ぼかし（内）」以外のときに使えます。", en: "Scales the mask up and lays it over the artwork like a magnifier. Available unless the blur goes inside the mask." },
            duplicateLoupe:    { ja: "元のマスクを残したままルーペを増やします。「変形効果で拡大」がオンなら、実体は増やさず［変形］効果のコピーで作ります。", en: "Keeps the original mask and adds the loupe beside it. With Scale with Transform effect on, the copy comes from the Transform effect instead of a real duplicate." },
            scaleByEffect:     { ja: "拡大と移動を［変形］効果として適用します。オブジェクトは変形されず、あとから数値を直せます。", en: "Applies the scaling and the move as a Transform effect, leaving the object itself untouched and editable afterwards." },
            loupeScale:        { ja: "ルーペの拡大率（%）です。", en: "How far the loupe is scaled up, in percent." },
            loupeOffsetX:      { ja: "ルーペを左右に動かします。マスクの幅に対する割合（%）です。", en: "Moves the loupe sideways, as a share of the mask width." },
            loupeOffsetY:      { ja: "ルーペを上下に動かします。マスクの高さに対する割合（%）で、下方向が正です。", en: "Moves the loupe up and down, as a share of the mask height. Positive values move it down." },
            resetPosition:     { ja: "XとYを0に戻します。", en: "Sets X and Y back to zero." },
            preview:           { ja: "設定の結果をドキュメント上で確認します。", en: "Shows the result on the document while you adjust the settings." },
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
            noDocument:           { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            needArtworkAndPath:   { ja: "画像またはグループと、パスを1つずつ選択してください。", en: "Select one image or group and one path." },
            connectorUnavailable: { ja: "コネクターのグラフィックスタイルを読み込めませんでした：", en: "The connector's graphic style could not be loaded:" }
        },
        button: {
            save:          { ja: "保存", en: "Save" },
            ok:            { ja: "OK", en: "OK" },
            cancel:        { ja: "キャンセル", en: "Cancel" },
            resetPosition: { ja: "位置をリセット", en: "Reset position" }
        }
    };

    // =========================================
    // 処理対象 / Targets
    // =========================================
    var doc = null;
    var originalArtwork = null;  /* 選択した画像またはグループ（A） / the selected image or group (A) */
    var originalMaskPath = null; /* 選択したマスク用パス（C） / the selected mask path (C) */

    /* プレビューのためだけに作った／隠したアイテム。確定実行では空のまま
       Items created or hidden only for the preview; the final run leaves these empty */
    var previewOnlyItems = [];
    var previewHiddenItems = [];

    /* マスクされる側に使えるアイテムの種類 / Item types that can be masked */
    var MASKABLE_TYPES = ["PlacedItem", "RasterItem", "GroupItem"];

    /* マスクに使えるパスの種類 / Path types that can serve as a mask */
    var MASK_PATH_TYPES = ["PathItem", "CompoundPathItem"];

    /**
     * アイテムの種類が一覧のどれかに当てはまるか調べる
     * @param {object} targetItem - 調べるページアイテム
     * @param {Array} typeNames - 種類名（typename）の配列
     * @returns {boolean} 当てはまれば true
     */
    function matchesTypename(targetItem, typeNames) {
        for (var i = 0; i < typeNames.length; i++) {
            if (targetItem.typename === typeNames[i]) return true;
        }
        return false;
    }

    /**
     * 選択範囲からマスクされるアイテムとマスク用パスを取り出す
     * 該当するものが何個あったかも返し、1つずつでなければ呼び出し側ではじけるようにする
     * @param {Array} selectedItems - 選択アイテムの配列
     * @returns {object} artwork、maskPath と、それぞれの個数を持つオブジェクト
     */
    function pickArtworkAndMaskPath(selectedItems) {
        var pickedItems = { artwork: null, maskPath: null, artworkCount: 0, maskPathCount: 0 };
        if (!selectedItems) return pickedItems;

        for (var i = 0; i < selectedItems.length; i++) {
            var selectedItem = selectedItems[i];
            if (matchesTypename(selectedItem, MASKABLE_TYPES)) {
                pickedItems.artworkCount++;
                if (!pickedItems.artwork) pickedItems.artwork = selectedItem;
            } else if (matchesTypename(selectedItem, MASK_PATH_TYPES)) {
                pickedItems.maskPathCount++;
                if (!pickedItems.maskPath) pickedItems.maskPath = selectedItem;
            }
        }
        return pickedItems;
    }

    /* 保存する項目（旧版の設定ファイルでは boolean を 1／0 で持っていた）
       The saved keys (the old settings file stored booleans as 1 and 0) */
    var SETTING_NUMBER_KEYS = ["blurRadius", "spotlightDarkness", "shadowOpacity", "shadowOffsetX", "shadowOffsetY",
        "shadowBlur", "shadowDarkness", "loupeScale", "loupeOffsetX", "loupeOffsetY"];
    var SETTING_FLAG_KEYS = ["addsStroke", "addsDropShadow", "addsConnector", "addsLoupe", "duplicatesLoupe", "scalesLoupeByEffect"];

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

    /* 保存した設定の置き場所（Folder.userData/illustrator-scripts/MaskSpotlight.json）
       Where the saved settings live */
    var settingsStore = createSettingsStore(SCRIPT_NAME, "persistent", {
        legacy: function () {
            var legacyValues = readSettingsLegacyFile(LEGACY_SETTINGS_FILE_PATH);
            /* v1.0.0 では blurArea という名前で書き出していた / v1.0.0 wrote the same value as blurArea */
            if (legacyValues && !legacyValues.effectMode && legacyValues.blurArea) legacyValues.effectMode = legacyValues.blurArea;
            return legacyValues;
        }
    });

    /**
     * 保存する設定の既定値を返す。数値は先頭のプリセットの値、effectMode が空なら「保存なし」
     * @returns {object} 既定値
     */
    function getDefaultSavedSettings() {
        var defaultSettings = { effectMode: "" };
        var i;
        for (i = 0; i < SETTING_NUMBER_KEYS.length; i++) defaultSettings[SETTING_NUMBER_KEYS[i]] = PRESETS[0][SETTING_NUMBER_KEYS[i]];
        for (i = 0; i < SETTING_FLAG_KEYS.length; i++) defaultSettings[SETTING_FLAG_KEYS[i]] = false;
        return defaultSettings;
    }

    /**
     * 今の設定を保存する
     * @param {object} settings - 保存する設定
     * @returns {boolean} 保存できたら true
     */
    function saveSettingsToFile(settings) {
        var settingValues = { effectMode: String(settings.effectMode) };
        var i;
        for (i = 0; i < SETTING_NUMBER_KEYS.length; i++) settingValues[SETTING_NUMBER_KEYS[i]] = Number(settings[SETTING_NUMBER_KEYS[i]]);
        for (i = 0; i < SETTING_FLAG_KEYS.length; i++) settingValues[SETTING_FLAG_KEYS[i]] = !!settings[SETTING_FLAG_KEYS[i]];
        return settingsStore.save(settingValues);
    }

    /**
     * 保存した設定を読み込み、プリセットと同じ形で返す
     * @returns {object} 読み込んだ設定。無ければ null
     */
    function loadSavedPreset() {
        var storedValues = settingsStore.load(getDefaultSavedSettings());
        if (!storedValues.effectMode) return null;

        var savedPreset = { labelKey: "preset.saved", effectMode: storedValues.effectMode };
        var j;
        /* 項目が欠けている（古い設定ファイル）ときは先頭のプリセットの値が入っている
           A key the file does not carry already holds the first preset's value */
        for (j = 0; j < SETTING_NUMBER_KEYS.length; j++) savedPreset[SETTING_NUMBER_KEYS[j]] = storedValues[SETTING_NUMBER_KEYS[j]];
        for (j = 0; j < SETTING_FLAG_KEYS.length; j++) savedPreset[SETTING_FLAG_KEYS[j]] = storedValues[SETTING_FLAG_KEYS[j]];
        return savedPreset;
    }

    /**
     * ダイアログを開いたときに選ぶプリセットの位置を返す
     * 保存した設定があればそれを優先し、なければ DEFAULT_PRESET_KEY のプリセットを選ぶ
     * @param {Array} presetList - ドロップダウンに並べるプリセット
     * @returns {number} 選択する位置
     */
    function findDefaultPresetIndex(presetList) {
        var i;
        for (i = 0; i < presetList.length; i++) {
            if (presetList[i].labelKey === "preset.saved") return i;
        }
        for (i = 0; i < presetList.length; i++) {
            if (presetList[i].labelKey === DEFAULT_PRESET_KEY) return i;
        }
        return 0;
    }

    /**
     * 値を下限〜上限の範囲に収める
     * @param {number} targetValue - 丸めたい値
     * @param {number} minValue - 下限
     * @param {number} maxValue - 上限
     * @param {number} fallbackValue - 数値として読めないときの値（省略時は下限）
     * @returns {number} 範囲内に収めた値
     */
    function clampRange(targetValue, minValue, maxValue, fallbackValue) {
        if (isNaN(targetValue)) {
            return (typeof fallbackValue === "number") ? fallbackValue : minValue;
        }
        if (targetValue < minValue) return minValue;
        if (targetValue > maxValue) return maxValue;
        return targetValue;
    }

    /**
     * ぼかし（ガウス）をライブエフェクトとして適用する
     * @param {object} targetItem - 対象のページアイテム
     * @param {number} blurRadius - ぼかしの半径（px）
     * @returns {void}
     */
    function applyGaussianBlur(targetItem, blurRadius) {
        var effectXml = '<LiveEffect name="Adobe PSL Gaussian Blur">' +
            '<Dict data="R blur ' + blurRadius + ' R PrevDocScale 1 I PrevDres ' + EFFECT_RESOLUTION + ' "/>' +
            '</LiveEffect>';
        targetItem.applyEffect(effectXml);
    }

    /**
     * ドロップシャドウをライブエフェクトとして適用する
     * @param {object} targetItem - 対象のページアイテム
     * @param {object} settings - shadowOpacity、shadowOffsetX、shadowOffsetY、shadowBlur、shadowDarkness を持つ設定
     * @returns {void}
     */
    function applyDropShadow(targetItem, settings) {
        /* 「濃さ」指定でも色の項目は残すため、ドキュメントのカラーモードに合わせた黒を入れる
           The color entry stays even in darkness mode, so fill it with black for the document color mode */
        var shadowColor = (doc.documentColorSpace === DocumentColorSpace.CMYK) ? "0 0 0 1" : "0 0 0";
        var effectXml = '<LiveEffect name="Adobe Drop Shadow"><Dict data="' +
            'I blnd ' + SHADOW_BLEND_MODE +
            ' R opac ' + (settings.shadowOpacity / 100) +
            ' R horz ' + settings.shadowOffsetX +
            ' R vert ' + settings.shadowOffsetY +
            ' R blur ' + settings.shadowBlur +
            ' B usePSLBlur 1 I csrc 1 R dark ' + settings.shadowDarkness + ' B pair 1 ">' +
            '<Entry name="sclr" valueType="F"><Fill color="' + shadowColor + '"/></Entry>' +
            '</Dict></LiveEffect>';
        targetItem.applyEffect(effectXml);
    }

    /**
     * パスをマスクにしてページアイテムをクリッピングする
     * @param {object} maskedItem - マスクされるアイテム
     * @param {object} clipPath - マスクに使うパス
     * @returns {object} 作成したクリップグループ
     */
    function createClipGroup(maskedItem, clipPath) {
        var clipGroup = doc.groupItems.add();
        /* マスク用パスがあった重ね順にグループを置く / keep the mask path's stacking position */
        clipGroup.move(clipPath, ElementPlacement.PLACEBEFORE);
        clipPath.move(clipGroup, ElementPlacement.PLACEATBEGINNING);
        maskedItem.move(clipGroup, ElementPlacement.PLACEATEND);
        clipGroup.clipped = true;
        return clipGroup;
    }

    /**
     * クリップグループに線を追加する
     * 線には「中マド」が乗り、グループ全体の「分割」は元がグループのときだけ適用する
     * @param {object} clipGroup - 対象のクリップグループ
     * @returns {void}
     */
    function addStrokeToClipGroup(clipGroup) {
        try {
            doc.selection = [clipGroup];
            /* 選択を反映させてからコマンドを流す / let the new selection settle before the command */
            app.redraw();
            app.executeMenuCommand('Adobe New Stroke Shortcut');
            /* 追加した線がアピアランスで選ばれている状態なので、中マドは線に乗る
               The new stroke is the active appearance row, so Exclude lands on the stroke */
            app.executeMenuCommand('Live Pathfinder Exclude');
        } catch (e) {
            /* 環境によっては実行できないため無視 / ignore when the commands are unavailable */
        }

        /* グループ全体への「分割」は、元がベクターのグループのときだけ
           画像（配置画像・ラスター画像）には分割するパスがなく、効かないので適用しない
           Divide only makes sense for a vector group; a placed or raster image has no paths to divide */
        if (originalArtwork.typename === "GroupItem") {
            clipGroup.applyEffect(PATHFINDER_DIVIDE_EFFECT);
        }
    }

    /**
     * 変形（効果）で拡大と移動を適用する（アイテムそのものは変形しない）
     * @param {object} targetItem - 対象のアイテム
     * @param {number} scalePercent - 拡大率（%）
     * @param {number} moveHorizontal - 左右の移動量（pt、右が正）
     * @param {number} moveVertical - 上下の移動量（pt、下が正）
     * @param {number} copyCount - コピーの数（1なら元を残したまま変形したコピーが1つ増える）
     * @returns {void}
     */
    function applyTransformEffect(targetItem, scalePercent, moveHorizontal, moveVertical, copyCount) {
        /* 変形効果は上方向が正なので符号を反転し、呼び出し側は「下が正」で揃える
           The Transform effect counts up as positive, so flip the sign and let callers treat down as positive */
        var effectXml = '<LiveEffect name="Adobe Transform"><Dict data="' +
            'R scaleH_Percent ' + scalePercent +
            ' R scaleV_Percent ' + scalePercent +
            ' R scaleH_Factor ' + (scalePercent / 100) +
            ' R scaleV_Factor ' + (scalePercent / 100) +
            ' R moveH_Pts ' + moveHorizontal +
            ' R moveV_Pts ' + (-moveVertical) +
            ' R rotate_Degrees 0 R rotate_Radians 0 I numCopies ' + copyCount +
            ' I pinPoint ' + TRANSFORM_PIN_CENTER +
            ' B scaleLines 1 B transformPatterns 1 B transformObjects 1' +
            ' B reflectX 0 B reflectY 0 B randomize 0 "/></LiveEffect>';
        targetItem.applyEffect(effectXml);
    }

    /**
     * クリップグループを拡大・移動してルーペにする
     * 「変形効果で拡大」がオンなら［変形］効果だけで済ませ、「元を残して複製」は効果のコピーで作る
     * オフのときは実際に複製してから拡大・移動する（「複製」がオフなら複製もしない）
     * @param {object} clipGroup - もとになるクリップグループ
     * @param {object} settings - duplicatesLoupe、scalesLoupeByEffect、loupeScale、loupeOffsetX、loupeOffsetY を持つ設定
     * @returns {object} ルーペになったグループ（複製、またはクリップグループ自身）
     */
    function applyLoupe(clipGroup, settings) {
        /* 移動量の基準はマスクのパスそのもの。クリップグループの境界だと
           中身（マスクの外まで広がる画像）や効果に引きずられて、縦横で違う値になる
           Measure from the mask path itself: the clip group's bounds follow its contents,
           which reach past the mask, and give a lopsided result */
        var maskBounds = originalMaskPath.geometricBounds; /* [left, top, right, bottom] */
        var maskWidth = maskBounds[2] - maskBounds[0];
        var maskHeight = maskBounds[1] - maskBounds[3];

        var scalePercent = settings.loupeScale;

        /* 移動量はマスクの大きさに対する割合 / the offsets are a share of the mask size */
        var moveHorizontal = maskWidth * settings.loupeOffsetX / 100;
        var moveVertical = maskHeight * settings.loupeOffsetY / 100;

        /* 変形効果で拡大するときは、複製も［変形］効果のコピー（numCopies）で作る
           オブジェクトは増えず、あとからコピーの数も位置も直せる
           With the effect, the copy comes from the Transform effect itself: no extra object
           is created and both the count and the placement stay editable */
        if (settings.scalesLoupeByEffect) {
            applyTransformEffect(clipGroup, scalePercent, moveHorizontal, moveVertical,
                settings.duplicatesLoupe ? 1 : 0);
            return clipGroup;
        }

        var loupeGroup = settings.duplicatesLoupe ?
            clipGroup.duplicate(clipGroup, ElementPlacement.PLACEBEFORE) :
            clipGroup;

        /* マスクも中身もまとめて、中心を動かさずに拡大 / scale mask and contents together about the center */
        loupeGroup.resize(scalePercent, scalePercent, true, true, true, true, scalePercent, Transformation.CENTER);
        /* DOMのY軸は上が正なので符号を反転する / the DOM's Y axis points up, so flip the sign */
        loupeGroup.translate(moveHorizontal, -moveVertical);
        return loupeGroup;
    }

    /**
     * プレビューの間だけアイテムを隠し、あとで戻せるように控える
     * @param {object} targetItem - 隠すページアイテム
     * @returns {void}
     */
    function hideForPreview(targetItem) {
        targetItem.hidden = true;
        previewHiddenItems.push(targetItem);
    }

    /**
     * マスク外をぼかす。確定実行は元のアイテムをそのままぼかし、プレビューはぼかした複製で代用する
     * @param {number} blurRadius - ぼかしの半径（px）
     * @param {boolean} isCommitRun - true で確定実行、false でプレビュー
     * @returns {void}
     */
    function blurOutsideMask(blurRadius, isCommitRun) {
        if (isCommitRun) {
            applyGaussianBlur(originalArtwork, blurRadius);
            return;
        }
        var blurredBackdropCopy = originalArtwork.duplicate(originalArtwork, ElementPlacement.PLACEBEFORE);
        applyGaussianBlur(blurredBackdropCopy, blurRadius);
        previewOnlyItems.push(blurredBackdropCopy);
        hideForPreview(originalArtwork);
    }

    /**
     * ドキュメントのカラーモードに合わせた黒を返す
     * @returns {object} CMYKColor または RGBColor
     */
    function createBlackColor() {
        if (doc.documentColorSpace === DocumentColorSpace.CMYK) {
            var cmykBlack = new CMYKColor();
            cmykBlack.cyan = 0;
            cmykBlack.magenta = 0;
            cmykBlack.yellow = 0;
            cmykBlack.black = 100;
            return cmykBlack;
        }
        var rgbBlack = new RGBColor();
        rgbBlack.red = 0;
        rgbBlack.green = 0;
        rgbBlack.blue = 0;
        return rgbBlack;
    }

    /**
     * 黒い長方形を元のアートワークのすぐ前面に重ねて、マスク外を暗くする
     * マスクした複製（B）はさらに前面に来るので、マスクの内側は暗くならず、穴は開けなくてよい
     * @param {number} darknessPercent - 暗さ（重ねる黒の不透明度、%）
     * @returns {object} 重ねた長方形
     */
    function dimOutsideMask(darknessPercent) {
        var artworkBounds = originalArtwork.visibleBounds; /* [left, top, right, bottom] */
        var dimOverlay = originalArtwork.parent.pathItems.rectangle(
            artworkBounds[1], artworkBounds[0],
            artworkBounds[2] - artworkBounds[0], artworkBounds[1] - artworkBounds[3]);

        /* 元のアートワークのすぐ前面へ。マスク用パスはこれより前面にあるので、
           クリップグループ（マスクした複製）は暗くならない
           Just in front of the artwork; the mask path sits further forward, so the clip group stays bright */
        dimOverlay.move(originalArtwork, ElementPlacement.PLACEBEFORE);
        dimOverlay.filled = true;
        dimOverlay.stroked = false;
        dimOverlay.fillColor = createBlackColor();
        dimOverlay.opacity = darknessPercent;
        return dimOverlay;
    }

    /**
     * マスクに使うパスを返す。確定実行は元のパス、プレビューはその複製
     * @param {boolean} isCommitRun - true で確定実行、false でプレビュー
     * @returns {object} マスクに使うパス
     */
    function prepareClipPath(isCommitRun) {
        if (isCommitRun) return originalMaskPath;

        var clipPathCopy = originalMaskPath.duplicate(originalMaskPath, ElementPlacement.PLACEBEFORE);
        hideForPreview(originalMaskPath);
        return clipPathCopy;
    }

    /**
     * マスクした複製を作り、ぼかし・スポットライト・線・ドロップシャドウ・ルーペを適用する
     * 確定実行では元のアイテムとパスをそのまま使うため、増えるのは複製1つとクリップグループだけ
     * @param {object} settings - effectMode、blurRadius、spotlightDarkness、addsStroke、addsDropShadow、ルーペ関連を持つ設定
     * @param {boolean} isCommitRun - true で確定実行、false でプレビュー
     * @returns {object} 作成したクリップグループ
     */
    function buildSpotlight(settings, isCommitRun) {
        /* マスクされる複製（B）。元のアイテムを隠す前に作る（隠した状態が複製に写るため）
           The copy to be masked (B), made before the original is hidden so it does not inherit that state */
        var maskedArtworkCopy = originalArtwork.duplicate(originalArtwork, ElementPlacement.PLACEBEFORE);

        /* 半径0ではぼかし効果を作れないので、ぼかさない扱いにする
           A radius of zero cannot make a blur, so treat it as no blur at all */
        if (settings.blurRadius > 0) {
            if (settings.effectMode === EFFECT_BLUR_INSIDE) {
                applyGaussianBlur(maskedArtworkCopy, settings.blurRadius);
            } else if (settings.effectMode === EFFECT_BLUR_OUTSIDE) {
                blurOutsideMask(settings.blurRadius, isCommitRun);
            }
        }

        /* スポットライトはぼかさず、マスク外を黒で暗くする
           暗さ0では見た目が変わらないので、そのときは重ねない
           Spotlight darkens the outside instead of blurring it; a darkness of zero lays nothing over it */
        if (settings.effectMode === EFFECT_SPOTLIGHT && settings.spotlightDarkness > 0) {
            var dimOverlay = dimOutsideMask(settings.spotlightDarkness);
            if (!isCommitRun) previewOnlyItems.push(dimOverlay);
        }

        var clipGroup = createClipGroup(maskedArtworkCopy, prepareClipPath(isCommitRun));
        if (!isCommitRun) {
            previewOnlyItems.push(clipGroup);
        }

        if (settings.addsStroke) {
            addStrokeToClipGroup(clipGroup);
        }
        if (settings.addsDropShadow) {
            applyDropShadow(clipGroup, settings);
        }

        /* マスク内をぼかすと中身がぼけてしまうので、そのときだけルーペは使わない
           Blurring the inside leaves nothing sharp to magnify, so the loupe is skipped there */
        var loupeGroup = null;
        if (settings.addsLoupe && settings.effectMode !== EFFECT_BLUR_INSIDE) {
            loupeGroup = applyLoupe(clipGroup, settings);
        }

        /* 複製していないときのルーペはクリップグループ自身なので、控えも選択も重ねない
           Without a copy the loupe is the clip group itself, so do not track or select it twice */
        var hasSeparateLoupe = (loupeGroup !== null && loupeGroup !== clipGroup);
        if (!isCommitRun && hasSeparateLoupe) {
            previewOnlyItems.push(loupeGroup);
        }

        /* 「拡大表示のコネクター」。グラフィックスタイルは適用先のアピアランスを置き換えるので、
           線・ドロップシャドウ・［変形］効果を残せるよう、グループでくるんでから適用する
           A graphic style replaces the appearance of whatever it lands on, so the result is wrapped
           in a group and the style goes on that group, leaving the stroke, shadow and Transform effect intact */
        if (settings.addsConnector && canAddConnector(settings)) {
            var connectorGroup = groupItemsTogether(hasSeparateLoupe ? [loupeGroup, clipGroup] : [clipGroup]);
            applyConnectorStyle(connectorGroup);
            /* 中身より後に控える。プレビューの後片付けで、空になったグループが最後に消える
               Tracked after its contents, so the cleanup empties the group before removing it */
            if (!isCommitRun) previewOnlyItems.push(connectorGroup);

            doc.selection = [connectorGroup];
            return connectorGroup;
        }

        doc.selection = hasSeparateLoupe ? [clipGroup, loupeGroup] : [clipGroup];
        return clipGroup;
    }

    /**
     * プレビューで作ったアイテムを消し、隠したアイテムを元に戻す
     * @returns {void}
     */
    function discardPreviewItems() {
        /* 削除より先に元へ戻す。削除でつまずいても元のアイテムを隠したままにしないため
           Restore first: a failed remove must not leave the user's artwork hidden */
        for (var i = 0; i < previewHiddenItems.length; i++) {
            previewHiddenItems[i].hidden = false;
        }
        previewHiddenItems = [];

        var leftoverItems = previewOnlyItems;
        previewOnlyItems = [];
        for (var j = 0; j < leftoverItems.length; j++) {
            leftoverItems[j].remove();
        }
    }

    // =========================================
    // コネクターのグラフィックスタイル / The connector's graphic style
    // =========================================

    /* ライブラリーからの取り込みを試したか（実行中だけ覚える）
       Whether the import has been attempted, remembered for this run */
    var hasTriedConnectorImport = false;

    /**
     * コネクターのグラフィックスタイルのライブラリーを返す（このスクリプトと同じ場所）
     * @returns {object} ライブラリーのファイル。無ければ null
     */
    function getConnectorLibraryFile() {
        /* スクリプトの場所が取れない実行方法もある / Some ways of running a script leave no path to work from */
        var scriptFolder = File($.fileName).parent;
        if (!scriptFolder) return null;

        var libraryFile = new File(scriptFolder.fsName + "/" + CONNECTOR_LIBRARY_NAME);
        return libraryFile.exists ? libraryFile : null;
    }

    /**
     * ドキュメントの［グラフィックスタイル］パネルに、その名前のスタイルがあるか
     * @param {string} styleName - 探すスタイル名
     * @returns {boolean} あれば true
     */
    function hasGraphicStyle(styleName) {
        for (var i = 0; i < doc.graphicStyles.length; i++) {
            if (doc.graphicStyles[i].name === styleName) return true;
        }
        return false;
    }

    /**
     * ライブラリーのグラフィックスタイルをドキュメントに取り込む
     * ライブラリーのオブジェクトを一時レイヤーへ貼り付けると、そのレイヤーを捨ててもスタイルはパネルに残る
     * @returns {void}
     */
    function importConnectorStyles() {
        var libraryFile = getConnectorLibraryFile();
        if (!libraryFile) return;

        /* すでに開いているライブラリーは開き直しても手前に来るだけでドキュメント数が変わらない。
           これを目印にすれば、パス文字列の比較（日本語パスで外れる）に頼らず判定できる
           Reopening an already open library only brings it to front, leaving the document count unchanged;
           that is a safer signal than comparing path strings */
        var documentCountBefore = app.documents.length;
        var libraryDoc = app.open(libraryFile);
        var wasLibraryOpen = (app.documents.length === documentCountBefore);

        try {
            /* コピーはメニューコマンドで行う（app.copy() は黙って失敗することがある）
               A menu command does the copy; app.copy() can fail silently */
            app.redraw();
            app.executeMenuCommand("selectallinartboard");
            app.executeMenuCommand("copy");
        } finally {
            /* 開いたのがこのスクリプトなら閉じる。もともと開いていたものは触らない / Close only what this script opened */
            if (!wasLibraryOpen) libraryDoc.close(SaveOptions.DONOTSAVECHANGES);
            app.activeDocument = doc;
        }

        /* 貼り付け前に選択を解除する（解除しないと選択中のオブジェクトが置き換わる）
           Clear the selection first, or the paste replaces what is selected */
        doc.selection = null;

        var importLayer = doc.layers.add();
        importLayer.name = CONNECTOR_IMPORT_LAYER;
        doc.activeLayer = importLayer;
        app.executeMenuCommand("paste");

        /* スタイルはパネルに残るので、貼り付けたものはレイヤーごと捨てる
           The styles stay in the panel, so what was pasted goes with the layer */
        try {
            importLayer.remove();
        } catch (eLayer) {
            /* レイヤーを消せなくても、取り込み自体は済んでいる / The import is done even when the layer cannot be removed */
        }
    }

    /**
     * コネクターのグラフィックスタイルを使える状態にする
     * 取り込みは一度で全スタイルが入るので、ライブラリーは開き直さない
     * @returns {boolean} 使える状態になったら true
     */
    function ensureConnectorStyle() {
        if (hasGraphicStyle(CONNECTOR_STYLE_NAME)) return true;
        if (hasTriedConnectorImport) return false;

        hasTriedConnectorImport = true;
        importConnectorStyles();
        return hasGraphicStyle(CONNECTOR_STYLE_NAME);
    }

    /**
     * 「拡大表示のコネクター」を使える設定か
     * つなぐ相手ができるのは、ルーペを複製するときだけ
     * @param {object} settings - effectMode、addsLoupe、duplicatesLoupe を持つ設定
     * @returns {boolean} 使えるなら true
     */
    function canAddConnector(settings) {
        return settings.addsLoupe && settings.duplicatesLoupe && settings.effectMode !== EFFECT_BLUR_INSIDE;
    }

    /**
     * 渡したアイテムを1つのグループにまとめる
     * @param {Array} targetItems - まとめるアイテム（前面のものから順に）
     * @returns {object} 作ったグループ
     */
    function groupItemsTogether(targetItems) {
        var newGroup = targetItems[0].parent.groupItems.add();
        newGroup.move(targetItems[0], ElementPlacement.PLACEBEFORE);
        for (var i = 0; i < targetItems.length; i++) {
            targetItems[i].move(newGroup, ElementPlacement.PLACEATEND);
        }
        return newGroup;
    }

    /**
     * コネクターのグラフィックスタイルを適用する
     * @param {object} targetGroup - 適用先のグループ
     * @returns {boolean} 適用できたら true
     */
    function applyConnectorStyle(targetGroup) {
        if (!ensureConnectorStyle()) return false;
        try {
            doc.graphicStyles.getByName(CONNECTOR_STYLE_NAME).applyTo(targetGroup);
            return true;
        } catch (eStyle) {
            /* 適用できなくても、マスクまでの結果は残す / A failure here must not discard the result built so far */
            return false;
        }
    }

    // =========================================
    // UI部品 / UI parts
    // =========================================

    /**
     * ∧∨と数値欄を隙間なく並べて追加する。範囲と増減後の処理は、あとから .stepOptions（min / max / onStep）に入れる
     * @param {object} parentGroup - 追加先
     * @param {number} defaultValue - 初期値
     * @param {string} unitSuffix - 欄の中に添える単位（例 " pt"、"%"）
     * @returns {object} 追加した数値欄（∧∨は .stepperGroup、増減の設定は .stepOptions で参照できる）
     */
    function addStepperNumberField(parentGroup, defaultValue, unitSuffix) {
        var stepperInputGroup = parentGroup.add('group');
        stepperInputGroup.orientation = 'row';
        stepperInputGroup.alignChildren = ['left', 'center'];
        stepperInputGroup.spacing = 0;
        stepperInputGroup.margins = 0;

        var stepOptions = { unit: unitSuffix };
        var numberField;
        var stepperGroup = addStepper(stepperInputGroup, function() { return numberField; }, stepOptions);
        numberField = stepperInputGroup.add('edittext', undefined, String(defaultValue) + unitSuffix);
        numberField.characters = 5;
        numberField.stepperGroup = stepperGroup;
        numberField.stepOptions = stepOptions;
        /* 数値だけで確定したら単位を書き足す（onChange より先に呼ばれる）/ append the unit to a bare number on commit (runs before onChange) */
        numberField.addEventListener('change', function() { appendUnitToPlainNumber(numberField, unitSuffix); });
        return numberField;
    }

    /**
     * 単位の付いていない数値だけの入力に、欄の単位を書き足す
     * @param {EditText} numberInput - 対象の入力欄
     * @param {string} unitSuffix - 欄の単位（例 " pt"）
     * @returns {void}
     */
    function appendUnitToPlainNumber(numberInput, unitSuffix) {
        var trimmedText = numberInput.text.replace(/^\s+|\s+$/g, "");
        if (/^[-+]?(\d+\.?\d*|\.\d+)$/.test(trimmedText)) numberInput.text = trimmedText + unitSuffix;
    }

    /**
     * ラベル＋数値欄の行を作る
     * @param {object} parentPanel - 行を追加する親
     * @param {string} labelPath - 項目名のラベルキー
     * @param {string} tooltipPath - tooltipのラベルキー
     * @param {number} defaultValue - 初期値
     * @param {string} unitSuffix - 欄の中に添える単位
     * @returns {object} 追加した数値欄
     */
    function createNumberFieldRow(parentPanel, labelPath, tooltipPath, defaultValue, unitSuffix) {
        var fieldRow = parentPanel.add('group');
        fieldRow.orientation = 'row';
        fieldRow.alignment = ['fill', 'top'];
        fieldRow.alignChildren = ['left', 'center'];

        var rowLabel = fieldRow.add('statictext', undefined, labelText(labelPath));
        rowLabel.preferredSize.width = NUMBER_LABEL_WIDTH;
        rowLabel.justify = 'right';

        var numberField = addStepperNumberField(fieldRow, defaultValue, unitSuffix);
        numberField.helpTip = getLabel(tooltipPath);
        return numberField;
    }

    /**
     * 「半径：」を1行目、数値欄を2行目に置く（幅の狭い列で使う）
     * @param {object} parentPanel - 行を追加する親
     * @param {string} labelPath - 項目名のラベルキー
     * @param {string} tooltipPath - tooltipのラベルキー
     * @param {number} defaultValue - 初期値
     * @param {string} unitSuffix - 欄の中に添える単位
     * @returns {object} 入れ物（group）と数値欄（field）を持つオブジェクト
     */
    function createStackedNumberField(parentPanel, labelPath, tooltipPath, defaultValue, unitSuffix) {
        var fieldColumn = parentPanel.add('group');
        fieldColumn.orientation = 'column';
        fieldColumn.alignment = ['left', 'top'];
        fieldColumn.alignChildren = ['left', 'top'];
        fieldColumn.spacing = 4;

        fieldColumn.add('statictext', undefined, labelText(labelPath));

        var numberField = addStepperNumberField(fieldColumn, defaultValue, unitSuffix);
        numberField.helpTip = getLabel(tooltipPath);

        return { group: fieldColumn, field: numberField };
    }

    /**
     * ラベル＋スライダーの行を作る
     * @param {object} parentPanel - 行を追加する親
     * @param {string} labelPath - 項目名のラベルキー
     * @param {string} tooltipPath - tooltipのラベルキー
     * @returns {object} 追加したスライダー
     */
    function createOffsetSliderRow(parentPanel, labelPath, tooltipPath) {
        var sliderRow = parentPanel.add('group');
        sliderRow.orientation = 'row';
        sliderRow.alignChildren = ['left', 'center'];
        sliderRow.alignment = ['fill', 'top'];

        var rowLabel = sliderRow.add('statictext', undefined, labelText(labelPath));
        rowLabel.preferredSize.width = SLIDER_LABEL_WIDTH;
        rowLabel.justify = 'left';

        var offsetSlider = sliderRow.add('slider', undefined, 0, -MAX_LOUPE_OFFSET, MAX_LOUPE_OFFSET);
        offsetSlider.helpTip = getLabel(tooltipPath);
        offsetSlider.preferredSize.width = SLIDER_WIDTH;
        offsetSlider.alignment = ['fill', 'center'];

        return offsetSlider;
    }

    /**
     * X/Yを0に戻すボタンを作る
     * @param {object} parentGroup - ボタンを追加する親
     * @returns {object} 追加したボタン
     */
    function createResetPositionButton(parentGroup) {
        var resetPositionButton = parentGroup.add('button', undefined, getLabel('button.resetPosition'));
        resetPositionButton.helpTip = getLabel('tooltip.resetPosition');
        resetPositionButton.alignment = ['right', 'center'];
        return resetPositionButton;
    }

    /**
     * プリセットの選択行を組み立てる
     * @param {object} parentWindow - 行を追加する親
     * @param {Array} presetList - ドロップダウンに並べるプリセット
     * @returns {object} dropdown と saveButton を持つオブジェクト
     */
    function createPresetRow(parentWindow, presetList) {
        var presetRow = parentWindow.add('group');
        presetRow.orientation = 'row';
        presetRow.alignment = ['fill', 'top'];
        presetRow.alignChildren = ['left', 'center'];

        /* 「プリセット：」は数値欄のラベル幅（NUMBER_LABEL_WIDTH）に収まらないので幅を固定しない
           This label does not fit the number-row label width, so let it size itself */
        var presetLabel = presetRow.add('statictext', undefined, labelText('label.preset'));
        presetLabel.helpTip = getLabel('tooltip.preset');

        var presetDropdown = presetRow.add('dropdownlist', undefined, []);
        for (var i = 0; i < presetList.length; i++) {
            presetDropdown.add('item', getLabel(presetList[i].labelKey));
        }
        /* 末尾は「カスタム」。手で値を変えたときに選ばれる / Custom sits last and is picked on any manual edit */
        presetDropdown.add('item', getLabel('preset.custom'));
        presetDropdown.helpTip = getLabel('tooltip.preset');
        presetDropdown.alignment = ['fill', 'center'];
        presetDropdown.selection = findDefaultPresetIndex(presetList);

        var saveButton = presetRow.add('button', undefined, getLabel('button.save'));
        saveButton.helpTip = getLabel('tooltip.save');
        /* 行が伸びてもボタンは広げない / the row may stretch, the button does not */
        saveButton.alignment = ['right', 'center'];
        saveButton.preferredSize.width = SAVE_BUTTON_WIDTH;

        return { dropdown: presetDropdown, saveButton: saveButton };
    }

    /**
     * 「ドロップシャドウ」パネルを組み立てる
     * @param {object} parentWindow - パネルを追加する親
     * @returns {object} チェックボックスと各数値欄を持つオブジェクト
     */
    function createDropShadowPanel(parentWindow) {
        var dropShadowPanel = parentWindow.add('panel', undefined, getLabel('panel.dropShadow'));
        setupPanel(dropShadowPanel);

        var addDropShadowCheckbox = dropShadowPanel.add('checkbox', undefined, getLabel('checkbox.dropShadow'));
        addDropShadowCheckbox.helpTip = getLabel('tooltip.dropShadow');
        addDropShadowCheckbox.alignment = ['left', 'center'];
        addDropShadowCheckbox.value = false;

        /* チェックと連動してまとめてディム表示にするための入れ物
           A container so the settings dim together with the checkbox */
        var shadowSettingsGroup = dropShadowPanel.add('group');
        shadowSettingsGroup.orientation = 'column';
        shadowSettingsGroup.alignChildren = ['fill', 'top'];
        shadowSettingsGroup.spacing = 6;

        return {
            addCheckbox: addDropShadowCheckbox,
            settingsGroup: shadowSettingsGroup,
            opacityField:  createNumberFieldRow(shadowSettingsGroup, 'label.shadowOpacity',  'tooltip.shadowOpacity',  DEFAULT_SHADOW_OPACITY,  '%'),
            offsetXField:  createNumberFieldRow(shadowSettingsGroup, 'label.offsetX',        'tooltip.shadowOffsetX',  DEFAULT_SHADOW_OFFSET_X, ' pt'),
            offsetYField:  createNumberFieldRow(shadowSettingsGroup, 'label.offsetY',        'tooltip.shadowOffsetY',  DEFAULT_SHADOW_OFFSET_Y, ' pt'),
            blurField:     createNumberFieldRow(shadowSettingsGroup, 'label.shadowBlur',     'tooltip.shadowBlur',     DEFAULT_SHADOW_BLUR,     ' pt'),
            darknessField: createNumberFieldRow(shadowSettingsGroup, 'label.shadowDarkness', 'tooltip.shadowDarkness', DEFAULT_SHADOW_DARKNESS, '%')
        };
    }

    /**
     * 「ルーペ」パネルを組み立てる
     * @param {object} parentWindow - パネルを追加する親
     * @returns {object} パネル本体と各コントロールを持つオブジェクト
     */
    function createLoupePanel(parentWindow) {
        var loupePanel = parentWindow.add('panel', undefined, getLabel('panel.loupe'));
        setupPanel(loupePanel);

        var addLoupeCheckbox = loupePanel.add('checkbox', undefined, getLabel('checkbox.addLoupe'));
        addLoupeCheckbox.helpTip = getLabel('tooltip.addLoupe');
        addLoupeCheckbox.alignment = ['left', 'center'];
        addLoupeCheckbox.value = false;

        /* チェックと連動してまとめてディム表示にするための入れ物
           A container so the settings dim together with the checkbox */
        var loupeSettingsGroup = loupePanel.add('group');
        loupeSettingsGroup.orientation = 'column';
        loupeSettingsGroup.alignChildren = ['fill', 'top'];
        loupeSettingsGroup.spacing = 6;

        var duplicateLoupeCheckbox = loupeSettingsGroup.add('checkbox', undefined, getLabel('checkbox.duplicateLoupe'));
        duplicateLoupeCheckbox.helpTip = getLabel('tooltip.duplicateLoupe');
        duplicateLoupeCheckbox.alignment = ['left', 'center'];
        duplicateLoupeCheckbox.value = false;

        var scaleByEffectCheckbox = loupeSettingsGroup.add('checkbox', undefined, getLabel('checkbox.scaleByEffect'));
        scaleByEffectCheckbox.helpTip = getLabel('tooltip.scaleByEffect');
        scaleByEffectCheckbox.alignment = ['left', 'center'];
        scaleByEffectCheckbox.value = false;

        return {
            panel: loupePanel,
            addCheckbox: addLoupeCheckbox,
            duplicateCheckbox: duplicateLoupeCheckbox,
            scaleByEffectCheckbox: scaleByEffectCheckbox,
            settingsGroup: loupeSettingsGroup,
            scaleField: createNumberFieldRow(loupeSettingsGroup, 'label.loupeScale', 'tooltip.loupeScale', DEFAULT_LOUPE_SCALE, '%'),
            offsetX: createOffsetSliderRow(loupeSettingsGroup, 'label.offsetX', 'tooltip.loupeOffsetX'),
            offsetY: createOffsetSliderRow(loupeSettingsGroup, 'label.offsetY', 'tooltip.loupeOffsetY'),
            resetPositionButton: createResetPositionButton(loupeSettingsGroup)
        };
    }

    /**
     * 「効果」パネルを組み立てる
     * @param {object} parentWindow - パネルを追加する親
     * @returns {object} 各ラジオと、半径・暗さの欄とその入れ物を持つオブジェクト
     */
    function createEffectPanel(parentWindow) {
        var effectPanel = parentWindow.add('panel', undefined, getLabel('panel.effect'));
        setupPanel(effectPanel);

        /* 左にラジオ、右に数値欄の2カラム / Two columns: the radios on the left, the number fields on the right */
        var effectBodyRow = effectPanel.add('group');
        effectBodyRow.orientation = 'row';
        effectBodyRow.alignment = ['fill', 'top'];
        effectBodyRow.alignChildren = ['left', 'top'];
        effectBodyRow.spacing = 15;

        /* ラジオは同じ親に入れないと排他にならない / radios must share a parent to stay exclusive */
        var effectRadioColumn = effectBodyRow.add('group');
        effectRadioColumn.orientation = 'column';
        effectRadioColumn.alignChildren = ['left', 'center'];
        effectRadioColumn.spacing = 6;

        var noneRadio = effectRadioColumn.add('radiobutton', undefined, getLabel('radio.effectNone'));
        noneRadio.helpTip = getLabel('tooltip.effectNone');

        var blurInsideRadio = effectRadioColumn.add('radiobutton', undefined, getLabel('radio.blurInside'));
        blurInsideRadio.helpTip = getLabel('tooltip.blurInside');
        blurInsideRadio.value = true;

        var blurOutsideRadio = effectRadioColumn.add('radiobutton', undefined, getLabel('radio.blurOutside'));
        blurOutsideRadio.helpTip = getLabel('tooltip.blurOutside');

        var spotlightRadio = effectRadioColumn.add('radiobutton', undefined, getLabel('radio.spotlight'));
        spotlightRadio.helpTip = getLabel('tooltip.spotlight');

        /* 選んだ効果で使う欄だけを有効にする。入れ物ごと切り替えて、項目名も一緒にディム表示にする
           Only the field the chosen effect uses stays enabled; switching the container dims its label too */
        var effectFieldColumn = effectBodyRow.add('group');
        effectFieldColumn.orientation = 'column';
        effectFieldColumn.alignChildren = ['left', 'top'];
        effectFieldColumn.spacing = 8;

        var blurRadius = createStackedNumberField(effectFieldColumn, 'label.blurRadius', 'tooltip.blurRadius', DEFAULT_BLUR_RADIUS, ' px');
        var spotlightDarkness = createStackedNumberField(effectFieldColumn, 'label.spotlightDarkness', 'tooltip.spotlightDarkness', DEFAULT_SPOTLIGHT_DARKNESS, '%');

        return {
            noneRadio: noneRadio,
            blurInsideRadio: blurInsideRadio,
            blurOutsideRadio: blurOutsideRadio,
            spotlightRadio: spotlightRadio,
            radiusGroup: blurRadius.group,
            radiusField: blurRadius.field,
            darknessGroup: spotlightDarkness.group,
            darknessField: spotlightDarkness.field
        };
    }

    /**
     * 「オプション」パネルを組み立てる
     * @param {object} parentWindow - パネルを追加する親
     * @returns {object} addStrokeCheckbox と addConnectorCheckbox を持つオブジェクト
     */
    function createOptionsPanel(parentWindow) {
        var optionsPanel = parentWindow.add('panel', undefined, getLabel('panel.option'));
        setupPanel(optionsPanel, 6);

        var addStrokeCheckbox = optionsPanel.add('checkbox', undefined, getLabel('checkbox.addStroke'));
        addStrokeCheckbox.helpTip = getLabel('tooltip.addStroke');
        addStrokeCheckbox.value = false;

        /* コネクターはライブラリーのグラフィックスタイルで描くので、ライブラリーが無ければ項目ごと出さない
           The connector is drawn by a graphic style from the library, so without the library the option is left out */
        var addConnectorCheckbox = null;
        if (getConnectorLibraryFile()) {
            addConnectorCheckbox = optionsPanel.add('checkbox', undefined, getLabel('checkbox.addConnector'));
            addConnectorCheckbox.helpTip = getLabel('tooltip.addConnector');
            addConnectorCheckbox.value = false;
        }

        return { addStrokeCheckbox: addStrokeCheckbox, addConnectorCheckbox: addConnectorCheckbox };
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
    // ダイアログボックス / Dialog
    // =========================================

    /**
     * ダイアログの中身を並べて、各パネルのコントロールを返す
     * @param {object} dialog - 追加先のダイアログ
     * @param {Array} presetList - ドロップダウンに並べるプリセット
     * @returns {object} preset、effect、option、dropShadow、loupe、buttonRow を持つオブジェクト
     */
    function createDialogContents(dialog, presetList) {
        var presetControls = createPresetRow(dialog, presetList);

        /* 上段：効果とオプション / Top row: the effect and the options */
        var topPanelRow = dialog.add('group');
        topPanelRow.orientation = 'row';
        topPanelRow.alignment = ['fill', 'top'];
        topPanelRow.alignChildren = ['fill', 'fill'];

        var effectControls = createEffectPanel(topPanelRow);
        var optionControls = createOptionsPanel(topPanelRow);

        /* 下段：ルーペとドロップシャドウ / Bottom row: loupe and drop shadow */
        var effectPanelRow = dialog.add('group');
        effectPanelRow.orientation = 'row';
        effectPanelRow.alignment = ['fill', 'top'];
        /* 背の低いルーペパネルを引き伸ばさず、上端で揃える
           Keep the shorter loupe panel at its own height, aligned to the top */
        effectPanelRow.alignChildren = ['fill', 'top'];

        var loupeControls = createLoupePanel(effectPanelRow);
        var dropShadowControls = createDropShadowPanel(effectPanelRow);

        /* ボタンエリア：左にプレビュー、右にキャンセル／OK / Button row: preview on the left, Cancel / OK on the right */
        var buttonRow = addButtonRow(dialog);
        var previewCheckbox = buttonRow.leftGroup.add('checkbox', undefined, getLabel('checkbox.preview'));
        previewCheckbox.helpTip = getLabel('tooltip.preview');
        previewCheckbox.value = true;
        var btnCancel = buttonRow.rightGroup.add('button', undefined, getLabel('button.cancel'), { name: 'cancel' });
        var btnOK = buttonRow.rightGroup.add('button', undefined, getLabel('button.ok'), { name: 'ok' });
        alignRightOnlyButtonRow(buttonRow);

        return {
            preset: presetControls,
            effect: effectControls,
            option: optionControls,
            loupe: loupeControls,
            dropShadow: dropShadowControls,
            buttonRow: { previewCheckbox: previewCheckbox, btnCancel: btnCancel, btnOK: btnOK }
        };
    }

    /**
     * 設定ダイアログを表示し、OKなら効果を確定する
     * @returns {void}
     */
    function showSettingsDialog() {
        var dialog = new Window('dialog', getLabel('dialog.title'));
        setupWindow(dialog);

        /* 保存した設定があれば先頭に置く。PRESETS は書き換えないよう複製してから使う
           The saved settings go first; copy PRESETS so the original array is never touched */
        var savedPreset = loadSavedPreset();
        var presetList = savedPreset ? [savedPreset].concat(PRESETS) : PRESETS.slice(0);
        var dialogControls = createDialogContents(dialog, presetList);
        var presetControls = dialogControls.preset;
        var effectControls = dialogControls.effect;
        var optionControls = dialogControls.option;
        var dropShadowControls = dialogControls.dropShadow;
        var loupeControls = dialogControls.loupe;
        var buttonRowControls = dialogControls.buttonRow;

        var isPreviewShown = false;
        var isClosedByButton = false;

        /**
         * 選択中のラジオから効果を読み取る
         * @returns {string} EFFECT_NONE / EFFECT_BLUR_INSIDE / EFFECT_BLUR_OUTSIDE / EFFECT_SPOTLIGHT のいずれか
         */
        function getEffectMode() {
            if (effectControls.noneRadio.value) return EFFECT_NONE;
            if (effectControls.blurOutsideRadio.value) return EFFECT_BLUR_OUTSIDE;
            if (effectControls.spotlightRadio.value) return EFFECT_SPOTLIGHT;
            return EFFECT_BLUR_INSIDE;
        }

        /* 数値欄と、その許容範囲。範囲はここだけに書く
           Every number field with its range, declared in one place */
        var numberFieldSpecs = {
            blurRadius:        { field: effectControls.radiusField,       min: 0,                  max: MAX_BLUR_RADIUS },
            spotlightDarkness: { field: effectControls.darknessField,     min: 0,                  max: 100 },
            shadowOpacity:     { field: dropShadowControls.opacityField,  min: 0,                  max: 100 },
            shadowOffsetX:     { field: dropShadowControls.offsetXField,  min: -MAX_SHADOW_OFFSET, max: MAX_SHADOW_OFFSET, fallback: 0 },
            shadowOffsetY:     { field: dropShadowControls.offsetYField,  min: -MAX_SHADOW_OFFSET, max: MAX_SHADOW_OFFSET, fallback: 0 },
            shadowBlur:        { field: dropShadowControls.blurField,     min: 0,                  max: MAX_SHADOW_BLUR },
            shadowDarkness:    { field: dropShadowControls.darknessField, min: 0,                  max: 100 },
            loupeScale:        { field: loupeControls.scaleField,         min: MIN_LOUPE_SCALE,    max: MAX_LOUPE_SCALE }
        };

        /* チェックボックスも設定キーで引けるようにする。読み取り・流し込み・イベント紐づけで共用する
           The checkboxes keyed by their setting name, shared by reading, applying and wiring */
        var checkboxSpecs = {
            addsStroke:          optionControls.addStrokeCheckbox,
            addsDropShadow:      dropShadowControls.addCheckbox,
            addsLoupe:           loupeControls.addCheckbox,
            duplicatesLoupe:     loupeControls.duplicateCheckbox,
            scalesLoupeByEffect: loupeControls.scaleByEffectCheckbox
        };
        /* コネクターは、ライブラリーがあってチェックボックスを出せたときだけ設定に加わる
           The connector joins the settings only when the library let its checkbox be created */
        if (optionControls.addConnectorCheckbox) {
            checkboxSpecs.addsConnector = optionControls.addConnectorCheckbox;
        }

        /**
         * 数値欄の現在値を、決めた範囲に収めて読み取る
         * @param {string} specKey - numberFieldSpecs のキー
         * @returns {number} 範囲内に収めた値
         */
        function readNumberField(specKey) {
            var fieldSpec = numberFieldSpecs[specKey];
            return clampRange(parseFloat(fieldSpec.field.text), fieldSpec.min, fieldSpec.max, fieldSpec.fallback);
        }

        /**
         * チェックの状態に合わせて各パネルの使用可否を切り替える
         * 半径はぼかすとき、暗さはスポットライトのとき、ルーペはマスク内をぼかすとき以外、
         * コネクターは「部分拡大」のときだけ使える
         * @returns {void}
         */
        function updateControlStates() {
            var effectMode = getEffectMode();
            effectControls.radiusGroup.enabled = (effectMode === EFFECT_BLUR_INSIDE || effectMode === EFFECT_BLUR_OUTSIDE);
            effectControls.darknessGroup.enabled = (effectMode === EFFECT_SPOTLIGHT);
            dropShadowControls.settingsGroup.enabled = dropShadowControls.addCheckbox.value;
            loupeControls.panel.enabled = (effectMode !== EFFECT_BLUR_INSIDE);
            loupeControls.settingsGroup.enabled = loupeControls.addCheckbox.value;
            /* ∧∨は自作描画なので、親の切り替えに合わせて描き直す / redraw the custom-drawn steppers */
            redrawSteppersIn(effectControls.radiusGroup);
            redrawSteppersIn(effectControls.darknessGroup);
            redrawSteppersIn(dropShadowControls.settingsGroup);
            redrawSteppersIn(loupeControls.panel);

            /* コネクターは、拡大したコピーができるとき（ルーペを複製するとき）だけ使える
               The connector needs a magnified copy to link to, so it follows the loupe's Duplicate */
            if (optionControls.addConnectorCheckbox) {
                optionControls.addConnectorCheckbox.enabled = canAddConnector({
                    effectMode: effectMode,
                    addsLoupe: loupeControls.addCheckbox.value,
                    duplicatesLoupe: loupeControls.duplicateCheckbox.value
                });
            }
        }

        /**
         * ダイアログの各コントロールから、今の設定をまとめて読み取る
         * @returns {object} プリセットと同じ形の設定
         */
        function collectSettings() {
            var settings = {
                effectMode: getEffectMode(),
                loupeOffsetX: Math.round(loupeControls.offsetX.value),
                loupeOffsetY: Math.round(loupeControls.offsetY.value)
            };
            var settingKey;
            for (settingKey in numberFieldSpecs) {
                settings[settingKey] = readNumberField(settingKey);
            }
            for (settingKey in checkboxSpecs) {
                settings[settingKey] = checkboxSpecs[settingKey].value;
            }
            return settings;
        }

        /**
         * 現在の設定で効果を組み立てる
         * @param {boolean} isCommitRun - true で確定実行、false でプレビュー
         * @returns {void}
         */
        function buildWithCurrentSettings(isCommitRun) {
            buildSpotlight(collectSettings(), isCommitRun);
        }

        /**
         * 表示中のプレビューを取り消す
         * @returns {void}
         */
        function clearPreview() {
            if (!isPreviewShown) return;
            discardPreviewItems();
            isPreviewShown = false;
        }

        /**
         * 直前のプレビューを取り消して描き直す
         * @returns {void}
         */
        function refreshPreview() {
            clearPreview();
            if (buttonRowControls.previewCheckbox.value) {
                /* 途中で失敗しても消し残さないよう、先にフラグを立てる
                   Flag it first so a failed build still gets cleaned up */
                isPreviewShown = true;
                buildWithCurrentSettings(false);
            }
            app.redraw();
        }

        /**
         * プレビューを取り消して、元の選択状態に戻す
         * @returns {void}
         */
        function restoreOriginalSelection() {
            clearPreview();
            doc.selection = [originalArtwork, originalMaskPath];
            app.redraw();
        }

        /**
         * プリセットの内容をダイアログの各コントロールへ流し込む
         * 値の代入では onClick / onChange が飛ばないので、描き直しは呼び出し側で行う
         * @param {object} preset - PRESETS の1件
         * @returns {void}
         */
        function applyPreset(preset) {
            effectControls.noneRadio.value = (preset.effectMode === EFFECT_NONE);
            effectControls.blurInsideRadio.value = (preset.effectMode === EFFECT_BLUR_INSIDE);
            effectControls.blurOutsideRadio.value = (preset.effectMode === EFFECT_BLUR_OUTSIDE);
            effectControls.spotlightRadio.value = (preset.effectMode === EFFECT_SPOTLIGHT);
            loupeControls.offsetX.value = preset.loupeOffsetX;
            loupeControls.offsetY.value = preset.loupeOffsetY;

            var settingKey;
            for (settingKey in numberFieldSpecs) {
                var presetField = numberFieldSpecs[settingKey].field;
                presetField.text = String(preset[settingKey]) + presetField.stepOptions.unit;
            }
            for (settingKey in checkboxSpecs) {
                checkboxSpecs[settingKey].value = preset[settingKey];
            }
        }

        /**
         * 手で値を変えたときに、プリセットの表示を「カスタム」へ移す
         * @returns {void}
         */
        function selectCustomPreset() {
            presetControls.dropdown.selection = presetList.length;
        }

        /**
         * 設定を変えたときの共通処理（カスタム表示にして、使用可否を直してから描き直す）
         * @returns {void}
         */
        function onSettingChanged() {
            selectCustomPreset();
            updateControlStates();
            refreshPreview();
        }

        /**
         * ルーペの位置を初期値（0）に戻して描き直す
         * @returns {void}
         */
        function resetLoupePosition() {
            loupeControls.offsetX.value = 0;
            loupeControls.offsetY.value = 0;
            onSettingChanged();
        }

        /**
         * 数値欄に∧∨・↑↓キーの範囲と入力確定をつなぐ
         * @param {object} fieldSpec - numberFieldSpecs の1件
         * @returns {void}
         */
        function wireNumberField(fieldSpec) {
            var stepOptions = fieldSpec.field.stepOptions;
            stepOptions.min = fieldSpec.min;
            stepOptions.max = fieldSpec.max;
            stepOptions.onStep = onSettingChanged;
            bindSteppedArrowKeys(fieldSpec.field, fieldSpec.field.stepperGroup); /* ↑↓キーも∧∨と同じ処理で増減 */
            fieldSpec.field.onChange = onSettingChanged;
        }

        var settingKey;
        for (settingKey in numberFieldSpecs) {
            wireNumberField(numberFieldSpecs[settingKey]);
        }
        for (settingKey in checkboxSpecs) {
            checkboxSpecs[settingKey].onClick = onSettingChanged;
        }

        /* コネクターはオンにした時点で取り込んでおく。プレビューにも出せて、読めないときはその場で分かる
           Importing the moment it is switched on lets the preview show it, and surfaces a failure right away */
        if (optionControls.addConnectorCheckbox) {
            optionControls.addConnectorCheckbox.onClick = function() {
                if (optionControls.addConnectorCheckbox.value && !ensureConnectorStyle()) {
                    optionControls.addConnectorCheckbox.value = false;
                    alert(getLabel('alert.connectorUnavailable') + '\n' + CONNECTOR_STYLE_NAME);
                }
                onSettingChanged();
            };
        }

        /* スライダーはドラッグ中の作り直しが重いので、離したときだけ描き直す
           Rebuilding while dragging is heavy, so only refresh once the slider is released */
        loupeControls.offsetX.onChange = onSettingChanged;
        loupeControls.offsetY.onChange = onSettingChanged;
        loupeControls.resetPositionButton.onClick = resetLoupePosition;

        effectControls.noneRadio.onClick = onSettingChanged;
        effectControls.blurInsideRadio.onClick = onSettingChanged;
        effectControls.blurOutsideRadio.onClick = onSettingChanged;
        effectControls.spotlightRadio.onClick = onSettingChanged;
        buttonRowControls.previewCheckbox.onClick = refreshPreview;

        presetControls.dropdown.onChange = function() {
            /* 末尾の「カスタム」を選んだときは何も流し込まない / picking Custom applies nothing */
            var presetIndex = presetControls.dropdown.selection.index;
            if (presetIndex >= presetList.length) return;

            applyPreset(presetList[presetIndex]);
            updateControlStates();
            refreshPreview();
        };

        presetControls.saveButton.onClick = function() {
            var settingsToSave = collectSettings();
            if (!saveSettingsToFile(settingsToSave)) return;

            /* 保存した設定をドロップダウンの先頭に反映する。既にあれば中身だけ差し替える
               Reflect it at the top of the dropdown, replacing the entry when one is already there */
            settingsToSave.labelKey = "preset.saved";
            if (presetList.length > 0 && presetList[0].labelKey === "preset.saved") {
                presetList[0] = settingsToSave;
            } else {
                presetList.unshift(settingsToSave);
                presetControls.dropdown.add('item', getLabel('preset.saved'), 0);
            }
            presetControls.dropdown.selection = 0;
        };

        buttonRowControls.btnOK.onClick = function() {
            /* プレビューを消してから確定実行 / drop the preview before the real run */
            clearPreview();
            buildWithCurrentSettings(true);
            /* 確定できてから閉じる印を立てる。途中で失敗したらプレビュー扱いのまま後片付けできる
               Flag it only once the build succeeded, so a failure still cleans up as a preview */
            isClosedByButton = true;
            app.redraw();
            dialog.close();
        };

        buttonRowControls.btnCancel.onClick = function() {
            isClosedByButton = true;
            restoreOriginalSelection();
            dialog.close();
        };

        /* 閉じるボタンで閉じられたときもプレビューを後片付けする
           Clean the preview up when the dialog is dismissed by its close box */
        dialog.onClose = function() {
            if (isClosedByButton) return;
            restoreOriginalSelection();
        };

        /* ダイアログを開いた時点の状態を整えてからプレビューを表示
           Settle the control states, then show the preview as the dialog opens */
        applyPreset(presetList[findDefaultPresetIndex(presetList)]);
        updateControlStates();
        refreshPreview();
        addVersionFooter(dialog);
        prepareDialogWindow(dialog, SCRIPT_NAME);
        dialog.show();
    }

    /**
     * 選択範囲のエッジとバウンディングボックスの表示を切り替える
     * どちらもトグルなので、実行時と終了時に1回ずつ呼べば元の状態に戻る
     * @returns {void}
     */
    function toggleEdgesAndBoundingBox() {
        app.executeMenuCommand('edge');
        app.executeMenuCommand('AI Bounding Box Toggle');
    }

    /**
     * 選択を確かめてダイアログを開く
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) {
            alert(getLabel('alert.noDocument'));
            return;
        }

        doc = app.activeDocument;

        var pickedItems = pickArtworkAndMaskPath(doc.selection);
        if (pickedItems.artworkCount !== 1 || pickedItems.maskPathCount !== 1) {
            alert(getLabel('alert.needArtworkAndPath'));
            return;
        }

        originalArtwork = pickedItems.artwork;
        originalMaskPath = pickedItems.maskPath;

        /* 実行中はエッジとバウンディングボックスを隠して、プレビューを仕上がりのまま確認できるようにする
           Hide the selection edges and the bounding box while the script runs, so the preview reads as the result */
        toggleEdgesAndBoundingBox();
        showSettingsDialog();
        toggleEdgesAndBoundingBox();
    }

    main();
})();
