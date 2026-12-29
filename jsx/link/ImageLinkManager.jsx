#target illustrator
#targetengine "ImageLinkManagerEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.ImageLinkManager
Meta-Default-language=ja
Name=配置画像の埋め込み・解除・リンクをまとめて扱う
Name[en]=Embed, unembed and relink placed images in one dialog
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.3.15
Release-Date=2025-12-21
Tags=link,リンク
X-com.swwwitch-Script-Name=ImageLinkManager
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ImageLinkManager.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ImageLinkManager.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/link/ImageLinkManager.jsx
Description-BEGIN
[ja]
配置画像に対する「埋め込み」「埋め込み解除」「リセット」「ケイ線」「リンク」を、1つのダイアログでまとめて扱います。
ダイアログ上部のモードで処理を切り替え、対応するパネルだけが有効になります。
[en]
Handles Embed, Unembed, Reset, Stroke and Relink for placed images from a single dialog.
The mode selector at the top switches the operation, and only the matching panel stays enabled.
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
    "Version": "1.3.15",
    "Name": "配置画像の埋め込み・解除・リンクをまとめて扱う",
    "X-com.swwwitch-Script-Name": "ImageLinkManager",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ImageLinkManager.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ImageLinkManager.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/link/ImageLinkManager.jsx"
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

    /* 日英ラベル定義 / Japanese-English label definitions */
    var LABELS = {
      dialogTitle: {
        ja: "まるっと配置画像",
        en: "Image Link Manager"
      },

      // ===== Mode (top) =====
      modeEmbed: { ja: "埋め込み", en: "Embed" },
      modeRelease: { ja: "解除", en: "Unembed" },
      modeKeisen: { ja: "ケイ", en: "Stroke" },
      modeReset: { ja: "リセット", en: "Reset" },
      modeLink: { ja: "リンク", en: "Link" },

      // ===== Tooltips =====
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
        stepDownInteger: { ja: "値を減らす（shift＋クリックで10の倍数へ）", en: "Decrease (Shift-click to snap to 10s)" }
      },
      tipModeEmbed: { ja: "配置画像をドキュメントに埋め込みます。", en: "Embeds the placed images into the document." },
      tipModeRelease: { ja: "埋め込み画像をファイルへ書き出し、リンクに戻します。", en: "Writes embedded images out to files and links to them instead." },
      tipModeKeisen: { ja: "配置画像にケイ線を追加します。", en: "Adds a rule around the placed images." },
      tipModeReset: { ja: "配置画像に掛かっている変形（回転・シアーなど）を元に戻します。", en: "Undoes the transforms applied to placed images, such as rotation and shear." },
      tipModeLink: { ja: "リンクの更新やさしかえを行います。", en: "Updates or replaces the links." },
      tipEmbedSelection: { ja: "選択している配置画像だけを埋め込みます。", en: "Embeds only the selected placed images." },
      tipEmbedAll: { ja: "ドキュメント内のすべての配置画像を埋め込みます。", en: "Embeds every placed image in the document." },
      tipReleaseSelection: { ja: "選択している埋め込み画像だけをリンクに戻します。", en: "Unembeds only the selected images." },
      tipReleaseAll: { ja: "ドキュメント内のすべての埋め込み画像をリンクに戻します。", en: "Unembeds every embedded image in the document." },
      tipKeisenStrokeOnly: { ja: "配置画像にそのまま線を追加します。画像の形は変わりません。", en: "Adds a stroke straight to the placed image, leaving its shape alone." },
      tipKeisenClipGroup: { ja: "配置画像を長方形でクリップしてから、その長方形に線を追加します。角丸にできます。", en: "Clips the image with a rectangle and strokes that rectangle, so the corners can be rounded." },
      tipKeisenRoundCorners: { ja: "クリップした長方形の角を丸めます。半径は右の欄で指定します。", en: "Rounds the corners of the clipping rectangle. The field on the right sets the radius." },
      tipLinkUpdate: { ja: "リンク切れや更新のある画像を、いまのリンク先で読み直します。", en: "Reloads the images from their current link paths." },
      tipLinkRelinkAll: { ja: "すべてのリンクを、選んだファイルへ張り替えます。", en: "Relinks every image to a file you choose." },
      tipResetReplace: { ja: "画像を同じ位置に置き直して、変形を落とします。", en: "Re-places the image at the same spot, dropping its transforms." },
      tipResetRotate: { ja: "回転を元に戻します。", en: "Clears the rotation." },
      tipResetSkew: { ja: "シアー（傾き）を元に戻します。", en: "Clears the shear." },
      tipResetRatio: { ja: "縦横比を元に戻します。", en: "Restores the original aspect ratio." },
      tipResetFlip: { ja: "反転を元に戻します。", en: "Clears the flip." },
      tipResetScale: { ja: "拡大・縮小率を右の欄の値にそろえます。", en: "Sets the scale to the value in the field on the right." },
      tipScale: { ja: "そろえる拡大・縮小率（％）です。", en: "The scale, in percent, every image is set to." },

      // ===== Panels =====
      panelEmbed: { ja: "埋め込み", en: "Embed" },
      panelRelease: { ja: "解除", en: "Unembed" },
      panelKeisen: { ja: "ケイ", en: "Stroke" },
      panelReset: { ja: "リセット", en: "Reset" },
      panelLink: { ja: "リンク", en: "Link" },
      linkUpdate: { ja: "リンクを更新", en: "Update links" },
      linkRelinkAll: { ja: "すべてさしかえ", en: "Relink all" },

      // ===== Embed options =====
      embedSelection: { ja: "選択した配置画像のみ", en: "Selected placed images only" },
      embedAll: { ja: "すべての配置画像", en: "All placed images" },

      // ===== Release options =====
      releaseSelection: { ja: "選択した画像のみ", en: "Selected images only" },
      releaseAll: { ja: "すべての画像", en: "All images" },

      // ===== Keisen options =====
      keisenStrokeOnly: { ja: "ケイ線のみを追加", en: "Add rules only" },
      keisenClipGroup: { ja: "クリップグループ", en: "Clipping group" },
      keisenRoundCorners: { ja: "角丸", en: "Round corners" },

      // ===== Reset options =====
      resetReplace: { ja: "再配置", en: "Re-place" },
      resetRotate: { ja: "回転", en: "Rotation" },
      resetSkew: { ja: "シアー", en: "Shear" },
      resetRatio: { ja: "縦横比", en: "Aspect ratio" },
      resetFlip: { ja: "反転", en: "Flip" },
      resetScale: { ja: "スケール", en: "Scale" },

      // ===== Buttons =====
      ok: { ja: "OK", en: "OK" },
      cancel: { ja: "キャンセル", en: "Cancel" },

      // ===== Alerts / Errors =====
      alertSelectObject: { ja: "オブジェクトを選択してください。", en: "Please select an object." },
      alertKeisenError: { ja: "ケイ線の処理中にエラーが発生しました。\n", en: "An error occurred while processing rules.\n" },
      alertClipCannot: {
        ja: "クリップグループ化できる選択ではありません。\n（例：画像1つ、または 画像1つ+パス1つ、または 複数オブジェクト+パス）",
        en: "The selection cannot be converted into a clipping group.\n(Example: one image, one image + one path, or multiple objects + one path)"
      },
      errInvalidRoundRadius: {
        ja: "角丸の値が不正です。0以上の数値を入力してください。",
        en: "Invalid round radius. Please enter a number 0 or greater."
      },
      alertLinkedCannotUnembed: {
        ja: "リンク画像は解除できません。\n埋め込み画像を選択して実行してください。",
        en: "Linked images cannot be unembedded.\nPlease select embedded images and run again."
      },
      alertDocNotSaved: {
        ja: "Illustratorドキュメントが保存されていないため、「埋め込み解除」は実行できません。\n先にドキュメントを保存してください。",
        en: "The Illustrator document is not saved. Unembed cannot be executed.\nPlease save the document first."
      },
      // ===== Link dialogs / alerts =====
      dialogSelectReplaceFile: { ja: "置換するファイルを選択してください", en: "Select a file to relink to" },
      alertSelectPlacedItem: { ja: "配置画像（リンク画像）を1つ選択してください。", en: "Please select one placed (linked) image." },
      alertSelectedNotPlacedItem: { ja: "選択されたアイテムは配置画像ではありません。", en: "The selected item is not a placed image." },
      alertFileSelectionCanceled: { ja: "ファイルの選択がキャンセルされました。", en: "File selection was canceled." },
      alertEmbeddedDoneSuffix: { ja: "個の画像を埋め込みました", en: " image(s) embedded." },
      alertReleasedDoneSuffix: { ja: "個の画像を解除しました", en: " image(s) unembedded." },
      alertLinkedCreatedPrefix: { ja: "（リンク作成: ", en: "(Links created: " },
      alertLinkedCreatedSuffix: { ja: "）", en: ")" },
      alertLinkedCreateZeroNote: {
        ja: "\n\n※リンク作成が確認できませんでした。書き出し先フォルダや権限、ドキュメントの保存状態をご確認ください。",
        en: "\n\nNote: No links were detected as created. Please check the export folder, permissions, and whether the document is saved."
      },
      alertUnembedFailed: {
        ja: "解除できませんでした。\n\n",
        en: "Unembed failed.\n\n"
      }
    };

    /**
     * ===== Units (from rulerType) =====
     */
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

    function showDialog() {
        var dlg = new Window('dialog', LABELS.dialogTitle[uiLang]);
        setupWindow(dlg);

        // ===== モード選択（上部）/ Mode (top) =====
        var modeWrap = dlg.add('group');
        modeWrap.orientation = 'row';
        modeWrap.alignment = 'center';

        var modeGroup = modeWrap.add('group');
        modeGroup.orientation = 'row';
        modeGroup.alignChildren = ['left', 'center'];

        var rbModeEmbed = modeGroup.add('radiobutton', undefined, getLabel('modeEmbed'));
        rbModeEmbed.helpTip = getLabel('tipModeEmbed');
        var rbModeRelease = modeGroup.add('radiobutton', undefined, getLabel('modeRelease'));
        rbModeRelease.helpTip = getLabel('tipModeRelease');
        var rbModeKeisen = modeGroup.add('radiobutton', undefined, getLabel('modeKeisen'));
        rbModeKeisen.helpTip = getLabel('tipModeKeisen');
        var rbModeReset = modeGroup.add('radiobutton', undefined, getLabel('modeReset'));
        rbModeReset.helpTip = getLabel('tipModeReset');
        var rbModeLink = modeGroup.add('radiobutton', undefined, getLabel('modeLink'));
        rbModeLink.helpTip = getLabel('tipModeLink');

        rbModeEmbed.value = true; // デフォルト

        // ===== 2 columns wrapper =====
        var columns = dlg.add('group');
        columns.orientation = 'row';
        columns.alignChildren = ['fill', 'top'];
        columns.spacing = COLUMN_SPACING;

        var leftCol = columns.add('group');
        leftCol.orientation = 'column';
        leftCol.alignChildren = ['fill', 'top'];

        var rightCol = columns.add('group');
        rightCol.orientation = 'column';
        rightCol.alignChildren = ['fill', 'top'];

        // ===== 埋め込み / Embed =====
        var panelEmbed = leftCol.add('panel', undefined, getLabel('panelEmbed'));
        setupPanel(panelEmbed, 6);
        panelEmbed.alignChildren = 'left';

        var rbEmbedSelection = panelEmbed.add('radiobutton', undefined, getLabel('embedSelection'));
        rbEmbedSelection.helpTip = getLabel('tipEmbedSelection');
        var rbEmbedAll = panelEmbed.add('radiobutton', undefined, getLabel('embedAll'));
        rbEmbedAll.helpTip = getLabel('tipEmbedAll');
        rbEmbedSelection.value = true; // デフォルト

        // 選択がない場合は「すべての配置画像」を自動選択
        var hasSelection = false;
        try {
            hasSelection = (app.documents.length > 0 && app.activeDocument.selection && app.activeDocument.selection.length > 0);
        } catch (e) {
            hasSelection = false;
        }
        if (!hasSelection) {
            rbEmbedSelection.value = false;
            rbEmbedAll.value = true;
        }

        // ===== 解除 / Release =====
        var panelRelease = leftCol.add('panel', undefined, getLabel('panelRelease'));
        setupPanel(panelRelease, 6);
        panelRelease.alignChildren = 'left';

        var rbReleaseSelection = panelRelease.add('radiobutton', undefined, getLabel('releaseSelection'));
        rbReleaseSelection.helpTip = getLabel('tipReleaseSelection');
        var rbReleaseAll = panelRelease.add('radiobutton', undefined, getLabel('releaseAll'));
        rbReleaseAll.helpTip = getLabel('tipReleaseAll');
        rbReleaseSelection.value = true; // デフォルト

        // 選択がない場合は「すべての画像」を自動選択（解除）
        if (!hasSelection) {
            rbReleaseSelection.value = false;
            rbReleaseAll.value = true;
        }

        // ===== ケイ線 / Rules =====
        var panelKeisen = leftCol.add('panel', undefined, getLabel('panelKeisen'));
        setupPanel(panelKeisen, 6);
        panelKeisen.alignChildren = ['left', 'top'];

        var rbKeisenStrokeOnly = panelKeisen.add('radiobutton', undefined, getLabel('keisenStrokeOnly'));
        rbKeisenStrokeOnly.helpTip = getLabel('tipKeisenStrokeOnly');
        var rbKeisenClipGroup = panelKeisen.add('radiobutton', undefined, getLabel('keisenClipGroup'));
        rbKeisenClipGroup.helpTip = getLabel('tipKeisenClipGroup');

        // 選択オブジェクト全体の外接矩形から角丸のデフォルト値を算出
        function calcDefaultRoundRadiusFromSelection(currentSelection) {
            try {
                if (!currentSelection || currentSelection.length === 0) return 10;

                var top = -Infinity, left = Infinity, bottom = Infinity, right = -Infinity;
                for (var i = 0, n = currentSelection.length; i < n; i++) {
                    var b = currentSelection[i].geometricBounds; // [top, left, bottom, right]
                    if (!b || b.length !== 4) continue;
                    if (b[0] > top) top = b[0];
                    if (b[1] < left) left = b[1];
                    if (b[2] < bottom) bottom = b[2];
                    if (b[3] > right) right = b[3];
                }

                if (!isFinite(top) || !isFinite(left) || !isFinite(bottom) || !isFinite(right)) return 10;

                var height = Math.abs(top - bottom);
                var width = Math.abs(right - left);
                var A = height + width;
                var B = A / 2;
                var r = Math.max(0, B / 20);
                return r;
            } catch (e) {
                return 10;
            }
        }

        /* 角丸の欄は定規の単位（ダイアログを開くときに一度だけ読む）/ The radius field uses the ruler unit, read once */
        var rulerUnit = getUnitInfo();

        /* 初期値は pt で求め、定規の単位にして小数2桁に丸める / The default is computed in pt, then shown in the ruler unit (2 decimals) */
        var defaultRoundRadiusPt = 10;
        try {
            if (app.documents.length > 0) {
                defaultRoundRadiusPt = calcDefaultRoundRadiusFromSelection(app.activeDocument.selection);
            }
        } catch (eSel) {
            defaultRoundRadiusPt = 10;
        }
        var defaultRoundRadius = Math.round(ptToUnit(defaultRoundRadiusPt, rulerUnit) * 100) / 100;

        // 角丸（クリップグループ用）
        var roundRow = panelKeisen.add('group');
        roundRow.orientation = 'row';
        roundRow.alignChildren = ['left', 'center'];
        roundRow.margins = [20, 0, 0, 0]; // インデント

        var cbKeisenRoundCorners = roundRow.add('checkbox', undefined, getLabel('keisenRoundCorners'));
        cbKeisenRoundCorners.helpTip = getLabel('tipKeisenRoundCorners');
        cbKeisenRoundCorners.value = true;

        /* ∧∨と入力欄は隙間0で突き合わせる。角丸は0以上 / stepper butts the field; radius is 0 or more */
        var roundFieldGroup = roundRow.add('group');
        roundFieldGroup.orientation = 'row';
        roundFieldGroup.alignChildren = ['left', 'center'];
        roundFieldGroup.spacing = 0;
        roundFieldGroup.margins = 0;
        var etKeisenRoundRadius;
        var roundRadiusStepper = addStepper(roundFieldGroup, function () { return etKeisenRoundRadius; }, { min: 0 });
        etKeisenRoundRadius = roundFieldGroup.add('edittext', undefined, String(defaultRoundRadius));
        etKeisenRoundRadius.stepperGroup = roundRadiusStepper;
        bindSteppedArrowKeys(etKeisenRoundRadius, roundRadiusStepper);
        etKeisenRoundRadius.helpTip = getLabel('tipKeisenRoundCorners');
        etKeisenRoundRadius.characters = 6;
        var stKeisenRoundUnit = roundRow.add('statictext', undefined, rulerUnit.label);

        // 初期状態
        cbKeisenRoundCorners.enabled = false;
        setFieldEnabled(etKeisenRoundRadius, false);
        stKeisenRoundUnit.enabled = false;

        rbKeisenStrokeOnly.value = true;

        function updateKeisenRoundUI() {
            var clipEnabled = (rbKeisenClipGroup.value === true);
            cbKeisenRoundCorners.enabled = clipEnabled;

            var radiusEnabled = clipEnabled && (cbKeisenRoundCorners.value === true);
            setFieldEnabled(etKeisenRoundRadius, radiusEnabled);
            stKeisenRoundUnit.enabled = radiusEnabled;
        }

        rbKeisenStrokeOnly.onClick = updateKeisenRoundUI;
        rbKeisenClipGroup.onClick = updateKeisenRoundUI;
        cbKeisenRoundCorners.onClick = updateKeisenRoundUI;
        updateKeisenRoundUI();

        etKeisenRoundRadius.onChange = function () {
            var v = Number(etKeisenRoundRadius.text);
            if (isNaN(v)) return;
            etKeisenRoundRadius.text = String(v);
        };

        // ===== リセット / Reset (right column) =====
        var panelReset = rightCol.add('panel', undefined, getLabel('panelReset'));
        setupPanel(panelReset, 6);
        panelReset.alignChildren = ['left', 'top'];

        // ===== リンク / Link (right column) =====
        var panelLink = rightCol.add('panel', undefined, getLabel('panelLink'));
        setupPanel(panelLink, 6);
        panelLink.alignChildren = ['left', 'top'];

        // リンク：操作（ロジックは追って）
        var gLinkMode = panelLink.add('group');
        gLinkMode.orientation = 'column';
        gLinkMode.alignChildren = ['left', 'center'];

        var rbLinkUpdate = gLinkMode.add('radiobutton', undefined, getLabel('linkUpdate'));
        rbLinkUpdate.helpTip = getLabel('tipLinkUpdate');
        var rbLinkRelinkAll = gLinkMode.add('radiobutton', undefined, getLabel('linkRelinkAll'));
        rbLinkRelinkAll.helpTip = getLabel('tipLinkRelinkAll');

        // デフォルト：リンクを更新
        rbLinkUpdate.value = true;

        // （ResetTransform のUIを右カラムに移植：ロジックは後で接続）
        var cbReplaceReset = panelReset.add('checkbox', undefined, getLabel('resetReplace'));
        cbReplaceReset.helpTip = getLabel('tipResetReplace');
        cbReplaceReset.value = false;

        var cbRotate = panelReset.add('checkbox', undefined, getLabel('resetRotate'));
        cbRotate.helpTip = getLabel('tipResetRotate');
        var cbSkew = panelReset.add('checkbox', undefined, getLabel('resetSkew'));
        cbSkew.helpTip = getLabel('tipResetSkew');
        var cbRatio = panelReset.add('checkbox', undefined, getLabel('resetRatio'));
        cbRatio.helpTip = getLabel('tipResetRatio');
        var cbFlip = panelReset.add('checkbox', undefined, getLabel('resetFlip'));
        cbFlip.helpTip = getLabel('tipResetFlip');
        var cbScale = panelReset.add('checkbox', undefined, getLabel('resetScale'));
        cbScale.helpTip = getLabel('tipResetScale');

        cbRotate.value = true;
        cbSkew.value = true;
        cbRatio.value = true;
        cbFlip.value = true;
        cbScale.value = false;

        // スケール（%）
        var gScale = panelReset.add('group');
        gScale.orientation = 'row';
        gScale.alignChildren = 'center';

        /* ∧∨と入力欄は隙間0で突き合わせる。倍率は1%以上 / stepper butts the field; scale is 1% or more */
        var scaleFieldGroup = gScale.add('group');
        scaleFieldGroup.orientation = 'row';
        scaleFieldGroup.alignChildren = ['left', 'center'];
        scaleFieldGroup.spacing = 0;
        scaleFieldGroup.margins = 0;
        var etScale;
        var scaleStepper = addStepper(scaleFieldGroup, function () { return etScale; }, { min: 1 });
        etScale = scaleFieldGroup.add('edittext', undefined, '100');
        etScale.stepperGroup = scaleStepper;
        bindSteppedArrowKeys(etScale, scaleStepper);
        etScale.helpTip = getLabel('tipScale');
        etScale.characters = 5;
        var stPercent = gScale.add('statictext', undefined, '%');

        /**
         * 入力欄の有効／無効を∧∨ごと切り替える（∧∨は自作描画なので描き直してディム表示を変える）
         * @param {EditText} numberInput - stepperGroup を持つ入力欄
         * @param {boolean} isEnabled - 有効にするなら true
         * @returns {void}
         */
        function setFieldEnabled(numberInput, isEnabled) {
            numberInput.enabled = isEnabled;
            numberInput.stepperGroup.enabled = isEnabled;
            redrawSteppersIn(numberInput.stepperGroup);
        }

        // スケールUIの有効/無効
        setFieldEnabled(etScale, cbScale.value);
        stPercent.enabled = cbScale.value;
        cbScale.onClick = function () {
            var on = cbScale.value;
            setFieldEnabled(etScale, on);
            stPercent.enabled = on;
            if (on) {
                try {
                    etScale.active = true;
                    if (typeof etScale.select === 'function') {
                        etScale.select();
                    } else if (typeof etScale.textselection !== 'undefined') {
                        etScale.textselection = etScale.text;
                    }
                } catch (e) { }
            }
        };

        // 再配置ONのときは他をディム（ただし「スケール」は指定可能）
        function updateResetPanelEnabled() {
            var replaceOn = cbReplaceReset.value;

            // 再配置ONのときは「スケール」を自動ON（デフォルト100%のまま指定可能に）
            if (replaceOn) {
                cbScale.value = true;
            }

            // 再配置ONのときは回転/シアー/縦横比/反転を無効化
            cbRotate.enabled = !replaceOn;
            cbSkew.enabled = !replaceOn;
            cbRatio.enabled = !replaceOn;
            cbFlip.enabled = !replaceOn;

            // スケールは再配置ONでも指定可能
            cbScale.enabled = true;

            // スケール入力欄は cbScale に追従（再配置ONでも可）
            setFieldEnabled(etScale, cbScale.value);
            stPercent.enabled = cbScale.value;
        }
        cbReplaceReset.onClick = function () { updateResetPanelEnabled(); };
        updateResetPanelEnabled();

        // UI：パネルのディム切替
        function updatePanelState() {
            panelEmbed.enabled = rbModeEmbed.value;
            panelRelease.enabled = rbModeRelease.value;
            panelReset.enabled = rbModeReset.value;
            panelKeisen.enabled = rbModeKeisen.value;
            panelLink.enabled = rbModeLink.value;
            /* ∧∨のディム表示を切り替える / update stepper dimming */
            redrawSteppersIn(panelReset);
            redrawSteppersIn(panelKeisen);
        }
        rbModeEmbed.onClick = updatePanelState;
        rbModeRelease.onClick = updatePanelState;
        rbModeReset.onClick = updatePanelState;
        rbModeKeisen.onClick = updatePanelState;
        rbModeLink.onClick = updatePanelState;
        updatePanelState();

        /* モードを 埋め込み(E) / 解除(U) / リセット(R) / ケイ線(S) / リンク(L) で切り替える（数値欄の入力中も効く）
           Switch the mode with E / U / R / S / L (also while a numeric field has focus) */
        addKeyShortcuts(dlg, {
            'E': rbModeEmbed,
            'U': rbModeRelease,
            'R': rbModeReset,
            'S': rbModeKeisen,
            'L': rbModeLink
        }, { numericFields: [etKeisenRoundRadius, etScale] });

        // ===== Buttons (center) =====
        var buttonRow = addButtonRow(dlg);

        var btnCancel = buttonRow.rightGroup.add('button', undefined, getLabel('cancel'), { name: 'cancel' });
        var btnOK = buttonRow.rightGroup.add('button', undefined, getLabel('ok'), { name: 'ok' });
        alignRightOnlyButtonRow(buttonRow);

        btnOK.onClick = function () {
            dlg.close(1);
        };
        btnCancel.onClick = function () {
            dlg.close(0);
        };

        addVersionFooter(dlg); /* 左下にスクリプト名とバージョン / script name and version at the bottom left */
        prepareDialogWindow(dlg, SCRIPT_NAME);
        var result = dlg.show();
        if (result !== 1) return null;

        return {
            mode: rbModeEmbed.value ? 'embed' : (rbModeRelease.value ? 'release' : (rbModeReset.value ? 'reset' : (rbModeLink.value ? 'link' : 'keisen'))),
            embedMode: rbEmbedAll.value ? 'all' : 'selection',
            releaseMode: rbReleaseAll.value ? 'all' : 'selection',
            keisenOptions: {
                mode: rbKeisenStrokeOnly.value ? 'strokeOnly' : 'clipGroup',
                roundCorners: (cbKeisenRoundCorners.value === true),
                /* 欄の値は定規の単位なので pt にする / the field is in the ruler unit, so convert to pt */
                roundRadius: (function () {
                    var n = parseFloat(etKeisenRoundRadius.text, 10);
                    if (isNaN(n)) n = 0;
                    if (n < 0) n = 0;
                    return unitToPt(n, rulerUnit);
                })()
            },
            linkOptions: {
                mode: rbLinkRelinkAll.value ? 'relinkAll' : 'update'
            },
            resetOptions: {
                rotate: cbRotate.value,
                skew: cbSkew.value,
                ratio: cbRatio.value,
                flip: cbFlip.value,
                replaceReset: cbReplaceReset.value,
                scale: cbScale.value,
                scalePercent: (function () {
                    var n = parseFloat(etScale.text, 10);
                    if (isNaN(n)) n = 100;
                    if (n <= 0) n = 100;
                    n = Math.round(n);
                    return n;
                })()
            }
        };
    }

    // ===== Collectors =====
    function collectPlacedItemsFromSelection(selection) {
        var results = [];

        function walk(item) {
            if (!item) return;
            if (item.typename === 'PlacedItem') {
                results.push(item);
                return;
            }
            if (item.typename === 'GroupItem') {
                for (var i = 0; i < item.pageItems.length; i++) {
                    walk(item.pageItems[i]);
                }
            }
        }

        for (var i = 0; i < selection.length; i++) {
            walk(selection[i]);
        }

        return results;
    }

    function collectAllPlacedItems(doc) {
        var results = [];
        var items = doc.placedItems;
        for (var i = 0; i < items.length; i++) {
            results.push(items[i]);
        }
        return results;
    }

    function collectRasterItemsFromSelection(selection) {
        var results = [];

        function isEmbeddedPlacedItem(it) {
            if (!it || it.typename !== 'PlacedItem') return false;
            try {
                return (it.file == null);
            } catch (e) {
                return true;
            }
        }

        function walk(item) {
            if (!item) return;

            if (item.typename === 'RasterItem') {
                results.push(item);
                return;
            }

            if (isEmbeddedPlacedItem(item)) {
                results.push(item);
                return;
            }

            if (item.typename === 'GroupItem') {
                for (var i = 0; i < item.pageItems.length; i++) {
                    walk(item.pageItems[i]);
                }
            }
        }

        for (var i = 0; i < selection.length; i++) {
            walk(selection[i]);
        }

        return results;
    }

    function collectAllRasterItems(doc) {
        var results = [];

        // RasterItem（埋め込み画像）
        try {
            var r = doc.rasterItems;
            for (var i = 0; i < r.length; i++) {
                results.push(r[i]);
            }
        } catch (e) { }

        // 念のため：埋め込み後も PlacedItem のまま残るケース
        try {
            var p = doc.placedItems;
            for (var j = 0; j < p.length; j++) {
                try {
                    if (p[j].file == null) {
                        results.push(p[j]);
                    }
                } catch (e2) {
                    // file 参照で例外の場合も embedded 扱い
                    results.push(p[j]);
                }
            }
        } catch (e3) { }

        return results;
    }

    function selectionHasLinkedPlacedItem(selection) {
        function isLinkedPlacedItem(it) {
            if (!it || it.typename !== 'PlacedItem') return false;
            try {
                return (it.file != null && it.file.exists);
            } catch (e) {
                // file 参照で例外の場合は「リンク」とは断定しない
                return false;
            }
        }

        function walk(item) {
            if (!item) return false;
            if (isLinkedPlacedItem(item)) return true;
            if (item.typename === 'GroupItem') {
                for (var i = 0; i < item.pageItems.length; i++) {
                    if (walk(item.pageItems[i])) return true;
                }
            }
            return false;
        }

        for (var i = 0; i < selection.length; i++) {
            if (walk(selection[i])) return true;
        }
        return false;
    }

    // ===== Reset Transform (placed/raster) =====
    function collectPlacedOrRasterFromSelection(selection) {
        var results = [];
        function walk(item) {
            if (!item) return;
            var itemTypeName = item.typename;
            if (itemTypeName === 'PlacedItem' || itemTypeName === 'RasterItem') {
                results.push(item);
                return;
            }
            if (itemTypeName === 'GroupItem') {
                for (var i = 0; i < item.pageItems.length; i++) {
                    walk(item.pageItems[i]);
                }
            }
        }
        for (var i = 0; i < selection.length; i++) {
            walk(selection[i]);
        }
        return results;
    }

    function applyResetTransformToItems(opts, items) {
        if (!items || items.length === 0) return;

        var previousInteractionLevel = app.userInteractionLevel;
        app.userInteractionLevel = UserInteractionLevel.DONTDISPLAYALERTS;

        try {
            for (var i = 0; i < items.length; i++) {
                var it = items[i];
                if (!it || !it.typename) continue;
                if (it.typename !== 'PlacedItem' && it.typename !== 'RasterItem') continue;
                resetTransformOne(it, it.typename, opts || {});
            }
        } finally {
            app.userInteractionLevel = previousInteractionLevel;
            app.redraw();
        }
    }

    function resetTransformOne(item, objectType, opts) {
        var sign = (objectType === 'RasterItem') ? -1 : 1;

        if (!opts) opts = {};
        if (!opts.rotate && !opts.skew && !opts.scale && !opts.ratio && !opts.flip && !opts.replaceReset) return;

        // Re-place reset (PlacedItem only)
        // ※再配置後にスケール（%）指定がある場合は、その値を適用できるようにする
        if (opts.replaceReset && objectType === 'PlacedItem') {
            var replaced = replacePlacedItemToReset(item); // old item is removed inside
            if (replaced && opts.scale) {
                // 念のため：基準を正規化してから指定%を適用
                try { normalizeScaleOnly(replaced); } catch (eNS) { }
                try { applyUniformScalePercent(replaced, opts.scalePercent); } catch (eSP) { }
            }
            return;
        }

        withBBoxResetAndRecenter(item, function () {
            if (opts.rotate && hasMatrix(item)) {
                cancelRotation(item, sign);
            }

            if (opts.flip && hasMatrix(item)) {
                try {
                    var mNow = item.matrix;
                    var fh = isFlippedHorizontal(mNow);
                    var fv = isFlippedVertical(mNow);
                    if (fh && fv) unflipBoth(item);
                    else if (fh) unflipHorizontal(item);
                    else if (fv) unflipVertical(item);
                } catch (eFlip) { }
            }

            if (opts.ratio) {
                equalizeScaleToMax(item);
            }

            if (opts.scale) {
                normalizeScaleOnly(item);
                applyUniformScalePercent(item, opts.scalePercent);
            }

            if (opts.skew) {
                removeSkewOnly(item);
                // retry
                try {
                    if (hasMatrix(item)) {
                        var m = item.matrix;
                        var d = decomposeQR(m.mValueA, m.mValueB, m.mValueC, m.mValueD);
                        if (Math.abs(d.shear) > 1e-6) {
                            removeSkewOnly(item);
                        }
                    }
                } catch (eSkew2) { }
            }
        });

        try {
            app.selection = null;
            app.selection = [item];
            app.executeMenuCommand('AI Reset Bounding Box');
        } catch (eBB) { }
    }

    function withBBoxResetAndRecenter(item, opFn) {
        var tl = item.position;
        var w1 = item.width;
        var h1 = item.height;
        if (typeof opFn === 'function') opFn();
        try {
            app.selection = null;
            app.selection = [item];
            app.executeMenuCommand('AI Reset Bounding Box');
        } catch (e) { }
        recenterToTopLeft(item, tl, w1, h1);
    }

    function recenterToTopLeft(item, tl, w1, h1) {
        var w2 = item.width;
        var h2 = item.height;
        item.position = [tl[0] + w1 / 2 - w2 / 2, tl[1] - h1 / 2 + h2 / 2];
    }

    function hasMatrix(obj) {
        try {
            return !!(obj && obj.matrix && typeof obj.matrix.mValueA !== 'undefined');
        } catch (e) { return false; }
    }

    function normalizeZero(n) { return (n === 0) ? 0 : n; }

    function getRotationAngleDeg(a, b, sign) {
        var ang = Math.atan2(b, a) * 180 / Math.PI;
        ang = (sign < 0) ? -ang : ang;
        return normalizeZero(ang);
    }

    function getRotationMatrixSafe(deg) {
        try { if (app && typeof app.getRotationMatrix === 'function') return app.getRotationMatrix(deg); } catch (e) { }
        var rad = deg * Math.PI / 180.0;
        var cosv = Math.cos(rad), sinv = Math.sin(rad);
        var M = new Matrix();
        M.mValueA = cosv; M.mValueB = sinv; M.mValueC = -sinv; M.mValueD = cosv;
        M.mValueTX = 0; M.mValueTY = 0;
        return M;
    }
    function rotateBy(item, deg) { item.transform(getRotationMatrixSafe(deg)); }

    function cancelRotation(item, sign) {
        if (!hasMatrix(item)) return 0;
        var a = item.matrix.mValueA, b = item.matrix.mValueB;
        var rot = getRotationAngleDeg(a, b, sign);
        rotateBy(item, rot);
        return rot;
    }

    function multiply2x2(a1, b1, c1, d1, a2, b2, c2, d2) { return { a: a1 * a2 + c1 * b2, b: b1 * a2 + d1 * b2, c: a1 * c2 + c1 * d2, d: b1 * c2 + d1 * d2 }; }
    function invert2x2(a, b, c, d) {
        var det = a * d - b * c; if (Math.abs(det) < 1e-8) det = (det < 0 ? -1 : 1) * 1e-8;
        var invDet = 1.0 / det; return { a: d * invDet, b: -b * invDet, c: -c * invDet, d: a * invDet };
    }
    function toMatrix(obj) { var M = new Matrix(); M.mValueA = obj.a; M.mValueB = obj.b; M.mValueC = obj.c; M.mValueD = obj.d; M.mValueTX = 0; M.mValueTY = 0; return M; }

    function decomposeQR(a, b, c, d) {
        var sx = Math.sqrt(a * a + b * b); if (sx === 0) sx = 1e-8;
        var q1x = a / sx, q1y = b / sx;
        var r12 = q1x * c + q1y * d;
        var u2x = c - r12 * q1x, u2y = d - r12 * q1y;
        var sy = Math.sqrt(u2x * u2x + u2y * u2y);
        if (sy === 0) { sy = 1e-8; u2x = -q1y; u2y = q1x; }
        var q2x = u2x / sy, q2y = u2y / sy;
        var shear = r12 / sx;
        return { sx: sx, sy: sy, shear: shear, q1x: q1x, q1y: q1y, q2x: q2x, q2y: q2y };
    }
    function buildFromQR(q1x, q1y, q2x, q2y, sx, sy, shear) {
        var r11 = sx, r12 = shear * sx, r21 = 0, r22 = sy;
        return { a: q1x * r11 + q2x * r21, b: q1y * r11 + q2y * r21, c: q1x * r12 + q2x * r22, d: q1y * r12 + q2y * r22 };
    }
    function applyDeltaToMatch(item, target2x2) {
        var m = item.matrix;
        var cur = { a: m.mValueA, b: m.mValueB, c: m.mValueC, d: m.mValueD };
        var inv = invert2x2(cur.a, cur.b, cur.c, cur.d);
        var delta = multiply2x2(inv.a, inv.b, inv.c, inv.d, target2x2.a, target2x2.b, target2x2.c, target2x2.d);
        item.transform(toMatrix(delta));
    }

    function removeSkewOnly(item) {
        if (!item || !hasMatrix(item)) return;
        var m = item.matrix;
        var dec = decomposeQR(m.mValueA, m.mValueB, m.mValueC, m.mValueD);
        var target = buildFromQR(dec.q1x, dec.q1y, dec.q2x, dec.q2y, dec.sx, dec.sy, 0);
        applyDeltaToMatch(item, target);
    }
    function normalizeScaleOnly(item) {
        if (!item || !hasMatrix(item)) return;
        var m = item.matrix;
        var dec = decomposeQR(m.mValueA, m.mValueB, m.mValueC, m.mValueD);
        var target = buildFromQR(dec.q1x, dec.q1y, dec.q2x, dec.q2y, 1, 1, dec.shear);
        applyDeltaToMatch(item, target);
    }
    function equalizeScaleToMax(item) {
        if (!item || !hasMatrix(item)) return;
        var m = item.matrix;
        var dec = decomposeQR(m.mValueA, m.mValueB, m.mValueC, m.mValueD);
        var u = Math.max(dec.sx, dec.sy);
        var uPercent = Math.round(u * 100); u = uPercent / 100;
        var target = buildFromQR(dec.q1x, dec.q1y, dec.q2x, dec.q2y, u, u, dec.shear);
        applyDeltaToMatch(item, target);
    }
    function applyUniformScalePercent(item, percent) {
        var p = Number(percent); if (!(p > 0)) return;
        try { item.resize(p, p, true, true, true, true, true); } catch (e) { }
    }

    function isFlippedHorizontal(mat) { return mat && mat.mValueA < 0; }
    // Placed/Raster は上下判定が特殊
    function isFlippedVertical(mat) { return mat && mat.mValueD > 0; }
    function unflipHorizontal(item) { item.transform(app.getScaleMatrix(-100, 100), true, true, true, true, true, Transformation.CENTER); }
    function unflipVertical(item) { item.transform(app.getScaleMatrix(100, -100), true, true, true, true, true, Transformation.CENTER); }
    function unflipBoth(item) { item.transform(app.getScaleMatrix(-100, -100), true, true, true, true, true, Transformation.CENTER); }

    function replacePlacedItemToReset(placedItem) {
        if (!placedItem || !placedItem.file) return null;
        try {
            var srcPos = placedItem.position;
            var srcW = placedItem.width;
            var srcH = placedItem.height;
            var srcCX = srcPos[0] + srcW / 2;
            var srcCY = srcPos[1] - srcH / 2;

            var doc = app.activeDocument;
            var newItem = doc.placedItems.add();
            newItem.file = placedItem.file;
            newItem.move(placedItem, ElementPlacement.PLACEBEFORE);

            try { normalizeScaleOnly(newItem); } catch (e) { }

            try {
                app.selection = null;
                app.selection = [newItem];
                app.executeMenuCommand('AI Reset Bounding Box');
            } catch (e2) { }

            try { if (placedItem.name) newItem.name = placedItem.name; } catch (e3) { }
            try { if (typeof placedItem.opacity !== 'undefined') newItem.opacity = placedItem.opacity; } catch (e4) { }
            try { if (typeof placedItem.blendingMode !== 'undefined') newItem.blendingMode = placedItem.blendingMode; } catch (e5) { }

            var newW = newItem.width;
            var newH = newItem.height;
            newItem.position = [srcCX - newW / 2, srcCY + newH / 2];

            try { placedItem.remove(); } catch (e6) { }
            return newItem;
        } catch (e7) { }
        return null;
    }

    // ===== Keisen (Rules) =====
    function applyKeisenToSelection(doc, opts) {
        if (!doc || !doc.selection || doc.selection.length === 0) return;

        var mode = (opts && opts.mode) ? opts.mode : 'strokeOnly';
        var doClipGroup = (mode === 'clipGroup');
        var doRound = (opts && opts.roundCorners === true);
        var roundRadius = (opts && typeof opts.roundRadius !== 'undefined') ? Number(opts.roundRadius) : 0;

        if (doRound) {
            if (isNaN(roundRadius) || roundRadius < 0) {
                throw new Error(getLabel('errInvalidRoundRadius'));
            }
        }

        // クリップグループ化（必要な場合）
        if (doClipGroup) {
            var g = makeClippingFromSelection(doc);
            if (!g) {
                alert(getLabel('alertClipCannot'));
                return;
            }
        }

        // ケイ線のみ
        if (!doClipGroup) {
            app.executeMenuCommand('Adobe New Stroke Shortcut');
            app.executeMenuCommand('Live Outline Object');
            return;
        }

        // クリップグループ後：各グループに適用
        var targets = doc.selection;
        if (targets && targets.length) {
            for (var i = 0; i < targets.length; i++) {
                var gi = targets[i];
                if (!gi || gi.typename !== 'GroupItem' || !gi.clipped) continue;

                if (doRound) {
                    applyRoundCornersLiveEffect(gi, roundRadius);
                }

                // メニューコマンドは単体選択で実行
                doc.selection = [gi];
                app.executeMenuCommand('Adobe New Stroke Shortcut');
                app.executeMenuCommand('Live Pathfinder Exclude');
            }
            // 選択を戻す
            doc.selection = targets;
        }
    }

    function isImageItem(item) {
        return item && (item.typename === 'PlacedItem' || item.typename === 'RasterItem');
    }

    function getFrontmostPath(pathArray) {
        var topPath = null;
        var highestZ = -1;
        for (var i = 0; i < pathArray.length; i++) {
            var item = pathArray[i];
            if (item && item.typename === 'PathItem' && item.zOrderPosition > highestZ) {
                highestZ = item.zOrderPosition;
                topPath = item;
            }
        }
        return topPath;
    }

    // 画像1つ → 画像外接の矩形でクリップ
    function createClippingMaskGroup(imageItem) {
        var targetLayer = imageItem.layer;
        var wasLocked = targetLayer.locked;
        var wasVisible = targetLayer.visible;
        var wasTemplate = targetLayer.isTemplate;

        if (wasLocked) targetLayer.locked = false;
        if (!wasVisible) targetLayer.visible = true;
        if (wasTemplate) targetLayer.isTemplate = false;

        var rect = targetLayer.pathItems.rectangle(
            imageItem.top,
            imageItem.left,
            imageItem.width,
            imageItem.height
        );
        rect.stroked = false;
        rect.filled = false;

        var groupItem = targetLayer.groupItems.add();
        imageItem.moveToBeginning(groupItem);
        rect.moveToBeginning(groupItem);
        groupItem.clipped = true;

        if (wasLocked) targetLayer.locked = true;
        if (!wasVisible) targetLayer.visible = false;
        if (wasTemplate) targetLayer.isTemplate = true;

        return groupItem;
    }

    // 画像1つ + パス1つ → パスでクリップ
    function createMaskWithPath(imageItem, pathItem) {
        var targetLayer = imageItem.layer;
        if (pathItem.layer != targetLayer) {
            pathItem.move(targetLayer, ElementPlacement.PLACEATBEGINNING);
        }

        var groupItem = targetLayer.groupItems.add();
        imageItem.moveToBeginning(groupItem);
        pathItem.moveToBeginning(groupItem);
        groupItem.clipped = true;

        return groupItem;
    }

    // 現在の選択から「クリップグループ」を作成し、選択を更新
    // 戻り値: 作成した groupItem（複数作成時は先頭を返す） / 作成できない場合は null
    function makeClippingFromSelection(doc) {
        var currentSelection = doc.selection;
        if (!currentSelection || currentSelection.length === 0) return null;

        // すでにクリップグループが1つ選択されているなら、そのまま
        if (currentSelection.length === 1 && currentSelection[0].typename === 'GroupItem' && currentSelection[0].clipped) {
            return currentSelection[0];
        }

        var images = [];
        var paths = [];
        var i;

        for (i = 0; i < currentSelection.length; i++) {
            if (!currentSelection[i]) continue;
            if (isImageItem(currentSelection[i])) {
                images.push(currentSelection[i]);
            } else if (currentSelection[i].typename === 'PathItem') {
                paths.push(currentSelection[i]);
            }
        }

        // 画像1 + パス1（選択がちょうど2つ）
        if (currentSelection.length === 2 && images.length === 1 && paths.length === 1) {
            var g1 = createMaskWithPath(images[0], paths[0]);
            doc.selection = [g1];
            return g1;
        }

        // 画像1のみ
        if (currentSelection.length === 1 && images.length === 1) {
            var g2 = createClippingMaskGroup(images[0]);
            doc.selection = [g2];
            return g2;
        }

        // パスが含まれている場合は、最前面パスをマスクとして全体をクリップ
        if (paths.length > 0) {
            var maskPath = getFrontmostPath(paths);
            if (!maskPath) return null;

            var targetLayer = maskPath.layer;
            var wasLocked = targetLayer.locked;
            var wasVisible = targetLayer.visible;
            var wasTemplate = targetLayer.isTemplate;

            if (wasLocked) targetLayer.locked = false;
            if (!wasVisible) targetLayer.visible = true;
            if (wasTemplate) targetLayer.isTemplate = false;

            var groupItem = targetLayer.groupItems.add();

            // マスク以外を先に移動（末尾から）
            for (i = currentSelection.length - 1; i >= 0; i--) {
                if (!currentSelection[i]) continue;
                if (currentSelection[i] === maskPath) continue;
                currentSelection[i].moveToBeginning(groupItem);
            }
            maskPath.moveToBeginning(groupItem);
            groupItem.clipped = true;

            if (wasLocked) targetLayer.locked = true;
            if (!wasVisible) targetLayer.visible = false;
            if (wasTemplate) targetLayer.isTemplate = true;

            doc.selection = [groupItem];
            return groupItem;
        }

        // 複数画像のみ → それぞれ外接矩形で個別にクリップ
        if (images.length > 0) {
            var groups = [];
            for (i = 0; i < images.length; i++) {
                try {
                    groups.push(createClippingMaskGroup(images[i]));
                } catch (e) { }
            }
            if (groups.length > 0) {
                doc.selection = groups;
                return groups[0];
            }
        }

        return null;
    }

    // 角丸 LiveEffect XML を生成
    function createRoundCornersEffectXML(radius) {
        var xml = '<LiveEffect name="Adobe Round Corners"><Dict data="R radius #value# "/></LiveEffect>';
        return xml.replace('#value#', radius);
    }

    // 角丸（LiveEffect: Adobe Round Corners）を適用
    function applyRoundCornersLiveEffect(targetItem, radius) {
        if (!targetItem) return false;
        var r = Number(radius);
        if (isNaN(r) || r < 0) return false;

        var xml = createRoundCornersEffectXML(r);

        try {
            targetItem.applyEffect(xml);
            return true;
        } catch (e) {
            return false;
        }
    }

    // ===== Embed =====
    function embedPlacedItems(placedItems) {
        var count = 0;

        for (var i = 0; i < placedItems.length; i++) {
            var item = placedItems[i];
            if (!item) continue;

            // 親がクリップグループかどうか
            var parent = item.parent;
            var isClipGroup = false;
            if (parent && parent.typename === 'GroupItem') {
                isClipGroup = parent.clipped;
            }

            // PSDファイルかどうか
            if (item.file && item.file.name.match(/\.psd$/i)) {
                try {
                    item.embed();
                    count++;
                } catch (e) {
                    continue;
                }

                if (!isClipGroup) {
                    try {
                        app.executeMenuCommand('ungroup');
                    } catch (e2) { }
                }
            } else {
                try {
                    item.embed();
                    count++;
                } catch (e3) {
                    continue;
                }
            }
        }

        return count;
    }

    function sanitizeFileBaseName(name) {
        if (!name) return '';
        // strip any path
        name = String(name).replace(/^.*[\\\/]/, '');
        // strip extension
        name = name.replace(/\.[^.]+$/, '');
        // replace invalid characters for mac/windows
        name = name.replace(/[\/:*?"<>|\r\n]+/g, '_');
        name = name.replace(/^\s+|\s+$/g, '');
        if (name.length > 120) name = name.substring(0, 120);
        return name;
    }

    function getFileNameFromXMPForEmbeddedItem(item) {
        try {
            var xmpStr = item.XMPString;
            if (!xmpStr) return '';

            // dc:title
            var titleMatch = xmpStr.match(/<dc:title>\s*<rdf:Alt>\s*<rdf:li[^>]*>(.*?)<\/rdf:li>/);
            if (titleMatch && titleMatch[1]) return titleMatch[1];

            // tiff:ImageDescription
            var descMatch = xmpStr.match(/tiff:ImageDescription>(.*?)<\/tiff:ImageDescription>/);
            if (descMatch && descMatch[1]) return descMatch[1];

            // photoshop:Source (sometimes contains a path)
            var srcMatch = xmpStr.match(/photoshop:Source="(.*?)"/);
            if (srcMatch && srcMatch[1]) return srcMatch[1];

            return '';
        } catch (e) {
            return '';
        }
    }

    function getPreferredBaseNameForUnembed(item, fallbackBaseName) {
        var name = '';

        // 1) item.name (レイヤーパネルの名称にファイル名が残っていることが多い)
        try {
            if (item.name && item.name !== '') name = item.name;
        } catch (e1) { }

        // 2) item.file.name（埋め込み後は null が多いが念のため）
        if (!name) {
            try {
                if (item.file && item.file.name) name = item.file.name;
            } catch (e2) { }
        }

        // 3) XMP
        if (!name) {
            name = getFileNameFromXMPForEmbeddedItem(item);
        }

        name = sanitizeFileBaseName(name);
        if (!name) name = fallbackBaseName;

        return name;
    }

    // ===== Release (Unembed) =====
    function releaseRasterItemsToLinks(doc, rasterItems) {
        var previousInteractionLevel = app.userInteractionLevel;
        app.userInteractionLevel = UserInteractionLevel.DONTDISPLAYALERTS;

        var exportErrors = [];
        var counter = 0;
        var linkedCount = 0;

        // export folder
        var exportFolder;
        try {
            exportFolder = Folder(doc.fullName.parent.fsName + '/Links/');
        } catch (e) {
            exportFolder = Folder(Folder.desktop.fsName + '/Links/');
        }
        if (!exportFolder.exists) {
            try { exportFolder.create(); } catch (e2) { }
        }

        try {
            // 後ろから処理（順序変化に強く）
            for (var i = rasterItems.length - 1; i >= 0; i--) {
                var oldImage = rasterItems[i];
                if (!oldImage) continue;

                var fallbackTitle = 'image' + (i + 1);
                var imageTitle = getPreferredBaseNameForUnembed(oldImage, fallbackTitle);

                // colorSpace
                var colorSpace;
                try {
                    // RasterItem
                    colorSpace = oldImage.imageColorSpace;
                } catch (eCS) {
                    // embedded PlacedItem など
                    try {
                        colorSpace = (doc.documentColorSpace === DocumentColorSpace.CMYK) ? ImageColorSpace.CMYK : ImageColorSpace.RGB;
                    } catch (eCS2) {
                        colorSpace = ImageColorSpace.RGB;
                    }
                }

                // script can't handle other colorSpaces
                if (
                    colorSpace != ImageColorSpace.CMYK &&
                    colorSpace != ImageColorSpace.RGB &&
                    colorSpace != ImageColorSpace.GrayScale
                ) {
                    exportErrors.push(imageTitle + ' has unsupported color space. (' + colorSpace + ')');
                    continue;
                }

                var position;
                try { position = oldImage.position; } catch (ePos) { position = [0, 0]; }

                // get current scale and rotation
                var sr;
                try {
                    sr = getLinkScaleAndRotation(oldImage);
                } catch (eSR) {
                    sr = [100, 100, 0];
                }
                var scale = [sr[0], sr[1]];
                var rotation = sr[2];

                // move to new document for exporting
                var temp;
                try {
                    temp = newDocument(imageTitle, colorSpace, 1000, 1000);
                } catch (eDoc) {
                    exportErrors.push('"' + imageTitle + '" failed to create temp doc. (' + eDoc.message + ')');
                    continue;
                }

                // duplicate to new document
                var workingImage;
                try {
                    workingImage = oldImage.duplicate(temp.layers[0], ElementPlacement.PLACEATBEGINNING);
                } catch (eDup) {
                    exportErrors.push('"' + imageTitle + '" failed to duplicate. (' + eDup.message + ')');
                    try { temp.close(SaveOptions.DONOTSAVECHANGES); } catch (eClose1) { }
                    continue;
                }

                // set image to 100% scale 0° rotation and position
                try {
                    var tm = app.getRotationMatrix(-rotation);
                    tm = app.concatenateScaleMatrix(tm, 100 / scale[0] * 100, 100 / scale[1] * 100);
                    workingImage.transform(tm, true, true, true, true, true);
                    workingImage.position = [0, workingImage.height];
                    temp.artboards[0].artboardRect = [0, workingImage.height, workingImage.width, 0];
                } catch (eTx) { }

                // export
                var file;
                try {
                    var path = getFilePathWithOverwriteProtectionSuffix(exportFolder.fsName + '/' + imageTitle + '.psd');
                    file = exportAsPSD(temp, path, colorSpace, 72);
                } catch (error) {
                    exportErrors.push('"' + imageTitle + '" failed to export. (' + error.message + ')');
                }

                // close temp doc
                try { temp.close(SaveOptions.DONOTSAVECHANGES); } catch (eClose2) { }

                if (!file || !file.exists) {
                    continue;
                }

                // place link in active layer then move to oldImage position in stack
                var newImage;
                try {
                    var targetLayer = doc.activeLayer || oldImage.layer;
                    newImage = targetLayer.placedItems.add();

                    // まず file を設定（基本）
                    newImage.file = file;

                    // 環境によっては file 代入だけでは反映されないことがあるため、relink/update を試行
                    try {
                        if (newImage.relink) newImage.relink(file);
                    } catch (eRelink) { }
                    try {
                        if (newImage.update) newImage.update();
                    } catch (eUpdate) { }

                    // リンクできているか簡易検証
                    try {
                        if (newImage.file != null && newImage.file.exists) {
                            linkedCount++;
                        }
                    } catch (eCheck) { }

                } catch (eLink) {
                    exportErrors.push('"' + imageTitle + '" failed to place link. (' + eLink.message + ')');
                    try { if (file && file.exists) file.remove(); } catch (eRm) { }
                    continue;
                }

                // scale, rotate, position to match original
                try {
                    var tm2 = app.getScaleMatrix(scale[0], scale[1]);
                    tm2 = app.concatenateRotationMatrix(tm2, rotation);
                    newImage.transform(tm2, true, true, true, true, true);
                } catch (eFit1) { }

                // stacking + position
                try {
                    newImage.move(oldImage, ElementPlacement.PLACEAFTER);
                } catch (eMove) { }
                try {
                    newImage.position = position;
                } catch (eFit2) { }

                // remove old embedded image
                try {
                    oldImage.remove();
                } catch (eDel) {
                    exportErrors.push('Warning: Could not remove embedded image for "' + imageTitle + '".');
                }

                counter++;
            }
        } finally {
            app.userInteractionLevel = previousInteractionLevel;
            app.redraw();
        }

        return {
            count: counter,
            linkedCount: linkedCount,
            errors: exportErrors
        };
    }

    // ===== Helpers (from reference, simplified) =====
    function exportAsPSD(doc, path, colorSpace, resolution) {
        var file = File(path);
        var options = new ExportOptionsPhotoshop();

        options.antiAliasing = false;
        options.artBoardClipping = true;
        options.imageColorSpace = colorSpace;
        options.editableText = false;
        options.flatten = true;
        options.maximumEditability = false;
        options.resolution = (resolution || 72);
        options.warnings = false;
        options.writeLayers = false;

        doc.exportFile(file, ExportType.PHOTOSHOP, options);
        return file;
    }

    function getLinkScaleAndRotation(item) {
        if (item == undefined) return;

        var m = item.matrix;
        var rotatedAmount;
        var unrotatedMatrix;
        var scaledAmount;

        var flipPlacedItem = (item.typename == 'PlacedItem') ? 1 : -1;

        try {
            rotatedAmount = item.tags.getByName('BBAccumRotation').value * 180 / Math.PI;
        } catch (error) {
            rotatedAmount = 0;
        }

        unrotatedMatrix = app.concatenateRotationMatrix(m, rotatedAmount * flipPlacedItem);
        scaledAmount = [unrotatedMatrix.mValueA * 100, unrotatedMatrix.mValueD * -100 * flipPlacedItem];

        return [scaledAmount[0], scaledAmount[1], rotatedAmount];
    }

    function newDocument(name, colorSpace, width, height) {
        var myDocPreset = new DocumentPreset();
        var myDocPresetType;

        myDocPreset.title = name;
        myDocPreset.width = width || 1000;
        myDocPreset.height = height || 1000;

        if (
            colorSpace == ImageColorSpace.CMYK ||
            colorSpace == ImageColorSpace.GrayScale ||
            colorSpace == ImageColorSpace.DeviceN
        ) {
            myDocPresetType = DocumentPresetType.BasicCMYK;
            myDocPreset.colorMode = DocumentColorSpace.CMYK;
        } else {
            myDocPresetType = DocumentPresetType.BasicRGB;
            myDocPreset.colorMode = DocumentColorSpace.RGB;
        }

        return app.documents.addDocument(myDocPresetType, myDocPreset);
    }

    function getFilePathWithOverwriteProtectionSuffix(path) {
        var index = 1;
        var parts = path.split(/(\.[^\.]+)$/);

        while (File(path).exists) {
            path = parts[0] + '(' + (++index) + ')' + parts[1];
        }

        return path;
    }

    // ===== Main =====
    function main() {
        if (app.documents.length === 0) return;

        var doc = app.activeDocument;

        var dialogResult = showDialog();
        if (!dialogResult) return;

        // リセット
        if (dialogResult.mode === 'reset') {
            if (!doc.selection || doc.selection.length === 0) {
                doc.selection = null;
                return;
            }
            var targets = collectPlacedOrRasterFromSelection(doc.selection);
            if (targets.length === 0) {
                doc.selection = null;
                return;
            }
            applyResetTransformToItems(dialogResult.resetOptions || {}, targets);
            doc.selection = null;
            return;
        }

        // リンク
        if (dialogResult.mode === 'link') {
            var linkMode = (dialogResult.linkOptions && dialogResult.linkOptions.mode) ? dialogResult.linkOptions.mode : 'update';

            // リンクを更新：ドキュメント内のすべてのリンク配置画像を対象
            if (linkMode === 'update') {
                var targetsAll = [];
                try {
                    var itemsAll = doc.placedItems;
                    for (var ai = 0; ai < itemsAll.length; ai++) {
                        var itAll = itemsAll[ai];
                        if (!itAll || itAll.typename !== 'PlacedItem') continue;
                        try {
                            if (itAll.file && itAll.file.exists) {
                                targetsAll.push(itAll);
                            }
                        } catch (eFile) { }
                    }
                } catch (eCollectAll) { }

                if (targetsAll.length > 0) {
                    try {
                        doc.selection = targetsAll;
                        app.executeMenuCommand('Adobe Update Link Shortcut');
                    } catch (eUpdAll) { }
                }

                doc.selection = null;
                return;
            }

            // すべてさしかえ
            // 選択した配置画像と「同じファイル名」のリンク配置画像をすべて、新しいファイルに差し替える
            if (linkMode === 'relinkAll') {
                var currentSelection = doc.selection;
                if (!currentSelection || currentSelection.length === 0) {
                    doc.selection = null;
                    alert(getLabel('alertSelectPlacedItem'));
                    return;
                }

                var selectedItem = currentSelection[0];
                if (!selectedItem || selectedItem.typename !== 'PlacedItem') {
                    doc.selection = null;
                    alert(getLabel('alertSelectedNotPlacedItem'));
                    return;
                }

                // 選択された配置画像のファイル名
                var fileName = '';
                try {
                    if (selectedItem.file && selectedItem.file.name) {
                        fileName = selectedItem.file.name;
                    }
                } catch (eFN) { }

                if (!fileName) {
                    doc.selection = null;
                    alert(getLabel('alertSelectPlacedItem'));
                    return;
                }

                // 同じ名前のリンク配置画像をすべて収集
                var targets = [];
                try {
                    var linkedItems = doc.placedItems;
                    for (var i = 0; i < linkedItems.length; i++) {
                        var it = linkedItems[i];
                        if (!it || it.typename !== 'PlacedItem') continue;

                        try {
                            if (it.file && it.file.name === fileName) {
                                targets.push(it);
                            }
                        } catch (eIt) { }
                    }
                } catch (eCollect) { }

                if (targets.length === 0) {
                    doc.selection = null;
                    return;
                }

                // 置換先ファイルを選択
                var fileToReplace = File.openDialog(getLabel('dialogSelectReplaceFile'));
                if (!fileToReplace) {
                    doc.selection = null;
                    alert(getLabel('alertFileSelectionCanceled'));
                    return;
                }

                // 差し替え（relink/update を優先）
                for (var j = 0; j < targets.length; j++) {
                    try {
                        if (targets[j].relink) {
                            targets[j].relink(fileToReplace);
                        } else {
                            targets[j].file = fileToReplace;
                        }
                        try { if (targets[j].update) targets[j].update(); } catch (eUpd2) { }
                    } catch (eRel) { }
                }

                // 画面更新
                app.redraw();

                // 既存の選択をクリア
                doc.selection = null;
                return;
            }

            doc.selection = null;
            return;
        }

        // ケイ線
        if (dialogResult.mode === 'keisen') {
            if (!doc.selection || doc.selection.length === 0) {
                alert(getLabel('alertSelectObject'));
                doc.selection = null;
                return;
            }

            try {
                applyKeisenToSelection(doc, dialogResult.keisenOptions || {});
            } catch (eKeisen) {
                alert(getLabel('alertKeisenError') + eKeisen);
            }

            doc.selection = null;
            return;
        }

        // モード分岐
        if (dialogResult.mode === 'embed') {
            var placedItems = [];

            if (dialogResult.embedMode === 'selection') {
                if (!doc.selection || doc.selection.length === 0) {
                    doc.selection = null;
                    return;
                }
                placedItems = collectPlacedItemsFromSelection(doc.selection);
            } else {
                placedItems = collectAllPlacedItems(doc);
            }

            if (placedItems.length === 0) {
                doc.selection = null;
                return;
            }

            var embeddedCount = embedPlacedItems(placedItems);
            if (embeddedCount > 0) {
                alert(embeddedCount + getLabel('alertEmbeddedDoneSuffix'));
            }

            doc.selection = null;
            return;
        }

        // ドキュメント未保存の場合は埋め込み解除を禁止
        try {
            if (!doc.saved) {
                alert(getLabel('alertDocNotSaved'));
                doc.selection = null;
                return;
            }
        } catch (eSave) { }

        // 解除（埋め込み解除）
        var rasterItems = [];

        if (dialogResult.releaseMode === 'selection') {
            if (!doc.selection || doc.selection.length === 0) {
                doc.selection = null;
                return;
            }
            // 選択に「リンク」画像（PlacedItem）が含まれている場合は解除できないため通知
            if (selectionHasLinkedPlacedItem(doc.selection)) {
                alert(getLabel('alertLinkedCannotUnembed'));
                doc.selection = null;
                return;
            }
            rasterItems = collectRasterItemsFromSelection(doc.selection);
        } else {
            rasterItems = collectAllRasterItems(doc);
        }

        if (rasterItems.length === 0) {
            doc.selection = null;
            return;
        }

        var result = releaseRasterItemsToLinks(doc, rasterItems);
        if (result) {
            if (result.count > 0) {
                var msg = result.count + getLabel('alertReleasedDoneSuffix');
                if (typeof result.linkedCount === 'number') {
                    msg += '\n' + getLabel('alertLinkedCreatedPrefix') + result.linkedCount + getLabel('alertLinkedCreatedSuffix');
                    if (result.linkedCount === 0) {
                        msg += getLabel('alertLinkedCreateZeroNote');
                    }
                }
                if (result.errors && result.errors.length > 0) {
                    msg += '\n\n' + result.errors.join('\n');
                }
                alert(msg);
            } else if (result.errors && result.errors.length > 0) {
                alert(getLabel('alertUnembedFailed') + result.errors.join('\n'));
            }
        }

        doc.selection = null;
    }

    main();

})();
