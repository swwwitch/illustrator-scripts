#target illustrator
#targetengine "SwwwitchPalettes"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference("ShowExternalJSXWarning", false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.AiSmartPathfinderPalette
Meta-Default-language=ja
Name=パスファインダー
Name[en]=Pathfinder operations from a palette
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.1.14
Release-Date=2026-07-10
Tags=effect,効果
X-com.swwwitch-Script-Name=AiSmartPathfinderPalette
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiSmartPathfinderPalette.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AiSmartPathfinderPalette.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n6909b836221a
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fx/AiSmartPathfinderPalette.jsx
Description-BEGIN
[ja]
選択した複数オブジェクトにパスファインダーを適用する常駐パレットです。
アイコンをクリックすると、その操作をメインエンジンへ委譲して即時に実行します。
[en]
A persistent palette that applies Pathfinder operations to the selected objects.
Clicking an icon delegates the operation to the main engine and runs it immediately.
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
    "Version": "1.1.14",
    "Name": "パスファインダー",
    "X-com.swwwitch-Script-Name": "AiSmartPathfinderPalette",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiSmartPathfinderPalette.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AiSmartPathfinderPalette.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n6909b836221a",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fx/AiSmartPathfinderPalette.jsx"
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

/* エンジンのグローバルを汚さないため IIFE で閉じる。パレット参照だけ $.global に残す。
 * Wrap everything in an IIFE; only the palette reference lives on $.global. */
(function () {
if (!IS_TARGET_APP) return;

/* ============================================================
 * ローカライズ / Localization
 * ============================================================ */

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

var LABELS = {
    dialog: {
        title: { ja: "パスファインダー", en: "Pathfinder" }
    },
    tab: {
        basic:   { ja: "基本",   en: "Basic" },
        special: { ja: "その他", en: "Special" }
    },
    panel: {
        shapeMode:  { ja: "形状モード",     en: "Shape Mode" },
        pathfinder: { ja: "パスファインダー", en: "Pathfinders" },
        mode:       { ja: "モード",         en: "Mode" },
        option:     { ja: "オプション",     en: "Options" },
        fillHoles:  { ja: "マド埋め",       en: "Fill Holes" },
        convert:    { ja: "変換",           en: "Convert" },
        appearance: { ja: "アピアランス",   en: "Appearance" },
        showPanel:  { ja: "ツール、パネルを表示", en: "Show Tools & Panels" }
    },
    mode: {
        unite:      { ja: "合体",                     en: "Unite(Add)" },
        minusFront: { ja: "前面オブジェクトで型抜き", en: "Minus Front" },
        intersect:  { ja: "交差",                     en: "Intersect" },
        exclude:    { ja: "中マド",                   en: "Exclude" }
    },
    pathfinder: {
        divide:    { ja: "分割",                   en: "Divide" },
        trim:      { ja: "刈り込み",               en: "Trim" },
        merge:     { ja: "合流",                   en: "Merge" },
        crop:      { ja: "切り抜き",               en: "Crop" },
        outline:   { ja: "アウトライン",           en: "Outline" },
        minusBack: { ja: "背面オブジェクトで型抜き", en: "Minus Back" }
    },
    caption: {
        unite:      { ja: "合体",         en: "Unite" },
        minusFront: { ja: "前面型抜き",   en: "Minus Front" },
        intersect:  { ja: "交差",         en: "Intersect" },
        exclude:    { ja: "中マド",       en: "Exclude" },
        divide:     { ja: "分割",         en: "Divide" },
        trim:       { ja: "刈り込み",     en: "Trim" },
        merge:      { ja: "合流",         en: "Merge" },
        crop:       { ja: "切り抜き",     en: "Crop" },
        outline:    { ja: "アウトライン", en: "Outline" },
        minusBack:  { ja: "背面型抜き",   en: "Minus Back" }
    },
    apply: {
        execute:  { ja: "パスに変換",             en: "Convert to Paths" },
        compound: { ja: "複合シェイプを作成",     en: "Compound shape" },
        effect:   { ja: "効果として適用",         en: "Apply as effect" }
    },
    button: {
        expand:        { ja: "複合シェイプを拡張", en: "Expand Compound Shape" },
        expandRelease: { ja: "複合シェイプを解除", en: "Release Compound Shape" },
        release:       { ja: "解除", en: "Release" },
        appearance:      { ja: "「アピアランス」パネル",     en: "Appearance Panel" },
        pathfinderPanel: { ja: "「パスファインダー」パネル", en: "Pathfinder Panel" },
        shapeBuilder:    { ja: "シェイプ形成ツール",         en: "Shape Builder Tool" },
        selectTool:      { ja: "選択ツール",                 en: "Selection Tool" },
        cleanup:         { ja: "強制",               en: "Force" },
        fillHolesExpand: { ja: "パスに変換",         en: "Convert to Paths" },
        fillHolesEffect: { ja: "効果として適用",     en: "Apply as Effect" },
        expandAppearance:{ ja: "分割",               en: "Expand" },
        clearEffectsOnly:{ ja: "効果のみを消去",     en: "Clear Effects" },
        clearAppearance: { ja: "（完全に）消去",       en: "Clear" },
        strokeToFill:    { ja: "線を塗りに変換",     en: "Convert Strokes to Fills" }
    },
    option: {
        removePoints:    { ja: "余分なポイントを削除",       en: "Remove redundant points" },
        removeUnpainted: { ja: "塗りのないアートワークを削除", en: "Remove unpainted artwork" }
    },
    status: {
        ready:   { ja: "アイコンをクリックして実行",       en: "Click an icon to apply" },
        applied: { ja: "適用しました",                    en: "Applied." },
        noDoc:   { ja: "ドキュメントが開かれていません",  en: "No document is open." },
        noSel:   { ja: "1つ以上のオブジェクトを選択してください", en: "Select one or more objects." },
        needTwo: { ja: "2つ以上のオブジェクトを選択してください", en: "Select two or more objects." },
        noCompound: { ja: "複合シェイプを選択してください", en: "Select a compound shape." },
        timeout: { ja: "タイムアウトしました",            en: "Timed out." },
        timeoutPending: { ja: "前回の処理がまだ続いている可能性があります。完了していれば［OK］で続行します。", en: "The previous operation may still be running. Click OK to continue once it has finished." },
        error:   { ja: "エラー: ",                        en: "Error: " },
        partial: { ja: "{count}個のオブジェクトは変更できませんでした", en: "{count} object(s) could not be changed." },
        undoHint: { ja: "グループが解除されたままです。［取り消し］で戻してください。", en: "Groups were left ungrouped. Use Undo to restore them." }
    },
    tip: {
        esc:             { ja: "Esc: パレットを閉じる",     en: "Esc: close the palette" },
        removeUnpainted: { ja: "分割・アウトラインのみ有効（効果として適用のときはOFF）", en: "Divide / Outline only (off in Apply-as-effect mode)" },
        compoundApply:   { ja: "形状モード（上段）のみ",    en: "Shape Mode (top row) only" },
        optionCompound:  { ja: "Option+クリックで複合シェイプ", en: "Option-click to make a compound shape" },
        expand:          { ja: "選択中の複合シェイプを通常のパスに拡張", en: "Expand the selected compound shape to paths" },
        release:         { ja: "選択中の複合シェイプを解除", en: "Release the selected compound shape" },
        optionRelease:   { ja: "Option+クリックで解除", en: "Option-click to release" },
        cleanup:         { ja: "直線上の冗長なアンカーポイントを削除（許容誤差 0.02）", en: "Remove redundant collinear anchor points (tolerance 0.02)" },
        appearance:      { ja: "アピアランスパネルを表示", en: "Show the Appearance panel" },
        pathfinderPanel: { ja: "パスファインダーパネルを表示", en: "Show the Pathfinder panel" },
        shapeBuilder:    { ja: "シェイプ形成ツールに切り替える", en: "Switch to the Shape Builder tool" },
        selectTool:      { ja: "選択ツールに切り替える",         en: "Switch to the Selection tool" },
        fillHolesExpand: { ja: "複合パスを解除して合体し、拡張して実パスにする（マド埋め）", en: "Fill holes and expand to real paths" },
        fillHolesEffect: { ja: "複合パスを解除して合体（ライブ効果のまま／マド埋め）", en: "Fill holes, keep as a live effect" },
        expandAppearance:{ ja: "選択オブジェクトのアピアランスを実体化（可能ならグループ解除）", en: "Expand the appearance of the selection (ungroup if possible)" },
        clearEffectsOnly:{ ja: "アピアランスを消去し、元の塗り・線（テキストは文字塗り）だけを戻す（＝効果のみ消去）", en: "Clear appearance but keep the original fill/stroke (removes effects only)" },
        clearAppearance: { ja: "選択オブジェクトのアピアランスを消去", en: "Clear the appearance of the selection" },
        optionEffect:    { ja: "Option+クリックで効果として適用", en: "Option-click to apply as a live effect" },
        strokeToFill:    { ja: "線をアウトライン化して1つの塗りにまとめる（ライブ効果）", en: "Outline strokes and merge into one fill (live effect)" },
        shortcutExecute:  { ja: "ショートカット: P", en: "Shortcut: P" },
        shortcutCompound: { ja: "ショートカット: C", en: "Shortcut: C" },
        shortcutEffect:   { ja: "ショートカット: F", en: "Shortcut: F" }
    }
};

/* ============================================================
 * 基本設定 / Settings
 * ============================================================ */

/* メインエンジンへの委譲を待つ上限（秒）。文字数の多いテキストなどは処理が長引くため余裕を持たせる。
 * この上限を過ぎても、メインエンジン側の処理自体は止まらない点に注意。
 * Upper bound (seconds) for one delegation; the main engine keeps working past it. */
var DELEGATE_TIMEOUT_SECONDS = 120;

/* ［強制］でアンカーを消す走査の最大繰り返し回数。削除数が 0 になれば途中で抜ける。
 * Max passes for the redundant-anchor sweep; it stops early once a pass removes nothing. */
var CLEANUP_MAX_PASSES = 8;

/* 選択状態の問い合わせを待つ上限（秒）。読み取りだけなので短くし、
 * 応答が無ければボタンは押せる側へフォールバックする。
 * Upper bound (seconds) for a read-only probe; it falls back to enabled when unanswered. */
var PROBE_TIMEOUT_SECONDS = 5;

/* ============================================================
 * シェイプモード定義 / Shape mode definitions
 * ============================================================ */

/* compoundValue と name は記録済み .aia から採取（ai_compound_shape の enumerated 値）
 * compoundValue    : B（複合シェイプ）用 ai_compound_shape の enumerated 値 / enumerated value for the compound-shape action
 * pathfinderCommand: A/C（実行・効果）用 Pathfinder XML の Command 番号 / Pathfinder XML Command index
 * name             : parameter-1 の /name（.aia に記録された表示名）/ recorded parameter name
 * icon             : onDraw の描画種別 / icon draw type
 * labelKey         : getLabel() のドットパス / dotted label key
 *
 * ★ 番号体系を分離して持つ / NOTE: two separate numbering systems, held in separate fields
 *   複合シェイプの enumerated 値と Pathfinder XML の Command は本来別体系。
 *   0/1/2/3 はたまたま両者で一致しているが、片方の割り当てが変わっても壊れないよう
 *   compoundValue / pathfinderCommand を別フィールドとして明示的に持つ。
 *   下段 PATHFINDER_MODES.command（4〜9）と合わせて Pathfinder Command は 0〜9 の連番になる。
 */
var SHAPE_MODES = [
    { compoundValue: 0, pathfinderCommand: 0, name: "追加",                   icon: "unite",      labelKey: "mode.unite" },
    { compoundValue: 3, pathfinderCommand: 3, name: "前面オブジェクトで型抜き", icon: "minusFront", labelKey: "mode.minusFront" },
    { compoundValue: 1, pathfinderCommand: 1, name: "交差",                   icon: "intersect",  labelKey: "mode.intersect" },
    { compoundValue: 2, pathfinderCommand: 2, name: "中マド",                 icon: "exclude",    labelKey: "mode.exclude" }
];

/* パスファインダー（Adobe Pathfinder ライブ効果）/ Pathfinders (Adobe Pathfinder live effect)
 * command  : ライブ効果の Command 番号 / live effect Command index
 * icon     : onDraw の描画種別 / icon draw type
 * labelKey : getLabel() のドットパス / dotted label key
 * unpainted: 「塗りのないアートワークを削除」が効くか（分割・アウトラインのみ）/ ExtractUnpainted applies (Divide/Outline only)
 */
var PATHFINDER_MODES = [
    { command: 5, icon: "divide",    labelKey: "pathfinder.divide",    unpainted: true },
    { command: 7, icon: "trim",      labelKey: "pathfinder.trim",      unpainted: false },
    { command: 8, icon: "merge",     labelKey: "pathfinder.merge",     unpainted: false },
    { command: 9, icon: "crop",      labelKey: "pathfinder.crop",      unpainted: false },
    { command: 6, icon: "outline",   labelKey: "pathfinder.outline",   unpainted: true },
    { command: 4, icon: "minusBack", labelKey: "pathfinder.minusBack", unpainted: false }
];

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

/* ============================================================
 * worker 関数（メインエンジンで実行）/ Worker functions (run in main engine)
 * ------------------------------------------------------------
 * ・DOM を触る処理はすべてここに集約し、押下のたびにメインエンジンへ委譲する
 * ・toString は改行を消すため、必ずセミコロンで終える
 * ・関数「本体内」にはコメント（// も /* *\/ も）を書かない。sliceWorkerSource は
 *   括弧の対応で本体末尾を探すため、コメント内の括弧・引用符で切り出し位置がずれる
 * ・追加・分割したら必ず WORKER_FUNCS に登録する
 * ============================================================ */

/**
 * 選択内にグループがあれば解除して中身を選択状態にする（メインエンジン用の共通ヘルパー）。
 * 実パスを対象にする「パスに変換」「複合シェイプを作成」の前処理として使う
 * （「効果として適用」はライブ効果をグループに乗せるため呼ばない）。
 * ungroupAll はネストしたグループもまとめて解除するためループは不要。
 * 解除すると selection が中身に入れ替わるので、呼び出し側は selection を読み直すこと。
 * @param {Document} currentDocument 対象ドキュメント / target document
 * @returns {boolean} グループを解除したか / whether any group was ungrouped
 */
function ungroupSelectedGroups(currentDocument) {
    var selectionToScan = currentDocument.selection;
    if (!selectionToScan || selectionToScan.length < 1) { return false; }
    var containsGroup = false;
    for (var i = 0; i < selectionToScan.length; i++) {
        if (selectionToScan[i].typename === "GroupItem") { containsGroup = true; break; }
    }
    if (!containsGroup) { return false; }
    try {
        app.executeMenuCommand("ungroupAll");
    } catch (ungroupSelectionError) {
        return false;
    }
    return true;
}

/**
 * 選択オブジェクトを複合シェイプ化する（メインエンジン用エントリ）。
 * 複合シェイプのまま残す（拡張は［複合シェイプを拡張］ボタンの担当）。
 * 選択にグループが含まれる場合は先に解除し、その中身を対象にする。
 * グループを解除したあとで失敗したときは、解除は戻せないので "ERRUNDO:..." を返し、取り消しを促す。
 * @param {number} shapeModeValue enumerated 値 / enumerated value
 * @param {string} shapeModeName parameter-1 の /name / recorded parameter name
 * @returns {string} マーカー "OK" / "NODOC" / "NOSEL"（1つも未選択）/ "NEEDTWO"（2つ未満）/ "ERR:..." / "ERRUNDO:..."
 */
function workerApplyCompoundShape(shapeModeValue, shapeModeName) {
    if (app.documents.length === 0) { return "NODOC"; }
    var currentDocument = app.activeDocument;
    var currentSelection = currentDocument.selection;
    if (!currentSelection || currentSelection.length < 1) { return "NOSEL"; }
    var ungroupedUserGroups = false;
    if (ungroupSelectedGroups(currentDocument)) {
        ungroupedUserGroups = true;
        currentSelection = currentDocument.selection;
    }
    if (!currentSelection || currentSelection.length < 1) { return "NOSEL"; }
    if (currentSelection.length < 2) { return "NEEDTWO"; }
    var errorPrefix = ungroupedUserGroups ? "ERRUNDO:" : "ERR:";
    var uniqueToken = "AiSmartPathfinder_"
        + (new Date()).getTime()
        + "_"
        + Math.floor(Math.random() * 100000);
    var actionConfig = {
        setName: uniqueToken + "_set",
        actionName: uniqueToken + "_action",
        internalName: "ai_compound_shape",
        localizedName: "複合シェイプ",
        shapeModeKey: 1851878757,
        shapeModeName: shapeModeName,
        shapeModeValue: shapeModeValue,
        expandKey: 1836016741
    };
    try {
        var actionSource = buildActionSource(actionConfig);
        if (!workerRunTemporaryAction(actionSource, actionConfig.setName, actionConfig.actionName)) { return errorPrefix + "Temporary action failed."; }
        app.redraw();
        return "OK";
    } catch (applyError) {
        return errorPrefix + applyError;
    }
}

/**
 * 選択オブジェクトにパスファインダー（Adobe Pathfinder ライブ効果）を適用する（メインエンジン用エントリ）。
 * destructive が true のときは選択内のグループを先に解除し、その中身を対象にする（NEEDTWO 判定も解除後の数で行う）。
 * 複数選択時は効果対象を1つにまとめるため一時的にグループ化する（効果のまま destructive=false なら単体でも実行可）。
 * destructive が true のときは適用後に拡張し、その一時グループを解除してフラットなパスへ戻す。
 * expandStyle は拡張結果を一時グループの中でさらにグループへ包むため、解除は ungroupAll で行う
 * （destructive のときは冒頭の ungroupSelectedGroups で利用者のグループは既に無い）。
 * エラー時は作成した一時グループだけを選択し直して解除する（他の階層・選択には触れない）。
 * 利用者のグループを解除したあとで失敗したときは、解除は戻せないので "ERRUNDO:..." を返し、取り消しを促す。
 * 効果のまま（destructive=false）一時グループに掛けたときは、［効果のみを消去］で外せるようにグループに印を付ける。
 * ※ この関数は BridgeTalk 委譲で toString 送信されるため、本体にコメントを書かず説明はこの JSDoc に集約する。
 * @param {number} command ライブ効果の Command 番号 / live effect Command index
 * @param {boolean} removeUnpainted 塗りのないアートワークを削除（分割・アウトラインのみ有効）/ remove unpainted (Divide/Outline only)
 * @param {boolean} removePoints 余分なポイントを削除 / remove redundant points
 * @param {boolean} destructive 実際にパスへ変換するか（true: 拡張＋グループ解除 / false: ライブ効果のまま）/ bake to paths
 * @returns {string} マーカー "OK" / "NODOC" / "NOSEL"（1つも未選択）/ "NEEDTWO"（実行モードで2つ未満）/ "ERR:..." / "ERRUNDO:..."
 */
function workerApplyPathfinder(command, removeUnpainted, removePoints, destructive) {
    if (app.documents.length === 0) { return "NODOC"; }
    var currentDocument = app.activeDocument;
    var currentSelection = currentDocument.selection;
    if (!currentSelection || currentSelection.length < 1) { return "NOSEL"; }
    var ungroupedUserGroups = false;
    if (destructive && ungroupSelectedGroups(currentDocument)) {
        ungroupedUserGroups = true;
        currentSelection = currentDocument.selection;
    }
    if (!currentSelection || currentSelection.length < 1) { return "NOSEL"; }
    if (destructive && currentSelection.length < 2) { return "NEEDTWO"; }

    var groupedForOperation = false;
    var temporaryGroup = null;
    try {
        var targetItem;
        if (currentSelection.length >= 2) {
            app.executeMenuCommand("group");
            groupedForOperation = true;
            temporaryGroup = currentDocument.selection[0];
            targetItem = temporaryGroup;
        } else {
            targetItem = currentSelection[0];
        }

        targetItem.applyEffect(buildPathfinderXML(command, removeUnpainted, removePoints));
        if (!destructive && temporaryGroup) { markEffectGroupForClear(temporaryGroup); }
        app.redraw();

        if (destructive) {
            app.executeMenuCommand("expandStyle");
            app.executeMenuCommand("ungroupAll");
            groupedForOperation = false;
            temporaryGroup = null;
        }

        app.redraw();
        return "OK";
    } catch (pathfinderError) {
        if (groupedForOperation && temporaryGroup) {
            try {
                currentDocument.selection = null;
                temporaryGroup.selected = true;
                if (currentDocument.selection.length === 1
                        && currentDocument.selection[0].typename === "GroupItem") {
                    app.executeMenuCommand("ungroup");
                }
            } catch (rollbackError) { }
        }
        return (ungroupedUserGroups ? "ERRUNDO:" : "ERR:") + pathfinderError;
    }
}

/**
 * Adobe Pathfinder ライブ効果の XML を生成する。
 * @param {number} command Command 番号 / Command index
 * @param {boolean} removeUnpainted ExtractUnpainted の値（塗りのないアートワークを削除）/ ExtractUnpainted flag
 * @param {boolean} removePoints RemovePoints の値（余分なポイントを削除）/ RemovePoints flag
 * @returns {string} ライブ効果 XML / live effect XML
 */
function buildPathfinderXML(command, removeUnpainted, removePoints) {
    var displayNames = ['Add', 'Intersect', 'Exclude', 'Minus Front', 'Minus Back', 'Divide', 'Outline', 'Trim', 'Merge', 'Crop', 'Hard Mix', 'Soft Mix', 'Trap'];
    return '<LiveEffect name="Adobe Pathfinder" isPre="1"><Dict data="I Command ' + command
        + ' B ConvertCustom 1 B ExtractUnpainted ' + (removeUnpainted ? 1 : 0)
        + ' R Mix 0.5 R Precision 10 B RemovePoints ' + (removePoints ? 1 : 0)
        + ' R TrapAspect 1 B TrapConvertCustom 1 R TrapMaxTint 1 B TrapReverse 0 R TrapThickness 0.25 R TrapTint 0.4 R TrapTintTolerance 0.05">'
        + '<Entry name="DisplayString" value="' + displayNames[command] + '" valueType="S"/></Dict></LiveEffect>';
}

/**
 * 複合シェイプ用の一時アクションソースを生成する。
 * @param {object} actionConfig setName / actionName / internalName / localizedName / shapeModeKey / shapeModeName / shapeModeValue / expandKey を持つ設定
 * @returns {string} .aia のソース文字列 / .aia source text
 */
function buildActionSource(actionConfig) {
    return ''
        + '/version 3\n'
        + buildNameLine('/name', actionConfig.setName)
        + '/isOpen 1\n'
        + '/actionCount 1\n'
        + '/action-1 {\n'
        + buildNameLine(' /name', actionConfig.actionName)
        + ' /keyIndex 0\n'
        + ' /colorIndex 0\n'
        + ' /isOpen 0\n'
        + ' /eventCount 1\n'
        + ' /event-1 {\n'
        + ' /useRulersIn1stQuadrant 0\n'
        + ' /internalName (' + actionConfig.internalName + ')\n'
        + buildNameLine(' /localizedName', actionConfig.localizedName)
        + ' /isOpen 1\n'
        + ' /isOn 1\n'
        + ' /hasDialog 0\n'
        + ' /parameterCount 2\n'
        + ' /parameter-1 {\n'
        + ' /key ' + actionConfig.shapeModeKey + '\n'
        + ' /showInPalette 4294967295\n'
        + ' /type (enumerated)\n'
        + buildNameLine(' /name', actionConfig.shapeModeName)
        + ' /value ' + actionConfig.shapeModeValue + '\n'
        + ' }\n'
        + ' /parameter-2 {\n'
        + ' /key ' + actionConfig.expandKey + '\n'
        + ' /showInPalette 4294967295\n'
        + ' /type (integer)\n'
        + ' /value 0\n'
        + ' }\n'
        + ' }\n'
        + '}\n';
}

/**
 * `/name [ <byteCount> <utf8Hex> ]` 形式の1行を生成する（16進化は workerToActionHex）。
 * @param {string} prefix 行頭のキー（先頭スペース含む）/ line key prefix
 * @param {string} text 対象文字列 / target string
 * @returns {string} 生成した1行 / generated line
 */
function buildNameLine(prefix, text) {
    var nameHex = workerToActionHex(text);
    return prefix + ' [ ' + (nameHex.length / 2) + ' ' + nameHex + ' ]\n';
}

/**
 * 選択中の複合シェイプを通常のパスへ拡張する（メインエンジン用エントリ）。
 * クリック時に選択を判定し、複合シェイプ（DOM 上 PluginItem）が無ければ "NOCS" を返す。
 * 複合シェイプがあればダイナミックアクション ai_expand_compound_shape を一時アクションとして再生する。
 * @returns {string} マーカー "OK" / "NODOC" / "NOCS"（複合シェイプ未選択）/ "ERR:..."
 */
function workerExpandCompoundShape() {
    return playCompoundShapeAction("AiSmartPathfinder_expand_", "ai_expand_compound_shape", "複合シェイプを拡張", 2020634212);
}

/**
 * 選択中の複合シェイプ（DOM 上 PluginItem）に対し、integer パラメータ1個の
 * ダイナミックアクションを一時アクションとして再生する。
 * 拡張と解除はアクション構造が同じ（internalName・localizedName・key だけが違う）ため共用する。
 * @param {string} tokenPrefix 一時アクション名の接頭辞 / prefix for the temporary action name
 * @param {string} internalName ダイナミックアクションの internalName
 * @param {string} localizedName 記録済み .aia の localizedName
 * @param {number} expandParamKey parameter-1 の key
 * @returns {string} マーカー "OK" / "NODOC" / "NOCS"（複合シェイプ未選択）/ "ERR:..."
 */
function playCompoundShapeAction(tokenPrefix, internalName, localizedName, expandParamKey) {
    if (app.documents.length === 0) { return "NODOC"; }
    var currentSelection = app.activeDocument.selection;
    if (!currentSelection || currentSelection.length < 1) { return "NOCS"; }
    var hasCompoundShape = false;
    for (var selectionIndex = 0; selectionIndex < currentSelection.length; selectionIndex++) {
        if (currentSelection[selectionIndex].typename === "PluginItem") { hasCompoundShape = true; break; }
    }
    if (!hasCompoundShape) { return "NOCS"; }
    var uniqueToken = tokenPrefix
        + (new Date()).getTime()
        + "_"
        + Math.floor(Math.random() * 100000);
    var actionConfig = {
        setName: uniqueToken + "_set",
        actionName: uniqueToken + "_action",
        internalName: internalName,
        localizedName: localizedName,
        expandParamKey: expandParamKey
    };
    try {
        var actionSource = buildExpandActionSource(actionConfig);
        if (!workerRunTemporaryAction(actionSource, actionConfig.setName, actionConfig.actionName)) { return "ERR:Temporary action failed."; }
        app.redraw();
        return "OK";
    } catch (compoundShapeError) {
        return "ERR:" + compoundShapeError;
    }
}

/**
 * 複合シェイプ拡張用の一時アクションソースを生成する（integer パラメータ1個）。
 * @param {object} actionConfig setName / actionName / internalName / localizedName / expandParamKey を持つ設定
 * @returns {string} .aia のソース文字列 / .aia source text
 */
function buildExpandActionSource(actionConfig) {
    return ''
        + '/version 3\n'
        + buildNameLine('/name', actionConfig.setName)
        + '/isOpen 1\n'
        + '/actionCount 1\n'
        + '/action-1 {\n'
        + buildNameLine(' /name', actionConfig.actionName)
        + ' /keyIndex 0\n'
        + ' /colorIndex 0\n'
        + ' /isOpen 0\n'
        + ' /eventCount 1\n'
        + ' /event-1 {\n'
        + ' /useRulersIn1stQuadrant 0\n'
        + ' /internalName (' + actionConfig.internalName + ')\n'
        + buildNameLine(' /localizedName', actionConfig.localizedName)
        + ' /isOpen 0\n'
        + ' /isOn 1\n'
        + ' /hasDialog 0\n'
        + ' /parameterCount 1\n'
        + ' /parameter-1 {\n'
        + ' /key ' + actionConfig.expandParamKey + '\n'
        + ' /showInPalette 4294967295\n'
        + ' /type (integer)\n'
        + ' /value 0\n'
        + ' }\n'
        + ' }\n'
        + '}\n';
}

/**
 * 選択中の複合シェイプを解除する（メインエンジン用エントリ）。
 * クリック時に選択を判定し、複合シェイプ（DOM 上 PluginItem）が無ければ "NOCS" を返す。
 * 複合シェイプがあればダイナミックアクション ai_release_compound_shape を一時アクションとして再生する。
 * アクション構造は拡張と同じ integer パラメータ1個のため playCompoundShapeAction を共用する。
 * @returns {string} マーカー "OK" / "NODOC" / "NOCS"（複合シェイプ未選択）/ "ERR:..."
 */
function workerReleaseCompoundShape() {
    return playCompoundShapeAction("AiSmartPathfinder_release_", "ai_release_compound_shape", "複合シェイプを解除", 1919710053);
}

/**
 * アピアランスパネルを表示する（メインエンジン用エントリ）。
 * ドキュメント不要のメニューコマンドでパネルの表示をトグルする。
 * @returns {string} マーカー "OK" / "ERR:..."
 */
function workerShowAppearancePanel() {
    try {
        app.executeMenuCommand("Style Palette");
        return "OK";
    } catch (appearanceError) {
        return "ERR:" + appearanceError;
    }
}

/**
 * マド埋め：選択を複合パス解除→ライブパスファインダー（合体）でマドを埋める（メインエンジン用エントリ）。
 * expand が true のときは expandStyle で実体化してグループ解除する（実パスへ／PathCleanupTool の fillHolesOnSelection 相当）。
 * expandStyle は拡張結果を一時グループの中でさらにグループへ包むため、解除は ungroupAll で行う
 * （合体済みなので利用者のグループは残っていない）。
 * expand が false のときはライブ効果（アピアランス）のまま残す（グループのまま）。単一で解除が失敗しても握りつぶす。
 * そのグループには、［効果のみを消去］で外せるように印を付ける。
 * 途中で失敗したときは、作成した一時グループだけを選択し直して解除する。
 * なお noCompoundPath による複合パスの解除は元に戻せないため、失敗時は取り消しが必要になる。
 * @param {boolean} expand 拡張して実パスにするか（false ならライブ効果のまま）
 * @returns {string} マーカー "OK" / "NODOC" / "NOSEL" / "ERR:..."
 */
function workerFillHoles(expand) {
    if (app.documents.length === 0) { return "NODOC"; }
    var currentDocument = app.activeDocument;
    var currentSelection = currentDocument.selection;
    if (!currentSelection || currentSelection.length < 1) { return "NOSEL"; }
    var temporaryGroup = null;
    try {
        app.executeMenuCommand("group");
        temporaryGroup = currentDocument.selection[0];
        app.executeMenuCommand("noCompoundPath");
        app.executeMenuCommand("Live Pathfinder Add");
        if (expand) {
            app.executeMenuCommand("expandStyle");
            try {
                app.executeMenuCommand("ungroupAll");
            } catch (ungroupError) { }
            temporaryGroup = null;
        } else if (temporaryGroup) {
            markEffectGroupForClear(temporaryGroup);
        }
        app.redraw();
        return "OK";
    } catch (fillHolesError) {
        if (temporaryGroup) {
            try {
                currentDocument.selection = null;
                temporaryGroup.selected = true;
                if (currentDocument.selection.length === 1
                        && currentDocument.selection[0].typename === "GroupItem") {
                    app.executeMenuCommand("ungroup");
                }
            } catch (rollbackError) { }
        }
        return "ERR:" + fillHolesError;
    }
}

/**
 * アピアランスを分割：選択オブジェクトのアピアランス（ライブ効果）を実体化する（メインエンジン用エントリ）。
 * 分割結果は通常グループになるため、続けてグループ解除を試みる（解除できない選択でも失敗は握りつぶす）。
 * @returns {string} マーカー "OK" / "NODOC" / "NOSEL" / "ERR:..."
 */
function workerExpandAppearance() {
    if (app.documents.length === 0) { return "NODOC"; }
    var currentSelection = app.activeDocument.selection;
    if (!currentSelection || currentSelection.length < 1) { return "NOSEL"; }
    try {
        app.executeMenuCommand("expandStyle");
        try {
            app.executeMenuCommand("ungroup");
        } catch (ungroupError) { }
        app.redraw();
        return "OK";
    } catch (expandAppearanceError) {
        return "ERR:" + expandAppearanceError;
    }
}

/**
 * 線を塗りに：ライブ効果で線をアウトライン化し、合流→合体で1つの塗りにまとめる（メインエンジン用エントリ）。
 * Live Outline Stroke → Live Pathfinder Merge → Live Pathfinder Add（いずれもライブ効果）。
 * @returns {string} マーカー "OK" / "NODOC" / "NOSEL" / "ERR:..."
 */
function workerStrokeToFill() {
    if (app.documents.length === 0) { return "NODOC"; }
    var currentSelection = app.activeDocument.selection;
    if (!currentSelection || currentSelection.length < 1) { return "NOSEL"; }
    try {
        app.executeMenuCommand("Live Outline Stroke");
        app.executeMenuCommand("Live Pathfinder Merge");
        app.executeMenuCommand("Live Pathfinder Add");
        app.redraw();
        return "OK";
    } catch (strokeToFillError) {
        return "ERR:" + strokeToFillError;
    }
}

/**
 * 選択パス（グループ・複合パス含む）から直線上の冗長なアンカーポイントを削除する（メインエンジン用エントリ）。
 * PathCleanupTool.jsx の「直線状のアンカーポイント」削除を許容誤差 0.02 固定で実行する。
 * 1回では消しきれない（削除の結果あらたに共線になる）ことがあるため、削除数が 0 になるまで繰り返す。
 * @param {number} maxPasses - 走査の最大繰り返し回数（パレット側の CLEANUP_MAX_PASSES。メインエンジンには定数が届かないので引数で受け取る）
 * @returns {string} マーカー "OK" / "NODOC" / "NOSEL" / "ERR:..."
 */
function workerCleanupCollinear(maxPasses) {
    if (app.documents.length === 0) { return "NODOC"; }
    var currentSelection = app.activeDocument.selection;
    if (!currentSelection || currentSelection.length < 1) { return "NOSEL"; }
    try {
        var targets = [];
        for (var i = 0; i < currentSelection.length; i++) {
            collectCleanupPathItems(currentSelection[i], targets);
        }
        for (var pass = 0; pass < maxPasses; pass++) {
            if (removeRedundantAnchorsCollinear(targets, 0.02) === 0) { break; }
        }
        app.redraw();
        return "OK";
    } catch (cleanupError) {
        return "ERR:" + cleanupError;
    }
}

/**
 * ロック・非表示（親・レイヤー含む）を判定する。処理対象から除外するため。
 * @param {object} item PageItem / Layer
 * @returns {boolean} スキップ対象なら true
 */
function isCleanupSkippable(item) {
    var currentItem = item;
    while (currentItem) {
        try {
            if (currentItem.locked === true) { return true; }
            if (currentItem.hidden === true) { return true; }
            if (currentItem.typename === "Layer") {
                if (currentItem.locked === true) { return true; }
                if (currentItem.visible === false) { return true; }
            }
            if (currentItem.layer) {
                try {
                    if (currentItem.layer.locked === true) { return true; }
                    if (currentItem.layer.visible === false) { return true; }
                } catch (layerError) { }
            }
        } catch (accessError) { }
        try {
            currentItem = currentItem.parent;
        } catch (parentError) {
            break;
        }
        if (!currentItem || currentItem.typename === "Document") { break; }
    }
    return false;
}

/**
 * 選択項目から PathItem を再帰的に収集する（GroupItem・CompoundPathItem を展開）。
 * @param {object} item 対象項目
 * @param {object[]} pathItems 収集先の配列
 * @returns {void}
 */
function collectCleanupPathItems(item, pathItems) {
    if (!item) { return; }
    if (isCleanupSkippable(item)) { return; }
    try {
        if (item.typename === "PathItem") {
            pathItems.push(item);
            return;
        }
        if (item.typename === "CompoundPathItem") {
            for (var ci = 0; ci < item.pathItems.length; ci++) {
                if (!isCleanupSkippable(item.pathItems[ci])) { pathItems.push(item.pathItems[ci]); }
            }
            return;
        }
        if (item.typename === "GroupItem") {
            for (var gi = 0; gi < item.pageItems.length; gi++) {
                collectCleanupPathItems(item.pageItems[gi], pathItems);
            }
            return;
        }
        if (item.pageItems && item.pageItems.length) {
            for (var pi = 0; pi < item.pageItems.length; pi++) {
                collectCleanupPathItems(item.pageItems[pi], pathItems);
            }
        }
    } catch (collectError) { }
}

/**
 * 点が直線 A-B 上にあるかを、点から直線への垂直距離で判定する。
 * A と B がほぼ同一点のときはマンハッタン距離で代用する。
 * @param {number[]} lineStart 直線の始点 [x,y]
 * @param {number[]} lineEnd 直線の終点 [x,y]
 * @param {number[]} testPoint 判定する点 [x,y]
 * @param {number} tolerance 許容誤差（pt）
 * @returns {boolean} 直線上とみなせれば true
 */
function isCleanupPointOnLine(lineStart, lineEnd, testPoint, tolerance) {
    var abx = lineEnd[0] - lineStart[0];
    var aby = lineEnd[1] - lineStart[1];
    var lineLength = Math.sqrt(abx * abx + aby * aby);
    if (lineLength < 1e-9) {
        return (Math.abs(testPoint[0] - lineStart[0]) + Math.abs(testPoint[1] - lineStart[1])) < tolerance;
    }
    var apx = testPoint[0] - lineStart[0];
    var apy = testPoint[1] - lineStart[1];
    return (Math.abs(abx * apy - aby * apx) / lineLength) <= tolerance;
}

/**
 * 3点が一直線上にあるかを、点Bから直線A-Cへの垂直距離で判定する。
 * 外積をそのまま比較するとセグメント長に比例して感度が変わり、許容誤差が距離として
 * 意味を持たなくなるため、距離に揃えて判定する（PathCleanupTool.jsx と同じ扱い）。
 * @param {number[]} pointA 端点1 [x,y]
 * @param {number[]} pointB 中間点 [x,y]
 * @param {number[]} pointC 端点2 [x,y]
 * @param {number} tolerance 許容誤差（pt）
 * B が A と C の間にあること（(B-A)・(C-B) が0以上）も条件にする。折り返し（C が A と B の間に戻る）の B を消すと形が変わるため。
 * @returns {boolean} 一直線上で、B が A と C の間にあれば true
 */
function isCleanupCollinear(pointA, pointB, pointC, tolerance) {
    var dotProduct = (pointB[0] - pointA[0]) * (pointC[0] - pointB[0]) + (pointB[1] - pointA[1]) * (pointC[1] - pointB[1]);
    if (dotProduct < 0) { return false; }
    return isCleanupPointOnLine(pointA, pointC, pointB, tolerance);
}

/**
 * 2つのアンカー間のセグメントが直線かを判定する。
 * 手前のアンカーの右ハンドルと次のアンカーの左ハンドルが、
 * アンカー同士を結ぶ直線上に載っているかで見る。
 * @param {object} point0 手前の PathPoint
 * @param {object} point1 次の PathPoint
 * @param {number} tolerance 許容誤差（pt）
 * @returns {boolean} 直線セグメントなら true
 */
function isCleanupStraightSegment(point0, point1, tolerance) {
    return isCleanupPointOnLine(point0.anchor, point1.anchor, point0.rightDirection, tolerance) &&
        isCleanupPointOnLine(point0.anchor, point1.anchor, point1.leftDirection, tolerance);
}

/**
 * 直線上の冗長なアンカーポイント（ハンドルなし・前後アンカーと一直線）を削除する。
 * オープンパスの端点は削除しない。削除でのインデックスずれを避けるため後ろから走査する。
 * 中間点B自身のハンドルが畳まれているだけでは足りない。手前のアンカーの右ハンドルや
 * 次のアンカーの左ハンドルが線から外れていると前後のセグメントは曲線なので、
 * B を消すと形が変わる。前後のセグメントが直線であることも確かめる。
 * @param {object[]} targets PathItem 配列
 * @param {number} tolerance 許容誤差（0.02）
 * @returns {number} 削除したアンカー数
 */
function removeRedundantAnchorsCollinear(targets, tolerance) {
    if (!targets || !targets.length) { return 0; }
    var removedCount = 0;
    for (var s = 0; s < targets.length; s++) {
        var item = targets[s];
        if (!item || isCleanupSkippable(item)) { continue; }
        try {
            var pts = item.pathPoints;
            var isClosed = item.closed;
            var startIndex = isClosed ? (pts.length - 1) : (pts.length - 2);
            var endIndex = isClosed ? 0 : 1;
            for (var i = startIndex; i >= endIndex; i--) {
                var currentLen = pts.length;
                if (currentLen < 3) { break; }
                if (i > currentLen - 1) { i = currentLen - 1; }
                if (i < endIndex) { break; }
                var prevIndex = (i - 1 + currentLen) % currentLen;
                var nextIndex = (i + 1) % currentLen;
                var pA = pts[prevIndex];
                var pB = pts[i];
                var pC = pts[nextIndex];
                var straightLeft = (Math.abs(pB.anchor[0] - pB.leftDirection[0]) + Math.abs(pB.anchor[1] - pB.leftDirection[1])) < tolerance;
                var straightRight = (Math.abs(pB.anchor[0] - pB.rightDirection[0]) + Math.abs(pB.anchor[1] - pB.rightDirection[1])) < tolerance;
                if (straightLeft && straightRight &&
                    isCleanupStraightSegment(pA, pB, tolerance) &&
                    isCleanupStraightSegment(pB, pC, tolerance) &&
                    isCleanupCollinear(pA.anchor, pB.anchor, pC.anchor, tolerance)) {
                    pB.remove();
                    removedCount++;
                }
            }
        } catch (anchorError) { }
    }
    return removedCount;
}

/**
 * パスファインダーパネルを表示する（メインエンジン用エントリ）。
 * ドキュメント不要のメニューコマンドでパネルの表示をトグルする。
 * @returns {string} マーカー "OK" / "ERR:..."
 */
function workerShowPathfinderPanel() {
    try {
        app.executeMenuCommand("Adobe PathfinderUI");
        return "OK";
    } catch (pathfinderPanelError) {
        return "ERR:" + pathfinderPanelError;
    }
}

/**
 * シェイプ形成ツールに切り替える（メインエンジン用エントリ）。
 * ツールの選択にはドキュメントが必要なため、未オープンなら NODOC を返す。
 * @returns {string} マーカー "OK" / "NODOC" / "ERR:..."
 */
function workerSelectShapeBuilderTool() {
    try {
        if (app.documents.length === 0) return "NODOC";
        app.selectTool("Adobe Shape Builder Tool");
        return "OK";
    } catch (shapeBuilderError) {
        return "ERR:" + shapeBuilderError;
    }
}

/**
 * 選択ツールに切り替える（メインエンジン用エントリ）。
 * ツールの選択にはドキュメントが必要なため、未オープンなら NODOC を返す。
 * @returns {string} マーカー "OK" / "NODOC" / "ERR:..."
 */
function workerSelectSelectionTool() {
    try {
        if (app.documents.length === 0) return "NODOC";
        app.selectTool("Adobe Select Tool");
        return "OK";
    } catch (selectToolError) {
        return "ERR:" + selectToolError;
    }
}

/**
 * 単一の enumerated パラメータを持つ一時アクションソースを生成する（アピアランスの消去などに使用）。
 * @param {object} actionConfig setName / actionName / internalName / localizedName / enumKey / enumName / enumValue を持つ設定
 * @returns {string} .aia のソース文字列 / .aia source text
 */
function buildEnumeratedActionSource(actionConfig) {
    return ''
        + '/version 3\n'
        + buildNameLine('/name', actionConfig.setName)
        + '/isOpen 1\n'
        + '/actionCount 1\n'
        + '/action-1 {\n'
        + buildNameLine(' /name', actionConfig.actionName)
        + ' /keyIndex 0\n'
        + ' /colorIndex 0\n'
        + ' /isOpen 0\n'
        + ' /eventCount 1\n'
        + ' /event-1 {\n'
        + ' /useRulersIn1stQuadrant 0\n'
        + ' /internalName (' + actionConfig.internalName + ')\n'
        + buildNameLine(' /localizedName', actionConfig.localizedName)
        + ' /isOpen 1\n'
        + ' /isOn 1\n'
        + ' /hasDialog 0\n'
        + ' /parameterCount 1\n'
        + ' /parameter-1 {\n'
        + ' /key ' + actionConfig.enumKey + '\n'
        + ' /showInPalette 4294967295\n'
        + ' /type (enumerated)\n'
        + buildNameLine(' /name', actionConfig.enumName)
        + ' /value ' + actionConfig.enumValue + '\n'
        + ' }\n'
        + ' }\n'
        + '}\n';
}

/**
 * アピアランスを解除：選択オブジェクトに「アピアランスを消去」ダイナミックアクションを再生する（メインエンジン用エントリ）。
 * アクションの組み立てと再生は playClearAppearanceAction に委ね、ここでは選択の判定だけを行う。塗り・線などの復元は行わない。
 * @returns {string} マーカー "OK" / "NODOC" / "NOSEL" / "ERR:..."
 */
function workerClearAppearance() {
    if (app.documents.length === 0) { return "NODOC"; }
    var currentSelection = app.activeDocument.selection;
    if (!currentSelection || currentSelection.length < 1) { return "NOSEL"; }
    try {
        playClearAppearanceAction();
        app.redraw();
        return "OK";
    } catch (clearAppearanceError) {
        return "ERR:" + clearAppearanceError;
    }
}

/**
 * 「アピアランスを消去」ダイナミックアクション（ai_plugin_appearance / key 1835363957 / value 6）を
 * 現在の選択に対して一時アクションとして1回再生する（呼び出し前に対象を選択しておくこと）。
 * ClearAppearance.jsx の act_Clear 相当。セット名のみユニーク化して既存アクションセットとの衝突を避ける。
 * 失敗したら例外を投げ、呼び出し元の後続処理（塗り・線の復元）を止めて "ERR:" で返させる。
 * @returns {void}
 */
function playClearAppearanceAction() {
    var uniqueToken = "AiSmartPathfinder_cleareffects_"
        + (new Date()).getTime()
        + "_"
        + Math.floor(Math.random() * 100000);
    var actionConfig = {
        setName: uniqueToken + "_set",
        actionName: uniqueToken + "_action",
        internalName: "ai_plugin_appearance",
        localizedName: "アピアランス",
        enumKey: 1835363957,
        enumName: "アピアランスを消去",
        enumValue: 6
    };
    var actionSource = buildEnumeratedActionSource(actionConfig);
    if (!workerRunTemporaryAction(actionSource, actionConfig.setName, actionConfig.actionName)) { throw new Error("Temporary action failed."); }
}

/**
 * 効果のみを消去（メインエンジン用エントリ）。
 * 選択オブジェクトのアピアランスを消去したうえで、元の塗り・線（テキストは文字塗り）だけを再適用する。
 * 結果として見た目上はライブ効果だけが消える（ClearAppearance.jsx の「復元する」既定と同等の固定オプション）。
 * 消去はオブジェクト単位で行うため、いったん個別選択→消去→復元を繰り返し、最後に元の選択へ戻す。
 * 一部のオブジェクトで失敗したときは、その数を "PARTIAL:件数" で返す。
 * @returns {string} マーカー "OK" / "PARTIAL:n" / "NODOC" / "NOSEL" / "ERR:..."
 */
function workerClearEffectsOnly() {
    if (app.documents.length === 0) { return "NODOC"; }
    var currentDocument = app.activeDocument;
    var currentSelection = currentDocument.selection;
    if (!currentSelection || currentSelection.length < 1) { return "NOSEL"; }
    var restoreOptions = {
        fillStroke: true,
        textFillFirst: false,
        textFillPerChar: true,
        strokeSettings: true,
        opacity: true,
        blendingMode: true,
        overprint: true
    };
    try {
        var originalSelection = snapshotItemsForClear(currentSelection);
        var releasedChildren = [];
        var failedCount = processClearEffectsItems(originalSelection, restoreOptions, releasedChildren);
        var reselectItems = originalSelection.concat(releasedChildren);
        currentDocument.selection = null;
        for (var r = 0; r < reselectItems.length; r++) {
            try { if (reselectItems[r]) { reselectItems[r].selected = true; } } catch (reselectError) { }
        }
        app.redraw();
        return (failedCount > 0) ? ("PARTIAL:" + failedCount) : "OK";
    } catch (clearEffectsError) {
        return "ERR:" + clearEffectsError;
    }
}

/**
 * ライブなコレクションを配列へ写し取る。
 * アピアランス消去はアイテムを差し替える・並べ替えることがあり、コレクションのまま回すと
 * 長さとインデックスがずれて兄弟を取りこぼすため、走査前に固定する。
 * @param {object} items PageItems コレクション / live collection
 * @returns {object[]} 写し取った配列 / plain array copy
 */
function snapshotItemsForClear(items) {
    var snapshot = [];
    for (var i = 0; i < items.length; i++) { snapshot.push(items[i]); }
    return snapshot;
}

/**
 * 選択項目を再帰的にたどり、種類ごとに効果のみ消去を適用する。
 * グループ（クリップ以外）は展開して再帰、クリップグループ・複合パスは消去のみ、パスは塗り・線を復元、テキストは文字塗りを復元。
 * このパレットが「効果として適用」で作った一時グループ（印付き）は、グループ自体に効果が付いているので解除して外す
 * （グループ自体にアピアランスの消去を掛けると中身の塗り・線まで消える恐れがあるため、印のないグループには掛けない）。
 * 上記以外（配置画像・ラスター・シンボル・メッシュ・プラグインアイテムなど）も、
 * 素通りさせると効果が残ったまま "OK" になるため、不透明度・描画モードだけ残して消去する。
 * @param {object[]} items 対象項目配列 / target items
 * @param {object} restoreOptions 復元オプション / restore options
 * @param {object[]|null} releasedChildren 最上位で解除したグループの中身を足す配列（選択し直す用。再帰では null）/ collects children of released top-level groups
 * @returns {number} 失敗したオブジェクトの数 / number of items that could not be changed
 */
function processClearEffectsItems(items, restoreOptions, releasedChildren) {
    var failedCount = 0;
    for (var i = 0; i < items.length; i++) {
        var item = items[i];
        if (!item) { continue; }
        switch (item.typename) {
            case "GroupItem":
                if (item.clipped) {
                    if (!clearEffectsAppearanceOnly(item, restoreOptions)) { failedCount++; }
                } else {
                    var childItems = snapshotItemsForClear(item.pageItems);
                    if (isEffectGroupForClear(item)) {
                        if (releaseEffectGroupForClear(item)) {
                            if (releasedChildren) { for (var c = 0; c < childItems.length; c++) { releasedChildren.push(childItems[c]); } }
                        } else {
                            failedCount++;
                        }
                    }
                    failedCount += processClearEffectsItems(childItems, restoreOptions, null);
                }
                break;
            case "PathItem":
                if (!clearEffectsPreserveFillStroke(item, restoreOptions)) { failedCount++; }
                break;
            case "CompoundPathItem":
                if (!clearEffectsAppearanceOnly(item, restoreOptions)) { failedCount++; }
                break;
            case "TextFrame":
                if (!clearEffectsTextPreserveFill(item, restoreOptions)) { failedCount++; }
                break;
            default:
                if (!clearEffectsAppearanceOnly(item, restoreOptions)) { failedCount++; }
                break;
        }
    }
    return failedCount;
}

/**
 * 「効果として適用」で作った一時グループに印（タグ）を付ける。［効果のみを消去］はこの印でグループごと外せると判断する。
 * @param {object} groupItem 一時グループ / temporary group
 * @returns {void}
 */
function markEffectGroupForClear(groupItem) {
    try {
        var effectTag = groupItem.tags.add();
        effectTag.name = "AiSmartPathfinderEffectGroup";
        effectTag.value = "1";
    } catch (tagError) { }
}

/**
 * 「効果として適用」で作った一時グループ（印付き）かを返す。
 * @param {object} groupItem グループ / group
 * @returns {boolean} 印があれば true
 */
function isEffectGroupForClear(groupItem) {
    try {
        for (var i = 0; i < groupItem.tags.length; i++) {
            if (groupItem.tags[i].name === "AiSmartPathfinderEffectGroup") { return true; }
        }
    } catch (tagReadError) { }
    return false;
}

/**
 * 印付きの一時グループを解除して、グループ自体に付いた効果を外す（中身はそのまま残る）。
 * @param {object} groupItem 印付きの一時グループ / marked temporary group
 * @returns {boolean} 解除できたら true
 */
function releaseEffectGroupForClear(groupItem) {
    try {
        selectOnlyForClear(groupItem);
        app.executeMenuCommand("ungroup");
        try { return !groupItem.typename; } catch (deadGroupError) { return true; }
    } catch (releaseError) {
        return false;
    }
}

/**
 * 対象1つだけを選択する（消去アクションを対象単位で効かせるため）。
 * @param {object} targetItem 対象項目 / target item
 * @returns {void}
 */
function selectOnlyForClear(targetItem) {
    var currentDocument = app.activeDocument;
    currentDocument.selection = null;
    targetItem.selected = true;
}

/**
 * クリップグループ・複合パス向け：アピアランスを消去し、不透明度・描画モードだけ戻す（塗り・線は戻さない）。
 * @param {object} item 対象項目 / target item
 * @param {object} restoreOptions 復元オプション / restore options
 * @returns {boolean} 消去できたら true（例外で失敗したら false）
 */
function clearEffectsAppearanceOnly(item, restoreOptions) {
    try {
        var savedOpacity = null;
        var savedBlendingMode = null;
        if (restoreOptions && restoreOptions.opacity) {
            try { savedOpacity = item.opacity; } catch (opacityReadError) { }
        }
        if (restoreOptions && restoreOptions.blendingMode) {
            try { savedBlendingMode = item.blendingMode; } catch (blendReadError) { }
        }
        selectOnlyForClear(item);
        playClearAppearanceAction();
        try { if (savedOpacity !== null) { item.opacity = savedOpacity; } } catch (opacityWriteError) { }
        try { if (savedBlendingMode !== null) { item.blendingMode = savedBlendingMode; } } catch (blendWriteError) { }
        return true;
    } catch (clearOnlyError) {
        return false;
    }
}

/**
 * パス向け：アピアランスを消去し、元の塗り・線・線幅（＋設定に応じて線属性・オーバープリント・不透明度・描画モード）を復元する。
 * 塗り・線があったのに cloneColorForClear が複製できなかった（未対応のカラー型）ときは、
 * NoColor で潰すと元の色を失うため何も書き戻さず、アクション直後の状態をそのまま残す。
 * @param {object} item PathItem
 * @param {object} restoreOptions 復元オプション / restore options
 * @returns {boolean} 消去できたら true（例外で失敗したら false）
 */
function clearEffectsPreserveFillStroke(item, restoreOptions) {
    try {
        var hasFill = item.filled;
        var hasStroke = item.stroked;
        var savedFill = hasFill ? cloneColorForClear(item.fillColor) : null;
        var savedStroke = hasStroke ? cloneColorForClear(item.strokeColor) : null;
        var savedStrokeWidth = hasStroke ? item.strokeWidth : 1;

        var savedStrokeCap = null;
        var savedStrokeJoin = null;
        var savedStrokeDashes = null;
        var savedStrokeDashOffset = null;
        var savedStrokeMiterLimit = null;
        var savedStrokeOverprint = null;
        var savedFillOverprint = null;

        if (hasFill && restoreOptions.overprint) {
            try { savedFillOverprint = item.fillOverprint; } catch (fillOverprintReadError) { }
        }
        if (hasStroke && restoreOptions.strokeSettings) {
            try { savedStrokeCap = item.strokeCap; } catch (capReadError) { }
            try { savedStrokeJoin = item.strokeJoin; } catch (joinReadError) { }
            try { savedStrokeDashes = item.strokeDashes ? item.strokeDashes.slice(0) : null; } catch (dashReadError) { }
            try { savedStrokeDashOffset = item.strokeDashOffset; } catch (dashOffsetReadError) { }
            try { savedStrokeMiterLimit = item.strokeMiterLimit; } catch (miterReadError) { }
        }
        if (hasStroke && restoreOptions.overprint) {
            try { savedStrokeOverprint = item.strokeOverprint; } catch (strokeOverprintReadError) { }
        }

        var savedOpacity = null;
        var savedBlendingMode = null;
        if (restoreOptions.opacity) {
            try { savedOpacity = item.opacity; } catch (opacityReadError) { }
        }
        if (restoreOptions.blendingMode) {
            try { savedBlendingMode = item.blendingMode; } catch (blendReadError) { }
        }

        selectOnlyForClear(item);
        playClearAppearanceAction();

        if (hasFill && savedFill) {
            item.filled = true;
            item.fillColor = savedFill;
            if (restoreOptions.overprint) {
                try { if (savedFillOverprint !== null) { item.fillOverprint = savedFillOverprint; } } catch (fillOverprintWriteError) { }
            }
        } else if (!hasFill) {
            item.filled = false;
            item.fillColor = makeNoColorForClear();
        }

        if (hasStroke && savedStroke) {
            item.stroked = true;
            item.strokeColor = savedStroke;
            item.strokeWidth = savedStrokeWidth;
            if (restoreOptions.strokeSettings) {
                try { if (savedStrokeCap !== null) { item.strokeCap = savedStrokeCap; } } catch (capWriteError) { }
                try { if (savedStrokeJoin !== null) { item.strokeJoin = savedStrokeJoin; } } catch (joinWriteError) { }
                try { if (savedStrokeDashes !== null) { item.strokeDashes = savedStrokeDashes; } } catch (dashWriteError) { }
                try { if (savedStrokeDashOffset !== null) { item.strokeDashOffset = savedStrokeDashOffset; } } catch (dashOffsetWriteError) { }
                try { if (savedStrokeMiterLimit !== null) { item.strokeMiterLimit = savedStrokeMiterLimit; } } catch (miterWriteError) { }
            }
            if (restoreOptions.overprint) {
                try { if (savedStrokeOverprint !== null) { item.strokeOverprint = savedStrokeOverprint; } } catch (strokeOverprintWriteError) { }
            }
        } else if (!hasStroke) {
            item.stroked = false;
            item.strokeColor = makeNoColorForClear();
        }

        try { if (savedOpacity !== null) { item.opacity = savedOpacity; } } catch (opacityWriteError) { }
        try { if (savedBlendingMode !== null) { item.blendingMode = savedBlendingMode; } } catch (blendWriteError) { }
        return true;
    } catch (preserveError) {
        return false;
    }
}

/**
 * テキスト向け：アピアランスを消去し、文字単位の塗りと線（textFillPerChar）を復元する。
 * @param {object} textFrame TextFrame
 * @param {object} restoreOptions 復元オプション / restore options
 * @returns {boolean} 消去できたら true（例外で失敗したら false）
 */
function clearEffectsTextPreserveFill(textFrame, restoreOptions) {
    try {
        var textRange = textFrame.textRange;
        var characters = null;
        var characterCount = 0;
        var characterColors = [];
        var hasCharacters = false;

        try {
            characters = textRange.characters;
            characterCount = characters.length;
            hasCharacters = (characterCount > 0);
        } catch (characterReadError) {
            characters = null;
            characterCount = 0;
            hasCharacters = false;
        }

        if (restoreOptions.textFillPerChar && hasCharacters) {
            for (var i = 0; i < characterCount; i++) {
                characterColors.push(getTextRangeColorsForClear(characters[i]));
            }
        }

        var firstCharacterColors = null;
        if (restoreOptions.textFillFirst && hasCharacters) {
            firstCharacterColors = getTextRangeColorsForClear(characters[0]);
        }

        var rangeColors = getTextRangeColorsForClear(textRange);

        var savedOpacity = null;
        var savedBlendingMode = null;
        if (restoreOptions.opacity) {
            try { savedOpacity = textFrame.opacity; } catch (opacityReadError) { }
        }
        if (restoreOptions.blendingMode) {
            try { savedBlendingMode = textFrame.blendingMode; } catch (blendReadError) { }
        }

        selectOnlyForClear(textFrame);
        playClearAppearanceAction();

        if (restoreOptions.textFillPerChar && hasCharacters) {
            for (var j = 0; j < characterCount; j++) {
                restoreTextColorsForClear(characters[j], characterColors[j]);
            }
        } else if (restoreOptions.textFillFirst) {
            var colorsToApply = (firstCharacterColors && firstCharacterColors.fill) ? firstCharacterColors : rangeColors;
            restoreTextColorsForClear(textRange, colorsToApply);
        }

        try { if (savedOpacity !== null) { textFrame.opacity = savedOpacity; } } catch (opacityWriteError) { }
        try { if (savedBlendingMode !== null) { textFrame.blendingMode = savedBlendingMode; } } catch (blendWriteError) { }
        return true;
    } catch (textPreserveError) {
        return false;
    }
}

/**
 * カラーオブジェクトを型ごとに安全に複製する。
 * @param {object} color 複製元カラー / source color
 * @returns {object} 複製したカラー（未対応型は null）/ cloned color (null when unsupported)
 */
function cloneColorForClear(color) {
    if (!color) { return null; }
    switch (color.typename) {
        case "RGBColor":
            var rgbColor = new RGBColor();
            rgbColor.red = color.red;
            rgbColor.green = color.green;
            rgbColor.blue = color.blue;
            return rgbColor;
        case "CMYKColor":
            var cmykColor = new CMYKColor();
            cmykColor.cyan = color.cyan;
            cmykColor.magenta = color.magenta;
            cmykColor.yellow = color.yellow;
            cmykColor.black = color.black;
            return cmykColor;
        case "GrayColor":
            var grayColor = new GrayColor();
            grayColor.gray = color.gray;
            return grayColor;
        case "SpotColor":
            var spotColor = new SpotColor();
            spotColor.spot = color.spot;
            spotColor.tint = color.tint;
            return spotColor;
        case "GradientColor":
            var gradientColor = new GradientColor();
            gradientColor.gradient = color.gradient;
            gradientColor.angle = color.angle;
            gradientColor.length = color.length;
            gradientColor.origin = color.origin;
            gradientColor.matrix = color.matrix;
            return gradientColor;
        case "PatternColor":
            var patternColor = new PatternColor();
            patternColor.pattern = color.pattern;
            try { patternColor.matrix = color.matrix; } catch (patternMatrixError) { }
            return patternColor;
        case "LabColor":
            var labColor = new LabColor();
            labColor.l = color.l;
            labColor.a = color.a;
            labColor.b = color.b;
            return labColor;
        case "NoColor":
            return new NoColor();
        default:
            return null;
    }
}

/**
 * NoColor を生成して返す。
 * @returns {NoColor} NoColor インスタンス / a NoColor instance
 */
function makeNoColorForClear() {
    return new NoColor();
}

/**
 * テキスト範囲の塗り・線を複製して返す（NoColor・取得失敗時はそれぞれ null）。
 * @param {object} textRange TextRange
 * @returns {object} { fill, stroke, strokeWeight } の複製 / cloned colors
 */
function getTextRangeColorsForClear(textRange) {
    var colors = { fill: null, stroke: null, strokeWeight: null };
    var attributes = null;
    try {
        attributes = textRange.characterAttributes;
    } catch (attributeReadError) {
        return colors;
    }
    try {
        var fillColor = attributes.fillColor;
        if (fillColor && fillColor.typename && fillColor.typename !== "NoColor") {
            colors.fill = cloneColorForClear(fillColor);
        }
    } catch (fillReadError) { }
    try {
        var strokeColor = attributes.strokeColor;
        if (strokeColor && strokeColor.typename && strokeColor.typename !== "NoColor") {
            colors.stroke = cloneColorForClear(strokeColor);
            colors.strokeWeight = attributes.strokeWeight;
        }
    } catch (strokeReadError) { }
    return colors;
}

/**
 * テキスト範囲に塗りと線を復元する。
 * 元が NoColor、または未対応のカラー型で複製できなかった側は NoColor を書き戻す。
 * @param {object} textRange TextRange
 * @param {object} colors getTextRangeColorsForClear が返した複製 / cloned colors
 * @returns {void}
 */
function restoreTextColorsForClear(textRange, colors) {
    var attributes = textRange.characterAttributes;
    attributes.fillColor = (colors && colors.fill) ? cloneColorForClear(colors.fill) : makeNoColorForClear();
    if (colors && colors.stroke) {
        attributes.strokeColor = cloneColorForClear(colors.stroke);
        if (colors.strokeWeight !== null) {
            try { attributes.strokeWeight = colors.strokeWeight; } catch (strokeWeightWriteError) { }
        }
    } else {
        attributes.strokeColor = makeNoColorForClear();
    }
}

/* 委譲する worker 関数はすべてここに登録する（登録漏れ防止）/ register every delegated worker function */
var WORKER_FUNCS = [
    ungroupSelectedGroups,
    workerApplyCompoundShape,
    workerApplyPathfinder,
    workerExpandCompoundShape,
    workerReleaseCompoundShape,
    playCompoundShapeAction,
    workerShowAppearancePanel,
    workerShowPathfinderPanel,
    workerSelectShapeBuilderTool,
    workerSelectSelectionTool,
    workerFillHoles,
    workerExpandAppearance,
    workerClearAppearance,
    workerClearEffectsOnly,
    playClearAppearanceAction,
    processClearEffectsItems,
    markEffectGroupForClear,
    isEffectGroupForClear,
    releaseEffectGroupForClear,
    snapshotItemsForClear,
    selectOnlyForClear,
    clearEffectsAppearanceOnly,
    clearEffectsPreserveFillStroke,
    clearEffectsTextPreserveFill,
    cloneColorForClear,
    makeNoColorForClear,
    getTextRangeColorsForClear,
    restoreTextColorsForClear,
    buildEnumeratedActionSource,
    workerStrokeToFill,
    workerCleanupCollinear,
    isCleanupSkippable,
    collectCleanupPathItems,
    isCleanupPointOnLine,
    isCleanupCollinear,
    isCleanupStraightSegment,
    removeRedundantAnchorsCollinear,
    buildPathfinderXML,
    buildActionSource,
    buildExpandActionSource,
    buildNameLine
].concat(TEMPORARY_ACTION_WORKER_FUNCS);

/* ============================================================
 * BridgeTalk 委譲 / Delegation to the main engine
 * ============================================================ */

/**
 * 同梱する関数のソースを、関数本体の閉じ括弧までで切り出す。
 *
 * ExtendScript の Function.toString() は直後に置かれた JSDoc まで巻き込み、しかも
 * コメント終端を欠落させて eval 全体を壊す。対応する閉じ括弧で切れば、後ろに何が
 * 付いていても確実に落とせる。文字列リテラル中の括弧は数えない。
 * 改行コードは環境によって CR が混ざるため、先に LF へ揃える。
 * @param {Function} workerFunction 同梱する関数 / function to bundle
 * @returns {string} 関数宣言だけを取り出したソース / the declaration alone
 */
function sliceWorkerSource(workerFunction) {
    var source = String(workerFunction).replace(/\r\n?/g, "\n");
    var quoteCharacter = null;
    var isEscaped = false;
    var depth = 0;
    var hasOpened = false;
    for (var i = 0; i < source.length; i++) {
        var currentCharacter = source.charAt(i);
        if (quoteCharacter !== null) {
            if (isEscaped) {
                isEscaped = false;
            } else if (currentCharacter === "\\") {
                isEscaped = true;
            } else if (currentCharacter === quoteCharacter) {
                quoteCharacter = null;
            }
            continue;
        }
        if (currentCharacter === '"' || currentCharacter === "'") {
            quoteCharacter = currentCharacter;
            continue;
        }
        if (currentCharacter === "{") {
            depth++;
            hasOpened = true;
        } else if (currentCharacter === "}") {
            depth--;
            if (hasOpened && depth === 0) { return source.substring(0, i + 1); }
        }
    }
    return source;
}

/* 同梱ソースは静的なので初回だけ組み立てて使い回す（クリックのたびに作り直さない）
 * the bundled source is static; build it once and reuse it on every click */
var workerSourceCache = null;

/**
 * 同梱する worker 関数群の連結ソースを返す（初回のみ組み立てる）。
 * @returns {string} 連結済みの worker ソース / concatenated worker source
 */
function getWorkerSource() {
    if (workerSourceCache === null) {
        var parts = [];
        for (var i = 0; i < WORKER_FUNCS.length; i++) {
            parts.push(sliceWorkerSource(WORKER_FUNCS[i]));
        }
        workerSourceCache = parts.join("\n");
    }
    return workerSourceCache;
}

/* 直近の委譲がタイムアウトしたかを置く $.global のキー。タイムアウトしてもメインエンジン側の処理は走り続けるため、
 * これを立てたまま次の委譲をブロックし、選択の奪い合いで結果が壊れるのを防ぐ。
 * パレットを閉じて開き直しても印が消えないよう、実行ごとの変数ではなく常駐エンジンの $.global に置く。
 * $.global key for "the last delegation timed out"; the main engine keeps working, so block the next call.
 * Kept on the persistent engine's $.global so reopening the palette does not clear it */
var PENDING_TIMEOUT_GLOBAL_KEY = "__AiSmartPathfinderPendingTimeout";

/**
 * worker 関数群と呼び出し式をメインエンジンで同期実行し、マーカー文字列を返す。
 * @param {string} callExpression メインエンジンで評価する呼び出し式 / call expression to evaluate
 * @returns {string} マーカー / marker string
 */
function delegateCall(callExpression) {
    var evalSource = getWorkerSource() + "\n" + callExpression + ";";

    var resultHolder = { value: "TIMEOUT" };
    var bridge = new BridgeTalk();
    bridge.target = BridgeTalk.appSpecifier;
    bridge.body = 'eval(decodeURIComponent("' + encodeURIComponent(evalSource) + '"));';
    bridge.onResult = function (message) { resultHolder.value = String(message.body); };
    bridge.onError = function (message) { resultHolder.value = "ERR:" + String(message.body); };
    bridge.onTimeout = function () { resultHolder.value = "TIMEOUT"; };
    bridge.send(DELEGATE_TIMEOUT_SECONDS);
    /* 上限を過ぎてもメインエンジンは処理を続けている。次の委譲を止めるため印を残す
     * the main engine is still working past the cap; latch it so the next call is blocked */
    if (resultHolder.value === "TIMEOUT") { $.global[PENDING_TIMEOUT_GLOBAL_KEY] = true; }
    return resultHolder.value;
}

/* 選択に複合シェイプ（DOM 上 PluginItem）があるかを返す式。worker 群を同梱せず単体で送れるよう
 * 自己完結した即時関数にしてある / self-contained probe, sent without the worker bundle */
var HAS_COMPOUND_SHAPE_PROBE = ''
    + '(function () {'
    + 'if (app.documents.length === 0) { return "NO"; }'
    + 'var sel = app.activeDocument.selection;'
    + 'if (!sel || sel.length < 1) { return "NO"; }'
    + 'for (var i = 0; i < sel.length; i++) { if (sel[i].typename === "PluginItem") { return "YES"; } }'
    + 'return "NO";'
    + '})()';

/**
 * worker 関数群を同梱せず、短い式だけをメインエンジンで評価する（状態の問い合わせ用）。
 * 同梱ソースが不要なぶん軽いので、選択状態の確認のように繰り返し呼ぶ用途に使う。
 * @param {string} expression メインエンジンで評価する式 / expression to evaluate
 * @returns {string} 評価結果の文字列（失敗・タイムアウト時は ""）/ result string, "" on failure
 */
function delegateProbe(expression) {
    var resultHolder = { value: "" };
    var bridge = new BridgeTalk();
    bridge.target = BridgeTalk.appSpecifier;
    bridge.body = 'eval(decodeURIComponent("' + encodeURIComponent(expression) + '"));';
    bridge.onResult = function (message) { resultHolder.value = String(message.body); };
    bridge.onError = function () { resultHolder.value = ""; };
    bridge.onTimeout = function () { resultHolder.value = ""; };
    bridge.send(PROBE_TIMEOUT_SECONDS);
    return resultHolder.value;
}

/**
 * 文字列を JS 呼び出し式へ安全に埋め込むためのダブルクォート付きリテラルに変換する。
 * @param {string} value 対象文字列 / target string
 * @returns {string} エスケープ済みの "..." リテラル / escaped double-quoted literal
 */
function quoteString(value) {
    return '"' + String(value)
        .replace(/\\/g, "\\\\")
        .replace(/"/g, '\\"')
        .replace(/\r/g, "\\r")
        .replace(/\n/g, "\\n") + '"';
}

/**
 * 選択オブジェクトを複合シェイプ化する / apply the compound shape
 * @param {number} shapeModeValue enumerated 値 / enumerated value
 * @param {string} shapeModeName parameter-1 の /name / recorded parameter name
 * @returns {string} マーカー / marker string
 */
function delegateApply(shapeModeValue, shapeModeName) {
    return delegateCall('workerApplyCompoundShape('
        + shapeModeValue + ', ' + quoteString(shapeModeName) + ')');
}

/**
 * 選択オブジェクトにパスファインダー（ライブ効果）を適用する / apply a Pathfinder
 * @param {number} command ライブ効果の Command 番号 / live effect Command index
 * @param {boolean} removeUnpainted 塗りのないアートワークを削除 / remove unpainted
 * @param {boolean} removePoints 余分なポイントを削除 / remove redundant points
 * @param {boolean} destructive 実際にパスへ変換するか（拡張＋グループ解除）/ bake to paths
 * @returns {string} マーカー / marker string
 */
function delegatePathfinder(command, removeUnpainted, removePoints, destructive) {
    return delegateCall('workerApplyPathfinder(' + command + ', '
        + (removeUnpainted ? 'true' : 'false') + ', ' + (removePoints ? 'true' : 'false') + ', '
        + (destructive ? 'true' : 'false') + ')');
}

/**
 * 選択中の複合シェイプを拡張する / expand the selected compound shape
 * @returns {string} マーカー / marker string
 */
function delegateExpandCompoundShape() {
    return delegateCall('workerExpandCompoundShape()');
}

/**
 * 選択中の複合シェイプを解除する / release the selected compound shape
 * @returns {string} マーカー / marker string
 */
function delegateReleaseCompoundShape() {
    return delegateCall('workerReleaseCompoundShape()');
}

/**
 * アピアランスパネルを表示する / show the Appearance panel
 * @returns {string} マーカー / marker string
 */
function delegateShowAppearancePanel() {
    return delegateCall('workerShowAppearancePanel()');
}

/**
 * パスファインダーパネルを表示する / show the Pathfinder panel
 * @returns {string} マーカー / marker string
 */
function delegateShowPathfinderPanel() {
    return delegateCall('workerShowPathfinderPanel()');
}

/**
 * シェイプ形成ツールに切り替える / switch to the Shape Builder tool
 * @returns {string} マーカー / marker string
 */
function delegateSelectShapeBuilderTool() {
    return delegateCall('workerSelectShapeBuilderTool()');
}

/**
 * 選択ツールに切り替える / switch to the Selection tool
 * @returns {string} マーカー / marker string
 */
function delegateSelectSelectionTool() {
    return delegateCall('workerSelectSelectionTool()');
}

/**
 * アピアランスを解除（消去＋基本属性の復元）する / clear appearance and restore basic attributes
 * @returns {string} マーカー / marker string
 */
function delegateClearAppearance() {
    return delegateCall('workerClearAppearance()');
}

/**
 * 効果のみを消去（アピアランス消去＋塗り・線の復元）する / clear effects only (clear appearance, keep fill/stroke)
 * @returns {string} マーカー / marker string
 */
function delegateClearEffectsOnly() {
    return delegateCall('workerClearEffectsOnly()');
}

/**
 * マド埋め（複合パス解除＋合体）を実行する / fill holes (release compound + unite)
 * @param {boolean} expand 拡張して実パスにするか（false ならライブ効果のまま）/ bake to paths (false keeps live effect)
 * @returns {string} マーカー / marker string
 */
function delegateFillHoles(expand) {
    return delegateCall('workerFillHoles(' + (expand ? 'true' : 'false') + ')');
}

/**
 * アピアランスを分割（実体化）する / expand appearance
 * @returns {string} マーカー / marker string
 */
function delegateExpandAppearance() {
    return delegateCall('workerExpandAppearance()');
}

/**
 * 線を塗りに（アウトライン化＋合流＋合体）を実行する / stroke to fill (outline + merge + add)
 * @returns {string} マーカー / marker string
 */
function delegateStrokeToFill() {
    return delegateCall('workerStrokeToFill()');
}

/**
 * 選択パスの直線上の冗長アンカーを削除（パスを整形）する / clean up collinear anchor points
 * @returns {string} マーカー / marker string
 */
function delegateCleanupCollinear() {
    return delegateCall('workerCleanupCollinear(' + CLEANUP_MAX_PASSES + ')');
}

/**
 * マーカー文字列をローカライズした status テキストに変換する。
 * @param {string} marker delegateToMain の戻り値 / marker from delegateToMain
 * @param {object} mode 適用した SHAPE_MODES の要素 / applied shape mode
 * @returns {string} 表示用テキスト / status text
 */
function markerToStatus(marker, mode) {
    if (marker === "OK") { return labelValueText(mode.labelKey, getLabel("status.applied")); }
    if (marker === "NODOC") { return getLabel("status.noDoc"); }
    if (marker === "NOSEL") { return getLabel("status.noSel"); }
    if (marker === "NEEDTWO") { return getLabel("status.needTwo"); }
    if (marker === "NOCS") { return getLabel("status.noCompound"); }
    if (marker === "TIMEOUT") { return getLabel("status.timeout"); }
    if (marker.indexOf("PARTIAL:") === 0) { return getLabel("status.partial", { count: marker.substring(8) }); }
    /* 欄は中ほどを省くので、取り消しの案内を先頭に置く / the status line truncates in the middle, so put the undo hint first */
    if (marker.indexOf("ERRUNDO:") === 0) { return getLabel("status.undoHint") + " " + getLabel("status.error") + marker.substring(8); }
    if (marker.indexOf("ERR:") === 0) { return getLabel("status.error") + marker.substring(4); }
    return marker;
}

/* ============================================================
 * アイコン描画 / Icon drawing
 * ============================================================ */

/**
 * UI が明るいテーマかどうかを判定する。
 * @returns {boolean} 明るい UI なら true / true if the UI is light
 */
function isLightUI() {
    try {
        return app.preferences.getRealPreference("uiBrightness") > 0.5;
    } catch (brightnessError) {
        return false; /* 取得失敗時は暗い側にフォールバック / fall back to dark */
    }
}

/**
 * UI の明暗に応じたアイコン色・背景色・中間色を返す。
 * @returns {{icon: number[], bg: number[], muted: number[]}} 描画色（RGBA 0〜1）/ drawing colors (RGBA 0-1)
 */
function getIconColors() {
    if (isLightUI()) {
        return { icon: [0.33, 0.33, 0.33, 1], bg: [0.93, 0.93, 0.93, 1], muted: [0.62, 0.62, 0.62, 1] };
    }
    return { icon: [0.85, 0.85, 0.85, 1], bg: [0.27, 0.27, 0.27, 1], muted: [0.55, 0.55, 0.55, 1] };
}

/**
 * 無効（ディム）表示用に、アイコン色を背景色へ寄せて薄くする。
 * @param {{icon: number[], bg: number[], muted: number[]}} colors 通常色 / normal colors
 * @returns {{icon: number[], bg: number[], muted: number[]}} ディム色 / dimmed colors
 */
function dimIconColors(colors) {
    var towardBg = 0.6; /* 0=そのまま / 1=背景色 / blend factor toward background */
    /**
     * カラーを背景色の方向へ混ぜて、淡くした色を返す
     * @param {Array<number>} color - 元のカラー [r, g, b]
     * @param {Array<number>} background - 背景のカラー [r, g, b]
     * @returns {Array<number>} 混色した [r, g, b, a]
     */
    function blendTowardBackground(color, background) {
        return [
            color[0] + (background[0] - color[0]) * towardBg,
            color[1] + (background[1] - color[1]) * towardBg,
            color[2] + (background[2] - color[2]) * towardBg,
            1
        ];
    }
    return { icon: blendTowardBackground(colors.icon, colors.bg), bg: colors.bg, muted: blendTowardBackground(colors.muted, colors.bg) };
}

/**
 * 矩形を塗る / fill a rectangle
 * @param {object} graphics ScriptUIGraphics
 * @param {object} brush ブラシ / brush
 * @param {number} x 左 / left
 * @param {number} y 上 / top
 * @param {number} rectWidth 幅 / width
 * @param {number} rectHeight 高さ / height
 * @returns {void}
 */
function fillRect(graphics, brush, x, y, rectWidth, rectHeight) {
    graphics.newPath();
    graphics.rectPath(x, y, rectWidth, rectHeight);
    graphics.fillPath(brush);
}

/**
 * 矩形の輪郭を描く / stroke a rectangle
 * @param {object} graphics ScriptUIGraphics
 * @param {object} pen ペン / pen
 * @param {number} x 左 / left
 * @param {number} y 上 / top
 * @param {number} rectWidth 幅 / width
 * @param {number} rectHeight 高さ / height
 * @returns {void}
 */
function strokeRect(graphics, pen, x, y, rectWidth, rectHeight) {
    graphics.newPath();
    graphics.rectPath(x, y, rectWidth, rectHeight);
    graphics.strokePath(pen);
}

/**
 * パスファインダー操作のアイコンを iconbutton に描画する（形状モード・パスファインダー共通）。
 * 左上（back）と右下（front）の2つの正方形の重なりで各操作を表現する。無効時はディム表示。
 * @param {object} control 描画対象の iconbutton / the iconbutton being drawn
 * @param {string} iconType 描画種別（unite / minusFront / intersect / exclude / divide / trim / merge / crop / outline / minusBack）
 * @returns {void}
 */
function drawOperationIcon(control, iconType) {
    var graphics = control.graphics;
    var colors = getIconColors();
    if (!control.enabled) { colors = dimIconColors(colors); }
    var iconBrush = graphics.newBrush(graphics.BrushType.SOLID_COLOR, colors.icon);
    var backgroundBrush = graphics.newBrush(graphics.BrushType.SOLID_COLOR, colors.bg);
    var iconPen = graphics.newPen(graphics.PenType.SOLID_COLOR, colors.icon, 2);
    var backgroundPen = graphics.newPen(graphics.PenType.SOLID_COLOR, colors.bg, 2);
    var mutedPen = graphics.newPen(graphics.PenType.SOLID_COLOR, colors.muted, 2);

    /* 背景を塗ってネイティブ枠を隠す / paint background to hide the native frame */
    fillRect(graphics, backgroundBrush, 0, 0, control.size[0], control.size[1]);

    /* 2つの正方形の配置 / two overlapping squares */
    var side = 22;
    var backX = 7, backY = 7;
    var frontX = 17, frontY = 17;
    var overlapWidth = (backX + side) - frontX;   /* 重なりの幅 / overlap width = 12 */
    var overlapHeight = (backY + side) - frontY;  /* 重なりの高さ / overlap height = 12 */

    if (iconType === "unite") {
        /* 合体：2つを同色で塗り、継ぎ目なしの和集合シルエット */
        fillRect(graphics, iconBrush, backX, backY, side, side);
        fillRect(graphics, iconBrush, frontX, frontY, side, side);
    } else if (iconType === "merge") {
        /* 合流：和集合シルエット。back を塗り、front の左辺のすぐ外側（back の下タブ側）に細い縦の白いシームを入れてから
         * front を塗り直し、front（重なり側）が欠けないようにする */
        fillRect(graphics, iconBrush, backX, backY, side, side);
        fillRect(graphics, backgroundBrush, frontX - 2, frontY, 2, overlapHeight);
        fillRect(graphics, iconBrush, frontX, frontY, side, side);
    } else if (iconType === "minusFront") {
        /* 前面型抜き：back を塗り、front を背景色で抜いて輪郭のみ残す */
        fillRect(graphics, iconBrush, backX, backY, side, side);
        fillRect(graphics, backgroundBrush, frontX, frontY, side, side);
        strokeRect(graphics, iconPen, frontX, frontY, side, side);
    } else if (iconType === "intersect") {
        /* 交差：2つは輪郭のみ、重なり部分だけ塗りつぶす */
        strokeRect(graphics, iconPen, backX, backY, side, side);
        strokeRect(graphics, iconPen, frontX, frontY, side, side);
        fillRect(graphics, iconBrush, frontX, frontY, overlapWidth, overlapHeight);
    } else if (iconType === "exclude") {
        /* 中マド：2つを塗り、重なり部分を背景色で抜く */
        fillRect(graphics, iconBrush, backX, backY, side, side);
        fillRect(graphics, iconBrush, frontX, frontY, side, side);
        fillRect(graphics, backgroundBrush, frontX, frontY, overlapWidth, overlapHeight);
    } else if (iconType === "divide") {
        /* 分割：2つを塗り、重なり部分の輪郭を背景色の線で囲って分割の継ぎ目（小さな窓）を見せる */
        fillRect(graphics, iconBrush, backX, backY, side, side);
        fillRect(graphics, iconBrush, frontX, frontY, side, side);
        strokeRect(graphics, backgroundPen, frontX, frontY, overlapWidth, overlapHeight);
    } else if (iconType === "trim") {
        /* 刈り込み：back を front で切り取った L字にし、front との境界に細い白いシームを残して front を最前面で塗る */
        var trimSeam = 3;
        fillRect(graphics, iconBrush, backX, backY, side, side);
        fillRect(graphics, backgroundBrush, frontX - trimSeam, frontY - trimSeam, side + trimSeam, side + trimSeam);
        fillRect(graphics, iconBrush, frontX, frontY, side, side);
    } else if (iconType === "crop") {
        /* 切り抜き：back は中間色の太い枠。front はベタ塗りしてから内側の右下（重なりを除く）を背景色でくり抜き、
         * 枠と重なりブロックを継ぎ目のない1つの黒い形にする（腕と中央が細い角だけで繋がってすき間に見えるのを防ぐ） */
        var cropBorder = 3;
        var cropBackPen = graphics.newPen(graphics.PenType.SOLID_COLOR, colors.muted, cropBorder);
        strokeRect(graphics, cropBackPen, backX, backY, side, side);
        fillRect(graphics, iconBrush, frontX, frontY, side, side);
        fillRect(graphics, backgroundBrush,
            frontX + overlapWidth, frontY + cropBorder,
            side - cropBorder - overlapWidth, side - cropBorder * 2);
        fillRect(graphics, backgroundBrush,
            frontX + cropBorder, frontY + overlapHeight,
            side - cropBorder * 2, side - cropBorder - overlapHeight);
        /* back の枠と front が交わる2点を背景色で抜き、light の枠と dark の図形を分離して見せる。
         * 抜きは front の枠（cropBorder）を貫く大きさにして、ブロックと腕をつなぐ細いブリッジを残さない */
        var cropGap = cropBorder * 2;
        fillRect(graphics, backgroundBrush,
            (backX + side) - cropGap / 2, frontY - cropGap / 2, cropGap, cropGap);
        fillRect(graphics, backgroundBrush,
            frontX - cropGap / 2, (backY + side) - cropGap / 2, cropGap, cropGap);
        /* 中央の■は欠けさせない：抜きの後に重なりブロックを塗り直して常に完全な正方形にする */
        fillRect(graphics, iconBrush, frontX, frontY, overlapWidth, overlapHeight);
    } else if (iconType === "outline") {
        /* アウトライン：2つとも同色の輪郭のみ（線に変換）。2つの交差点を背景色で抜き、
         * 交差の中心に白い窓を空けて2つの枠が編み込まれて見えるようにする */
        strokeRect(graphics, iconPen, backX, backY, side, side);
        strokeRect(graphics, iconPen, frontX, frontY, side, side);
        var outlineGap = 5;
        fillRect(graphics, backgroundBrush,
            (backX + side) - outlineGap / 2, frontY - outlineGap / 2, outlineGap, outlineGap);
        fillRect(graphics, backgroundBrush,
            frontX - outlineGap / 2, (backY + side) - outlineGap / 2, outlineGap, outlineGap);
    } else if (iconType === "minusBack") {
        /* 背面型抜き：front（背面側＝右下）を塗り、back（前面側＝左上）を背景色で塗って輪郭を付け、重なりを白く抜く */
        fillRect(graphics, iconBrush, frontX, frontY, side, side);
        fillRect(graphics, backgroundBrush, backX, backY, side, side);
        strokeRect(graphics, iconPen, backX, backY, side, side);
    }
}

/* ============================================================
 * レイアウト / Layout
 * ============================================================ */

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

var ICON_PANEL_MARGINS = [8, 16, 8, 8];  /* アイコンボタンのみのパネルは余白を狭く / tighter margins for icon-only panels */
var ICON_SPACING = 8;                    /* アイコンボタンどうしの間隔 / spacing between icon buttons */

/* ============================================================
 * パレット UI / Palette UI
 * ============================================================ */

/**
 * onDraw から iconType を束縛したクロージャを返す / bind iconType for onDraw
 * @param {string} iconType 描画種別 / icon draw type
 * @returns {function} onDraw ハンドラ / onDraw handler
 */
function makeIconDrawer(iconType) {
    return function () {
        drawOperationIcon(this, iconType);
    };
}

/**
 * 操作アイコンボタン（46x46・onDraw 描画）＋直下のキャプションを container に追加する。
 * アイコンとラベルを縦グループにまとめ、キャプションは caption.<icon> のローカライズ短縮名を使う。
 * 有効/無効の切り替えでキャプションも一緒にディムできるよう、button に __caption 参照を持たせる。
 * @param {object} container 追加先のパネル/グループ / parent container
 * @param {object} operation icon / labelKey を持つ操作定義 / operation with icon & labelKey
 * @param {function} onClickHandler クリック時の処理 / click handler
 * @returns {object} 追加した iconbutton（__caption にキャプションを保持）/ the added iconbutton (holds its caption on __caption)
 */
function addOperationButton(container, operation, onClickHandler) {
    var cell = container.add("group");
    cell.orientation = "column";
    cell.alignChildren = "center";
    cell.spacing = 2;
    var button = cell.add("iconbutton", undefined, undefined, { style: "toolbutton" });
    button.preferredSize = [46, 46];
    button.helpTip = getLabel(operation.labelKey);
    button.onDraw = makeIconDrawer(operation.icon);
    button.onClick = onClickHandler;
    var caption = cell.add("statictext", undefined, getLabel("caption." + operation.icon));
    caption.justify = "center";
    button.__caption = caption;
    button.__cell = cell;
    return button;
}

/**
 * アイコンセル群の幅を最大キャプション幅に統一する（列を揃えるため）。
 * 各キャプションの描画幅を measureString で測って最大値を求め、全セル・全キャプションへ適用する。
 * @param {object[]} buttons addOperationButton が返した iconbutton 配列（__cell / __caption 保持）
 * @returns {void}
 */
function unifyIconCellWidths(buttons) {
    var maxWidth = 46;
    for (var i = 0; i < buttons.length; i++) {
        var caption = buttons[i].__caption;
        if (!caption) { continue; }
        var measuredWidth = 0;
        try {
            measuredWidth = caption.graphics.measureString(caption.text, caption.graphics.font, 1000)[0];
        } catch (measureError) {
            measuredWidth = 0;
        }
        if (measuredWidth > maxWidth) { maxWidth = measuredWidth; }
    }
    for (var j = 0; j < buttons.length; j++) {
        if (buttons[j].__cell) { buttons[j].__cell.preferredSize.width = maxWidth; }
        if (buttons[j].__caption) { buttons[j].__caption.preferredSize.width = maxWidth; }
    }
}

/**
 * モードパネル（出力モードの排他ラジオ）を構築する。
 * @param {Window} parentWindow 親ウィンドウ / parent window
 * @returns {{execute: object, compound: object, effect: object}} ラジオボタン群 / radios
 */
function buildModePanel(parentWindow) {
    var panel = parentWindow.add("panel", undefined, getLabel("panel.mode"));
    setupPanel(panel, 6);
    var radios = {
        execute:  panel.add("radiobutton", undefined, getLabel("apply.execute")),
        compound: panel.add("radiobutton", undefined, getLabel("apply.compound")),
        effect:   panel.add("radiobutton", undefined, getLabel("apply.effect"))
    };
    radios.execute.value = true;
    /* ショートカットは UI ラベルには出さず helpTip に載せる / show shortcuts in helpTip, not in the label */
    radios.execute.helpTip = getLabel("tip.shortcutExecute");
    radios.compound.helpTip = getLabel("tip.compoundApply") + " / " + getLabel("tip.shortcutCompound");
    radios.effect.helpTip = getLabel("tip.shortcutEffect");
    /* ボタン類は広げず左寄せ / keep button-like controls left-aligned */
    radios.execute.alignment = "left";
    radios.compound.alignment = "left";
    radios.effect.alignment = "left";
    return radios;
}

/**
 * 形状モードのアイコンパネル（横1行）を構築する。
 * @param {Window} parentWindow 親ウィンドウ / parent window
 * @returns {object} パネル / the panel
 */
function buildShapeModePanel(parentWindow) {
    var panel = parentWindow.add("panel", undefined, getLabel("panel.shapeMode"));
    setupPanel(panel, ICON_SPACING);
    panel.orientation = "row";
    panel.alignChildren = "center";
    panel.margins = ICON_PANEL_MARGINS;
    return panel;
}

/**
 * パスファインダーのアイコン行（3個×2行）を構築する。
 * @param {Window} parentWindow 親ウィンドウ / parent window
 * @returns {object[]} 2つの行グループ / two row groups
 */
function buildPathfinderRows(parentWindow) {
    var panel = parentWindow.add("panel", undefined, getLabel("panel.pathfinder"));
    setupPanel(panel, ICON_SPACING);
    panel.alignChildren = "center";
    panel.margins = ICON_PANEL_MARGINS;
    var rows = [panel.add("group"), panel.add("group")];
    for (var rowIndex = 0; rowIndex < rows.length; rowIndex++) {
        rows[rowIndex].orientation = "row";
        rows[rowIndex].alignChildren = "center";
        rows[rowIndex].spacing = ICON_SPACING;
    }
    return rows;
}

/**
 * オプションパネル（チェックボックス＋拡張ボタン＋パスを整形ボタン）を構築する。
 * 拡張ボタンは複合シェイプ選択時のみ機能するが、判定はクリック時に worker 側で行うため常に押せる。
 * Option（Alt）+クリックで拡張ではなく解除する（配線は showPalette 側）。
 * パスを整形ボタンは選択パスの直線上の冗長アンカーを削除する（許容誤差 0.02 固定）。
 * @param {Window} parentWindow 親ウィンドウ / parent window
 * @returns {{removePoints: object, removeUnpainted: object, expand: object, cleanup: object}} 各コントロール / controls
 */
function buildOptionPanel(parentWindow) {
    var panel = parentWindow.add("panel", undefined, getLabel("panel.option"));
    setupPanel(panel, 6);
    /* 「余分なポイントを削除」と［強制］ボタンを同じ行に横並び / removePoints checkbox + Force button on one row */
    var removePointsRow = panel.add("group");
    setupRow(removePointsRow, "left", 8);
    var controls = {
        removePoints:    removePointsRow.add("checkbox", undefined, getLabel("option.removePoints")),
        cleanup:         removePointsRow.add("button", undefined, getLabel("button.cleanup")),
        removeUnpainted: panel.add("checkbox", undefined, getLabel("option.removeUnpainted")),
        expand:          panel.add("button", undefined, getLabel("button.expand"))
    };
    controls.removePoints.value = true;
    controls.removeUnpainted.value = false;
    controls.removeUnpainted.helpTip = getLabel("tip.removeUnpainted");
    controls.expand.helpTip = getLabel("tip.expand") + " / " + getLabel("tip.optionRelease");
    controls.cleanup.helpTip = getLabel("tip.cleanup");
    controls.removeUnpainted.alignment = "left";
    controls.expand.alignment = "center";
    return controls;
}

/**
 * 常駐パレットを表示する。二重起動を回避（既に開いていれば前面化して終了）。
 * @returns {void}
 */
function showPalette() {
    /* 二重起動回避：既存パレットが生きていれば作り直さず前面化して終了 / avoid double launch: reuse existing */
    if ($.global.__pfPaletteWindow) {
        try {
            $.global.__pfPaletteWindow.show();
            try { $.global.__pfPaletteWindow.active = true; } catch (activeError) { }
            return;
        } catch (reuseError) {
            /* 参照が無効なら作り直す / stale reference → recreate */
            $.global.__pfPaletteWindow = null;
        }
    }

    /* 再入防止（BridgeTalk 同期送信中の多重発火を防ぐ）/ re-entrancy guard for this palette session */
    var isBusy = false;

    var paletteWindow = new Window("palette", getLabel("dialog.title"), undefined, { resizeable: false });
    setupWindow(paletteWindow);
    /* タブを入れるので外周余白は小さめにし、各タブ側で内側余白を持たせる / smaller window margin; tabs hold the inner padding */
    paletteWindow.margins = 8;

    /* タブ（基本／Special）/ Tabs (Basic / Special) */
    var tabbedPanel = paletteWindow.add("tabbedpanel");
    tabbedPanel.alignChildren = "fill";
    tabbedPanel.alignment = "fill";

    var basicTab = tabbedPanel.add("tab", undefined, getLabel("tab.basic"));
    setupTab(basicTab, WINDOW_SPACING);

    var specialTab = tabbedPanel.add("tab", undefined, getLabel("tab.special"));
    setupTab(specialTab, WINDOW_SPACING);

    tabbedPanel.selection = 0;

    /* 実行結果の表示欄。タブの外に置いて両タブで共有する
     * status line, placed outside the tabs so both share it */
    var statusText = paletteWindow.add("statictext", undefined, getLabel("status.ready"), { truncate: "middle" });
    statusText.alignment = "fill";
    statusText.helpTip = getLabel("tip.esc");

    /* モードパネル（出力モードの排他ラジオ・最上段）/ Mode panel (output-mode radios, top)
     * A: 実行（実際にパスへ）/ B: 複合シェイプ（上段のみ）/ C: 効果として適用（ライブ）
     */
    var modeRadios = buildModePanel(basicTab);
    var modeExecuteRadio = modeRadios.execute;
    var modeCompoundRadio = modeRadios.compound;
    var modeEffectRadio = modeRadios.effect;

    /* 形状モードパネル（アイコンボタンは後段で追加）/ Shape mode panel (buttons added below) */
    var shapeModePanel = buildShapeModePanel(basicTab);

    /* パスファインダーパネル（3個×2行, ボタンは後段で追加）/ Pathfinder panel (3 per row × 2, buttons added below) */
    var pathfinderRows = buildPathfinderRows(basicTab);

    /* オプションパネル（チェックボックス＋拡張ボタン）/ Options panel (checkboxes + expand button) */
    var optionControls = buildOptionPanel(basicTab);
    var removePointsCheckbox = optionControls.removePoints;
    var removeUnpaintedCheckbox = optionControls.removeUnpainted;
    var expandButton = optionControls.expand;
    var cleanupButton = optionControls.cleanup;

    /* その他タブ：マド埋め／変換／アピアランス／ツール、パネルを表示の4パネル / "Special" tab: four grouped panels */
    var fillHolesPanel = specialTab.add("panel", undefined, getLabel("panel.fillHoles"));
    setupPanel(fillHolesPanel, 6);
    var fillHolesRow = fillHolesPanel.add("group");
    fillHolesRow.orientation = "column";
    fillHolesRow.alignment = "left";
    fillHolesRow.alignChildren = "fill";
    var fillHolesExpandButton = fillHolesRow.add("button", undefined, getLabel("button.fillHolesExpand"));
    fillHolesExpandButton.helpTip = getLabel("tip.fillHolesExpand");
    var fillHolesEffectButton = fillHolesRow.add("button", undefined, getLabel("button.fillHolesEffect"));
    fillHolesEffectButton.helpTip = getLabel("tip.fillHolesEffect");

    var convertPanel = specialTab.add("panel", undefined, getLabel("panel.convert"));
    setupPanel(convertPanel, 6);
    var strokeToFillButton = convertPanel.add("button", undefined, getLabel("button.strokeToFill"));
    strokeToFillButton.helpTip = getLabel("tip.strokeToFill");
    strokeToFillButton.alignment = "left";

    var appearancePanel = specialTab.add("panel", undefined, getLabel("panel.appearance"));
    setupPanel(appearancePanel, 6);
    var appearanceRow = appearancePanel.add("group");
    appearanceRow.orientation = "column";
    appearanceRow.alignment = "left";
    appearanceRow.alignChildren = "fill";
    var expandAppearanceButton = appearanceRow.add("button", undefined, getLabel("button.expandAppearance"));
    expandAppearanceButton.helpTip = getLabel("tip.expandAppearance");
    var clearEffectsOnlyButton = appearanceRow.add("button", undefined, getLabel("button.clearEffectsOnly"));
    clearEffectsOnlyButton.helpTip = getLabel("tip.clearEffectsOnly");
    var clearAppearanceButton = appearanceRow.add("button", undefined, getLabel("button.clearAppearance"));
    clearAppearanceButton.helpTip = getLabel("tip.clearAppearance");

    var showPanelPanel = specialTab.add("panel", undefined, getLabel("panel.showPanel"));
    setupPanel(showPanelPanel, 6);
    var appearanceButton = showPanelPanel.add("button", undefined, getLabel("button.appearance"));
    appearanceButton.helpTip = getLabel("tip.appearance");
    appearanceButton.alignment = "left";
    var pathfinderPanelButton = showPanelPanel.add("button", undefined, getLabel("button.pathfinderPanel"));
    pathfinderPanelButton.helpTip = getLabel("tip.pathfinderPanel");
    pathfinderPanelButton.alignment = "left";
    var shapeBuilderButton = showPanelPanel.add("button", undefined, getLabel("button.shapeBuilder"));
    shapeBuilderButton.helpTip = getLabel("tip.shapeBuilder");
    shapeBuilderButton.alignment = "left";
    var selectToolButton = showPanelPanel.add("button", undefined, getLabel("button.selectTool"));
    selectToolButton.helpTip = getLabel("tip.selectTool");
    selectToolButton.alignment = "left";

    /**
     * ステータス欄の文言を差し替える
     * @param {string} message - 表示する文言
     * @returns {void}
     */
    function setStatus(message) {
        statusText.text = message;
    }

    /* isBusy ガード付きで委譲を実行する / guarded delegate */
    /**
     * 処理中の多重実行を防ぎながら渡した処理を実行し、戻り値をステータス欄へ出す
     * @param {Function} produceStatus - 実行する処理（ステータス文言を返す）
     * @returns {void}
     */
    function runExclusive(produceStatus) {
        if (isBusy) { return; }
        /* タイムアウトしてもメインエンジン側の処理は走り続ける。完了前に次を投げると
         * 選択を奪い合って結果が壊れるため、ユーザーの確認が取れるまでブロックする
         * the main engine keeps working past a timeout; block until the user confirms */
        if ($.global[PENDING_TIMEOUT_GLOBAL_KEY]) {
            if (!confirm(getLabel("status.timeoutPending"))) {
                setStatus(getLabel("status.timeoutPending"));
                return;
            }
            $.global[PENDING_TIMEOUT_GLOBAL_KEY] = false;
        }
        isBusy = true;
        var status = "";
        try {
            status = produceStatus();
        } catch (delegateError) {
            status = getLabel("status.error") + delegateError;
        } finally {
            isBusy = false;
        }
        if (status) { setStatus(status); }
        updateExpandEnabled();
    }

    /* 形状モード（上段4つ）クリックで即適用する / apply a Shape Mode on click
     * B 複合シェイプ → ダイナミックアクション（複合シェイプのまま）
     * A 実行 / C 効果 → XML ライブ効果（value は Adobe Pathfinder の Command 番号と一致）。A は拡張＋グループ解除、C はライブのまま
     * ※ ダイナミックアクションの複合シェイプは expandStyle で綺麗に焼き込めないため A も XML を使う
     */
    /**
     * 形状モードのボタン用に、クリックハンドラーを生成する
     *
     * Option＋クリックのときは複合シェイプとして適用する。
     * @param {Object} mode - 形状モードの定義
     * @returns {Function} onClick に割り当てるハンドラー
     */
    function makeApplyHandler(mode) {
        return function () {
            /* onClick は event を持たないため、直前の mousedown で記録した Option 状態を読む
             * onClick carries no event; read the Option state recorded by the preceding mousedown */
            var withOption = (this.__altPressed === true);
            this.__altPressed = false;
            runExclusive(function () {
                if (modeCompoundRadio.value || withOption) {
                    /* B: ai_compound_shape の enumerated 値を渡す / pass the compound-shape enumerated value */
                    return markerToStatus(delegateApply(mode.compoundValue, mode.name), mode);
                }
                var destructive = !modeEffectRadio.value;
                /* A/C: Pathfinder XML の Command 番号を渡す / pass the Pathfinder XML Command index */
                var marker = delegatePathfinder(mode.pathfinderCommand, false, removePointsCheckbox.value, destructive);
                return markerToStatus(marker, mode);
            });
        };
    }

    /* mousedown で Option（alt）状態をボタンに記録する（onClick は event を持たない）
     * record the Option (alt) state on mousedown; onClick has no event to read it from */
    /**
     * mousedown時のOptionキー状態をボタンへ記録するハンドラーを生成する
     *
     * onClick は event を持たないため、直前の mousedown で状態を控えておく。
     * @param {Button} button - 状態を記録する対象のボタン
     * @returns {Function} mousedown に割り当てるハンドラー
     */
    function makeAltRecorder(button) {
        return function (mouseEvent) {
            button.__altPressed = (mouseEvent.altKey === true);
        };
    }

    for (var i = 0; i < SHAPE_MODES.length; i++) {
        var mode = SHAPE_MODES[i];
        var shapeModeButton = addOperationButton(shapeModePanel, mode, makeApplyHandler(mode));
        /* Option+クリックのヒントと mousedown での alt 記録を上乗せ / add Option-click hint & alt recorder */
        shapeModeButton.helpTip = getLabel(mode.labelKey) + " / " + getLabel("tip.optionCompound");
        shapeModeButton.addEventListener("mousedown", makeAltRecorder(shapeModeButton));
    }

    /* クリックで該当パスファインダーを即適用する / apply the Pathfinder immediately on click
     * C 効果 → ライブ効果のまま / A 実行 → 拡張＋グループ解除で実際にパスへ
     * Option+クリック → 出力モードに関係なく効果として適用（＝モード C と同じ）
     * ※ B（複合シェイプ）選択時は下段が無効化されクリックできない。removeUnpainted は分割・アウトラインのみ有効
     */
    /**
     * パスファインダーのボタン用に、クリックハンドラーを生成する
     * @param {Object} pathfinder - パスファインダー操作の定義
     * @returns {Function} onClick に割り当てるハンドラー
     */
    function makePathfinderHandler(pathfinder) {
        return function () {
            /* onClick は event を持たないため、直前の mousedown で記録した Option 状態を読む
             * onClick carries no event; read the Option state recorded by the preceding mousedown */
            var withOption = (this.__altPressed === true);
            this.__altPressed = false;
            runExclusive(function () {
                var destructive = !modeEffectRadio.value && !withOption;
                /* 「効果として適用」（ライブ効果＝アピアランスに残る）ときは removeUnpainted を強制OFF
                 * ExtractUnpainted はライブ効果だと分割・アウトラインの見た目を壊すため、実行モードのみ有効
                 * force removeUnpainted OFF in effect mode; only apply it in the destructive (Apply) mode */
                var shouldRemoveUnpainted = pathfinder.unpainted && removeUnpaintedCheckbox.value && destructive;
                var marker = delegatePathfinder(pathfinder.command, shouldRemoveUnpainted, removePointsCheckbox.value, destructive);
                return markerToStatus(marker, pathfinder);
            });
        };
    }

    var pathfinderButtons = [];
    for (var pathfinderIndex = 0; pathfinderIndex < PATHFINDER_MODES.length; pathfinderIndex++) {
        var pathfinder = PATHFINDER_MODES[pathfinderIndex];
        var pathfinderRow = pathfinderRows[Math.floor(pathfinderIndex / 3)]; /* 3個ごとに改行 / 3 per row */
        var pathfinderButton = addOperationButton(pathfinderRow, pathfinder, makePathfinderHandler(pathfinder));
        /* Option+クリックのヒントと mousedown での alt 記録を上乗せ / add Option-click hint & alt recorder */
        pathfinderButton.helpTip = getLabel(pathfinder.labelKey) + " / " + getLabel("tip.optionEffect");
        pathfinderButton.addEventListener("mousedown", makeAltRecorder(pathfinderButton));
        pathfinderButtons.push(pathfinderButton);
    }
    /* 6アイコン（2行×3）をひとつのセットとしてセル幅を統一し、上下の列を揃える
     * unify the 6 pathfinder cells (2 rows × 3) as one set so columns line up */
    unifyIconCellWidths(pathfinderButtons);

    /* B（複合シェイプ）は形状モード専用 → 選択時は下段パスファインダーを無効化 / disable Pathfinders under mode B */
    /**
     * 出力モードに応じて、パスファインダーのボタンの有効／無効を更新する
     * @returns {void}
     */
    function updatePathfinderEnabled() {
        var enabled = !modeCompoundRadio.value;
        for (var buttonIndex = 0; buttonIndex < pathfinderButtons.length; buttonIndex++) {
            pathfinderButtons[buttonIndex].enabled = enabled;
            if (pathfinderButtons[buttonIndex].__caption) {
                pathfinderButtons[buttonIndex].__caption.enabled = enabled;
            }
        }
    }
    modeExecuteRadio.onClick = updatePathfinderEnabled;
    modeCompoundRadio.onClick = updatePathfinderEnabled;
    modeEffectRadio.onClick = updatePathfinderEnabled;
    updatePathfinderEnabled();

    /* 選択に複合シェイプが無ければ拡張ボタンをディムする。
     * パレットは選択変更の通知を受け取れないため、パレットがアクティブになった時と
     * 各操作の直後に問い合わせ直す。押せてしまった場合も worker 側で "NOCS" を返す。
     * dim the Expand button unless the selection holds a compound shape; the palette gets no
     * selection-change event, so re-probe on activation and after each operation */
    /**
     * 選択内容に応じて［複合シェイプを拡張］ボタンの有効／無効を更新する
     * @returns {void}
     */
    function updateExpandEnabled() {
        if (isBusy || $.global[PENDING_TIMEOUT_GLOBAL_KEY]) { return; }
        var probeResult = delegateProbe(HAS_COMPOUND_SHAPE_PROBE);
        expandButton.enabled = (probeResult !== "NO");
    }
    paletteWindow.onActivate = function () { updateExpandEnabled(); };
    updateExpandEnabled();

    /* 拡張ボタンのクリックで選択中の複合シェイプを拡張する（判定はクリック時に worker 側でも実施）
     * Option（Alt）+クリックのときは拡張ではなく解除する（直前の mousedown で記録した Option 状態を読む）
     * expand the compound shape on click; Option-click releases it instead (read the Option state
     * recorded by the preceding mousedown). Validate the selection at click time in the worker. */
    expandButton.addEventListener("mousedown", makeAltRecorder(expandButton));
    expandButton.onClick = function () {
        var withOption = (this.__altPressed === true);
        this.__altPressed = false;
        runExclusive(function () {
            if (withOption) {
                return markerToStatus(delegateReleaseCompoundShape(), { labelKey: "button.release" });
            }
            return markerToStatus(delegateExpandCompoundShape(), { labelKey: "button.expand" });
        });
    };

    /* Option（Alt）押下中は拡張ボタンのラベルを「複合シェイプを解除」に切り替える（見た目だけ。実処理は onClick 側で判定）
     * ボタン上での mousemove（Option 状態を含む）と、ウィンドウの keydown/keyup で更新する
     * ※ macOS の ScriptUI では修飾キー単独の keydown が発火しないことがあるため、ボタンにマウスを重ねる mousemove を主トリガにする
     * swap the label to Release while Option is held (cosmetic; the action is decided in onClick) */
    /**
     * Optionキーの状態に応じて、拡張ボタンのラベルを切り替える
     * @param {boolean} withOption - Optionキーが押されているか
     * @returns {void}
     */
    function updateExpandButtonLabel(withOption) {
        expandButton.text = withOption
            ? getLabel("button.expandRelease")
            : getLabel("button.expand");
    }
    expandButton.addEventListener("mousemove", function (mouseEvent) {
        updateExpandButtonLabel(mouseEvent.altKey === true);
    });
    expandButton.addEventListener("mouseout", function () {
        updateExpandButtonLabel(false);
    });
    paletteWindow.addEventListener("keydown", function (kbEvent) {
        if (kbEvent.altKey === true) { updateExpandButtonLabel(true); }
    });
    paletteWindow.addEventListener("keyup", function (kbEvent) {
        updateExpandButtonLabel(kbEvent.altKey === true);
    });

    /* パスを整形ボタンのクリックで直線上の冗長アンカーを削除する（許容誤差 0.02）
     * clean up collinear anchor points on click (tolerance 0.02) */
    cleanupButton.onClick = function () {
        runExclusive(function () {
            return markerToStatus(delegateCleanupCollinear(), { labelKey: "button.cleanup" });
        });
    };

    /* マド埋め（拡張）：複合パス解除＋合体して実パスに拡張 / fill holes and expand to paths */
    fillHolesExpandButton.onClick = function () {
        runExclusive(function () {
            return markerToStatus(delegateFillHoles(true), { labelKey: "button.fillHolesExpand" });
        });
    };

    /* マド埋め（効果）：複合パス解除＋合体をライブ効果のまま残す / fill holes, keep as live effect */
    fillHolesEffectButton.onClick = function () {
        runExclusive(function () {
            return markerToStatus(delegateFillHoles(false), { labelKey: "button.fillHolesEffect" });
        });
    };

    /* 線を塗りに：アウトライン化＋合流＋合体をライブ効果で実行する / stroke to fill on click */
    strokeToFillButton.onClick = function () {
        runExclusive(function () {
            return markerToStatus(delegateStrokeToFill(), { labelKey: "button.strokeToFill" });
        });
    };

    /* アピアランスを分割ボタンのクリックでアピアランスを実体化する / expand appearance on click */
    expandAppearanceButton.onClick = function () {
        runExclusive(function () {
            return markerToStatus(delegateExpandAppearance(), { labelKey: "button.expandAppearance" });
        });
    };

    /* 効果のみを消去：アピアランスを消去し、元の塗り・線（テキストは文字塗り）だけを戻す / clear effects only, keep fill/stroke */
    clearEffectsOnlyButton.onClick = function () {
        runExclusive(function () {
            return markerToStatus(delegateClearEffectsOnly(), { labelKey: "button.clearEffectsOnly" });
        });
    };

    /* （完全に）消去：消去して塗り・線などの基本属性を復元する / clear appearance and restore attributes */
    clearAppearanceButton.onClick = function () {
        runExclusive(function () {
            return markerToStatus(delegateClearAppearance(), { labelKey: "button.clearAppearance" });
        });
    };

    /* アピアランスボタンのクリックでアピアランスパネルを表示する / show the Appearance panel on click */
    appearanceButton.onClick = function () {
        runExclusive(function () {
            return markerToStatus(delegateShowAppearancePanel(), { labelKey: "button.appearance" });
        });
    };

    /* パスファインダーボタンのクリックでパスファインダーパネルを表示する / show the Pathfinder panel on click */
    pathfinderPanelButton.onClick = function () {
        runExclusive(function () {
            return markerToStatus(delegateShowPathfinderPanel(), { labelKey: "button.pathfinderPanel" });
        });
    };

    /* シェイプ形成ツールボタンのクリックでツールを切り替える / switch to the Shape Builder tool on click */
    shapeBuilderButton.onClick = function () {
        runExclusive(function () {
            return markerToStatus(delegateSelectShapeBuilderTool(), { labelKey: "button.shapeBuilder" });
        });
    };

    /* 選択ツールボタンのクリックでツールを切り替える / switch to the Selection tool on click */
    selectToolButton.onClick = function () {
        runExclusive(function () {
            return markerToStatus(delegateSelectSelectionTool(), { labelKey: "button.selectTool" });
        });
    };

    /* 出力モードを選択し、パスファインダーの有効状態を更新する / select an output mode and refresh Pathfinder state */
    /**
     * 出力モードのラジオボタンを排他的に切り替える
     * @param {RadioButton} targetRadio - 選択状態にするラジオボタン
     * @returns {void}
     */
    function selectOutputMode(targetRadio) {
        modeExecuteRadio.value = (targetRadio === modeExecuteRadio);
        modeCompoundRadio.value = (targetRadio === modeCompoundRadio);
        modeEffectRadio.value = (targetRadio === modeEffectRadio);
        updatePathfinderEnabled();
    }

    /* キーボードショートカット / Keyboard shortcuts
     * Esc: 閉じる / P: パスに変換 / C: 複合シェイプにする / F: 効果として適用
     */
    addKeyShortcuts(paletteWindow, {
        "Escape": { target: function () { paletteWindow.close(); }, inFields: true },
        "P": function () { selectOutputMode(modeExecuteRadio); },
        "C": function () { selectOutputMode(modeCompoundRadio); },
        "F": function () { selectOutputMode(modeEffectRadio); }
    });

    /* 閉じたら常駐参照をクリア / clear the persistent reference on close */
    paletteWindow.onClose = function () {
        $.global.__pfPaletteWindow = null;
        return true;
    };

    /* 常駐エンジンに参照を保持して GC を回避 / keep the reference alive to avoid GC */
    $.global.__pfPaletteWindow = paletteWindow;

    /* レイアウトを確定させてから全プッシュボタンの高さのみ -2 で詰める（アイコンボタンは対象外）
     * finalize layout, then trim only the height of every push button by 2px (icon buttons excluded) */
    /* フッターは layout の前に足す（後だと場所が無く表示されない） / Add the footer before layout, or it has no room and does not show */
    addVersionFooter(paletteWindow);
    paletteWindow.layout.layout(true);
    /* 長い文言でパレットが広がらないよう、確定した幅で頭打ちにする（以降は truncate で省略）
     * cap the status width at its laid-out size so long messages cannot widen the palette */
    statusText.maximumSize.width = statusText.size.width;
    var trimTargetButtons = [
        expandButton, cleanupButton,
        fillHolesExpandButton, fillHolesEffectButton,
        strokeToFillButton,
        expandAppearanceButton, clearEffectsOnlyButton, clearAppearanceButton,
        appearanceButton, pathfinderPanelButton, shapeBuilderButton, selectToolButton
    ];
    for (var trimIndex = 0; trimIndex < trimTargetButtons.length; trimIndex++) {
        trimButtonHeight(trimTargetButtons[trimIndex], 2);
    }

    paletteWindow.show();
}

showPalette();

})();
