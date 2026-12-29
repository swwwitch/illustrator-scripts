#target illustrator
#targetengine "AIBatchVersionSaveEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.AIBatchVersionSave
Meta-Default-language=ja
Name=フォルダー内のAI／SVGをバージョン指定で一括保存
Name[en]=Batch-save AI/SVG files in a folder at a chosen version
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.5.14
Tags=file,ファイル
X-com.swwwitch-Script-Name=AIBatchVersionSave
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AIBatchVersionSave.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AIBatchVersionSave.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/files/AIBatchVersionSave.jsx
Description-BEGIN
[ja]
フォルダー内の Illustrator ファイル（.ai / .svg）を、指定したバージョン形式でまとめて保存します。
上書きモードとカスタム保存先を切り替えられ、対象の拡張子やパス表示の形式も指定できます。
[en]
Batch-saves the Illustrator files (.ai / .svg) in a folder in a chosen file-format version.
You can switch between overwrite mode and a custom destination, and choose the target extensions and how paths are displayed.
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
    "Version": "1.5.14",
    "Name": "フォルダー内のAI／SVGをバージョン指定で一括保存",
    "X-com.swwwitch-Script-Name": "AIBatchVersionSave",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AIBatchVersionSave.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AIBatchVersionSave.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/files/AIBatchVersionSave.jsx"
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

    /* 保存オプション（保存バージョンと PDF 互換はダイアログの設定を使う）
       Save options (the version and PDF compatibility come from the dialog) */
    var SAVE_OPTS = {
        /* ファイル形式 / File format */
        compressed: true,                /* 圧縮を使用 / Use compression */

        /* 埋め込みリソース / Embedded resources */
        embedLinkedFiles: false,         /* 配置画像を埋め込む【7 or later】/ Embed linked images */
        embedICCProfile: false,          /* ICC プロファイルを埋め込む【10 or later】/ Embed ICC profile */
        fontSubsetThreshold: 100,        /* フォントサブセット閾値（％）/ Font subset threshold (%) */

        /* 出力処理 / Output rendering */
        /* PRESERVEPDFOVERPRINT（保持）/ DISCARDPDFOVERPRINT（破棄） */
        overprint: PDFOverprint.PRESERVEPDFOVERPRINT,
        /* PRESERVEAPPEARANCE（アピアランス保持）/ PRESERVEPATHS（パス保持） */
        flattenOutput: OutputFlattening.PRESERVEAPPEARANCE
    };

    /* Dropbox のローカルマウントパス接頭辞（環境に合わせて書き換える）/ Local Dropbox mount prefix — adjust to your env */
    var DROPBOX_PREFIX = "/Users/takano/sw Dropbox/takano masahiro/";

    /* ファイル名の区切り文字の候補と初期値 / Separator choices and the default one */
    var SEPARATOR_OPTIONS = ["-", "_"];
    var SEPARATOR_DEFAULT_INDEX = 1;

    // =========================================
    // 環境設定キー / Preference key
    // =========================================

    /* ［更新済み］をファイル名に付ける環境設定 / Preference that appends [Converted] to file names */
    var CONVERTED_PREF_KEY = "fileFormatGetFile/ConvertedInFilename";

    // =========================================
    // レイアウト / Layout
    // =========================================

    /* フォルダー指定のボタン幅とパス表示の幅 / Folder button width and path label width */
    var FOLDER_BUTTON_WIDTH = 90;
    var FOLDER_LABEL_WIDTH = 320;

    /* ファイル名に付ける文字列の入力欄（文字数） / Width of the suffix fields in characters */
    var SUFFIX_FIELD_CHARACTERS = 12;

    /* 進捗ウィンドウの幅 / Progress window width */
    var PROGRESS_WIDTH = 420;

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
            title: { ja: "バージョン指定で一括保存", en: "Batch Save As Version" }
        },
        prompt: {
            selectSourceFolder: {
                ja: "対象ファイル（.ai / .svg）の入っているフォルダを選択してください",
                en: "Select the folder containing target files (.ai / .svg)"
            },
            selectDestFolder: { ja: "保存するフォルダを選択してください", en: "Select the destination folder" }
        },
        panel: {
            folders: { ja: "フォルダー指定", en: "Folders" },
            targets: { ja: "対象", en: "Targets" },
            saveOptions: { ja: "保存設定", en: "Save Settings" },
            filename: { ja: "ファイル名の調整", en: "Filename Adjustments" }
        },
        radio: {
            overwrite: { ja: "上書きモード", en: "Overwrite mode" },
            customMode: { ja: "カスタム", en: "Custom" }
        },
        checkbox: {
            sameAsSource: { ja: "保存先を対象と同じにする", en: "Use same folder as source" },
            fullPath: { ja: "フルパス", en: "Full path" },
            dropbox: { ja: "Dropboxパスを短縮", en: "Shorten Dropbox path" },
            appendConverted: { ja: "Illustratorの［更新済み］付与を使用", en: "Use Illustrator's [Converted] suffix" },
            pdfCompatible: { ja: "PDF互換ファイルを作成", en: "Create PDF Compatible File" },
            filenameSuffix: { ja: "保存バージョンを付加", en: "Append save version" },
            customSuffix: { ja: "任意の文字列を付加", en: "Append custom text" }
        },
        fieldLabel: {
            saveVersion: { ja: "保存バージョン", en: "Save version" },
            separator: { ja: "区切り文字", en: "Separator" }
        },
        button: {
            setSource: { ja: "対象...", en: "Source..." },
            setDestination: { ja: "保存先...", en: "Destination..." },
            cancel: { ja: "キャンセル", en: "Cancel" }
        },
        status: {
            sourceNotSet: { ja: "未指定", en: "Not set" },
            destinationNotSet: { ja: "未指定", en: "Not set" },
            destinationSameAsSource: { ja: "〈対象と同じ〉", en: "〈Same as source〉" },
            processing: { ja: "処理中", en: "Processing" }
        },
        tooltip: {
            sourceFolder: {
                ja: "処理対象のファイル（.ai / .svg）が入っているフォルダーを指定します。未指定の場合はOK後に選択します。",
                en: "Selects the folder containing target files (.ai / .svg). If not set, you will be asked after clicking OK."
            },
            destinationFolder: {
                ja: "別名保存先のフォルダーを指定します。未指定の場合は対象フォルダー選択後に確認します。",
                en: "Selects the destination folder for saved copies. If not set, you will be asked after choosing the source folder."
            },
            sameAsSource: {
                ja: "保存先フォルダーを指定せず、対象と同じフォルダーへ保存します。ファイル名にサフィックスや任意文字列を付けて別名保存できます。",
                en: "Save into the source folder without picking a separate destination. Add a suffix or custom text to keep filenames distinct."
            },
            fullPath: {
                ja: "ONにすると ~ 短縮を無効にしてフルパス表示。Dropboxパス短縮がONの場合は無効。",
                en: "When ON, disables ~ abbreviation and shows the full path. Ignored when Dropbox shortening is ON."
            },
            dropbox: { ja: "Dropbox ローカルマウントの接頭辞を取り除いて表示します。", en: "Strips the local Dropbox mount prefix from the displayed path." },
            targetAi: { ja: ".ai ファイルを処理対象に含めます。", en: "Include .ai files in the batch." },
            targetSvg: {
                ja: ".svg ファイルを処理対象に含めます。開いた後、選択した Illustrator バージョンの .ai として保存します。",
                en: "Include .svg files in the batch. Opened and saved as .ai using the selected Illustrator version."
            },
            saveVersion: { ja: "実行中のIllustratorで保存できるバージョンのみ表示します。", en: "Lists only versions supported by the running Illustrator." },
            appendConverted: {
                ja: "Illustrator標準の［更新済み］付与設定を一時的に切り替えます。処理後は元の設定に戻します。",
                en: "Temporarily changes Illustrator's built-in [Converted] filename setting, then restores it after processing."
            },
            pdfCompatible: {
                ja: "PDF互換ファイルを作成します。互換性は上がりますが、ファイルサイズが大きくなる場合があります。",
                en: "Creates a PDF-compatible file. This improves compatibility but may increase file size."
            },
            overwrite: {
                ja: "対象フォルダー内のファイルを、同じファイル名で .ai として保存します（.ai 入力は上書き、.svg 入力は同名の .ai を生成）。保存先フォルダーやファイル名への付加設定は無効になります。",
                en: "Saves files in the source folder as .ai using the same base name (overwrites .ai inputs; .svg inputs generate a same-named .ai). Destination folder and filename append options are disabled."
            },
            customMode: {
                ja: "保存先フォルダーとファイル名の調整を指定して .ai として保存します。",
                en: "Saves as .ai using the destination folder and filename settings below."
            },
            filenameSuffix: {
                ja: "選択した保存バージョンに対応する文字列をファイル名の末尾に付加します。",
                en: "Appends text matching the selected save version to the end of the filename."
            },
            customSuffix: { ja: "任意の文字列を、保存バージョンの文字列の後ろに追加します。", en: "Adds custom text after the save-version suffix." },
            separator: {
                ja: "元のファイル名内のスペース、および付加文字列との区切りに使う文字です。",
                en: "Used to replace spaces in the original filename and to separate appended text."
            }
        },
        alert: {
            processingComplete: { ja: "処理が完了しました。スクリプトを終了します。", en: "Processing complete. Exiting script." },
            noFilesFound: { ja: "対象のファイルが見つかりませんでした。", en: "No matching files were found." },
            noTargetSelected: { ja: "処理対象が選択されていません。", en: "No target file types are selected." },
            noVersionsAvailable: {
                ja: "このIllustratorでは選択可能な保存バージョンがありません。",
                en: "No save-version targets are available in this Illustrator."
            },
            confirmSameFolder: {
                ja: "対象フォルダーと保存先フォルダーが同じで、ファイル名への追加もありません。\n同名で上書きされます（明示的に上書きしたい場合は「上書きモード」をご利用ください）。続行しますか？",
                en: "Source and destination folders are the same, and no filename suffix is set.\nFiles will be overwritten with the same name (use the “Overwrite” mode for explicit overwriting). Continue?"
            },
            confirmOverwriteSvg: {
                ja: "上書きモードで .svg を対象にしています。\n.svg ファイル自体は上書きされませんが、同じフォルダー内に同名の .ai がある場合は上書きされます。続行しますか？",
                en: "Overwrite mode includes .svg files.\nThe .svg files themselves will not be overwritten, but same-named .ai files in the source folder will be overwritten. Continue?"
            }
        }
    };

    /**
     * 複数のコントロールに同じ tooltip を設定する
     * @param {Object[]} controls - 設定するコントロール
     * @param {string} tooltipPath - tooltip の LABELS パス
     * @returns {void}
     */
    function setHelpTips(controls, tooltipPath) {
        for (var i = 0; i < controls.length; i++) {
            controls[i].helpTip = getLabel(tooltipPath);
        }
    }

    // =========================================
    // ファイルとパス / Files and paths
    // =========================================

    /**
     * Illustrator ファイル（.ai）か
     * @param {File|Folder} fileEntry - 調べるファイル
     * @returns {boolean} .ai ファイルなら true
     */
    function isIllustratorFile(fileEntry) {
        return (fileEntry instanceof File) && (/\.ai$/i).test(fileEntry.name);
    }

    /**
     * SVG ファイルか
     * @param {File|Folder} fileEntry - 調べるファイル
     * @returns {boolean} .svg ファイルなら true
     */
    function isSvgFile(fileEntry) {
        return (fileEntry instanceof File) && (/\.svg$/i).test(fileEntry.name);
    }

    /**
     * 選んだ種類（.ai / .svg）のファイルだけを通すフィルターを作る
     * @param {boolean} includeAi - .ai を含めるか
     * @param {boolean} includeSvg - .svg を含めるか
     * @returns {Function} Folder.getFiles() に渡すフィルター
     */
    function buildTargetFileFilter(includeAi, includeSvg) {
        return function (fileEntry) {
            if (includeAi && isIllustratorFile(fileEntry)) return true;
            if (includeSvg && isSvgFile(fileEntry)) return true;
            return false;
        };
    }

    /**
     * ファイル一覧に指定の種類が含まれるか
     * @param {File[]} fileList - ファイル一覧
     * @param {Function} matchesType - isIllustratorFile / isSvgFile
     * @returns {boolean} 1つでもあれば true
     */
    function containsFileType(fileList, matchesType) {
        for (var i = 0; i < fileList.length; i++) {
            if (matchesType(fileList[i])) return true;
        }
        return false;
    }

    /**
     * フォルダー内の .ai / .svg ファイル数を数える
     * @param {Folder} folder - 調べるフォルダー
     * @returns {{ai: number, svg: number}} 種類ごとのファイル数
     */
    function countTargetFiles(folder) {
        var fileCounts = { ai: 0, svg: 0 };
        /* フォルダーの読み取りに失敗したら 0 件 / count nothing when the folder cannot be read */
        try {
            var folderFiles = folder.getFiles(function (fileEntry) { return fileEntry instanceof File; });
            if (!folderFiles) return fileCounts;
            for (var i = 0; i < folderFiles.length; i++) {
                var fileName = folderFiles[i].name;
                if ((/\.ai$/i).test(fileName)) fileCounts.ai++;
                else if ((/\.svg$/i).test(fileName)) fileCounts.svg++;
            }
        } catch (countError) { }
        return fileCounts;
    }

    /**
     * URI エンコードされたファイル名をデコードする
     * @param {string} rawName - File.name の値
     * @returns {string} デコードした名前（失敗時は元の文字列）
     */
    function decodeFileName(rawName) {
        /* 不正なエスケープは URIError / malformed escapes throw URIError */
        try {
            return decodeURI(rawName);
        } catch (decodeError) {
            return rawName;
        }
    }

    /**
     * 区切り文字をはさんでファイル名の部品をつなぐ（空の部品は足さない）
     * @param {string} currentName - ここまでの名前
     * @param {string} namePart - 足す部品
     * @param {string} separator - 区切り文字
     * @returns {string} つないだ名前
     */
    function appendNamePart(currentName, namePart, separator) {
        if (namePart === "") return currentName;
        if (currentName === "") return namePart;
        return currentName + separator + namePart;
    }

    /**
     * ホームディレクトリ部分を ~ に短縮する
     * @param {string} fsPath - パス
     * @returns {string} 短縮したパス
     */
    function toTildePath(fsPath) {
        /* ホームフォルダーが取れなければそのまま / keep the path when the home folder cannot be resolved */
        try {
            var homePath = Folder("~").fsName;
            if (homePath && homePath.length > 0) {
                if (fsPath === homePath) return "~";
                if (fsPath.indexOf(homePath + "/") === 0) return "~" + fsPath.substr(homePath.length);
                if (fsPath.indexOf(homePath + "\\") === 0) return "~" + fsPath.substr(homePath.length);
            }
        } catch (homeError) { }
        return fsPath;
    }

    /**
     * 表示用にパスを整形する（Dropbox 接頭辞の除去が優先、次に ~ 短縮）
     * @param {string} fsPath - パス
     * @param {boolean} useTilde - ~ に短縮するか
     * @param {boolean} useDropbox - Dropbox 接頭辞を取り除くか
     * @returns {string} 表示用のパス
     */
    function formatDisplayPath(fsPath, useTilde, useDropbox) {
        if (!fsPath) return fsPath;
        if (useDropbox && DROPBOX_PREFIX && fsPath.indexOf(DROPBOX_PREFIX) === 0) {
            return fsPath.substr(DROPBOX_PREFIX.length);
        }
        if (useTilde) return toTildePath(fsPath);
        return fsPath;
    }

    // =========================================
    // バージョン定義 / Version Options
    // =========================================

    /* ドロップダウンの並び順＝ここでの定義順。デフォルトは isDefault:true の項目。
       実行中のIllustratorが対応していないバージョンは自動的に除外される。
       Dropdown order follows this list; the isDefault item is preselected. Versions the running Illustrator lacks are skipped. */
    var VERSION_OPTIONS = [];

    /**
     * 実行中の Illustrator に Compatibility の値があるバージョンだけを候補に加える
     * @param {string} label - ドロップダウンの表示名
     * @param {string} suffix - ファイル名に付ける文字列
     * @param {string} enumKey - Compatibility のキー
     * @param {boolean} [isDefault] - 初期選択にするか
     * @returns {void}
     */
    function addVersionOption(label, suffix, enumKey, isDefault) {
        /* 古い版の列挙値が無い環境もある / older enum values may be missing */
        try {
            var compatibilityValue = Compatibility[enumKey];
            if (compatibilityValue == null) return;
            VERSION_OPTIONS.push({
                label: label,
                suffix: suffix,
                compatibility: compatibilityValue,
                isDefault: (isDefault === true)
            });
        } catch (e) { }
    }

    /* Illustrator CC (v17) 以降は内部ファイル形式が変わっていないため v17 に集約 / CC (v17) onward share the same .ai format */
    addVersionOption("Illustrator CC以降 (v17)", "v17", "ILLUSTRATOR17", true);
    addVersionOption("Illustrator CS6 (v16)", "v16", "ILLUSTRATOR16");
    addVersionOption("Illustrator CS5 (v15)", "v15", "ILLUSTRATOR15");
    addVersionOption("Illustrator CS4 (v14)", "v14", "ILLUSTRATOR14");
    addVersionOption("Illustrator CS3 (v13)", "v13", "ILLUSTRATOR13");
    addVersionOption("Illustrator CS2 (v12)", "v12", "ILLUSTRATOR12");
    addVersionOption("Illustrator CS (v11)", "v11", "ILLUSTRATOR11");
    addVersionOption("Illustrator 10 (v10)", "v10", "ILLUSTRATOR10");
    addVersionOption("Illustrator 9 (v9)", "v9", "ILLUSTRATOR9");
    addVersionOption("Illustrator 8 (v8)", "v8", "ILLUSTRATOR8");

    /**
     * 初期選択の版が除外されていたら、先頭の版を初期選択にする
     * @returns {void}
     */
    function ensureDefaultVersion() {
        if (VERSION_OPTIONS.length === 0) return;
        for (var i = 0; i < VERSION_OPTIONS.length; i++) {
            if (VERSION_OPTIONS[i].isDefault) return;
        }
        VERSION_OPTIONS[0].isDefault = true;
    }
    ensureDefaultVersion();

    // =========================================
    // 保存 / Saving
    // =========================================

    /**
     * 保存先のファイルを決める
     * @param {File} sourceFile - 元のファイル
     * @param {Folder} destinationFolder - 保存先フォルダー
     * @param {Object} batchSettings - ダイアログの設定
     * @returns {File} 保存先のファイル
     */
    function getOutputFile(sourceFile, destinationFolder, batchSettings) {
        /* File.name はURIエンコード文字列なので先にデコード / File.name is URI-encoded — decode first */
        var decodedName = decodeFileName(sourceFile.name);
        var dotIndex = decodedName.lastIndexOf(".");
        var baseName = (dotIndex >= 0) ? decodedName.substr(0, dotIndex) : decodedName;

        if (batchSettings.overwrite) {
            /* 上書きモード：ファイル名は加工せず、拡張子のみ小文字 .ai に統一 / In overwrite mode, keep filename but force lowercase .ai */
            return new File(sourceFile.parent.fsName + "/" + baseName + ".ai");
        }

        var separator = batchSettings.separator;
        /* 半角/全角スペース・タブを区切り文字に変換 / Convert half/full-width spaces and tabs to the chosen separator */
        var outputName = baseName.replace(/[ \t　]+/g, separator);
        /* 末尾の区切り文字を除去して二重連結を防止 / Strip trailing separator to avoid double joins */
        while (outputName.length > 0 && outputName.charAt(outputName.length - 1) === separator) {
            outputName = outputName.substr(0, outputName.length - 1);
        }
        outputName = appendNamePart(outputName, batchSettings.suffix, separator);
        outputName = appendNamePart(outputName, batchSettings.customSuffix, separator);
        return new File(destinationFolder.fsName + "/" + outputName + ".ai");
    }

    /**
     * 保存オプションを作る
     * @param {Object} batchSettings - ダイアログの設定
     * @returns {IllustratorSaveOptions} 保存オプション
     */
    function createSaveOptions(batchSettings) {
        var saveOptions = new IllustratorSaveOptions();

        /* 保存バージョン・PDF互換はダイアログ設定から / Version & PDF compatibility from dialog */
        saveOptions.compatibility = batchSettings.compatibility;
        saveOptions.pdfCompatible = batchSettings.pdfCompatible;

        /* それ以外は SAVE_OPTS を参照 / Others from SAVE_OPTS */
        saveOptions.compressed = SAVE_OPTS.compressed;
        saveOptions.embedLinkedFiles = SAVE_OPTS.embedLinkedFiles;
        saveOptions.embedICCProfile = SAVE_OPTS.embedICCProfile;
        saveOptions.fontSubsetThreshold = SAVE_OPTS.fontSubsetThreshold;
        saveOptions.overprint = SAVE_OPTS.overprint;
        saveOptions.flattenOutput = SAVE_OPTS.flattenOutput;

        return saveOptions;
    }

    /**
     * 1ファイルを開いて .ai で保存し、閉じる
     * @param {File} sourceFile - 元のファイル
     * @param {Folder} destinationFolder - 保存先フォルダー
     * @param {Object} batchSettings - ダイアログの設定
     * @returns {void}
     */
    function saveOneFile(sourceFile, destinationFolder, batchSettings) {
        var sourceDocument = null;

        try {
            sourceDocument = app.open(sourceFile);
            sourceDocument.saveAs(getOutputFile(sourceFile, destinationFolder, batchSettings), createSaveOptions(batchSettings));
        } finally {
            /* 保存中にエラーが出ても、開いたドキュメントを閉じる / Close opened document even if saving fails */
            if (sourceDocument != null) {
                try {
                    sourceDocument.close(SaveOptions.DONOTSAVECHANGES);
                } catch (closeError) { }
            }
        }
    }

    /**
     * 進捗ウィンドウを作って表示する
     * @param {number} totalCount - ファイルの総数
     * @returns {{update: Function, close: Function}} 進捗の更新と閉じる操作
     */
    function createProgressWindow(totalCount) {
        var progressWindow = new Window("palette", getLabel("dialog.title"));
        setupWindow(progressWindow, 8);

        var statusText = progressWindow.add("statictext", undefined, "");
        statusText.preferredSize.width = PROGRESS_WIDTH;

        var progressBar = progressWindow.add("progressbar", undefined, 0, totalCount);
        progressBar.preferredSize.width = PROGRESS_WIDTH;
        progressBar.preferredSize.height = 8;

        progressWindow.show();

        return {
            update: function (currentIndex, filename) {
                progressBar.value = currentIndex;
                statusText.text = getLabel("status.processing") + " (" + currentIndex + "/" + totalCount + "): " + filename;
                progressWindow.update();
            },
            close: function () {
                /* 既に閉じていても続行 / ignore when already closed */
                try { progressWindow.close(); } catch (closeError) { }
            }
        };
    }

    /**
     * ［更新済み］の設定と警告の抑制を切り替えて、全ファイルを保存する（終わったら元に戻す）
     * @param {File[]} targetFileList - 保存するファイル
     * @param {Folder} destinationFolder - 保存先フォルダー
     * @param {Object} batchSettings - ダイアログの設定
     * @returns {void}
     */
    function runBatchSave(targetFileList, destinationFolder, batchSettings) {
        /* ［更新済み］付与の環境設定を一時的に変更し、処理後に元へ戻す / Toggle [Converted] pref then restore */
        var originalConvertedPref;
        try {
            originalConvertedPref = app.preferences.getBooleanPreference(CONVERTED_PREF_KEY);
        } catch (e) {
            originalConvertedPref = false;
        }
        app.preferences.setBooleanPreference(CONVERTED_PREF_KEY, batchSettings.appendConverted);

        /* Illustrator の各種警告ダイアログを抑制（カラープロファイル、フォント置換、上書き確認など）/ Suppress Illustrator interaction dialogs during batch */
        var originalInteractionLevel = app.userInteractionLevel;
        app.userInteractionLevel = UserInteractionLevel.DONTDISPLAYALERTS;

        var progressUI = null;
        try {
            progressUI = createProgressWindow(targetFileList.length);
            for (var i = 0; i < targetFileList.length; i++) {
                progressUI.update(i + 1, decodeFileName(targetFileList[i].name));
                saveOneFile(targetFileList[i], destinationFolder, batchSettings);
            }
        } finally {
            /* 中断されても進捗ウィンドウを閉じ、環境設定とユーザー操作レベルを元に戻す / Close progress window, restore preference and interaction level even if interrupted */
            if (progressUI != null) progressUI.close();
            app.preferences.setBooleanPreference(CONVERTED_PREF_KEY, originalConvertedPref);
            app.userInteractionLevel = originalInteractionLevel;
        }
        /* 完了通知は元に戻してから / Notify after restoring */
        alert(getLabel("alert.processingComplete"));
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
     * 設定ダイアログを表示する
     * @returns {Object|null} 設定（キャンセル時は null）
     */
    function showSettingsDialog() {
        var settingsDialog = new Window("dialog", getLabel("dialog.title"));
        setupWindow(settingsDialog);

        var dialogUi = {};
        buildModeControls(settingsDialog, dialogUi);
        buildFolderPickerControls(settingsDialog, dialogUi);
        buildTargetPanel(settingsDialog, dialogUi);
        buildSaveOptionsPanel(settingsDialog, dialogUi);
        buildFilenamePanel(settingsDialog, dialogUi);
        var buttonRow = addButtonRow(settingsDialog);
        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var btnOK = buttonRow.rightGroup.add("button", undefined, "OK", { name: "ok" });
        bindDialogEvents(dialogUi);

        alignRightOnlyButtonRow(buttonRow);
        addVersionFooter(settingsDialog);
        prepareDialogWindow(settingsDialog, SCRIPT_NAME);
        if (settingsDialog.show() !== 1) return null;
        return readDialogSettings(dialogUi);
    }

    /**
     * モード切り替え（ダイアログ最上部、中央寄せ）を作る
     * @param {Window} settingsDialog - ダイアログ
     * @param {Object} dialogUi - コントロールの控え
     * @returns {void}
     */
    function buildModeControls(settingsDialog, dialogUi) {
        var modeGroup = settingsDialog.add("group");
        modeGroup.orientation = "row";
        modeGroup.alignChildren = ["center", "center"];
        modeGroup.alignment = ["center", "top"];
        dialogUi.overwriteRadio = modeGroup.add("radiobutton", undefined, getLabel("radio.overwrite"));
        dialogUi.customRadio = modeGroup.add("radiobutton", undefined, getLabel("radio.customMode"));
        dialogUi.customRadio.value = true;
        dialogUi.overwriteRadio.value = false;
        dialogUi.overwriteRadio.helpTip = getLabel("tooltip.overwrite");
        dialogUi.customRadio.helpTip = getLabel("tooltip.customMode");
    }

    /**
     * フォルダー指定ボタンとパス表示の1行を作る
     * @param {Panel} folderPanel - 追加先
     * @param {string} buttonLabelPath - ボタンの LABELS パス
     * @param {string} pathLabelPath - パス表示の初期文字の LABELS パス
     * @param {string} tooltipPath - tooltip の LABELS パス
     * @returns {{button: Button, pathLabel: StaticText}} ボタンとパス表示
     */
    function addFolderPickerRow(folderPanel, buttonLabelPath, pathLabelPath, tooltipPath) {
        var pickerRow = folderPanel.add("group");
        var pickerButton = pickerRow.add("button", undefined, getLabel(buttonLabelPath));
        pickerButton.preferredSize.width = FOLDER_BUTTON_WIDTH;
        var pathLabel = pickerRow.add("statictext", undefined, getLabel(pathLabelPath));
        pathLabel.preferredSize.width = FOLDER_LABEL_WIDTH;
        setHelpTips([pickerButton, pathLabel], tooltipPath);
        return { button: pickerButton, pathLabel: pathLabel };
    }

    /**
     * フォルダー指定パネルを作る
     * @param {Window} settingsDialog - ダイアログ
     * @param {Object} dialogUi - コントロールの控え
     * @returns {void}
     */
    function buildFolderPickerControls(settingsDialog, dialogUi) {
        var folderPanel = settingsDialog.add("panel", undefined, getLabel("panel.folders"));
        setupPanel(folderPanel, 6);
        folderPanel.alignChildren = ["left", "top"]; /* 行グループを左に寄せる / keep the row groups packed left */

        var sourceRow = addFolderPickerRow(folderPanel, "button.setSource", "status.sourceNotSet", "tooltip.sourceFolder");
        dialogUi.sourceButton = sourceRow.button;
        dialogUi.sourcePathLabel = sourceRow.pathLabel;
        dialogUi.pickedSourceFolder = null;

        var destinationRow = addFolderPickerRow(folderPanel, "button.setDestination", "status.destinationSameAsSource", "tooltip.destinationFolder");
        dialogUi.destinationButton = destinationRow.button;
        dialogUi.destinationPathLabel = destinationRow.pathLabel;
        dialogUi.pickedDestinationFolder = null;

        /* 保存先＝対象フォルダー切替 / Same-as-source toggle */
        var sameAsSourceGroup = folderPanel.add("group");
        sameAsSourceGroup.orientation = "row";
        sameAsSourceGroup.alignChildren = ["left", "center"];
        dialogUi.sameAsSourceCheckbox = sameAsSourceGroup.add("checkbox", undefined, getLabel("checkbox.sameAsSource"));
        dialogUi.sameAsSourceCheckbox.value = true;
        dialogUi.sameAsSourceCheckbox.helpTip = getLabel("tooltip.sameAsSource");

        /* パス表示オプション / Path display options */
        var pathOptionGroup = folderPanel.add("group");
        pathOptionGroup.orientation = "row";
        pathOptionGroup.alignChildren = ["left", "center"];
        pathOptionGroup.margins = [0, 10, 0, 0];
        dialogUi.fullPathCheckbox = pathOptionGroup.add("checkbox", undefined, getLabel("checkbox.fullPath"));
        dialogUi.fullPathCheckbox.value = false;
        dialogUi.dropboxCheckbox = pathOptionGroup.add("checkbox", undefined, getLabel("checkbox.dropbox"));
        dialogUi.dropboxCheckbox.value = true;
        dialogUi.fullPathCheckbox.helpTip = getLabel("tooltip.fullPath");
        dialogUi.dropboxCheckbox.helpTip = getLabel("tooltip.dropbox");
        /* Dropbox 短縮 ON のときフルパスは意味がないので無効化 / Disable full-path toggle when Dropbox shortening overrides */
        dialogUi.fullPathCheckbox.enabled = !dialogUi.dropboxCheckbox.value;
    }

    /**
     * 対象ファイルの種類（.ai / .svg）のパネルを作る
     * @param {Window} settingsDialog - ダイアログ
     * @param {Object} dialogUi - コントロールの控え
     * @returns {void}
     */
    function buildTargetPanel(settingsDialog, dialogUi) {
        var targetPanel = settingsDialog.add("panel", undefined, getLabel("panel.targets"));
        setupPanel(targetPanel, 6);
        targetPanel.alignChildren = ["left", "top"]; /* 行グループを左に寄せる / keep the row groups packed left */

        var targetTypeGroup = targetPanel.add("group");
        targetTypeGroup.orientation = "row";
        targetTypeGroup.alignChildren = ["left", "center"];

        dialogUi.aiCheckbox = targetTypeGroup.add("checkbox", undefined, ".ai");
        dialogUi.aiCheckbox.value = true;
        dialogUi.aiCheckbox.helpTip = getLabel("tooltip.targetAi");

        dialogUi.svgCheckbox = targetTypeGroup.add("checkbox", undefined, ".svg");
        dialogUi.svgCheckbox.value = true;
        dialogUi.svgCheckbox.helpTip = getLabel("tooltip.targetSvg");
    }

    /**
     * 保存設定パネル（保存バージョン・［更新済み］・PDF互換）を作る
     * @param {Window} settingsDialog - ダイアログ
     * @param {Object} dialogUi - コントロールの控え
     * @returns {void}
     */
    function buildSaveOptionsPanel(settingsDialog, dialogUi) {
        var saveOptionsPanel = settingsDialog.add("panel", undefined, getLabel("panel.saveOptions"));
        setupPanel(saveOptionsPanel, 6);
        saveOptionsPanel.alignChildren = ["left", "top"]; /* 行グループを左に寄せる / keep the row groups packed left */

        var versionGroup = saveOptionsPanel.add("group");
        dialogUi.versionLabel = versionGroup.add("statictext", undefined, labelText("fieldLabel.saveVersion"));
        dialogUi.versionDropdown = versionGroup.add("dropdownlist");
        setHelpTips([dialogUi.versionLabel, dialogUi.versionDropdown], "tooltip.saveVersion");

        dialogUi.defaultVersionIndex = 0;
        for (var i = 0; i < VERSION_OPTIONS.length; i++) {
            dialogUi.versionDropdown.add("item", VERSION_OPTIONS[i].label);
            if (VERSION_OPTIONS[i].isDefault) dialogUi.defaultVersionIndex = i;
        }
        dialogUi.versionDropdown.selection = dialogUi.defaultVersionIndex;

        dialogUi.convertedCheckbox = saveOptionsPanel.add("checkbox", undefined, getLabel("checkbox.appendConverted"));
        dialogUi.convertedCheckbox.value = true;
        dialogUi.convertedCheckbox.helpTip = getLabel("tooltip.appendConverted");

        dialogUi.pdfCheckbox = saveOptionsPanel.add("checkbox", undefined, getLabel("checkbox.pdfCompatible"));
        dialogUi.pdfCheckbox.value = true;
        dialogUi.pdfCheckbox.helpTip = getLabel("tooltip.pdfCompatible");
    }

    /**
     * チェックボックスと入力欄の1行（ファイル名に付ける文字列）を作る
     * @param {Panel} filenamePanel - 追加先
     * @param {string} checkboxLabelPath - チェックボックスの LABELS パス
     * @param {string} initialText - 入力欄の初期値
     * @param {string} tooltipPath - tooltip の LABELS パス
     * @returns {{checkbox: Checkbox, input: EditText}} チェックボックスと入力欄
     */
    function addSuffixRow(filenamePanel, checkboxLabelPath, initialText, tooltipPath) {
        var suffixRow = filenamePanel.add("group");
        var suffixCheckbox = suffixRow.add("checkbox", undefined, labelText(checkboxLabelPath));
        var suffixInput = suffixRow.add("edittext", undefined, initialText);
        suffixInput.characters = SUFFIX_FIELD_CHARACTERS;
        setHelpTips([suffixCheckbox, suffixInput], tooltipPath);
        return { checkbox: suffixCheckbox, input: suffixInput };
    }

    /**
     * ファイル名の調整パネル（保存バージョン・任意の文字列・区切り文字）を作る
     * @param {Window} settingsDialog - ダイアログ
     * @param {Object} dialogUi - コントロールの控え
     * @returns {void}
     */
    function buildFilenamePanel(settingsDialog, dialogUi) {
        var filenamePanel = settingsDialog.add("panel", undefined, getLabel("panel.filename"));
        setupPanel(filenamePanel, 6);
        filenamePanel.alignChildren = ["left", "top"]; /* 行グループを左に寄せる / keep the row groups packed left */

        var versionSuffixRow = addSuffixRow(filenamePanel, "checkbox.filenameSuffix", VERSION_OPTIONS[dialogUi.defaultVersionIndex].suffix, "tooltip.filenameSuffix");
        dialogUi.suffixCheckbox = versionSuffixRow.checkbox;
        dialogUi.suffixCheckbox.value = true;
        dialogUi.suffixInput = versionSuffixRow.input;

        var customSuffixRow = addSuffixRow(filenamePanel, "checkbox.customSuffix", "", "tooltip.customSuffix");
        dialogUi.customCheckbox = customSuffixRow.checkbox;
        dialogUi.customCheckbox.value = false;
        dialogUi.customInput = customSuffixRow.input;
        dialogUi.customInput.enabled = dialogUi.customCheckbox.value;

        var separatorGroup = filenamePanel.add("group");
        dialogUi.separatorLabel = separatorGroup.add("statictext", undefined, labelText("fieldLabel.separator"));
        dialogUi.separatorLabel.helpTip = getLabel("tooltip.separator");

        dialogUi.separatorRadios = [];
        for (var i = 0; i < SEPARATOR_OPTIONS.length; i++) {
            var separatorRadio = separatorGroup.add("radiobutton", undefined, SEPARATOR_OPTIONS[i]);
            separatorRadio.value = (i === SEPARATOR_DEFAULT_INDEX);
            separatorRadio.helpTip = getLabel("tooltip.separator");
            dialogUi.separatorRadios.push(separatorRadio);
        }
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
     * フォルダー選択ダイアログを開き、選ばれたフォルダーを返す
     * @param {string} promptPath - 案内文の LABELS パス
     * @returns {Folder|null} 選ばれたフォルダー（キャンセル時は null）
     */
    function selectFolder(promptPath) {
        return Folder.selectDialog(getLabel(promptPath));
    }

    /**
     * ダイアログのイベントを設定する
     * @param {Object} dialogUi - コントロールの控え
     * @returns {void}
     */
    function bindDialogEvents(dialogUi) {
        dialogUi.sourceButton.onClick = function () {
            var selectedFolder = selectFolder("prompt.selectSourceFolder");
            if (selectedFolder != null) {
                dialogUi.pickedSourceFolder = selectedFolder;
                /* ツールチップは常にフルパスで確認可能 / Tooltip always shows the full path */
                dialogUi.sourcePathLabel.helpTip = selectedFolder.fsName;
                refreshPathDisplays(dialogUi);
                updateTargetAvailability(dialogUi);
            }
        };

        dialogUi.destinationButton.onClick = function () {
            var selectedFolder = selectFolder("prompt.selectDestFolder");
            if (selectedFolder != null) {
                dialogUi.pickedDestinationFolder = selectedFolder;
                dialogUi.destinationPathLabel.helpTip = selectedFolder.fsName;
                refreshPathDisplays(dialogUi);
            }
        };

        dialogUi.fullPathCheckbox.onClick = function () {
            refreshPathDisplays(dialogUi);
        };
        dialogUi.dropboxCheckbox.onClick = function () {
            /* Dropbox 短縮 ON のときフルパスは意味がないので disable / Full-path toggle has no effect when Dropbox shortening is ON */
            dialogUi.fullPathCheckbox.enabled = !dialogUi.dropboxCheckbox.value;
            refreshPathDisplays(dialogUi);
        };

        dialogUi.suffixCheckbox.onClick = function () {
            dialogUi.suffixInput.enabled = dialogUi.suffixCheckbox.value;
        };

        dialogUi.versionDropdown.onChange = function () {
            dialogUi.suffixInput.text = VERSION_OPTIONS[dialogUi.versionDropdown.selection.index].suffix;
        };

        dialogUi.customCheckbox.onClick = function () {
            dialogUi.customInput.enabled = dialogUi.customCheckbox.value;
        };

        var onModeChange = function () {
            updateOverwriteState(dialogUi);
        };
        dialogUi.overwriteRadio.onClick = onModeChange;
        dialogUi.customRadio.onClick = onModeChange;
        dialogUi.sameAsSourceCheckbox.onClick = onModeChange;
        updateOverwriteState(dialogUi);
    }

    /**
     * 対象の種類のチェックを、フォルダー内のファイルの有無に合わせる（無い種類は無効＋OFF）
     * @param {Object} dialogUi - コントロールの控え
     * @returns {void}
     */
    function updateTargetAvailability(dialogUi) {
        var hasAi = true;
        var hasSvg = true;
        /* フォルダー未選択時は両方を初期状態（有効＋ON）に戻す / Reset to enabled + ON when no folder is picked */
        if (dialogUi.pickedSourceFolder) {
            var fileCounts = countTargetFiles(dialogUi.pickedSourceFolder);
            hasAi = fileCounts.ai > 0;
            hasSvg = fileCounts.svg > 0;
        }
        dialogUi.aiCheckbox.enabled = hasAi;
        dialogUi.svgCheckbox.enabled = hasSvg;
        /* ファイル有無に合わせて value も同期（有ればON、無ければOFF）/ Sync value to availability */
        dialogUi.aiCheckbox.value = hasAi;
        dialogUi.svgCheckbox.value = hasSvg;
    }

    /**
     * フルパス／Dropbox 短縮の状態に合わせて、フォルダーの表示用パスを返す
     * @param {Object} dialogUi - コントロールの控え
     * @param {Folder} folder - 表示するフォルダー
     * @returns {string} 表示用のパス
     */
    function getFolderDisplayPath(dialogUi, folder) {
        return formatDisplayPath(folder.fsName, !dialogUi.fullPathCheckbox.value, dialogUi.dropboxCheckbox.value);
    }

    /**
     * パス表示を今の設定で更新する
     * @param {Object} dialogUi - コントロールの控え
     * @returns {void}
     */
    function refreshPathDisplays(dialogUi) {
        if (dialogUi.pickedSourceFolder) {
            dialogUi.sourcePathLabel.text = getFolderDisplayPath(dialogUi, dialogUi.pickedSourceFolder);
        }
        refreshDestinationLabel(dialogUi);
    }

    /**
     * 保存先の表示を更新する（「保存先を対象と同じにする」がオンなら〈対象と同じ〉）
     * @param {Object} dialogUi - コントロールの控え
     * @returns {void}
     */
    function refreshDestinationLabel(dialogUi) {
        var destinationPathLabel = dialogUi.destinationPathLabel;
        if (dialogUi.sameAsSourceCheckbox.value && !dialogUi.overwriteRadio.value) {
            destinationPathLabel.text = getLabel("status.destinationSameAsSource");
            destinationPathLabel.helpTip = dialogUi.pickedSourceFolder ? dialogUi.pickedSourceFolder.fsName : getLabel("tooltip.sameAsSource");
            return;
        }
        if (dialogUi.pickedDestinationFolder) {
            destinationPathLabel.text = getFolderDisplayPath(dialogUi, dialogUi.pickedDestinationFolder);
            destinationPathLabel.helpTip = dialogUi.pickedDestinationFolder.fsName;
        } else {
            destinationPathLabel.text = getLabel("status.destinationNotSet");
            destinationPathLabel.helpTip = getLabel("tooltip.destinationFolder");
        }
    }

    /**
     * モード（上書き／カスタム）と「保存先を対象と同じにする」に合わせて、各コントロールの状態を更新する
     * @param {Object} dialogUi - コントロールの控え
     * @returns {void}
     */
    function updateOverwriteState(dialogUi) {
        var isOverwrite = dialogUi.overwriteRadio.value;
        var hideDestination = isOverwrite || dialogUi.sameAsSourceCheckbox.value;
        if (isOverwrite) {
            dialogUi.convertedCheckbox.value = false;
            dialogUi.suffixCheckbox.value = false;
            dialogUi.customCheckbox.value = false;
        } else {
            dialogUi.suffixCheckbox.value = true;
        }
        dialogUi.convertedCheckbox.enabled = !isOverwrite;
        dialogUi.suffixCheckbox.enabled = !isOverwrite;
        dialogUi.suffixInput.enabled = !isOverwrite && dialogUi.suffixCheckbox.value;
        dialogUi.customCheckbox.enabled = !isOverwrite;
        dialogUi.customInput.enabled = !isOverwrite && dialogUi.customCheckbox.value;
        dialogUi.separatorLabel.enabled = !isOverwrite;
        for (var i = 0; i < dialogUi.separatorRadios.length; i++) {
            dialogUi.separatorRadios[i].enabled = !isOverwrite;
        }
        /* 上書きモードでは sameAsSource は暗黙的に true なので操作不可 / In overwrite mode, sameAsSource is implicit */
        dialogUi.sameAsSourceCheckbox.enabled = !isOverwrite;
        dialogUi.destinationButton.enabled = !hideDestination;
        dialogUi.destinationPathLabel.enabled = !hideDestination;
        refreshDestinationLabel(dialogUi);
    }

    /**
     * 選ばれている区切り文字を返す
     * @param {Object} dialogUi - コントロールの控え
     * @returns {string} 区切り文字
     */
    function getSelectedSeparator(dialogUi) {
        for (var i = 0; i < dialogUi.separatorRadios.length; i++) {
            if (dialogUi.separatorRadios[i].value) return SEPARATOR_OPTIONS[i];
        }
        return SEPARATOR_OPTIONS[SEPARATOR_DEFAULT_INDEX];
    }

    /**
     * ダイアログの設定を読み取る
     * @param {Object} dialogUi - コントロールの控え
     * @returns {Object} 設定
     */
    function readDialogSettings(dialogUi) {
        var selectedVersion = VERSION_OPTIONS[dialogUi.versionDropdown.selection.index];
        return {
            compatibility: selectedVersion.compatibility,
            suffix: dialogUi.suffixCheckbox.value ? dialogUi.suffixInput.text : "",
            customSuffix: dialogUi.customCheckbox.value ? dialogUi.customInput.text : "",
            separator: getSelectedSeparator(dialogUi),
            pdfCompatible: dialogUi.pdfCheckbox.value,
            appendConverted: dialogUi.convertedCheckbox.value,
            overwrite: dialogUi.overwriteRadio.value,
            sameAsSource: dialogUi.sameAsSourceCheckbox.value,
            targetAi: dialogUi.aiCheckbox.value,
            targetSvg: dialogUi.svgCheckbox.value,
            sourceFolder: dialogUi.pickedSourceFolder,
            destinationFolder: dialogUi.pickedDestinationFolder
        };
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * 保存先を決める（上書き・「対象と同じ」→対象フォルダー／ダイアログで指定済み→それ／未指定→ここで聞く）
     * @param {Object} batchSettings - ダイアログの設定
     * @param {Folder} sourceFolder - 対象フォルダー
     * @returns {Folder|null} 保存先（キャンセル時は null）
     */
    function resolveDestinationFolder(batchSettings, sourceFolder) {
        if (batchSettings.overwrite || batchSettings.sameAsSource) return sourceFolder;
        if (batchSettings.destinationFolder != null) return batchSettings.destinationFolder;
        return selectFolder("prompt.selectDestFolder");
    }

    /**
     * 上書きの危険がある組み合わせなら確認する
     * @param {Object} batchSettings - ダイアログの設定
     * @param {File[]} targetFileList - 保存するファイル
     * @param {Folder} sourceFolder - 対象フォルダー
     * @param {Folder} destinationFolder - 保存先フォルダー
     * @returns {boolean} 続行するなら true
     */
    function confirmOverwriteRisks(batchSettings, targetFileList, sourceFolder, destinationFolder) {
        /* 上書き事故防止：実際に .ai 入力があり、同一フォルダかつサフィックスなしなら確認 / Prevent accidental overwrite only when actual .ai inputs exist */
        if (!batchSettings.overwrite &&
            containsFileType(targetFileList, isIllustratorFile) &&
            String(sourceFolder.fsName) === String(destinationFolder.fsName) &&
            batchSettings.suffix === "" &&
            batchSettings.customSuffix === "" &&
            !batchSettings.appendConverted) {
            if (!confirm(getLabel("alert.confirmSameFolder"), true)) return false;
        }

        /* 上書きモードで実際に .svg を処理する場合のみ、同名 .ai の上書き可能性を確認 / Confirm only when SVG files actually exist in the batch */
        if (batchSettings.overwrite && batchSettings.targetSvg && containsFileType(targetFileList, isSvgFile)) {
            if (!confirm(getLabel("alert.confirmOverwriteSvg"), true)) return false;
        }
        return true;
    }

    /**
     * フォルダー内のファイルを指定のバージョンで一括保存する
     * @returns {void}
     */
    function main() {
        if (VERSION_OPTIONS.length === 0) {
            alert(getLabel("alert.noVersionsAvailable"));
            return;
        }

        var batchSettings = showSettingsDialog();
        if (batchSettings == null) return;

        /* 対象が一つも選択されていない場合は早期終了（フォルダー選択ダイアログを開く前に弾く）/ Early exit when no target type is selected (before any folder picker) */
        if (!batchSettings.targetAi && !batchSettings.targetSvg) {
            alert(getLabel("alert.noTargetSelected"));
            return;
        }

        /* 入力フォルダ決定：ダイアログで指定済→それ／未指定→ここで聞く / Resolve source: picked-in-dialog → use it / otherwise → ask now */
        var sourceFolder = (batchSettings.sourceFolder != null) ? batchSettings.sourceFolder : selectFolder("prompt.selectSourceFolder");
        if (sourceFolder == null) return;

        var destinationFolder = resolveDestinationFolder(batchSettings, sourceFolder);
        if (destinationFolder == null) return;

        /* 対象パネルで選択された拡張子（.ai / .svg）のファイルを収集 / Collect files matching the selected target extensions */
        var targetFileList = sourceFolder.getFiles(buildTargetFileFilter(batchSettings.targetAi, batchSettings.targetSvg));
        if (targetFileList.length === 0) {
            alert(getLabel("alert.noFilesFound"));
            return;
        }

        if (!confirmOverwriteRisks(batchSettings, targetFileList, sourceFolder, destinationFolder)) return;

        runBatchSave(targetFileList, destinationFolder, batchSettings);
    }

    main();

})();
