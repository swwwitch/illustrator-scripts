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
Script-ID=com.swwwitch.illustrator.LinkedImageManagerPalette
Meta-Default-language=ja
Name=リンク画像の管理
Name[en]=Linked image management
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.7.4
Release-Date=2026-04-24
Tags=link,リンク
X-com.swwwitch-Script-Name=LinkedImageManagerPalette
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/LinkedImageManagerPalette.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/LinkedImageManagerPalette.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/na66732d2056a
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/link/LinkedImageManagerPalette.jsx
Description-BEGIN
[ja]
ドキュメント内の配置画像（リンク画像・埋め込み画像）を解析して一覧表示し、ソート・絞り込み・再リンク・リネーム・削除・埋め込み／解除までを一元化する常駐パレットです。
一覧とカンバスの選択は相互に連動します。
[en]
A persistent palette that lists every placed image in the document — linked and embedded — and centralizes sorting, filtering, relinking, renaming, deleting, and embedding or unembedding.
The list and the canvas selection stay in sync with each other.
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
    "Version": "1.7.4",
    "Name": "リンク画像の管理",
    "X-com.swwwitch-Script-Name": "LinkedImageManagerPalette",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/LinkedImageManagerPalette.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/LinkedImageManagerPalette.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/na66732d2056a",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/link/LinkedImageManagerPalette.jsx"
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

    /* 共通エンジンでは大域の SCRIPT_* が後から起動したスクリプトに上書きされるので、起動時の値を控える / In the shared engine a later script overwrites the global SCRIPT_*, so keep the launch-time values */
    var launchScriptName = SCRIPT_NAME;

    // ユーザー設定 / User configuration
    // =========================================

    /* Dropboxのローカルマウントパス。空文字にするとホーム直下から自動検出 / Local Dropbox mount path ("" = auto detect) */
    var DROPBOX_MOUNT_PATH = "";
    /* マウントパスの直下で、さらに表示から省くフォルダー名。チームDropboxの直下にフォルダーが複数あるときは、この名前を含むものをアカウントのフォルダーとみなす
       Extra folders dropped from displayed paths; a folder holding one of these is taken as the account folder */
    var DROPBOX_SKIP_FOLDERS = ["Dropbox-shared"];
    var DROPBOX_PREFIXES = resolveDropboxPrefixes(DROPBOX_MOUNT_PATH);

    // 「ファイル名不明」を worker → palette 間で運ぶためのセンチネル（JSON では ￾ がエスケープされ往復する）
    var UNKNOWN_NAME = "￾UNKNOWN";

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
            main: { ja: "リンク画像の管理", en: "Linked Image Manager" },
            changeExt: { ja: "拡張子の変更", en: "Change Extension" },
            clipGroupDelete: { ja: "クリップグループ内の画像", en: "Image inside a clip group" }
        },

        panel: {
            sort: { ja: "ソート", en: "Sort" },
            sameFile: { ja: "同一ファイル", en: "Same Files" },
            status: { ja: "ステータス", en: "Status" },
            artboard: { ja: "アートボード", en: "Artboard" },
            displayColumn: { ja: "表示列", en: "Display Options" },
            path: { ja: "ファイルパス", en: "File Path" },
            extension: { ja: "拡張子", en: "Extension" },
            destFolder: { ja: "変更先のフォルダー", en: "Destination Folder" }
        },

        sort: {
            by: { ja: "並び順", en: "Sort by" },
            fileName: { ja: "ファイル名", en: "File Name" },
            fileSize: { ja: "サイズ", en: "Size" },
            fileCount: { ja: "使用数", en: "Usage Count" },
            artboard: { ja: "アートボード", en: "Artboard" },
            width: { ja: "幅", en: "Width" },
            height: { ja: "高さ", en: "Height" },
            scale: { ja: "スケール", en: "Scale" },
            ppi: { ja: "PPI", en: "PPI" },
            status: { ja: "ステータス", en: "Status" },
            colorSpace: { ja: "カラースペース", en: "Color Space" },
            asc: { ja: "昇順", en: "Ascending" },
            desc: { ja: "降順", en: "Descending" }
        },

        column: {
            fileName: { ja: "ファイル名", en: "File Name" },
            fileSizeMb: { ja: "サイズ(MB)", en: "Size (MB)" },
            fileSize: { ja: "サイズ", en: "Size" },
            fileCount: { ja: "使用数", en: "Usage Count" },
            widthMm: { ja: "幅(mm)", en: "Width (mm)" },
            heightMm: { ja: "高さ(mm)", en: "Height (mm)" },
            scale: { ja: "スケール", en: "Scale" },
            ppi: { ja: "PPI", en: "PPI" },
            artboards: { ja: "アートボード", en: "Artboards" },
            colorSpace: { ja: "カラースペース", en: "Color Space" }
        },

        checkbox: {
            dedup: { ja: "同一ファイルをまとめる", en: "Group Same Files" },
            unit: { ja: "単位表示「MB」", en: "Use MB" },
            displaySize: { ja: "サイズ", en: "Size" },
            displayFileCount: { ja: "使用数を表示", en: "Show Usage Count" },
            displayDimScalePpi: { ja: "サイズ、%、PPI", en: "Dimensions, Scale, PPI" },
            displayColorSpace: { ja: "カラースペース", en: "Color Space" },
            fullPath: { ja: "フルパス", en: "Full path" },
            dropbox: { ja: "Dropboxパスを短縮", en: "Shorten Dropbox Path" },
            fileName: { ja: "ファイル名", en: "Name" },
            showOnCanvas: { ja: "選択時にズーム表示", en: "Zoom to Selection" },
            filterOk: { ja: "✓ リンク正常", en: "✓ Link OK" },
            filterBroken: { ja: "⚠ リンク切れ", en: "⚠ Broken Link" },
            filterUpdate: { ja: "⟳ 更新が必要", en: "⟳ Needs Update" },
            filterEmbedded: { ja: "▣ 埋め込み", en: "▣ Embedded" },
            collectAfterRelink: { ja: "再リンク後に収集", en: "Collect after relinking" }
        },

        /* 埋め込み解除の失敗理由（worker はコードのみ返す）*/
        reason: {
            LOCKED_LAYER: { ja: "レイヤーがロックされています", en: "The layer is locked" },
            HIDDEN_LAYER: { ja: "レイヤーが非表示です", en: "The layer is hidden" },
            LOCKED_ITEM: { ja: "画像または親グループがロックされています", en: "The image or its parent group is locked" },
            HIDDEN_ITEM: { ja: "画像または親グループが非表示です", en: "The image or its parent group is hidden" },
            SELECT_FAILED: { ja: "対象の画像を選択できませんでした", en: "Could not select the target image" },
            ACTION_RESULT_MISSING: { ja: "置換結果を取得できませんでした", en: "Could not get the replaced image" },
            ACTION_FILE_FAILED: { ja: "一時アクションファイルを作成できませんでした", en: "Could not create the temporary action file" },
            UNSUPPORTED_COLORSPACE: { ja: "未対応のカラースペース", en: "Unsupported color space" },
            SCALE_UNAVAILABLE: { ja: "拡大率を取得できませんでした", en: "Could not get the scale" },
            EXPORT_FAILED: { ja: "PSDを書き出せませんでした", en: "Could not export the PSD" },
            DOC_NOT_SAVED: { ja: "ドキュメントが保存されていません", en: "The document has not been saved" },
            LINKS_FOLDER_FAILED: { ja: "「Links」フォルダーを作成できませんでした", en: "Could not create the \"Links\" folder" },
            COPY_FAILED: { ja: "リンクファイルを複製できませんでした", en: "Could not copy the linked file" },
            TRANSFORM_RESTORE_FAILED: { ja: "回転・拡大率を元に戻せませんでした（リンクには置き換え済み）", en: "Could not restore the rotation and scale (the link is already in place)" }
        },

        button: {
            rename: { ja: "リネーム", en: "Rename" },
            open: { ja: "開く", en: "Open" },
            "delete": { ja: "削除", en: "Delete" },
            deleteImageOnly: { ja: "画像のみを削除", en: "Delete image only" },
            deleteWithClipGroup: { ja: "クリップグループごと削除", en: "Delete entire clip group" },
            copyFileName: { ja: "ファイル名をコピー", en: "Copy File Name" },
            openFolder: { ja: "開く", en: "Open" },
            relinkSelected: { ja: "再リンク", en: "Relink Selected" },
            relinkAll: { ja: "一括再リンク", en: "Relink All" },
            relinkFolder: { ja: "フォルダー再リンク", en: "Relink Folder" },
            embed: { ja: "埋め込み", en: "Embed" },
            unembed: { ja: "埋め込み解除", en: "Unembed" },
            unembedAll: { ja: "一括埋め込み解除", en: "Unembed All" },
            changeExtension: { ja: "拡張子の変更", en: "Change Extension" },
            chooseFolder: { ja: "フォルダー指定", en: "Choose Folder" },
            collectLinks: { ja: "リンクを収集", en: "Collect Links" },
            openLinksPanel: { ja: "［リンク］パネルを開く", en: "Open Links Panel" },
            reload: { ja: "更新", en: "Reload" },
            close: { ja: "閉じる", en: "Close" },
            cancel: { ja: "キャンセル", en: "Cancel" }
        },

        message: {
            noDocument: { ja: "ドキュメントが開いていません。", en: "No document is open." },
            noPlacedItems: {
                ja: "配置されているリンク画像が見つかりませんでした。",
                en: "No linked placed images were found."
            },
            selectItem: { ja: "リストからアイテムを選択してください。", en: "Please select an item from the list." },
            noValidPath: { ja: "有効なファイルパスがありません。", en: "No valid file path is available." },
            openFolderFailed: { ja: "フォルダを開けませんでした：", en: "Could not open the folder: " },
            selectLinkedFolder: { ja: "リンクフォルダを選択してください。", en: "Please select a linked folder." },
            linkFileNotFound: { ja: "リンクファイルが見つかりません：", en: "Linked file not found: " },
            clipGroupDelete: {
                ja: "選択した画像はクリップグループ内にあります。どのように削除しますか？",
                en: "The selected image is inside a clip group. How would you like to delete it?"
            },
            confirmDeleteLinks: {
                ja: "選択したリンクファイルをドキュメントからすべて削除します。",
                en: "Remove the selected file(s) from the document?"
            },
            deleteDone: { ja: "削除完了", en: "Delete Complete" },
            copyFileNameDone: { ja: "ファイル名をコピーしました", en: "File name copied to clipboard" },
            copyFileNameFailed: { ja: "ファイル名のコピーに失敗しました", en: "Failed to copy file name" },
            promptNewFileName: {
                ja: "新しいファイル名を入力してください。\n（拡張子 {ext} は自動で保持されます）\n\n現在のファイル名：{name}",
                en: "Enter the new file name.\n(Extension {ext} will be kept automatically)\n\nCurrent file name: {name}"
            },
            invalidFileName: { ja: "ファイル名に / や \\ は使用できません。", en: "File name must not contain / or \\." },
            confirmOverwrite: {
                ja: "同名のファイルが既に存在します。\n上書きしますか？\n\n",
                en: "A file with the same name already exists.\nOverwrite?\n\n"
            },
            renameFailed: { ja: "ファイルのリネームに失敗しました。", en: "Failed to rename the file." },
            renameDone: { ja: "リネームして再リンクしました", en: "Renamed and relinked" },
            nameUnchanged: {
                ja: "ファイル名が変更されていません。処理を中断します。",
                en: "The file name has not changed. Aborting."
            },
            confirmBatchRelink: {
                ja: "複数のリンクを一括で再リンクします。よろしいですか？",
                en: "Multiple links will be relinked at once. Continue?"
            },
            relinkDone: { ja: "リンク更新完了", en: "Relink Complete" },
            confirmBatchEmbed: {
                ja: "選択したリンクの配置をすべて埋め込み画像に変換します。よろしいですか？",
                en: "All placements of the selected link will be embedded. Continue?"
            },
            embedDone: { ja: "埋め込み完了", en: "Embed Complete" },
            confirmUnembedAll: {
                ja: "一覧に表示中の埋め込み画像をすべてリンク画像に戻します。よろしいですか？",
                en: "All embedded images shown in the list will be turned back into links. Continue?"
            },
            noEmbeddedInList: { ja: "一覧に埋め込み画像がありません。", en: "No embedded images in the list." },
            unembedDone: { ja: "埋め込み解除完了", en: "Unembed Complete" },
            unembedFailedDetail: { ja: "埋め込み解除できなかった画像があります。", en: "Some images could not be unembedded." },
            changeExtDone: { ja: "拡張子を変更しました", en: "Extension changed" },
            docNotSaved: {
                ja: "ドキュメントが保存されていません。保存してからもう一度お試しください。",
                en: "The document has not been saved. Please save the document and try again."
            },
            createLinksFolderFailed: { ja: "Linksフォルダーを作成できませんでした。", en: "Could not create the Links folder." },
            collectLinksDone: { ja: "リンクのコピーと再リンクが完了しました", en: "Copy and Relink Complete" }
        },

        label: {
            statusOk: { ja: "✓ リンク正常", en: "✓ Link OK" },
            statusBroken: { ja: "⚠ リンク切れ", en: "⚠ Broken Link" },
            statusUpdate: { ja: "⟳ 更新が必要", en: "⟳ Needs Update" },
            statusEmbedded: { ja: "▣ 埋め込み", en: "▣ Embedded" },
            artboardAll: { ja: "すべて", en: "All" },
            artboardFallback: { ja: "アートボード", en: "Artboard" },
            prevArtboardTip: { ja: "前のアートボード", en: "Previous Artboard" },
            nextArtboardTip: { ja: "次のアートボード", en: "Next Artboard" },
            pathPlaceholder: {
                ja: "リストからアイテムを選択してください",
                en: "Select an item from the list."
            },
            pathHelpTip: { ja: "パスの表示", en: "File path" },
            items: { ja: "件", en: "item(s)" },
            target: { ja: "対象", en: "Target" },
            success: { ja: "成功", en: "Succeeded" },
            failed: { ja: "失敗", en: "Failed" },
            skipped: { ja: "スキップ", en: "Skipped" },
            copied: { ja: "コピー", en: "Copied" },
            noExt: { ja: "(なし)", en: "(none)" },
            fileNameUnknown: { ja: "(ファイル名不明)", en: "(Unknown File Name)" },
            selectNewLinkFile: { ja: "新しいリンクファイルを選択", en: "Select a new linked file" },
            selectAltFolder: { ja: "代替フォルダを選択", en: "Select a replacement folder" },
            linkedFolders: { ja: "リンクフォルダー一覧", en: "Linked Folders" },
            selectExtensionReferenceFolder: {
                ja: "拡張子変更で参照するフォルダーを選択してください",
                en: "Select the folder to search for files with the new extension"
            },
            extensionReferenceFolderPlaceholder: { ja: "参照フォルダー未指定", en: "No reference folder selected" }
        },

        status: {
            ready: { ja: "準備完了", en: "Ready" },
            loaded: { ja: "読み込み完了", en: "Loaded" },
            loadFailed: { ja: "読み込みに失敗しました", en: "Failed to load" },
            noDocument: { ja: "ドキュメントが開いていません", en: "No document is open" },
            noPlaced: { ja: "配置されているリンク画像がありません", en: "No linked images found" },
            busy: { ja: "処理中です...", en: "Working..." },
            actionFailed: { ja: "処理に失敗しました", en: "The operation failed" },
            staleDocument: {
                ja: "ドキュメントが変更されています。［更新］で読み込み直してください",
                en: "The document has changed. Click Reload to update the list."
            },
            staleReloaded: {
                ja: "ドキュメントが変更されていたため、一覧を読み込み直しました。もう一度操作してください",
                en: "The document had changed, so the list was reloaded. Please try again."
            },
            notWired: {
                ja: "この操作は次のステップで有効化されます（現在は準備中）",
                en: "This action will be enabled in a later step."
            }
        }
    };

    // 数値＋単位をローカライズ付きで整形
    function withUnit(value, unitKey) {
        return (uiLang === 'ja')
            ? (value + getLabel(unitKey))
            : (value + " " + getLabel(unitKey));
    }

    // alert / status 用に「ラベル：値+単位」を 1 行で組み立てる
    function kvLine(labelKey, value, unitKey) {
        var sep = (uiLang === 'ja' ? '：' : ': ');
        var valueText = unitKey ? withUnit(value, unitKey) : String(value);
        return getLabel(labelKey) + sep + valueText;
    }

    // ステータスコードから表示用ラベル・アイコン・正常判定を返す（worker はコードのみ返す）
    function statusDisplay(statusCode) {
        if (statusCode === "broken") return { status: getLabel('label.statusBroken'), statusIcon: "⚠", isLinkOk: false };
        if (statusCode === "update") return { status: getLabel('label.statusUpdate'), statusIcon: "⟳", isLinkOk: false };
        if (statusCode === "embedded") return { status: getLabel('label.statusEmbedded'), statusIcon: "▣", isLinkOk: true };
        return { status: getLabel('label.statusOk'), statusIcon: "✓", isLinkOk: true };
    }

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
    // パレット側 純粋ヘルパー / Palette-side pure helpers（DOM を触らない）
    // =========================================

    function safeRelayout() {
        for (var i = 0; i < arguments.length; i++) {
            var comp = arguments[i];
            if (!comp) continue;
            ignoreError(function () { comp.layout.layout(true); });
        }
    }

    // UI の明暗を判定（uiBrightness > 0.5 で明。取得失敗は暗い側にフォールバック）
    function isLightUI() {
        var b = tryGet(function () { return app.preferences.getRealPreference("uiBrightness"); }, 0);
        return b > 0.5;
    }

    /* ◀ ▶ ボタンの描画色。三角（mark）より枠（frame）を薄くして主張を抑える */
    var ARROW_COLORS = {
        light:         { mark: [0.40, 0.40, 0.40, 1], frame: [0.60, 0.60, 0.60, 1] }, /* #666 / #999 */
        lightDisabled: { mark: [0.72, 0.72, 0.72, 1], frame: [0.82, 0.82, 0.82, 1] },
        dark:          { mark: [0.65, 0.65, 0.65, 1], frame: [0.45, 0.45, 0.45, 1] },
        darkDisabled:  { mark: [0.38, 0.38, 0.38, 1], frame: [0.30, 0.30, 0.30, 1] }
    };

    // ボタン面に三角形（◀ / ▶）を onDraw で自前描画する。
    // フォントグリフに依存せず、枠＋塗り三角をベクターで描く。direction: -1=左, +1=右
    function attachArrowDraw(btn, direction) {
        btn.text = "";
        btn.onDraw = function () {
            var g = this.graphics;
            var w = this.size[0], h = this.size[1];
            if (!w || !h) return;
            var scheme = isLightUI()
                ? (this.enabled ? ARROW_COLORS.light : ARROW_COLORS.lightDisabled)
                : (this.enabled ? ARROW_COLORS.dark : ARROW_COLORS.darkDisabled);
            var pen = g.newPen(g.PenType.SOLID_COLOR, scheme.frame, 1);
            var brush = g.newBrush(g.BrushType.SOLID_COLOR, scheme.mark);

            // 枠
            g.newPath();
            g.moveTo(0.5, 0.5);
            g.lineTo(w - 0.5, 0.5);
            g.lineTo(w - 0.5, h - 0.5);
            g.lineTo(0.5, h - 0.5);
            g.closePath();
            g.strokePath(pen);

            // 三角
            var cx = w / 2, cy = h / 2;
            var half = Math.min(w, h) * 0.26;
            g.newPath();
            if (direction < 0) {
                g.moveTo(cx - half, cy);
                g.lineTo(cx + half, cy - half);
                g.lineTo(cx + half, cy + half);
            } else {
                g.moveTo(cx + half, cy);
                g.lineTo(cx - half, cy - half);
                g.lineTo(cx - half, cy + half);
            }
            g.closePath();
            g.fillPath(brush);
        };
    }

    function tryGet(fn, fallback) {
        try {
            return fn();
        } catch (e) {
            return fallback;
        }
    }

    function ignoreError(fn) {
        try { fn(); } catch (e) { }
    }

    function lastPathSep(path) {
        return Math.max(path.lastIndexOf("/"), path.lastIndexOf("\\"));
    }

    function pathParent(path) {
        if (!path || path === "---") return "";
        var sep = lastPathSep(path);
        return (sep > 0) ? path.substring(0, sep) : "";
    }

    function pathBaseName(path) {
        if (!path || path === "---") return "";
        var sep = lastPathSep(path);
        return (sep >= 0) ? path.substring(sep + 1) : path;
    }

    function toFolderOnly(path) {
        if (!path || path === "---") return path;
        var sep = lastPathSep(path);
        if (sep < 0) return path;
        return path.substring(0, sep + 1);
    }

    /**
     * ホーム直下から「Dropbox」を含むフォルダーを探す。
     * チームフォルダー（「sw Dropbox」など）を優先する。
     * 個人用の「Dropbox」は「~/Dropbox/」として短縮できるため、優先度を下げている。
     * @returns {Folder|null} 見つかったフォルダー。なければnull
     */
    function findDropboxFolder() {
        var homeFolder = Folder("~");
        if (!homeFolder.exists) return null;

        var entryList = tryGet(function () { return homeFolder.getFiles(); }, []);
        var personalFolder = null;
        var teamFolder     = null;

        for (var i = 0; i < entryList.length; i++) {
            var entry = entryList[i];
            if (!(entry instanceof Folder)) continue;

            var entryName = tryGet(function () { return decodeURI(String(entry.name)); }, String(entry.name));
            if (entryName.charAt(0) === ".") continue;
            if (entryName.indexOf("Dropbox") === -1) continue;

            if (entryName === "Dropbox") {
                if (!personalFolder) personalFolder = entry;
            } else if (!teamFolder) {
                teamFolder = entry;
            }
        }
        return teamFolder ? teamFolder : personalFolder;
    }

    /**
     * チームDropboxの中から、メンバーフォルダー（アカウント名のフォルダー）を探す。
     * 直下のサブフォルダーが1つならそれを、共有フォルダーなどが並んでいて複数あるときは、
     * DROPBOX_SKIP_FOLDERS のフォルダーを含むものを選ぶ
     * @param {Folder} dropboxFolder - Dropboxのフォルダー
     * @returns {Folder|null} メンバーフォルダー。1つに決められないときは null
     */
    function findMemberFolder(dropboxFolder) {
        var entryList = tryGet(function () { return dropboxFolder.getFiles(); }, []);
        var subFolders = [];
        for (var i = 0; i < entryList.length; i++) {
            var entry = entryList[i];
            if (!(entry instanceof Folder)) continue;
            if (tryGet(function () { return decodeURI(String(entry.name)); }, String(entry.name)).charAt(0) === ".") continue;
            subFolders.push(entry);
        }
        if (subFolders.length === 1) return subFolders[0];

        var memberFolder = null;
        for (var j = 0; j < subFolders.length; j++) {
            if (!containsSkippedFolder(subFolders[j])) continue;
            if (memberFolder) return null; /* 候補が複数あるときは決めない / ambiguous */
            memberFolder = subFolders[j];
        }
        return memberFolder;
    }

    /**
     * フォルダーの直下に、DROPBOX_SKIP_FOLDERS のフォルダーがあるか判定する
     * @param {Folder} parentFolder - 調べるフォルダー
     * @returns {boolean} ひとつでもあれば true
     */
    function containsSkippedFolder(parentFolder) {
        for (var i = 0; i < DROPBOX_SKIP_FOLDERS.length; i++) {
            if (new Folder(parentFolder.fsName + "/" + DROPBOX_SKIP_FOLDERS[i]).exists) return true;
        }
        return false;
    }

    /**
     * パス表示で省く、Dropboxまでのプレフィックスを決める。
     * 手動指定が空のときは、ホーム直下の「Dropbox」を含むフォルダーを探す。
     * メンバーフォルダーの外（チームの共有フォルダーなど）も短縮できるよう、長いほうから順に並べる
     * @param {string} manualPath - 手動で指定するパス。空文字なら自動検出
     * @returns {string[]} 末尾に「/」を付けたプレフィックス。見つからない場合は空の配列
     */
    function resolveDropboxPrefixes(manualPath) {
        if (manualPath) {
            return [(manualPath.charAt(manualPath.length - 1) === "/") ? manualPath : manualPath + "/"];
        }

        var dropboxFolder = findDropboxFolder();
        if (!dropboxFolder) return [];

        var memberFolder = findMemberFolder(dropboxFolder);
        var dropboxPrefixes = [dropboxFolder.fsName + "/"];
        if (memberFolder) dropboxPrefixes.unshift(memberFolder.fsName + "/");
        return dropboxPrefixes;
    }

    /**
     * Dropboxのマウントパスからの相対パスから、先頭の共有フォルダー名を省く
     * @param {string} relativePath - マウントパスからの相対パス
     * @returns {string} 共有フォルダー名を省いたパス。該当しなければ元のまま
     */
    function stripSkippedFolders(relativePath) {
        for (var i = 0; i < DROPBOX_SKIP_FOLDERS.length; i++) {
            var skipPrefix = DROPBOX_SKIP_FOLDERS[i] + "/";
            if (relativePath.indexOf(skipPrefix) === 0) return relativePath.substring(skipPrefix.length);
        }
        return relativePath;
    }

    /**
     * Dropbox配下のパスから、Dropboxまでのプレフィックスと共有フォルダー名を省く
     * @param {string} fsPath - 元のパス
     * @returns {string|null} 省いたパス。Dropbox配下でなければ null
     */
    function stripDropboxPrefix(fsPath) {
        for (var i = 0; i < DROPBOX_PREFIXES.length; i++) {
            if (fsPath.indexOf(DROPBOX_PREFIXES[i]) === 0) return stripSkippedFolders(fsPath.substring(DROPBOX_PREFIXES[i].length));
        }
        return null;
    }

    function toTildePath(path) {
        if (!path || path === "---") return path;
        var home = tryGet(function () { return Folder("~").fsName; }, "");
        if (home && home.length > 0) {
            if (path === home) return "~";
            if (path.indexOf(home + "/") === 0) return "~" + path.substring(home.length);
            if (path.indexOf(home + "\\") === 0) return "~" + path.substring(home.length);
        }
        return path;
    }

    function formatDisplayPath(absPath, useTilde, useDropbox) {
        if (!absPath || absPath === "---") return absPath;
        var dropboxPath = useDropbox ? stripDropboxPrefix(absPath) : null;
        if (dropboxPath !== null) return dropboxPath;
        if (useTilde) {
            return toTildePath(absPath);
        }
        return absPath;
    }

    function splitFileName(name) {
        var dotIdx = name.lastIndexOf(".");
        if (dotIdx <= 0) {
            return { base: name, ext: "" };
        }
        return {
            base: name.substring(0, dotIdx),
            ext: name.substring(dotIdx)
        };
    }

    function getRealFileName(file) {
        return file.fsName.split(/[\\\/]/).pop();
    }

    function promptNewFileName(originalName, message) {
        var parts = splitFileName(originalName);
        var ext = parts.ext;
        var base = parts.base;

        var msg = message || getLabel('message.promptNewFileName')
            .replace("{ext}", ext || getLabel('label.noExt'))
            .replace("{name}", originalName);
        var input = prompt(msg, base);
        if (input === null) return null;
        input = input.replace(/^\s+|\s+$/g, "");
        if (input === "") return null;

        if (ext && input.length > ext.length &&
            input.substr(input.length - ext.length).toLowerCase() === ext.toLowerCase()) {
            input = input.slice(0, -ext.length);
        }

        return input + ext;
    }

    function formatFileSize(bytes) {
        if (bytes === null || bytes === undefined || isNaN(bytes) || bytes < 0) return "-";
        return (bytes / (1024 * 1024)).toFixed(2);
    }

    function formatFileSizeAuto(bytes) {
        if (bytes === null || bytes === undefined || isNaN(bytes) || bytes < 0) return "-";
        if (bytes < 1024) return bytes + "B";
        if (bytes < 1024 * 1024) return Math.round(bytes / 1024) + "KB";
        if (bytes < 1024 * 1024 * 1024) return (bytes / (1024 * 1024)).toFixed(1) + "MB";
        return (bytes / (1024 * 1024 * 1024)).toFixed(2) + "GB";
    }

    function normalizeFolderPathForCompare(path) {
        if (!path) return "";
        path = String(path).replace(/\\/g, "/");
        path = path.replace(/\/+$/g, "");
        return path;
    }

    // File 操作（存在確認・rename・copy・getFiles）は常駐エンジンでも動くためパレット側で完結できる。
    // DOM を触るのは placedItem.file への代入のみで、そこだけ worker（relinkPairs）へ委譲する。

    // 上書き先がいる場合の処理（確認＋削除）。true=rename 続行可、false=中止
    function prepareRenameOverwrite(oldFile, newFile) {
        if (!newFile.exists) return true;
        if (newFile.fsName.toLowerCase() === oldFile.fsName.toLowerCase()) return true;
        if (!confirm(getLabel('message.confirmOverwrite') + newFile.fsName, true)) return false;
        var removed = tryGet(function () { return newFile.remove(); }, false);
        if (!removed) {
            setStatus(getLabel('message.renameFailed'));
            return false;
        }
        return true;
    }

    // 2 つのファイルを同じものとみなせるか（パスが同じか、大きさと更新日時が同じ。worker の w_isSameFile と同じ判定）
    function isSameFileForCollect(fileA, fileB) {
        if (fileA.fsName === fileB.fsName) return true;
        return tryGet(function () {
            var isSame = (fileA.length === fileB.length && fileA.modified.getTime() === fileB.modified.getTime());
            return isSame;
        }, false);
    }

    // 収集先のファイルを決める。同じ名前の別のファイルがあれば「-1」などの連番を付ける（worker の w_resolveCollectDestination と同じ）
    function resolveCollectDestination(linksFolder, sourceFile) {
        var nameParts = splitFileName(getRealFileName(sourceFile));
        var destFile = new File(linksFolder.fsName + "/" + nameParts.base + nameParts.ext);
        var counter = 1;
        while (destFile.exists && !isSameFileForCollect(destFile, sourceFile)) {
            destFile = new File(linksFolder.fsName + "/" + nameParts.base + "-" + counter + nameParts.ext);
            counter++;
        }
        return destFile;
    }

    // 参照フォルダー内で baseName＋指定拡張子（primary→fallback）のファイルを大小文字無視で探す
    function findReplacementFileByExtension(folder, baseName, primaryExt, fallbackExt) {
        if (!folder || !baseName || !primaryExt) return null;
        var candidateExts = [String(primaryExt).toLowerCase()];
        if (fallbackExt) candidateExts.push(String(fallbackExt).toLowerCase());
        var baseLower = String(baseName).toLowerCase();
        var files;
        try {
            files = folder.getFiles(function (f) { return !(f instanceof Folder); });
        } catch (e) {
            return null;
        }
        if (!files) return null;
        for (var extIdx = 0; extIdx < candidateExts.length; extIdx++) {
            var targetExt = candidateExts[extIdx];
            for (var i = 0; i < files.length; i++) {
                var parts = splitFileName(decodeURI(files[i].name));
                if (!parts.ext) continue;
                if (parts.base.toLowerCase() === baseLower && parts.ext.toLowerCase() === targetExt) {
                    return files[i];
                }
            }
        }
        return null;
    }

    // =========================================
    // BridgeTalk 委譲インフラ / Delegation infrastructure
    // =========================================

    // 再入防止：委譲中に別の委譲を走らせない
    var isBusy = false;
    // worker 常駐済みフラグ（メインエンジンに __LIM を一度だけ送る）
    var workerPersisted = false;

    // 文字列を worker 呼び出し式に安全に埋め込むための JS 文字列リテラル化
    function jsString(s) {
        if (s === null || s === undefined) s = "";
        s = String(s);
        var out = '"';
        for (var i = 0; i < s.length; i++) {
            var c = s.charAt(i);
            var code = s.charCodeAt(i);
            if (c === '"') out += '\\"';
            else if (c === '\\') out += '\\\\';
            else if (c === '\n') out += '\\n';
            else if (c === '\r') out += '\\r';
            else if (c === '\t') out += '\\t';
            else if (code < 32 || code > 126) {
                var h = code.toString(16);
                while (h.length < 4) h = "0" + h;
                out += '\\u' + h;
            } else out += c;
        }
        return out + '"';
    }

    // 整数配列を JS 配列リテラルに
    function jsIntArray(arr) {
        var parts = [];
        for (var i = 0; i < arr.length; i++) parts.push(String(parseInt(arr[i], 10)));
        return "[" + parts.join(",") + "]";
    }

    // worker 関数群を 1 つの IIFE にまとめてメインエンジンへ送る本文を組み立てる。
    // 全ヘルパーを IIFE クロージャ内に置き、$.global.__LIM にエントリだけ公開することで、
    // グローバル関数宣言の永続化に依存せず確実に常駐させる。
    // toString() は関数本体の前後に周辺コメントの断片（閉じ「*/」を欠いたもの）を含めて返すことがある。
    // そのままつなぐと未終端コメントが次の関数を飲み込むため、宣言行から閉じ括弧行までを行単位で抜き出す。
    function sliceFunctionSource(rawSource) {
        var lines = rawSource.replace(/\r\n?/g, "\n").split("\n");
        var first = 0;
        while (first < lines.length && lines[first].indexOf("function ") !== 0) first++;
        if (first >= lines.length) return rawSource; /* 想定外の形式：そのまま返す */
        var last = lines.length - 1;
        while (last > first && !/^\s*\}\s*$/.test(lines[last])) last--;
        return lines.slice(first, last + 1).join("\n");
    }

    function buildWorkerBundle() {
        var src = "$.global.__LIM = (function () {\n";
        for (var i = 0; i < WORKER_FUNCS.length; i++) {
            src += sliceFunctionSource(WORKER_FUNCS[i].toString()) + "\n";
        }
        src += "return { analyze: w_analyze, currentIndex: w_currentIndex, select: w_select, fitArtboard: w_fitArtboard, openLinksPanel: w_openLinksPanel, relinkPairs: w_relinkPairs, embed: w_embed, unembed: w_unembed, verify: w_verify, probeDelete: w_probeDelete, del: w_del, docFolder: w_docFolder, copyText: w_copyText };\n";
        src += "})();";
        return src;
    }

    // メインエンジンへ 1 文を同期送信。結果 body を返す。エラー／タイムアウトは null
    // timeoutSec 省略時は 10 秒（PSD 書き出しなど長い処理は呼び出し側で延ばす）
    // 直近の送信失敗理由（エラー本文／タイムアウト）。失敗時のステータス表示に使う
    var lastBridgeError = "";

    function sendRaw(bodyExpr, timeoutSec) {
        var holder = {};
        var bridge = new BridgeTalk();
        bridge.target = BridgeTalk.appSpecifier;
        bridge.body = "eval(decodeURIComponent(\"" + encodeURIComponent(bodyExpr) + "\"))";
        bridge.onResult = function (msg) { holder.value = msg.body; };
        bridge.onError = function (msg) { holder.error = msg.body; };
        lastBridgeError = "";
        bridge.send(timeoutSec || 10);
        if (holder.hasOwnProperty("error")) {
            lastBridgeError = String(holder.error);
            return null;
        }
        if (!holder.hasOwnProperty("value")) {
            lastBridgeError = "timeout";
            return null;
        }
        return holder.value;
    }

    // worker が未常駐なら常駐させる
    function ensureWorker() {
        if (workerPersisted) return true;
        var r = sendRaw(buildWorkerBundle());
        if (r === null) return false;
        workerPersisted = true;
        return true;
    }

    // 委譲呼び出し：常駐確認 → 呼び出し式送信 → 失敗時は再常駐して 1 度だけリトライ
    // タイムアウトのときは送り直さない（メインエンジンでは処理が続いているため、送り直すと二重に実行される）
    function delegate(callExpr, timeoutSec) {
        if (!ensureWorker()) return null;
        var res = sendRaw(callExpr, timeoutSec);
        if (res === null && lastBridgeError !== "timeout") {
            workerPersisted = false;
            if (!ensureWorker()) return null;
            res = sendRaw(callExpr, timeoutSec);
        }
        return res;
    }

    // 委譲呼び出し（リトライなし）。書き込みを伴う長時間処理は再送すると二重実行になるためこちらを使う
    function delegateOnce(callExpr, timeoutSec) {
        if (!ensureWorker()) return null;
        return sendRaw(callExpr, timeoutSec);
    }

    // "OK\n<json>" / "NODOC" / "ERR\n<msg>" を分解 (最初の \n が区切り)
    function parseWorkerResult(res) {
        if (res === null || res === undefined) return { marker: "ERR", body: lastBridgeError || "no result" };
        var sep = res.indexOf("\n");
        if (sep < 0) return { marker: res, body: "" };
        return { marker: res.substring(0, sep), body: res.substring(sep + 1) };
    }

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

    // =========================================
    // WORKER 関数（メインエンジンで実行）/ Worker functions (run in main engine)
    // toString で連結して送るため：// 行コメント禁止・/* */ のみ・必ずセミコロンで終える。
    // 相互参照は w_ プレフィックス名で行う（同一 IIFE クロージャ内に置かれるため確実）。
    // =========================================

    /* 値を ASCII のみの JSON 文字列に符号化（非 ASCII・制御文字は \\u エスケープ） */
    function w_jsonStr(v) {
        if (v === null || v === undefined) return "null";
        var t = typeof v;
        if (t === "number") { if (isNaN(v) || !isFinite(v)) return "null"; return String(v); }
        if (t === "boolean") { return v ? "true" : "false"; }
        if (t === "string") {
            var out = "\"";
            for (var i = 0; i < v.length; i++) {
                var c = v.charAt(i);
                var code = v.charCodeAt(i);
                if (c === "\"") { out += "\\\""; }
                else if (c === "\\") { out += "\\\\"; }
                else if (code < 32 || code > 126) {
                    var h = code.toString(16);
                    while (h.length < 4) { h = "0" + h; }
                    out += "\\u" + h;
                } else { out += c; }
            }
            return out + "\"";
        }
        if (v instanceof Array) {
            var parts = [];
            for (var j = 0; j < v.length; j++) { parts.push(w_jsonStr(v[j])); }
            return "[" + parts.join(",") + "]";
        }
        var op = [];
        for (var k in v) { if (v.hasOwnProperty(k)) { op.push(w_jsonStr(String(k)) + ":" + w_jsonStr(v[k])); } }
        return "{" + op.join(",") + "}";
    }

    function w_tryGet(fn, fallback) {
        try { return fn(); } catch (e) { return fallback; }
    }

    function w_safeExists(target) {
        return w_tryGet(function () { return !!(target && target.exists); }, false);
    }

    function w_safeProp(obj, key, fallback) {
        return w_tryGet(function () {
            var value = obj[key];
            return (value !== undefined && value !== null && value !== "") ? value : fallback;
        }, fallback);
    }

    function w_readU16BE(bytes, offset) {
        return ((bytes.charCodeAt(offset) & 0xFF) << 8) | (bytes.charCodeAt(offset + 1) & 0xFF);
    }

    function w_readU32BE(bytes, offset) {
        return ((bytes.charCodeAt(offset) & 0xFF) * 16777216) +
            ((bytes.charCodeAt(offset + 1) & 0xFF) << 16) +
            ((bytes.charCodeAt(offset + 2) & 0xFF) << 8) +
            (bytes.charCodeAt(offset + 3) & 0xFF);
    }

    /* ICC プロファイルのバイナリから desc タグ（プロファイル名）を取り出す */
    function w_readIccDesc(iccBuffer) {
        if (!iccBuffer || iccBuffer.length < 132) return "";
        return w_tryGet(function () {
            var tagCount = w_readU32BE(iccBuffer, 128);
            for (var i = 0; i < tagCount; i++) {
                var tagOffset = 132 + i * 12;
                if (tagOffset + 12 > iccBuffer.length) break;
                var tagSignature = iccBuffer.substr(tagOffset, 4);
                if (tagSignature === "desc") {
                    var dataOffset = w_readU32BE(iccBuffer, tagOffset + 4);
                    var dataSize = w_readU32BE(iccBuffer, tagOffset + 8);
                    if (dataOffset + dataSize > iccBuffer.length) return "";
                    var dataType = iccBuffer.substr(dataOffset, 4);
                    if (dataType === "desc") {
                        var asciiCount = w_readU32BE(iccBuffer, dataOffset + 8);
                        if (asciiCount > 0) {
                            var asciiString = iccBuffer.substr(dataOffset + 12, asciiCount);
                            return asciiString.replace(/\0+$/g, "").replace(/\0.*$/g, "");
                        }
                    } else if (dataType === "mluc") {
                        var recordCount = w_readU32BE(iccBuffer, dataOffset + 8);
                        if (recordCount > 0) {
                            var recordOffset = dataOffset + 16;
                            var stringLength = w_readU32BE(iccBuffer, recordOffset + 4);
                            var stringOffset = w_readU32BE(iccBuffer, recordOffset + 8);
                            if (dataOffset + stringOffset + stringLength <= iccBuffer.length && stringLength > 0) {
                                var rawBytes = iccBuffer.substr(dataOffset + stringOffset, stringLength);
                                var decoded = "";
                                for (var byteIdx = 0; byteIdx + 1 < rawBytes.length; byteIdx += 2) {
                                    var codeUnit = ((rawBytes.charCodeAt(byteIdx) & 0xFF) << 8) | (rawBytes.charCodeAt(byteIdx + 1) & 0xFF);
                                    if (codeUnit === 0) break;
                                    decoded += String.fromCharCode(codeUnit);
                                }
                                return decoded;
                            }
                        }
                    }
                    break;
                }
            }
            return "";
        }, "");
    }

    /* PNG IHDR / iCCP / sRGB から幅高さ・カラーモード・ICC 名 */
    function w_readPngImageInfo(binaryFile) {
        var info = { width: null, height: null, colorMode: "", iccDesc: "" };
        binaryFile.seek(16);
        var ihdrBytes = binaryFile.read(10);
        if (ihdrBytes && ihdrBytes.length === 10) {
            info.width = w_readU32BE(ihdrBytes, 0);
            info.height = w_readU32BE(ihdrBytes, 4);
            var colorType = ihdrBytes.charCodeAt(9) & 0xFF;
            if (colorType === 0 || colorType === 4) { info.colorMode = "Grayscale"; }
            else if (colorType === 3) { info.colorMode = "Indexed"; }
            else { info.colorMode = "RGB"; }
        }
        binaryFile.seek(8 + 4 + 4 + 13 + 4);
        for (var chunkIdx = 0; chunkIdx < 32; chunkIdx++) {
            var pngChunkLengthBytes = binaryFile.read(4);
            if (!pngChunkLengthBytes || pngChunkLengthBytes.length < 4) break;
            var chunkLength = w_readU32BE(pngChunkLengthBytes, 0);
            var chunkType = binaryFile.read(4);
            if (!chunkType || chunkType.length < 4) break;
            if (chunkType === "iCCP") {
                var chunkData = binaryFile.read(chunkLength);
                if (chunkData) {
                    var nullIndex = chunkData.indexOf("\0");
                    if (nullIndex > 0) { info.iccDesc = chunkData.substring(0, nullIndex); }
                }
                break;
            } else if (chunkType === "sRGB") {
                info.iccDesc = "sRGB IEC61966-2.1";
                break;
            } else if (chunkType === "IDAT" || chunkType === "IEND") {
                break;
            } else {
                binaryFile.seek(binaryFile.tell() + chunkLength + 4);
            }
        }
        return info;
    }

    /* JPEG SOFn / APP2(ICC) から幅高さ・コンポーネント数・ICC */
    function w_readJpegImageInfo(binaryFile) {
        var info = { width: null, height: null, colorMode: "", iccDesc: "" };
        binaryFile.seek(2);
        var iccPieces = {};
        var iccTotalPieces = 0;
        var componentCount = 0;
        for (var markerIdx = 0; markerIdx < 64; markerIdx++) {
            var markerBytes = binaryFile.read(2);
            if (!markerBytes || markerBytes.length < 2) break;
            if ((markerBytes.charCodeAt(0) & 0xFF) !== 0xFF) break;
            var markerCode = markerBytes.charCodeAt(1) & 0xFF;
            if (markerCode === 0xD9 || markerCode === 0xDA) break;
            var segmentLengthBytes = binaryFile.read(2);
            if (!segmentLengthBytes || segmentLengthBytes.length < 2) break;
            var segmentLength = w_readU16BE(segmentLengthBytes, 0);
            var segmentDataLength = segmentLength - 2;
            if (segmentDataLength < 0) break;
            var segmentStart = binaryFile.tell();
            var isSof = (markerCode >= 0xC0 && markerCode <= 0xCF) && markerCode !== 0xC4 && markerCode !== 0xC8 && markerCode !== 0xCC;
            if (isSof) {
                var sofBytes = binaryFile.read(6);
                if (sofBytes && sofBytes.length === 6) {
                    info.height = w_readU16BE(sofBytes, 1);
                    info.width = w_readU16BE(sofBytes, 3);
                    componentCount = sofBytes.charCodeAt(5) & 0xFF;
                }
                binaryFile.seek(segmentStart + segmentDataLength);
            } else if (markerCode === 0xE2) {
                var appSegmentHeader = binaryFile.read(14);
                if (appSegmentHeader && appSegmentHeader.length === 14 && appSegmentHeader.substring(0, 12) === "ICC_PROFILE\0") {
                    var sequenceNumber = appSegmentHeader.charCodeAt(12) & 0xFF;
                    var totalPieces = appSegmentHeader.charCodeAt(13) & 0xFF;
                    iccTotalPieces = totalPieces;
                    var pieceLength = segmentDataLength - 14;
                    if (pieceLength > 0) { iccPieces[sequenceNumber] = binaryFile.read(pieceLength); }
                    else { binaryFile.seek(segmentStart + segmentDataLength); }
                } else {
                    binaryFile.seek(segmentStart + segmentDataLength);
                }
            } else {
                binaryFile.seek(segmentStart + segmentDataLength);
            }
        }
        if (componentCount === 1) { info.colorMode = "Grayscale"; }
        else if (componentCount === 4) { info.colorMode = "CMYK"; }
        else if (componentCount > 0) { info.colorMode = "RGB"; }
        if (iccTotalPieces > 0) {
            var iccData = "";
            var allPiecesReceived = true;
            for (var pieceIdx = 1; pieceIdx <= iccTotalPieces; pieceIdx++) {
                if (!iccPieces[pieceIdx]) { allPiecesReceived = false; break; }
                iccData += iccPieces[pieceIdx];
            }
            if (allPiecesReceived && iccData.length > 0) { info.iccDesc = w_readIccDesc(iccData); }
        }
        return info;
    }

    /* PSD ヘッダ / Image Resources(0x040F) から幅高さ・modeCode・ICC */
    function w_readPsdImageInfo(binaryFile) {
        var info = { width: null, height: null, colorMode: "", iccDesc: "" };
        binaryFile.seek(14);
        var psdDimsBytes = binaryFile.read(8);
        if (psdDimsBytes && psdDimsBytes.length === 8) {
            info.height = w_readU32BE(psdDimsBytes, 0);
            info.width = w_readU32BE(psdDimsBytes, 4);
        }
        var depthModeBytes = binaryFile.read(4);
        if (depthModeBytes && depthModeBytes.length === 4) {
            var modeCode = w_readU16BE(depthModeBytes, 2);
            if (modeCode === 0) { info.colorMode = "Bitmap"; }
            else if (modeCode === 1) { info.colorMode = "Grayscale"; }
            else if (modeCode === 2) { info.colorMode = "Indexed"; }
            else if (modeCode === 3) { info.colorMode = "RGB"; }
            else if (modeCode === 4) { info.colorMode = "CMYK"; }
            else if (modeCode === 7) { info.colorMode = "Multichannel"; }
            else if (modeCode === 8) { info.colorMode = "Duotone"; }
            else if (modeCode === 9) { info.colorMode = "Lab"; }
        }
        var colorModeDataLengthBytes = binaryFile.read(4);
        if (!colorModeDataLengthBytes || colorModeDataLengthBytes.length < 4) return info;
        var colorModeDataLength = w_readU32BE(colorModeDataLengthBytes, 0);
        var imageResourceStart = 30 + colorModeDataLength;
        binaryFile.seek(imageResourceStart);
        var imageResourceLengthBytes = binaryFile.read(4);
        if (!imageResourceLengthBytes || imageResourceLengthBytes.length < 4) return info;
        var imageResourceLength = w_readU32BE(imageResourceLengthBytes, 0);
        var imageResourceEnd = imageResourceStart + 4 + imageResourceLength;
        while (binaryFile.tell() < imageResourceEnd) {
            var positionBefore = binaryFile.tell();
            var resourceSigBytes = binaryFile.read(4);
            if (!resourceSigBytes || resourceSigBytes.length < 4 || resourceSigBytes !== "8BIM") break;
            var resourceIdBytes = binaryFile.read(2);
            if (!resourceIdBytes || resourceIdBytes.length < 2) break;
            var resourceId = w_readU16BE(resourceIdBytes, 0);
            var nameLengthByte = binaryFile.read(1);
            if (!nameLengthByte) break;
            var nameLength = nameLengthByte.charCodeAt(0) & 0xFF;
            var paddedNameLength = nameLength + 1;
            if (paddedNameLength % 2 !== 0) paddedNameLength++;
            binaryFile.seek(binaryFile.tell() + (paddedNameLength - 1));
            var dataSizeBytes = binaryFile.read(4);
            if (!dataSizeBytes || dataSizeBytes.length < 4) break;
            var dataSize = w_readU32BE(dataSizeBytes, 0);
            var paddedDataSize = (dataSize % 2 === 0) ? dataSize : dataSize + 1;
            if (resourceId === 0x040F) {
                var iccProfileData = binaryFile.read(dataSize);
                if (iccProfileData && iccProfileData.length > 0) { info.iccDesc = w_readIccDesc(iccProfileData); }
                break;
            } else {
                binaryFile.seek(binaryFile.tell() + paddedDataSize);
            }
            if (binaryFile.tell() <= positionBefore) break;
        }
        return info;
    }

    /* 画像ファイルを 1 度開いて寸法・カラーモード・ICC 名を取得。失敗時 null */
    function w_readImageInfo(file) {
        if (!file) return null;
        if (!w_safeExists(file)) return null;
        var binaryFile = new File(file.fsName);
        binaryFile.encoding = "BINARY";
        if (!binaryFile.open("r")) return null;
        var info = null;
        try {
            var signature = binaryFile.read(8);
            if (signature && signature.length >= 4) {
                var b0 = signature.charCodeAt(0) & 0xFF;
                var b1 = signature.charCodeAt(1) & 0xFF;
                var b2 = signature.charCodeAt(2) & 0xFF;
                var b3 = signature.charCodeAt(3) & 0xFF;
                if (b0 === 0x89 && b1 === 0x50 && b2 === 0x4E && b3 === 0x47) { info = w_readPngImageInfo(binaryFile); }
                else if (b0 === 0xFF && b1 === 0xD8) { info = w_readJpegImageInfo(binaryFile); }
                else if (b0 === 0x38 && b1 === 0x42 && b2 === 0x50 && b3 === 0x53) { info = w_readPsdImageInfo(binaryFile); }
            }
        } catch (e) {
            info = null;
        } finally {
            binaryFile.close();
        }
        return info;
    }

    function w_lastPathSep(path) {
        return Math.max(path.lastIndexOf("/"), path.lastIndexOf("\\"));
    }

    function w_pathBaseName(path) {
        if (!path || path === "---") return "";
        var sep = w_lastPathSep(path);
        return (sep >= 0) ? path.substring(sep + 1) : path;
    }

    function w_formatFileSize(bytes) {
        if (bytes === null || bytes === undefined || isNaN(bytes) || bytes < 0) return "-";
        return (bytes / (1024 * 1024)).toFixed(2);
    }

    function w_getEffectivePPI(item, pixelSize) {
        if (!pixelSize) return null;
        var placedWidthPt = w_tryGet(function () { return item.width; }, null);
        var placedHeightPt = w_tryGet(function () { return item.height; }, null);
        if (!placedWidthPt || !placedHeightPt) return null;
        var ppiX = pixelSize.width * 72 / placedWidthPt;
        var ppiY = pixelSize.height * 72 / placedHeightPt;
        /* 回転していると幅・高さは外接枠になるため、行列の回転と拡大率から画像の向きの寸法に戻す / Width and height are the bounding box when rotated; recover the image's own size from the matrix */
        var matrix = w_tryGet(function () { return item.matrix; }, null);
        if (matrix) {
            var scaleX = Math.sqrt(matrix.mValueA * matrix.mValueA + matrix.mValueB * matrix.mValueB);
            var scaleY = Math.sqrt(matrix.mValueC * matrix.mValueC + matrix.mValueD * matrix.mValueD);
            var angle = Math.atan2(matrix.mValueB, matrix.mValueA);
            var cosAbs = Math.abs(Math.cos(angle));
            var sinAbs = Math.abs(Math.sin(angle));
            var widthDenominator = pixelSize.width * scaleX * cosAbs + pixelSize.height * scaleY * sinAbs;
            var heightDenominator = pixelSize.width * scaleX * sinAbs + pixelSize.height * scaleY * cosAbs;
            if (scaleX > 0 && scaleY > 0 && widthDenominator > 0 && heightDenominator > 0) {
                var unitFromWidth = placedWidthPt / widthDenominator;
                var unitFromHeight = placedHeightPt / heightDenominator;
                ppiX = 72 / (unitFromWidth * scaleX);
                ppiY = 72 / (unitFromHeight * scaleY);
            }
        }
        return Math.round((ppiX + ppiY) / 2);
    }

    /* XMP の ISO 8601 日付文字列を Date に変換 */
    function w_parseXmpDate(dateString) {
        if (!dateString) return null;
        var m = String(dateString).match(
            /^\s*(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}))?(?:\.\d+)?\s*(Z|[+\-]\d{2}:?\d{2})?)?/
        );
        if (!m) return null;
        var year = parseInt(m[1], 10);
        var month = parseInt(m[2], 10) - 1;
        var day = parseInt(m[3], 10);
        var hour = m[4] ? parseInt(m[4], 10) : 0;
        var minute = m[5] ? parseInt(m[5], 10) : 0;
        var second = m[6] ? parseInt(m[6], 10) : 0;
        var tz = m[7];
        var parsed;
        if (tz) {
            var offsetMinutes = 0;
            if (tz !== "Z") {
                var sign = (tz.charAt(0) === "-") ? -1 : 1;
                var tzDigits = tz.substring(1).replace(":", "");
                offsetMinutes = sign * (parseInt(tzDigits.substring(0, 2), 10) * 60 + parseInt(tzDigits.substring(2, 4), 10));
            }
            parsed = new Date(Date.UTC(year, month, day, hour, minute, second) - offsetMinutes * 60000);
        } else {
            parsed = new Date(year, month, day, hour, minute, second);
        }
        if (isNaN(parsed.getTime())) return null;
        return parsed;
    }

    function w_isLinkOutOfDate(placedFile, xmpLastModifyDate) {
        if (!w_safeExists(placedFile) || !xmpLastModifyDate) return false;
        var storedDate = w_parseXmpDate(xmpLastModifyDate);
        var currentDate = w_tryGet(function () { return placedFile.modified; }, null);
        if (!storedDate || !currentDate) return false;
        return (currentDate.getTime() - storedDate.getTime()) > 5000;
    }

    /* リンク状態を判定（コードのみ返す。ローカライズはパレット側）*/
    function w_resolveLinkStatus(placedFile, xmpLastModifyDate) {
        if (!w_safeExists(placedFile)) { return { statusCode: "broken", statusIcon: "⚠", isLinkOk: false }; }
        if (w_isLinkOutOfDate(placedFile, xmpLastModifyDate)) { return { statusCode: "update", statusIcon: "⟳", isLinkOk: false }; }
        return { statusCode: "ok", statusIcon: "✓", isLinkOk: true };
    }

    function w_getScaleInfo(item) {
        var matrix = w_tryGet(function () { return item.matrix; }, null);
        if (!matrix) return { scalePct: null, scaleText: "---" };
        var scaleX = Math.sqrt(matrix.mValueA * matrix.mValueA + matrix.mValueB * matrix.mValueB);
        var scaleY = Math.sqrt(matrix.mValueC * matrix.mValueC + matrix.mValueD * matrix.mValueD);
        var scaleXPct = scaleX * 100;
        var scaleYPct = scaleY * 100;
        var averagePct = (scaleXPct + scaleYPct) / 2;
        var scaleText = (Math.abs(scaleXPct - scaleYPct) < 0.1)
            ? scaleXPct.toFixed(1) + "%"
            : scaleXPct.toFixed(1) + "% × " + scaleYPct.toFixed(1) + "%";
        return { scalePct: averagePct, scaleText: scaleText };
    }

    /* mm への換算と表示用の文字列はパレット側（localizeEntry）で行う / mm conversion and display text are done palette-side (localizeEntry) */
    function w_getDimensionsPt(item) {
        var widthPt = w_tryGet(function () { return item.width; }, null);
        var heightPt = w_tryGet(function () { return item.height; }, null);
        if (!widthPt || !heightPt) return { widthPt: null, heightPt: null };
        return { widthPt: widthPt, heightPt: heightPt };
    }

    function w_getArtboardNumber(item, doc) {
        var itemBounds = w_tryGet(function () { return item.visibleBounds; }, null);
        if (!itemBounds) return null;
        var centerX = (itemBounds[0] + itemBounds[2]) / 2;
        var centerY = (itemBounds[1] + itemBounds[3]) / 2;
        var artboards = w_tryGet(function () { return doc.artboards; }, null);
        if (!artboards) return null;
        for (var i = 0; i < artboards.length; i++) {
            var artboardRect = w_tryGet(function () { return artboards[i].artboardRect; }, null);
            if (!artboardRect) continue;
            var xMin = Math.min(artboardRect[0], artboardRect[2]);
            var xMax = Math.max(artboardRect[0], artboardRect[2]);
            var yMin = Math.min(artboardRect[1], artboardRect[3]);
            var yMax = Math.max(artboardRect[1], artboardRect[3]);
            if (centerX >= xMin && centerX <= xMax && centerY >= yMin && centerY <= yMax) { return i + 1; }
        }
        return null;
    }

    /* XMP メタデータからリンク参照情報を収集 */
    function w_collectXmpLinkedRefs(doc) {
        var refs = [];
        var xmp = w_tryGet(function () { return new XML(doc.XMPString); }, null);
        if (!xmp) return refs;
        var paths = w_tryGet(function () { return xmp.xpath("//stRef:filePath"); }, null);
        var dates = w_tryGet(function () { return xmp.xpath("//stRef:lastModifyDate"); }, null);
        if (!paths) return refs;
        for (var i = 0; i < paths.length(); i++) {
            var filePath = paths[i].toString();
            var lastModifyDate = (dates && i < dates.length()) ? dates[i].toString() : "";
            refs.push({ filePath: filePath, fileName: filePath.replace(/^.*[\/\\]/, ""), lastModifyDate: lastModifyDate });
        }
        return refs;
    }

    /* File.name は URI エンコードされているため表示前にデコードする（失敗時は元の文字列）*/
    function w_decodeName(name) {
        if (name === null || name === undefined || name === "") return name;
        return w_tryGet(function () { return decodeURI(String(name)); }, String(name));
    }

    function w_xmpNameKey(name) {
        if (!name) return "";
        var decoded = w_tryGet(function () { return decodeURI(String(name)); }, String(name));
        return decoded.toLowerCase();
    }

    function w_resolveXmpRef(item, positionalRef, xmpByName) {
        var linkedFile = w_tryGet(function () { return item.file; }, null);
        if (linkedFile) {
            var key = w_xmpNameKey(w_safeProp(linkedFile, "name", ""));
            if (key && xmpByName[key]) return xmpByName[key];
        }
        return positionalRef;
    }

    /* 配置アイテムのファイル名を取得（リンク切れ時は XMP 由来名を優先。不明はセンチネル）*/
    function w_getPlacedItemFileName(placedItem, fallbackName, defaultName) {
        var UNKNOWN = "￾UNKNOWN";
        var fileName = defaultName || UNKNOWN;
        var placedFile = w_tryGet(function () { return placedItem.file; }, null);
        if (placedFile) { fileName = w_decodeName(w_safeProp(placedFile, "name", fileName)); }
        if (fileName === UNKNOWN && fallbackName) { fileName = fallbackName; }
        if (fileName === UNKNOWN) { fileName = w_safeProp(placedItem, "name", fileName); }
        return fileName;
    }

    function w_getPlacementFileBasics(item, xmpRef) {
        var UNKNOWN = "￾UNKNOWN";
        var basics = {
            linkedFile: w_tryGet(function () { return item.file; }, null),
            filePath: "---",
            fileName: UNKNOWN,
            fileSize: "---",
            fileSizeBytes: -1,
            statusCode: "broken",
            statusIcon: "⚠",
            isLinkOk: false
        };
        if (basics.linkedFile) {
            basics.fileName = w_decodeName(w_safeProp(basics.linkedFile, "name", basics.fileName));
            basics.filePath = w_safeProp(basics.linkedFile, "fsName", basics.filePath);
            var resolved = w_resolveLinkStatus(basics.linkedFile, xmpRef ? xmpRef.lastModifyDate : "");
            basics.statusCode = resolved.statusCode;
            basics.statusIcon = resolved.statusIcon;
            basics.isLinkOk = resolved.isLinkOk;
            if (w_safeExists(basics.linkedFile)) {
                var byteLength = w_tryGet(function () { return basics.linkedFile.length; }, -1);
                if (byteLength >= 0) {
                    basics.fileSizeBytes = byteLength;
                    basics.fileSize = w_formatFileSize(basics.fileSizeBytes);
                }
            }
        }
        basics.fileName = w_getPlacedItemFileName(item, xmpRef ? xmpRef.fileName : "", basics.fileName);
        if (basics.fileName === UNKNOWN && basics.filePath !== "---") {
            var derivedName = w_pathBaseName(basics.filePath);
            if (derivedName) basics.fileName = derivedName;
        }
        return basics;
    }

    function w_getPlacementGeometry(item, doc) {
        var dimensions = w_getDimensionsPt(item);
        var scaleInfo = w_getScaleInfo(item);
        return {
            artboardNum: w_getArtboardNumber(item, doc),
            widthPt: dimensions.widthPt,
            heightPt: dimensions.heightPt,
            scalePct: scaleInfo.scalePct,
            scaleText: scaleInfo.scaleText
        };
    }

    function w_getPlacementImageMeta(item, linkedFile) {
        var ppi = null;
        var colorSpace = "";
        if (linkedFile) {
            var info = w_tryGet(function () { return w_readImageInfo(linkedFile); }, null);
            if (info) {
                if (info.width && info.height) { ppi = w_getEffectivePPI(item, { width: info.width, height: info.height }); }
                if (info.colorMode) {
                    colorSpace = info.iccDesc ? info.colorMode + "（" + info.iccDesc + "）" : info.colorMode;
                }
            }
        }
        return { ppi: ppi, ppiText: (ppi !== null) ? String(ppi) : "---", colorSpace: colorSpace };
    }

    function w_buildPlacementEntry(item, itemIndex, xmpRef, doc) {
        var basics = w_getPlacementFileBasics(item, xmpRef);
        var geometry = w_getPlacementGeometry(item, doc);
        var imageMeta = w_getPlacementImageMeta(item, basics.linkedFile);
        return {
            kind: "placed",
            itemIndex: itemIndex,
            index: itemIndex + 1,
            fileName: basics.fileName,
            filePath: basics.filePath,
            fileSize: basics.fileSize,
            fileSizeBytes: basics.fileSizeBytes,
            statusIcon: basics.statusIcon,
            statusCode: basics.statusCode,
            isLinkOk: basics.isLinkOk,
            artboardNum: geometry.artboardNum,
            artboards: (geometry.artboardNum !== null) ? String(geometry.artboardNum) : "-",
            widthPt: geometry.widthPt,
            heightPt: geometry.heightPt,
            scalePct: geometry.scalePct,
            scaleText: geometry.scaleText,
            ppi: imageMeta.ppi,
            ppiText: imageMeta.ppiText,
            colorSpace: imageMeta.colorSpace,
            itemSig: w_itemSig(item),
            itemIndices: [itemIndex]
        };
    }

    /* 埋め込みラスターの itemIndex を placedItems と衝突しない値へずらすためのオフセット。
       これ以上なら rasterItems、未満なら placedItems の添字として解決する（w_itemByIndex）*/
    function w_rasterIndexBase() {
        return 1000000;
    }

    /* エンコード済み itemIndex から実アイテムを取得（placedItems / rasterItems を自動判別）*/
    function w_itemByIndex(doc, itemIndex) {
        var base = w_rasterIndexBase();
        if (itemIndex >= base) return doc.rasterItems[itemIndex - base];
        return doc.placedItems[itemIndex];
    }

    /* ドキュメントの識別子（パスか名前と、配置画像・埋め込み画像の数）。一覧を読んだあとの切り替え・追加・削除を見分ける / Document key: path or name plus the item counts, to notice a switch, addition or deletion since the list was read */
    function w_docKey(doc) {
        var docPath = "";
        try { docPath = doc.fullName.fsName; } catch (e) { docPath = ""; }
        if (!docPath) { try { docPath = doc.name; } catch (e2) { docPath = ""; } }
        var placedCount = -1;
        var rasterCount = -1;
        try { placedCount = doc.placedItems.length; } catch (e3) { placedCount = -1; }
        try { rasterCount = doc.rasterItems.length; } catch (e4) { rasterCount = -1; }
        return docPath + "|" + placedCount + "|" + rasterCount;
    }

    /* アイテムの目印（種類と位置）。添字が同じアイテムを指しているかを確かめる / Item signature (type and bounds), to check that an index still points to the same item */
    function w_itemSig(item) {
        var typeName = "";
        var bounds = null;
        try { typeName = String(item.typename); } catch (e) { typeName = ""; }
        try { bounds = item.geometricBounds; } catch (e2) { bounds = null; }
        if (!bounds) return typeName;
        return typeName + ":" + bounds[0].toFixed(2) + "," + bounds[1].toFixed(2) + "," + bounds[2].toFixed(2) + "," + bounds[3].toFixed(2);
    }

    /* 一覧を読んだときと同じドキュメント・同じアイテムかを確かめる。guard が無ければ確かめない / Check that the document and items are the ones the list was read from; no guard means no check */
    function w_checkGuard(doc, guard, indices) {
        if (!guard) return true;
        if (w_docKey(doc) !== guard.docKey) return false;
        for (var i = 0; i < indices.length; i++) {
            var item = null;
            try { item = w_itemByIndex(doc, indices[i]); } catch (e) { item = null; }
            if (!item) return false;
            if (w_itemSig(item) !== guard.sigs[i]) return false;
        }
        return true;
    }

    /* RasterItem.imageColorSpace を表示用文字列へ（リンク側の colorMode 表記に合わせる）*/
    function w_rasterColorSpaceText(item) {
        var raw = w_tryGet(function () { return String(item.imageColorSpace); }, "");
        if (!raw) return "";
        var name = raw.replace(/^.*\./, "");
        if (/^grayscale$/i.test(name)) return "Grayscale";
        if (/^lab$/i.test(name)) return "Lab";
        if (/^rgb$/i.test(name)) return "RGB";
        if (/^cmyk$/i.test(name)) return "CMYK";
        return name;
    }

    /* 埋め込みラスター 1 件分のエントリを組み立てる。
       パス・ファイルサイズ・PPI は埋め込み後に取得手段が無いため "---" 固定 */
    function w_buildEmbeddedEntry(item, rasterIndex, displayIndex, doc, manifestName) {
        var UNKNOWN = "￾UNKNOWN";
        var itemIndex = w_rasterIndexBase() + rasterIndex;
        var geometry = w_getPlacementGeometry(item, doc);
        var fileName = UNKNOWN;
        var sourceFile = w_tryGet(function () { return item.file; }, null);
        if (sourceFile) fileName = w_decodeName(w_safeProp(sourceFile, "name", fileName));
        /* 埋め込み後は item.file を辿れないため、拡張子つきの名前 → リンクパネルと同じ元ファイル名 → 自身の名前の順に拾う
           Without item.file: a name with an extension, then the Links panel's original file name, then the item's own name */
        if (fileName === UNKNOWN) {
            var ownName = w_getImageNameFromItem(item);
            if (ownName && /\.[a-z][a-z0-9]{1,4}\s*$/i.test(ownName)) fileName = ownName;
            else fileName = manifestName || ownName || fileName;
        }
        return {
            kind: "raster",
            itemIndex: itemIndex,
            index: displayIndex,
            fileName: fileName,
            filePath: "---",
            fileSize: "---",
            fileSizeBytes: -1,
            statusIcon: "▣",
            statusCode: "embedded",
            isLinkOk: true,
            artboardNum: geometry.artboardNum,
            artboards: (geometry.artboardNum !== null) ? String(geometry.artboardNum) : "-",
            widthPt: geometry.widthPt,
            heightPt: geometry.heightPt,
            scalePct: geometry.scalePct,
            scaleText: geometry.scaleText,
            ppi: null,
            ppiText: "---",
            colorSpace: w_rasterColorSpaceText(item),
            itemSig: w_itemSig(item),
            itemIndices: [itemIndex]
        };
    }

    /* ドキュメント内の埋め込みラスターを収集（リンク画像は PlacedItem 側で扱う）*/
    function w_collectEmbeddedEntries(doc, displayIndexOffset) {
        var entries = [];
        var rasters = w_tryGet(function () { return doc.rasterItems; }, null);
        if (!rasters) return entries;
        var orderedNames = w_tryGet(function () { return w_getEmbeddedNamesInRasterOrder(doc); }, []);
        for (var i = 0; i < rasters.length; i++) {
            var raster = rasters[i];
            var isEmbedded = w_tryGet(function () { return raster.embedded; }, true);
            if (isEmbedded === false) continue;
            entries.push(w_buildEmbeddedEntry(raster, i, displayIndexOffset + entries.length + 1, doc, orderedNames[i] || ""));
        }
        return entries;
    }

    /* XMP マニフェストのうち埋め込み（EmbedByReference）の元ファイル名を、並びを保ったまま返す（重複も残す）。
       リンクパネルが埋め込み画像に出す名前はここにある / The Links panel's names for embedded images, in order, duplicates kept */
    function w_getEmbeddedManifestNames(doc) {
        var names = [];
        var xmpText = w_tryGet(function () { return String(doc.XMPString); }, "");
        var start = xmpText.indexOf("<xmpMM:Manifest");
        if (start < 0) return names;
        var end = xmpText.indexOf("</xmpMM:Manifest>", start);
        if (end < 0) return names;
        var chunks = xmpText.substring(start, end).split("</rdf:li>");
        for (var i = 0; i < chunks.length; i++) {
            var linkForm = chunks[i].match(/linkForm(?:>|=")([^<"]*)/);
            var filePath = chunks[i].match(/filePath(?:>|=")([^<"]*)/);
            if (!linkForm || !filePath || linkForm[1] !== "EmbedByReference") continue;
            var pathText = filePath[1].replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, "\"").replace(/&apos;/g, "'").replace(/&amp;/g, "&");
            names.push(w_decodeName(pathText).replace(/^.*[\/\\]/, ""));
        }
        return names;
    }

    /* マニフェストの埋め込みの名前を doc.rasterItems の添字に対応づけて返す。対応が確かでなければ null。
       - 件数が rasterItems と一致すること（ラスタライズ等でできた画像があると一致しない）
       - 拡張子つきの名前を持つ画像は、同じ位置の名前と一致すること
       - 未保存のドキュメントでは、少なくとも 1 件が一致して並びを確かめられること
       Map the names to doc.rasterItems indices; null when the match is uncertain */
    function w_getManifestNamesInRasterOrder(doc) {
        var manifestNames = w_getEmbeddedManifestNames(doc);
        var rasters = doc.rasterItems;
        if (manifestNames.length === 0 || manifestNames.length !== rasters.length) return null;
        var hasExtension = /\.[a-z][a-z0-9]{1,4}\s*$/i;
        var matchedCount = 0;
        for (var i = 0; i < rasters.length; i++) {
            var ownName = String(w_getImageNameFromItem(rasters[i]) || "").replace(/\s+$/, "").toLowerCase();
            var manifestName = manifestNames[i].toLowerCase();
            if (ownName === "") continue;
            if (hasExtension.test(ownName)) {
                /* 拡張子つきの名前が 1 件でも食い違えば並びが変わっている / Any mismatch means the order changed */
                if (ownName !== manifestName) return null;
                matchedCount++;
            } else if (ownName === manifestName.replace(hasExtension, "")) {
                /* 拡張子のないレイヤー名（Illustrator の既定名）が一致するときも確かめられたとみなす / A matching default layer name also confirms */
                matchedCount++;
            }
        }
        var isSaved = w_tryGet(function () { return doc.saved; }, false);
        if (!isSaved && matchedCount === 0) return null;
        return manifestNames;
    }

    /* 埋め込み画像の名前の控え（ドキュメントごと、uuid → 名前）。メインエンジンの $.global に置き、委譲をまたいで残す。
       埋め込み解除で画像が減ると、保存するまで XMP マニフェストと件数が合わなくなるため、残りの画像の名前はここから引く
       Per-document cache (uuid -> name) kept in the main engine; after an unembed the manifest no longer matches until saved */
    function w_embeddedNameCache(doc) {
        if (!$.global.__LIM_EMBED_NAMES) $.global.__LIM_EMBED_NAMES = {};
        var store = $.global.__LIM_EMBED_NAMES;
        var docPath = w_tryGet(function () { return doc.fullName.fsName; }, "");
        if (!docPath) docPath = w_tryGet(function () { return doc.name; }, "");
        if (!store.hasOwnProperty(docPath)) store[docPath] = {};
        return store[docPath];
    }

    /* doc.rasterItems の添字ごとの元ファイル名（不明は ""）。マニフェストと対応がとれたら控えを更新し、とれなければ控えから引く
       Names per rasterItems index ("" when unknown): refresh the cache when the manifest matches, otherwise read the cache */
    function w_getEmbeddedNamesInRasterOrder(doc) {
        var rasters = doc.rasterItems;
        var cache = w_embeddedNameCache(doc);
        var manifestNames = w_tryGet(function () { return w_getManifestNamesInRasterOrder(doc); }, null);
        var names = [];
        for (var i = 0; i < rasters.length; i++) {
            var raster = rasters[i];
            var uuid = w_tryGet(function () { return String(raster.uuid); }, "");
            if (manifestNames) {
                names.push(manifestNames[i]);
                if (uuid) cache[uuid] = manifestNames[i];
            } else {
                names.push((uuid && cache.hasOwnProperty(uuid)) ? cache[uuid] : "");
            }
        }
        return names;
    }

    function w_getLinkGroupKey(info) {
        /* 名前が分かる埋め込み画像は、同じ名前どうしをまとめる / Embedded images with a known name group by that name */
        if (info.kind === "raster") {
            if (info.fileName && info.fileName !== "￾UNKNOWN") return "__embedded__:" + String(info.fileName).toLowerCase();
            return "__embedded__#" + info.itemIndex;
        }
        if (info.filePath && info.filePath !== "---") return info.filePath;
        return "__broken__#" + info.itemIndex + "#" + (info.fileName || "");
    }

    function w_assignFileCounts(linkInfoList) {
        var countMap = {};
        for (var i = 0; i < linkInfoList.length; i++) {
            var key = w_getLinkGroupKey(linkInfoList[i]);
            countMap[key] = (countMap[key] || 0) + 1;
        }
        for (var j = 0; j < linkInfoList.length; j++) {
            linkInfoList[j].fileCount = countMap[w_getLinkGroupKey(linkInfoList[j])];
        }
    }

    function w_dedupeByFile(linkInfoList) {
        var uniqueList = [];
        var keyToEntry = {};
        for (var di = 0; di < linkInfoList.length; di++) {
            var dedupInfo = linkInfoList[di];
            var dedupKey = w_getLinkGroupKey(dedupInfo);
            if (keyToEntry[dedupKey]) {
                keyToEntry[dedupKey].itemIndices.push(dedupInfo.itemIndex);
                if (dedupInfo.artboardNum !== null) { keyToEntry[dedupKey].artboardSet[dedupInfo.artboardNum] = true; }
            } else {
                var artboardSet = {};
                if (dedupInfo.artboardNum !== null) artboardSet[dedupInfo.artboardNum] = true;
                var entry = {
                    index: uniqueList.length + 1,
                    kind: dedupInfo.kind,
                    fileName: dedupInfo.fileName,
                    filePath: dedupInfo.filePath,
                    fileSize: dedupInfo.fileSize,
                    fileSizeBytes: dedupInfo.fileSizeBytes,
                    statusIcon: dedupInfo.statusIcon,
                    statusCode: dedupInfo.statusCode,
                    isLinkOk: dedupInfo.isLinkOk,
                    fileCount: dedupInfo.fileCount,
                    artboardNum: dedupInfo.artboardNum,
                    artboardSet: artboardSet,
                    widthPt: dedupInfo.widthPt,
                    heightPt: dedupInfo.heightPt,
                    scalePct: dedupInfo.scalePct,
                    scaleText: dedupInfo.scaleText,
                    ppi: dedupInfo.ppi,
                    ppiText: dedupInfo.ppiText,
                    colorSpace: dedupInfo.colorSpace,
                    itemIndices: [dedupInfo.itemIndex]
                };
                keyToEntry[dedupKey] = entry;
                uniqueList.push(entry);
            }
        }
        for (var ui = 0; ui < uniqueList.length; ui++) {
            var uniqueEntry = uniqueList[ui];
            var artboardNumbers = [];
            for (var abKey in uniqueEntry.artboardSet) {
                if (uniqueEntry.artboardSet.hasOwnProperty(abKey)) artboardNumbers.push(parseInt(abKey, 10));
            }
            artboardNumbers.sort(function (a, b) { return a - b; });
            uniqueEntry.artboards = (artboardNumbers.length > 0) ? artboardNumbers.join(", ") : "-";
            uniqueEntry.artboardNum = (artboardNumbers.length > 0) ? artboardNumbers[0] : null;
        }
        return uniqueList;
    }

    function w_collectLinkInfo(doc, placedItems) {
        var xmpRefs = w_collectXmpLinkedRefs(doc);
        var xmpByName = {};
        for (var r = 0; r < xmpRefs.length; r++) {
            var nameKey = w_xmpNameKey(xmpRefs[r].fileName);
            if (nameKey && !xmpByName[nameKey]) xmpByName[nameKey] = xmpRefs[r];
        }
        var linkInfoList = [];
        for (var i = 0; i < placedItems.length; i++) {
            var effectiveRef = w_resolveXmpRef(placedItems[i], xmpRefs[i] || null, xmpByName);
            linkInfoList.push(w_buildPlacementEntry(placedItems[i], i, effectiveRef, doc));
        }
        /* 埋め込み画像はリンクの後ろに続けて並べる（以降の集計・重複統合は同じ経路を通す）*/
        var embeddedEntries = w_collectEmbeddedEntries(doc, linkInfoList.length);
        for (var e = 0; e < embeddedEntries.length; e++) linkInfoList.push(embeddedEntries[e]);
        w_assignFileCounts(linkInfoList);
        var uniqueList = w_dedupeByFile(linkInfoList);
        return { linkInfoList: linkInfoList, uniqueList: uniqueList };
    }

    /* selection から単一 PlacedItem を抽出（クリップグループ配下に 1 つだけの場合も対応）*/
    function w_pickSinglePlacedItem(selection) {
        if (!selection || selection.length !== 1) return null;
        var topItem = selection[0];
        if (!topItem) return null;
        var typeName = w_tryGet(function () { return topItem.typename; }, "");
        if (typeName === "PlacedItem") return topItem;
        if (typeName !== "GroupItem") return null;
        var found = null;
        var multiple = false;
        function visit(group) {
            if (multiple) return;
            var children = w_tryGet(function () { return group.pageItems; }, null);
            if (!children) return;
            for (var i = 0; i < children.length; i++) {
                var child = children[i];
                var childTypeName = w_tryGet(function () { return child.typename; }, "");
                if (childTypeName === "PlacedItem") {
                    if (found) { multiple = true; return; }
                    found = child;
                } else if (childTypeName === "GroupItem") {
                    visit(child);
                    if (multiple) return;
                }
            }
        }
        visit(topItem);
        return (found && !multiple) ? found : null;
    }

    /* 選択オブジェクトを画面いっぱいにズーム・センタリング */
    function w_zoomToSelection(doc) {
        var selection = doc.selection;
        if (!selection || selection.length === 0) return;
        var firstBounds = selection[0].visibleBounds;
        var minL = firstBounds[0], maxT = firstBounds[1], maxR = firstBounds[2], minB = firstBounds[3];
        for (var i = 1; i < selection.length; i++) {
            var bounds = selection[i].visibleBounds;
            if (bounds[0] < minL) minL = bounds[0];
            if (bounds[1] > maxT) maxT = bounds[1];
            if (bounds[2] > maxR) maxR = bounds[2];
            if (bounds[3] < minB) minB = bounds[3];
        }
        var centerX = (minL + maxR) / 2;
        var centerY = (maxT + minB) / 2;
        var selectionWidth = Math.max(maxR - minL, 1);
        var selectionHeight = Math.max(maxT - minB, 1);
        var view = doc.views[0];
        var viewBounds = view.bounds;
        var viewWidth = Math.abs(viewBounds[2] - viewBounds[0]);
        var viewHeight = Math.abs(viewBounds[1] - viewBounds[3]);
        var margin = 1.2;
        var zoomX = view.zoom * viewWidth / (selectionWidth * margin);
        var zoomY = view.zoom * viewHeight / (selectionHeight * margin);
        var newZoom = Math.min(zoomX, zoomY);
        if (newZoom < 0.03125) newZoom = 0.03125;
        if (newZoom > 64) newZoom = 64;
        view.zoom = newZoom;
        view.centerPoint = [centerX, centerY];
    }

    /* 指定アートボードをアクティブにしてビューをフィット */
    function w_fitViewToArtboard(doc, abIndex) {
        doc.artboards.setActiveArtboardIndex(abIndex);
        var rect = doc.artboards[abIndex].artboardRect;
        var centerX = (rect[0] + rect[2]) / 2;
        var centerY = (rect[1] + rect[3]) / 2;
        var view = doc.views[0];
        view.centerPoint = [centerX, centerY];
        var viewWidth = Math.abs(view.bounds[2] - view.bounds[0]);
        var viewHeight = Math.abs(view.bounds[1] - view.bounds[3]);
        var artboardWidth = Math.abs(rect[2] - rect[0]);
        var artboardHeight = Math.abs(rect[1] - rect[3]);
        var zoomX = view.zoom * viewWidth / artboardWidth;
        var zoomY = view.zoom * viewHeight / artboardHeight;
        view.zoom = Math.min(zoomX, zoomY) * 0.9;
    }

    /* ===== 委譲エントリポイント / Delegated entry points ===== */

    /* 全配置画像を解析し、entries / unique / artboards / preIndex を JSON で返す */
    /* 単独選択されている配置画像／埋め込み画像の itemIndex を返す。該当なしは -1 */
    function w_findSelectedItemIndex(doc) {
        var placed = doc.placedItems;
        var pre = -1;
        var sel = w_tryGet(function () { return doc.selection; }, null);
        var single = w_pickSinglePlacedItem(sel);
        if (single) {
            for (var s = 0; s < placed.length; s++) { if (placed[s] === single) { pre = s; break; } }
            if (pre < 0) {
                var sb = w_tryGet(function () { return single.geometricBounds; }, null);
                if (sb) {
                    for (var t = 0; t < placed.length; t++) {
                        var cb = w_tryGet(function () { return placed[t].geometricBounds; }, null);
                        if (cb && cb[0] === sb[0] && cb[1] === sb[1] && cb[2] === sb[2] && cb[3] === sb[3]) { pre = t; break; }
                    }
                }
            }
        }
        /* 埋め込みラスターが単独選択されている場合はそちらを対象にする */
        if (pre < 0 && sel && sel.length === 1) {
            var selTypeName = w_tryGet(function () { return sel[0].typename; }, "");
            if (selTypeName === "RasterItem") {
                var rasters = w_tryGet(function () { return doc.rasterItems; }, null);
                if (rasters) {
                    for (var r = 0; r < rasters.length; r++) {
                        if (rasters[r] === sel[0]) { pre = w_rasterIndexBase() + r; break; }
                    }
                }
            }
        }
        return pre;
    }

    function w_analyze() {
        try {
            if (app.documents.length === 0) return "NODOC";
            var doc = app.activeDocument;
            var collected = w_collectLinkInfo(doc, doc.placedItems);
            var abs = [];
            for (var a = 0; a < doc.artboards.length; a++) { abs.push(w_safeProp(doc.artboards[a], "name", "")); }
            var payload = {
                docOpen: true,
                docKey: w_docKey(doc),
                artboards: abs,
                preIndex: w_findSelectedItemIndex(doc),
                entries: collected.linkInfoList,
                unique: collected.uniqueList
            };
            return "OK\n" + w_jsonStr(payload);
        } catch (e) {
            return "ERR\n" + e;
        }
    }

    /* カンバスで単独選択されている画像の itemIndex を返す（カンバス→一覧の逆同期用） */
    function w_currentIndex() {
        try {
            if (app.documents.length === 0) return "NODOC";
            var doc = app.activeDocument;
            return "OK\n" + w_jsonStr({ index: w_findSelectedItemIndex(doc), docKey: w_docKey(doc) });
        } catch (e) {
            return "ERR\n" + e;
        }
    }

    /* itemIndex 配列に対応する配置画像／埋め込み画像をカンバス上で選択＆ズーム */
    function w_select(indices, guard) {
        try {
            if (app.documents.length === 0) return "NODOC";
            var doc = app.activeDocument;
            if (!w_checkGuard(doc, guard, indices)) return "STALE";
            var items = [];
            for (var i = 0; i < indices.length; i++) {
                w_tryGet(function () { items.push(w_itemByIndex(doc, indices[i])); return 1; }, 0);
            }
            var selectItems = function () {
                doc.selection = null;
                var selectedCount = 0;
                for (var k = 0; k < items.length; k++) {
                    selectedCount += w_tryGet(function () { items[k].selected = true; return 1; }, 0);
                }
                return selectedCount;
            };
            /* 編集モードの外の画像は選択できないので、編集モードを抜けて選び直す / Art outside isolation mode cannot be selected: leave it and try again */
            if (selectItems() < items.length) {
                w_exitIsolationMode();
                selectItems();
            }
            w_zoomToSelection(doc);
            app.redraw();
            return "OK";
        } catch (e) {
            return "ERR\n" + e;
        }
    }

    /* 0 始まりアートボード番号にビューをフィット */
    function w_fitArtboard(ab0) {
        try {
            if (app.documents.length === 0) return "NODOC";
            var doc = app.activeDocument;
            if (ab0 < 0 || ab0 >= doc.artboards.length) return "OK";
            w_fitViewToArtboard(doc, ab0);
            app.redraw();
            return "OK";
        } catch (e) {
            return "ERR\n" + e;
        }
    }

    /* ［リンク］パネルを開く */
    function w_openLinksPanel() {
        try {
            app.executeMenuCommand("Adobe LinkPalette Menu Item");
            return "OK";
        } catch (e) {
            return "ERR\n" + e;
        }
    }

    /* 編集モード（グループの分離）を抜ける。編集モードの外にある画像は「編集できないアート」レイヤーに入り、選択できないため。
       編集モードでないときは何も起きない。抜けると placedItems・rasterItems の並びが変わるので、参照を確保してから呼ぶ
       Leave isolation mode: art outside it sits in a locked pseudo layer and cannot be selected. A no-op when not isolated.
       The item order changes on exit, so take the references first */
    function w_exitIsolationMode() {
        w_tryGet(function () { app.executeMenuCommand("exitFocus"); return 1; }, 0);
    }

    /* PlacedItem の祖先から最も近いクリップグループ（clipped===true）を返す。無ければ null */
    function w_findEnclosingClipGroup(item) {
        var ancestor = w_tryGet(function () { return item.parent; }, null);
        while (ancestor) {
            var typeName = w_tryGet(function () { return ancestor.typename; }, "");
            if (typeName !== "GroupItem") return null;
            var clipped = w_tryGet(function () { return ancestor.clipped; }, false);
            if (clipped) return ancestor;
            ancestor = w_tryGet(function () { return ancestor.parent; }, null);
        }
        return null;
    }

    /* [index, path] のペア配列に沿って placedItem のリンク先を差し替え。counts を返す。
       埋め込み画像（エンコード済み index）は再リンクできないため失敗として数える */
    function w_relinkPairs(pairs, guard) {
        try {
            if (app.documents.length === 0) return "NODOC";
            var doc = app.activeDocument;
            var pairIndices = [];
            for (var pi = 0; pi < pairs.length; pi++) pairIndices.push(pairs[pi][0]);
            if (!w_checkGuard(doc, guard, pairIndices)) return "STALE";
            var placed = doc.placedItems;
            var success = 0, failed = 0;
            for (var i = 0; i < pairs.length; i++) {
                if (pairs[i][0] >= w_rasterIndexBase()) { failed++; continue; }
                try {
                    placed[pairs[i][0]].file = new File(pairs[i][1]);
                    success++;
                } catch (e) {
                    failed++;
                }
            }
            app.redraw();
            return "OK\n" + w_jsonStr({ success: success, failed: failed, total: pairs.length });
        } catch (e2) {
            return "ERR\n" + e2;
        }
    }

    /*
     * art item 配下の RasterItem を再帰的に集める（クリップグループの中も辿る）。
     * @param {object} item - PageItem（RasterItem / GroupItem など）
     * @param {Array<RasterItem>} results - 収集先の配列
     * @returns {void}
     */
    function w_collectRasterItems(item, results) {
        var typeName = w_tryGet(function () { return item.typename; }, "");
        if (typeName === "RasterItem") { results.push(item); return; }
        if (typeName !== "GroupItem") return;
        var children = w_tryGet(function () { return item.pageItems; }, null);
        if (!children) return;
        for (var i = 0; i < children.length; i++) w_collectRasterItems(children[i], results);
    }

    /*
     * 埋め込み直後（選択中）のラスターに元リンクのファイル名を拡張子つきで付ける。
     * Illustrator の既定名は拡張子を落とすため、一覧表示と埋め込み解除の名前復元がこれに依存する。
     * ただし親グループが既に同じ名前を持つ場合は付けない（レイヤーパネルで同名が親子に並ぶため）。
     * ラスターが複数に分かれた場合は取り違えるため何もしない。
     */
    function w_nameEmbeddedRaster(doc, linkName) {
        if (!linkName) return;
        var rasters = [];
        w_tryGet(function () {
            var selection = doc.selection;
            for (var i = 0; i < selection.length; i++) w_collectRasterItems(selection[i], rasters);
            return 1;
        }, 0);
        if (rasters.length !== 1) return;
        var raster = rasters[0];
        if (w_safeProp(raster, "name", "") === linkName) return;
        var parentItem = w_tryGet(function () { return raster.parent; }, null);
        var parentIsGroup = !!parentItem && w_tryGet(function () { return parentItem.typename; }, "") === "GroupItem";
        /* 親グループ名は w_getImageNameFromItem が拾うため、ラスターが1つだけのグループなら付け直さない */
        if (parentIsGroup &&
            w_safeProp(parentItem, "name", "") === linkName &&
            w_tryGet(function () { return parentItem.rasterItems.length; }, 0) === 1) return;
        w_tryGet(function () { raster.name = linkName; return 1; }, 0);
    }

    /* グループ内のクリッピングパス（マスク）を返す。無ければ null */
    function w_findClippingPath(group) {
        var items = w_tryGet(function () { return group.pageItems; }, null);
        if (!items) return null;
        for (var i = 0; i < items.length; i++) {
            var item = items[i];
            if (w_tryGet(function () { return item.typename; }, "") !== "PathItem") continue;
            if (w_tryGet(function () { return item.clipping; }, false)) return item;
        }
        return null;
    }

    /* マスクがグループ内の他アイテムを覆いきっている（＝実際にはトリミングしていない）か */
    function w_clipCoversItems(group, maskPath) {
        var maskBounds = w_tryGet(function () { return maskPath.geometricBounds; }, null);
        if (!maskBounds) return false;
        var items = w_tryGet(function () { return group.pageItems; }, null);
        if (!items) return false;
        var tolerance = 0.5;
        for (var i = 0; i < items.length; i++) {
            var item = items[i];
            if (item === maskPath) continue;
            var itemBounds = w_tryGet(function () { return item.geometricBounds; }, null);
            if (!itemBounds) return false;
            if (itemBounds[0] < maskBounds[0] - tolerance) return false;
            if (itemBounds[1] > maskBounds[1] + tolerance) return false;
            if (itemBounds[2] > maskBounds[2] + tolerance) return false;
            if (itemBounds[3] < maskBounds[3] - tolerance) return false;
        }
        return true;
    }

    /* 埋め込みで生じたグループを DOM 操作で解除し、中身を選択状態にする。
       Illustrator は埋め込んだラスターをロックするため executeMenuCommand("ungroup") は効かない。
       クリップグループの場合、マスクが実際にトリミングしているなら見た目が変わるのでグループのまま残す。*/
    function w_releaseEmbeddedGroup(doc, group) {
        if (!group || w_tryGet(function () { return group.typename; }, "") !== "GroupItem") return false;
        var maskPath = null;
        if (w_tryGet(function () { return group.clipped; }, false)) {
            maskPath = w_findClippingPath(group);
            if (!maskPath || !w_clipCoversItems(group, maskPath)) return false;
            w_tryGet(function () { group.clipped = false; return 1; }, 0);
            w_tryGet(function () { maskPath.remove(); return 1; }, 0);
        }
        var moved = [];
        var guard = 0;
        while (w_tryGet(function () { return group.pageItems.length; }, 0) > 0 && guard++ < 1000) {
            var child = group.pageItems[0];
            w_tryGet(function () { child.locked = false; return 1; }, 0);
            w_tryGet(function () { child.hidden = false; return 1; }, 0);
            if (!w_tryGet(function () { child.move(group, ElementPlacement.PLACEBEFORE); return 1; }, 0)) break;
            moved.push(child);
        }
        if (moved.length === 0) return false;
        w_tryGet(function () { group.remove(); return 1; }, 0);
        w_tryGet(function () { doc.selection = null; return 1; }, 0);
        for (var m = 0; m < moved.length; m++) {
            var movedItem = moved[m];
            w_tryGet(function () { movedItem.selected = true; return 1; }, 0);
        }
        return true;
    }

    /* indices の placedItem を埋め込み画像へ変換。PSD はクリップグループ外のときのみグループ解除。counts を返す */
    function w_embed(indices, guard) {
        try {
            if (app.documents.length === 0) return "NODOC";
            var doc = app.activeDocument;
            if (!w_checkGuard(doc, guard, indices)) return "STALE";
            /* embed() で placedItems の並びが変わるため、先に参照と付随情報を確保しておく */
            var targets = [];
            for (var i = 0; i < indices.length; i++) {
                if (indices[i] >= w_rasterIndexBase()) continue; /* 既に埋め込み済み */
                w_tryGet(function () {
                    var pr = doc.placedItems[indices[i]];
                    var linkName = w_decodeName(w_tryGet(function () { return String(pr.file.name); }, ""));
                    targets.push({
                        placed: pr,
                        linkName: linkName,
                        isPsd: /\.psd$/i.test(linkName),
                        inClipGroup: (w_findEnclosingClipGroup(pr) !== null)
                    });
                    return 1;
                }, 0);
            }
            /* 編集モードの外の画像は選択できず、PSD のグループ解除やロックの解除が効かない / Art outside isolation mode cannot be selected */
            w_exitIsolationMode();
            var success = 0, failed = 0;
            for (var k = 0; k < targets.length; k++) {
                var target = targets[k];
                try {
                    w_tryGet(function () { doc.selection = null; return 1; }, 0);
                    w_tryGet(function () { target.placed.selected = true; return 1; }, 0);
                    target.placed.embed();
                    /* PSD は埋め込み時にレイヤーがグループ化されるため、クリップグループ外なら解除する */
                    if (target.isPsd && !target.inClipGroup) {
                        w_tryGet(function () {
                            var sel = doc.selection;
                            if (sel && sel.length > 0) w_releaseEmbeddedGroup(doc, sel[0]);
                            return 1;
                        }, 0);
                    }
                    /* クリップグループを残した場合、Illustrator が付けたロックのままだと選択も埋め込み解除もできない */
                    w_tryGet(function () {
                        var embedded = [];
                        var sel = doc.selection;
                        for (var s = 0; s < sel.length; s++) w_collectRasterItems(sel[s], embedded);
                        for (var e = 0; e < embedded.length; e++) embedded[e].locked = false;
                        return 1;
                    }, 0);
                    /* 拡張子つきの名前を残す（グループ解除で親グループ名が失われるため）*/
                    w_nameEmbeddedRaster(doc, target.linkName);
                    success++;
                } catch (e) {
                    failed++;
                }
            }
            w_tryGet(function () { doc.selection = null; return 1; }, 0);
            app.redraw();
            return "OK\n" + w_jsonStr({ success: success, failed: failed });
        } catch (e2) {
            return "ERR\n" + e2;
        }
    }

    /* ===== 埋め込み解除（UnembedToLinks.jsx のロジックを worker へ移植）===== */

    /* 埋め込み解除で使う定数。worker へは関数しか転送しないため定数も関数から返す */
    function w_unembedConfig() {
        return {
            actionSetName: "LinkedImageManagerTempSet",
            actionName: "LinkedImageManagerPlace",
            linksFolderName: "Links",
            exportResolution: 72
        };
    }

    /* adobe_placeDocument のパラメーター定義（記録した .aia から採取した値）。
       ustring（ファイルパス）だけ実行時に差し込む */
    function w_placeParameters() {
        return [
            { key: 1851878757, type: "ustring", value: null },
            { key: 1818848875, type: "boolean", value: "1" },
            { key: 1919970403, type: "boolean", value: "1" },
            { key: 1953329260, type: "boolean", value: "0" },
            { key: 1768779887, type: "boolean", value: "0" },
            { key: 1885828462, type: "boolean", value: "0" },
            { key: 1935895653, type: "real", value: "1.0" },
            { key: 1953656440, type: "real", value: "0.0" },
            { key: 1953656441, type: "real", value: "0.0" }
        ];
    }

    /* .aia のテキスト値（[ バイト数 16進 ]）を組み立てる。16進は記録された .aia と同じく 32 バイトごとに改行する */
    function w_buildTextValue(sourceText, indentText) {
        var hexText = workerToActionHex(sourceText);
        if (hexText.length === 0) return "[ 0 ]";
        var lineList = [];
        for (var start = 0; start < hexText.length; start += 64) {
            lineList.push(indentText + "\t" + hexText.substr(start, 64));
        }
        return "[ " + (hexText.length / 2) + "\n"
            + lineList.join("\n") + "\n"
            + indentText + "]";
    }

    /* パラメーター 1 件分の .aia ブロック */
    function w_buildParameterBlock(index, parameter, filePath) {
        var indentText = "\t\t\t";
        var valueText = (parameter.value !== null) ? parameter.value : w_buildTextValue(filePath, indentText);
        return "\t\t/parameter-" + index + " {\n"
            + indentText + "/key " + parameter.key + "\n"
            + indentText + "/showInPalette 4294967295\n"
            + indentText + "/type (" + parameter.type + ")\n"
            + indentText + "/value " + valueText + "\n"
            + "\t\t}\n";
    }

    /* 配置（adobe_placeDocument）を実行する一時アクションのソースを生成 */
    function w_buildActionSource(setName, actionName, filePath) {
        var parameters = w_placeParameters();
        var parameterText = "";
        for (var i = 0; i < parameters.length; i++) {
            parameterText += w_buildParameterBlock(i + 1, parameters[i], filePath);
        }
        return ""
            + "/version 3\n"
            + "/name " + w_buildTextValue(setName, "") + "\n"
            + "/isOpen 1\n"
            + "/actionCount 1\n"
            + "/action-1 {\n"
            + "\t/name " + w_buildTextValue(actionName, "\t") + "\n"
            + "\t/keyIndex 0\n"
            + "\t/colorIndex 0\n"
            + "\t/isOpen 1\n"
            + "\t/eventCount 1\n"
            + "\t/event-1 {\n"
            + "\t\t/useRulersIn1stQuadrant 0\n"
            + "\t\t/internalName (adobe_placeDocument)\n"
            + "\t\t/localizedName [ 0 ]\n"
            + "\t\t/isOpen 1\n"
            + "\t\t/isOn 1\n"
            + "\t\t/hasDialog 1\n"
            + "\t\t/showDialog 0\n"
            + "\t\t/parameterCount " + parameters.length + "\n"
            + parameterText
            + "\t}\n"
            + "}\n";
    }

    /* 選択できない理由コードを返す。選択できる場合は空文字（祖先のロック・非表示も見る）*/
    /* 選択を妨げるロックを一時的に外す。Illustrator は埋め込んだラスターを自動でロックするため。
       戻り値は復元対象の配列 */
    function w_unlockForSelection(item) {
        var unlockedNodes = [];
        var node = item;
        while (node) {
            var nodeTypeName = w_tryGet(function () { return node.typename; }, "Document");
            /* レイヤーのロックは利用者が掛けたものなので外さない（w_findSelectionBlocker が理由を返す） / Leave layer locks alone; they are the user's, and w_findSelectionBlocker reports them */
            if (nodeTypeName === "Document" || nodeTypeName === "Layer") break;
            var target = node;
            if (w_tryGet(function () { return target.locked; }, false)) {
                if (w_tryGet(function () { target.locked = false; return 1; }, 0)) unlockedNodes.push(target);
            }
            node = w_tryGet(function () { return target.parent; }, null);
        }
        return unlockedNodes;
    }

    /* w_unlockForSelection で外したロックを戻す（差し替えで消えたアイテムは無視される）*/
    function w_restoreLocks(unlockedNodes) {
        for (var i = 0; i < unlockedNodes.length; i++) {
            var target = unlockedNodes[i];
            w_tryGet(function () { target.locked = true; return 1; }, 0);
        }
    }

    function w_findSelectionBlocker(item) {
        var node = item;
        while (node && node.typename !== "Document") {
            if (node.typename === "Layer") {
                if (node.locked) return "LOCKED_LAYER";
                if (!node.visible) return "HIDDEN_LAYER";
            } else {
                if (node.locked) return "LOCKED_ITEM";
                if (node.hidden) return "HIDDEN_ITEM";
            }
            node = node.parent;
        }
        return "";
    }

    /* 2 つのアイテムが同じアートオブジェクトを指しているか（uuid を参照できない場合は判定しない）*/
    function w_isSameArtItem(itemA, itemB) {
        return w_tryGet(function () { return itemA.uuid === itemB.uuid; }, true);
    }

    /* 中身が 1 つだけのグループをたどって、その中のアイテムを返す。PSD を埋め込んでできたグループでは、
       中の画像を選んでも doc.selection がグループを返すため / Walk down groups holding a single item:
       for the group made by embedding a PSD, doc.selection reports the group even when the image inside is selected */
    function w_unwrapSingleItemGroup(item) {
        var current = item;
        while (w_tryGet(function () { return current.typename === "GroupItem" && current.pageItems.length === 1; }, false)) {
            current = current.pageItems[0];
        }
        return current;
    }

    /* 埋め込み画像を一時アクション経由でリンク画像に置き換える。
       「選択オブジェクトと置換」で配置するため、位置・サイズ・回転・重ね順はアクション側が引き継ぐ */
    function w_relinkByAction(doc, item, targetFile, status) {
        /* 埋め込み時に付いたロックは選択できない原因になるだけなので、置換の間だけ外す */
        var unlockedNodes = w_unlockForSelection(item);
        try {
            var blocker = w_findSelectionBlocker(item);
            if (blocker) throw new Error(blocker);
            var config = w_unembedConfig();
            doc.activeLayer = item.layer;
            doc.selection = null;
            item.selected = true;
            var currentSelection = doc.selection;
            if (!currentSelection || currentSelection.length !== 1 || !w_isSameArtItem(w_unwrapSingleItemGroup(currentSelection[0]), item)) {
                doc.selection = null;
                throw new Error("SELECT_FAILED");
            }
            var actionSource = w_buildActionSource(config.actionSetName, config.actionName, targetFile.fsName);
            /* ここから先はアクションが実行済みとして扱う */
            status.actionPlayed = true;
            if (!workerLoadTemporaryActionSet(actionSource, config.actionSetName)) throw new Error("ACTION_FILE_FAILED");
            try {
                app.doScript(config.actionName, config.actionSetName, false);
            } finally {
                workerUnloadTemporaryActionSet(config.actionSetName);
            }
            var newSelection = doc.selection;
            /* 置き換えてもグループは残り、選択はグループを返すことがある / The wrapping group stays, and the selection may report it */
            var placedItem = (newSelection && newSelection.length > 0) ? w_unwrapSingleItemGroup(newSelection[0]) : null;
            if (!placedItem || placedItem.typename !== "PlacedItem") {
                throw new Error("ACTION_RESULT_MISSING");
            }
            return placedItem;
        } finally {
            w_restoreLocks(unlockedNodes);
        }
    }

    /* 2 つのファイルを同一とみなせるか */
    function w_isSameFile(fileA, fileB) {
        if (fileA.fsName === fileB.fsName) return true;
        return fileA.length === fileB.length && fileA.modified.getTime() === fileB.modified.getTime();
    }

    /* 収集先ファイルを決める。同名で内容が異なる場合は連番を付ける */
    function w_resolveCollectDestination(linksFolder, sourceFile) {
        var fileName = w_decodeName(sourceFile.name);
        var dotIndex = fileName.lastIndexOf(".");
        var baseName = (dotIndex > 0) ? fileName.substring(0, dotIndex) : fileName;
        var extension = (dotIndex > 0) ? fileName.substring(dotIndex) : "";
        var destFile = new File(linksFolder.fsName + "/" + fileName);
        var counter = 1;
        while (destFile.exists && !w_isSameFile(destFile, sourceFile)) {
            destFile = new File(linksFolder.fsName + "/" + baseName + "-" + counter + extension);
            counter++;
        }
        return destFile;
    }

    /* ドキュメントと同階層の「Links」フォルダーを返す（無ければ作成）*/
    function w_getLinksFolder(doc) {
        var config = w_unembedConfig();
        var docFile = w_tryGet(function () { return doc.fullName; }, null);
        if (!docFile || !docFile.exists) throw new Error("DOC_NOT_SAVED");
        var linksFolder = new Folder(docFile.parent.fsName + "/" + config.linksFolderName);
        if (!linksFolder.exists && !linksFolder.create()) throw new Error("LINKS_FOLDER_FAILED");
        return linksFolder;
    }

    /* リンク先を「Links」フォルダーへ複製してリンクを張り替える */
    function w_collectLink(doc, placedItem, sourceFile) {
        var linksFolder = w_getLinksFolder(doc);
        var destFile = w_resolveCollectDestination(linksFolder, sourceFile);
        if (!destFile.exists && !sourceFile.copy(destFile.fsName)) throw new Error("COPY_FAILED");
        placedItem.file = destFile;
        return destFile;
    }

    /* 埋め込み画像の元ファイル（参照自体が失敗することがあるため tryGet 経由）*/
    function w_getEmbeddedSourceFile(item) {
        return w_tryGet(function () {
            return (item.file && item.file.exists) ? item.file : null;
        }, null);
    }

    /*
     * 埋め込み画像自身が持つ名前を返す。
     * Illustrator は埋め込み時、RasterItem にはレイヤー名（拡張子なし）を、
     * 親グループに拡張子つきの元ファイル名を付けるため、拡張子つきの名前を優先する。
     * 親グループ名は、そのグループにラスターが 1 つだけのときのみ採用する（取り違え防止）。
     * @param {RasterItem} item - 埋め込み画像
     * @returns {string} 名前（取得できないときは空文字）
     */
    function w_getImageNameFromItem(item) {
        var hasExtension = /\.[a-z][a-z0-9]{1,4}\s*$/i;
        var itemName = w_safeProp(item, "name", "");
        if (itemName && hasExtension.test(itemName)) return itemName;
        var parentItem = w_tryGet(function () { return item.parent; }, null);
        if (!parentItem || w_tryGet(function () { return parentItem.typename; }, "") !== "GroupItem") return itemName;
        if (w_tryGet(function () { return parentItem.rasterItems.length; }, 0) !== 1) return itemName;
        var parentName = w_safeProp(parentItem, "name", "");
        return hasExtension.test(parentName) ? parentName : itemName;
    }

    /* XMP マニフェストから埋め込み前の元ファイル名を出現順に取得 */
    function w_getManifestFileNames(doc) {
        var nameList = [];
        var foundNames = {};
        var filePaths = w_tryGet(function () {
            var documentXMP = new XML(doc.XMPString);
            var refs = documentXMP.xpath("//stMfs:reference/stRef:filePath");
            if (refs == null || refs.length() === 0) refs = documentXMP.xpath("//stRef:filePath");
            return refs;
        }, null);
        if (filePaths == null) return nameList;
        for (var i = 0; i < filePaths.length(); i++) {
            var fileName = w_decodeName(String(filePaths[i])).replace(/^.*[\/\\]/, "");
            var nameKey = fileName.toLowerCase();
            if (fileName === "" || foundNames[nameKey]) continue;
            foundNames[nameKey] = true;
            nameList.push(fileName);
        }
        return nameList;
    }

    /* 名前が取れなかった画像を XMP マニフェストの元ファイル名で補う。
       候補数と名前未定の件数が一致するときだけ割り当て、取り違えを避ける */
    function w_fillNamesFromManifest(doc, nameList) {
        var manifestNames = w_getManifestFileNames(doc);
        if (manifestNames.length === 0) return;
        var knownNames = {};
        var missingCount = 0;
        var i;
        for (i = 0; i < nameList.length; i++) {
            if (nameList[i] === "") { missingCount++; continue; }
            knownNames[nameList[i].toLowerCase()] = true;
        }
        if (missingCount === 0) return;
        var remainingNames = [];
        for (i = 0; i < manifestNames.length; i++) {
            if (!knownNames[manifestNames[i].toLowerCase()]) remainingNames.push(manifestNames[i]);
        }
        if (remainingNames.length !== missingCount) return;
        var nameIndex = 0;
        for (i = 0; i < nameList.length; i++) {
            if (nameList[i] === "") { nameList[i] = remainingNames[nameIndex]; nameIndex++; }
        }
    }

    /* 拡張子と使用できない文字を除いてファイル名として整える */
    function w_toSafeBaseName(fileName, fallbackName) {
        var baseName = (fileName || "").replace(/\.[a-z][a-z0-9]{1,4}$/i, "").replace(/^\s+|\s+$/g, "");
        baseName = baseName.replace(/[\\\/:*?"<>|]/g, "_");
        return (baseName === "") ? fallbackName : baseName;
    }

    /* 埋め込み画像ごとの書き出し名（拡張子なし）を uuid をキーに決める */
    function w_buildExportNameMap(doc) {
        var allItems = doc.rasterItems;
        var nameList = [];
        var i;
        for (i = 0; i < allItems.length; i++) { nameList.push(w_getImageNameFromItem(allItems[i])); }
        /* 拡張子のない名前は、リンクパネルと同じ元ファイル名に置き換える / Names without an extension take the Links panel's original name */
        var orderedNames = w_tryGet(function () { return w_getEmbeddedNamesInRasterOrder(doc); }, []);
        for (i = 0; i < nameList.length; i++) {
            if (orderedNames[i] && !/\.[a-z][a-z0-9]{1,4}\s*$/i.test(nameList[i])) nameList[i] = orderedNames[i];
        }
        w_fillNamesFromManifest(doc, nameList);
        var nameMap = {};
        for (i = 0; i < allItems.length; i++) {
            var uuid = w_tryGet(function () { return allItems[i].uuid; }, "");
            if (uuid !== "") nameMap[uuid] = w_toSafeBaseName(nameList[i], "image" + (i + 1));
        }
        return nameMap;
    }

    /* PSD 書き出しに対応するカラースペースか（CMYK / RGB / グレースケール）*/
    function w_isSupportedColorSpace(imageColorSpace) {
        return imageColorSpace == ImageColorSpace.CMYK
            || imageColorSpace == ImageColorSpace.RGB
            || imageColorSpace == ImageColorSpace.GrayScale;
    }

    /* 画像に蓄積された回転角（度）*/
    function w_getAccumulatedRotation(item) {
        var itemTags = w_tryGet(function () { return item.tags; }, null);
        if (!itemTags) return 0;
        for (var i = 0; i < itemTags.length; i++) {
            if (itemTags[i].name === "BBAccumRotation") return itemTags[i].value * 180 / Math.PI;
        }
        return 0;
    }

    /* 画像の拡大率と回転角（RasterItem は行列の Y 方向が反転している）*/
    function w_getScaleAndRotation(item) {
        var placedItemFlip = (item.typename === "PlacedItem") ? 1 : -1;
        var rotationAngle = w_getAccumulatedRotation(item);
        var unrotatedMatrix = app.concatenateRotationMatrix(item.matrix, rotationAngle * placedItemFlip);
        return {
            scaleX: unrotatedMatrix.mValueA * 100,
            scaleY: unrotatedMatrix.mValueD * -100 * placedItemFlip,
            rotation: rotationAngle
        };
    }

    /* 既存ファイルを上書きしないパス（連番の接尾辞を付ける）*/
    function w_getNonOverwritingFilePath(filePath) {
        var suffixIndex = 1;
        var pathParts = filePath.split(/(\.[^\.]+)$/);
        while (File(filePath).exists) {
            suffixIndex++;
            filePath = pathParts[0] + "(" + suffixIndex + ")" + pathParts[1];
        }
        return filePath;
    }

    /* ===== 変形行列（拡大・回転・傾き・反転の部分 a, b, c, d）/ Transformation matrix (linear part) ===== */
    function w_getLinearPart(matrix) {
        return { a: matrix.mValueA, b: matrix.mValueB, c: matrix.mValueC, d: matrix.mValueD };
    }

    /* 2 つの線形部分の積（p を先に、q をあとに適用）*/
    function w_multiplyLinear(p, q) {
        return { a: p.a * q.a + p.b * q.c, b: p.a * q.b + p.b * q.d, c: p.c * q.a + p.d * q.c, d: p.c * q.b + p.d * q.d };
    }

    /* 線形部分の逆。潰れていて逆がなければ null */
    function w_invertLinear(p) {
        var determinant = p.a * p.d - p.b * p.c;
        if (Math.abs(determinant) < 1e-12) return null;
        return { a: p.d / determinant, b: -p.b / determinant, c: -p.c / determinant, d: p.a / determinant };
    }

    /* 線形部分から、移動を含まない Matrix を作る */
    function w_toTransformMatrix(p) {
        var matrix = app.getIdentityMatrix();
        matrix.mValueA = p.a;
        matrix.mValueB = p.b;
        matrix.mValueC = p.c;
        matrix.mValueD = p.d;
        matrix.mValueTX = 0;
        matrix.mValueTY = 0;
        return matrix;
    }

    /* 2 つの線形部分がほぼ等しいか */
    function w_isSameLinear(p, q) {
        var tolerance = 1e-3 * Math.max(1, Math.abs(q.a), Math.abs(q.b), Math.abs(q.c), Math.abs(q.d));
        return Math.abs(p.a - q.a) < tolerance && Math.abs(p.b - q.b) < tolerance
            && Math.abs(p.c - q.c) < tolerance && Math.abs(p.d - q.d) < tolerance;
    }

    /* アイテムの拡大・回転・傾き・反転を、中心を基準に目標の線形部分へそろえる。
       transform() の掛ける順序は結果で確かめ、合わなければ元に戻して逆の順序を試す。そろえられなければ false（元の状態のまま）*/
    function w_setLinearPart(item, targetLinear) {
        var currentLinear = w_getLinearPart(item.matrix);
        if (w_isSameLinear(currentLinear, targetLinear)) return true;
        var inverseLinear = w_invertLinear(currentLinear);
        if (!inverseLinear) return false;
        var candidates = [w_multiplyLinear(inverseLinear, targetLinear), w_multiplyLinear(targetLinear, inverseLinear)];
        for (var i = 0; i < candidates.length; i++) {
            var undoLinear = w_invertLinear(candidates[i]);
            if (!undoLinear) continue;
            try {
                item.transform(w_toTransformMatrix(candidates[i]), true, true, true, true, true, Transformation.CENTER);
            } catch (e) {
                return false;
            }
            if (w_isSameLinear(w_getLinearPart(item.matrix), targetLinear)) return true;
            /* 順序が合わなかったので元に戻す / Wrong order: undo */
            try {
                item.transform(w_toTransformMatrix(undoLinear), true, true, true, true, true, Transformation.CENTER);
            } catch (e2) {
                return false;
            }
        }
        return false;
    }

    /* アイテムの中心（geometricBounds の中央）*/
    function w_getItemCenter(item) {
        var bounds = item.geometricBounds;
        return [(bounds[0] + bounds[2]) / 2, (bounds[1] + bounds[3]) / 2];
    }

    /* 書き出した PSD に置き換えたリンク画像を、元の埋め込み画像と同じ拡大・回転・傾き・反転と中心に戻す。
       RasterItem と PlacedItem は行列の表し方が異なり、同じ見た目なら b・d の符号が逆になる（実測）*/
    function w_restorePlacedTransform(placedItem, rasterLinear, rasterCenter) {
        var targetLinear = { a: rasterLinear.a, b: -rasterLinear.b, c: rasterLinear.c, d: -rasterLinear.d };
        if (!w_setLinearPart(placedItem, targetLinear)) return false;
        var placedCenter = w_getItemCenter(placedItem);
        placedItem.translate(rasterCenter[0] - placedCenter[0], rasterCenter[1] - placedCenter[1]);
        return true;
    }

    /* 書き出し用の新規ドキュメントを作成 */
    function w_createExportDocument(documentTitle, imageColorSpace) {
        var documentPreset = new DocumentPreset();
        var documentPresetType;
        documentPreset.title = documentTitle;
        documentPreset.width = 1000;
        documentPreset.height = 1000;
        if (imageColorSpace == ImageColorSpace.RGB) {
            documentPresetType = DocumentPresetType.BasicRGB;
            documentPreset.colorMode = DocumentColorSpace.RGB;
        } else {
            documentPresetType = DocumentPresetType.BasicCMYK;
            documentPreset.colorMode = DocumentColorSpace.CMYK;
        }
        return app.documents.addDocument(documentPresetType, documentPreset);
    }

    /* ドキュメントを PSD として書き出す */
    function w_exportDocumentAsPSD(exportDocument, exportFilePath, imageColorSpace, resolution) {
        var exportedFile = File(exportFilePath);
        var psdOptions = new ExportOptionsPhotoshop();
        psdOptions.antiAliasing = false;
        psdOptions.artBoardClipping = true;
        psdOptions.imageColorSpace = imageColorSpace;
        psdOptions.editableText = false;
        psdOptions.flatten = true;
        psdOptions.maximumEditability = false;
        psdOptions.resolution = (resolution || 72);
        psdOptions.warnings = false;
        psdOptions.writeLayers = false;
        exportDocument.exportFile(exportedFile, ExportType.PHOTOSHOP, psdOptions);
        return exportedFile;
    }

    /* 元ファイルが不明な埋め込み画像を一時ドキュメントへ複製し、等倍・回転なしで PSD に書き出す。
       再配置はアクションの置換が行うため、ここでは変形を戻した素の画像だけを書き出す。
       reuseCache を渡すと、同じ名前・カラースペース・等倍の寸法の画像は先に書き出した PSD を使い回す（同じ画像の複数配置で (2)(3) を作らない）。
       { file, reused } を返す / Returns { file, reused }; with reuseCache, an image matching an earlier one reuses its PSD */
    function w_exportEmbeddedImageAsPSD(doc, item, baseName, reuseCache) {
        var config = w_unembedConfig();
        var linksFolder = w_getLinksFolder(doc);
        var imageColorSpace = item.imageColorSpace;
        var scaleAndRotation = w_getScaleAndRotation(item);
        var previousInteractionLevel = app.userInteractionLevel;
        app.userInteractionLevel = UserInteractionLevel.DONTDISPLAYALERTS;
        var exportDocument = null;
        var exportedFile = null;
        var reuseKey = "";
        var isReused = false;
        var isNormalized = false;
        try {
            /* 作成に失敗しても警告の表示を元に戻すよう、try の中で作る / Created inside try so the alert level is restored even when this fails */
            exportDocument = w_createExportDocument(baseName, imageColorSpace);
            var workingImage = item.duplicate(exportDocument.layers[0], ElementPlacement.PLACEATBEGINNING);
            /* 拡大・回転・傾き・反転をすべて外し、1 ピクセル＝1 pt の素の画像にする（回転は配置後に加え直す）
               Remove scale, rotation, skew and reflection; they are put back after placing */
            isNormalized = w_setLinearPart(workingImage, { a: 1, b: 0, c: 0, d: 1 });
            if (!isNormalized) {
                /* 外せないときは従来どおり、蓄積された回転角と拡大率だけを戻す / Fallback: the previous method */
                if (!scaleAndRotation.scaleX || !scaleAndRotation.scaleY) throw new Error("SCALE_UNAVAILABLE");
                var transformMatrix = app.getRotationMatrix(-scaleAndRotation.rotation);
                transformMatrix = app.concatenateScaleMatrix(transformMatrix,
                    100 / scaleAndRotation.scaleX * 100,
                    100 / scaleAndRotation.scaleY * 100);
                workingImage.transform(transformMatrix, true, true, true, true, true);
            }
            workingImage.position = [0, workingImage.height];
            reuseKey = baseName.toLowerCase() + "|" + String(imageColorSpace) + "|" + (isNormalized ? "n" : "f") + "|" + Math.round(workingImage.width * 10) + "x" + Math.round(workingImage.height * 10);
            if (reuseCache && reuseCache[reuseKey] && reuseCache[reuseKey].exists) {
                exportedFile = reuseCache[reuseKey];
                isReused = true;
            } else {
                exportDocument.artboards[0].artboardRect = [0, workingImage.height, workingImage.width, 0];
                var exportFilePath = w_getNonOverwritingFilePath(linksFolder.fsName + "/" + baseName + ".psd");
                exportedFile = w_exportDocumentAsPSD(exportDocument, exportFilePath, imageColorSpace, config.exportResolution);
            }
        } finally {
            if (exportDocument) w_tryGet(function () { exportDocument.close(SaveOptions.DONOTSAVECHANGES); return 1; }, 0);
            app.userInteractionLevel = previousInteractionLevel;
            /* 一時ドキュメントを閉じたあと、確実に元のドキュメントへ戻す */
            app.activeDocument = doc;
        }
        if (!exportedFile || !exportedFile.exists) throw new Error("EXPORT_FAILED");
        if (reuseCache && !isReused) reuseCache[reuseKey] = exportedFile;
        return { file: exportedFile, reused: isReused, normalized: isNormalized };
    }

    /* indices の埋め込み画像をリンク画像へ戻す。collect が true なら「Links」フォルダーへ収集。
       counts と失敗理由（コード）を返す */
    function w_unembed(indices, collect, guard) {
        try {
            if (app.documents.length === 0) return "NODOC";
            var doc = app.activeDocument;
            if (!w_checkGuard(doc, guard, indices)) return "STALE";
            /* 置換で rasterItems の並びが変わるため、先に参照を確保しておく */
            var targets = [];
            for (var i = 0; i < indices.length; i++) {
                if (indices[i] < w_rasterIndexBase()) continue;
                w_tryGet(function () { targets.push(w_itemByIndex(doc, indices[i])); return 1; }, 0);
            }
            /* 編集モードの外の画像は選択できず、SELECT_FAILED になる / Art outside isolation mode cannot be selected (SELECT_FAILED) */
            w_exitIsolationMode();
            var success = 0, skipped = 0, failed = 0;
            var details = [];
            var placedList = [];
            var nameMap = w_tryGet(function () { return w_buildExportNameMap(doc); }, {});
            var exportCache = {};
            for (var k = 0; k < targets.length; k++) {
                var item = targets[k];
                var itemName = w_safeProp(item, "name", "") || ("#" + (k + 1));
                var targetFile = w_getEmbeddedSourceFile(item);
                var isExported = false;
                var isReusedExport = false;
                var isNormalizedExport = false;
                if (!targetFile) {
                    if (!w_isSupportedColorSpace(w_tryGet(function () { return item.imageColorSpace; }, null))) {
                        skipped++;
                        details.push({ name: itemName, code: "UNSUPPORTED_COLORSPACE" });
                        continue;
                    }
                    var baseName = w_tryGet(function () { return nameMap[item.uuid]; }, "") || ("image" + (k + 1));
                    try {
                        var exportResult = w_exportEmbeddedImageAsPSD(doc, item, baseName, exportCache);
                        targetFile = exportResult.file;
                        isExported = true;
                        isReusedExport = exportResult.reused;
                        isNormalizedExport = exportResult.normalized;
                    } catch (eExport) {
                        failed++;
                        details.push({ name: itemName, code: String(eExport.message) });
                        continue;
                    }
                }
                var status = { actionPlayed: false };
                /* 置き換えで元の画像は消えるため、変形と中心を先に控える / Record the transform before the item is replaced */
                var rasterLinear = w_getLinearPart(item.matrix);
                var rasterCenter = w_getItemCenter(item);
                try {
                    var placedItem = w_relinkByAction(doc, item, targetFile, status);
                    placedList.push(placedItem);
                    /* 回転を外して書き出した PSD は、配置後に元の拡大・回転・位置へ戻す / Put the rotation back on the placed PSD */
                    if (isNormalizedExport) {
                        var isRestored = w_tryGet(function () { return w_restorePlacedTransform(placedItem, rasterLinear, rasterCenter); }, false);
                        if (!isRestored) details.push({ name: itemName, code: "TRANSFORM_RESTORE_FAILED" });
                    }
                    /* 書き出した PSD はすでに収集先にあるため、収集は不要 */
                    if (collect && !isExported) {
                        try {
                            w_collectLink(doc, placedItem, targetFile);
                        } catch (eCollect) {
                            details.push({ name: itemName, code: String(eCollect.message) });
                        }
                    }
                    success++;
                } catch (eRelink) {
                    /* アクション実行前に失敗した場合だけ、未使用の PSD を片付ける */
                    /* 使い回した PSD はほかの画像がリンクしているので消さない / A reused PSD is linked by another image, so keep it */
                    if (isExported && !isReusedExport && !status.actionPlayed) {
                        w_tryGet(function () { if (targetFile.exists) targetFile.remove(); return 1; }, 0);
                        for (var cacheKey in exportCache) {
                            if (exportCache.hasOwnProperty(cacheKey) && exportCache[cacheKey] === targetFile) delete exportCache[cacheKey];
                        }
                    }
                    failed++;
                    details.push({ name: itemName, code: String(eRelink.message) });
                }
            }
            w_tryGet(function () { doc.selection = null; return 1; }, 0);
            for (var p = 0; p < placedList.length; p++) {
                w_tryGet(function () { placedList[p].selected = true; return 1; }, 0);
            }
            app.redraw();
            return "OK\n" + w_jsonStr({ success: success, skipped: skipped, failed: failed, details: details });
        } catch (e2) {
            return "ERR\n" + e2;
        }
    }

    /* 一覧を読んだときと同じドキュメント・同じアイテムかだけを確かめる（ファイルの名前を変える前など）。OK / STALE を返す */
    function w_verify(indices, guard) {
        try {
            if (app.documents.length === 0) return "NODOC";
            return w_checkGuard(app.activeDocument, guard, indices) ? "OK" : "STALE";
        } catch (e) {
            return "ERR\n" + e;
        }
    }

    /* 削除対象にクリップグループ内のものが含まれるか。CLIP / PLAIN を返す */
    function w_probeDelete(indices, guard) {
        try {
            if (app.documents.length === 0) return "NODOC";
            var doc = app.activeDocument;
            if (!w_checkGuard(doc, guard, indices)) return "STALE";
            for (var i = 0; i < indices.length; i++) {
                var g = w_tryGet(function () { return w_findEnclosingClipGroup(w_itemByIndex(doc, indices[i])); }, null);
                if (g) return "CLIP";
            }
            return "PLAIN";
        } catch (e) {
            return "ERR\n" + e;
        }
    }

    /* indices を一括削除（clipMode==='group' なら囲むクリップグループごと）。counts を返す */
    function w_del(indices, clipMode, guard) {
        try {
            if (app.documents.length === 0) return "NODOC";
            var doc = app.activeDocument;
            if (!w_checkGuard(doc, guard, indices)) return "STALE";
            var refs = [];
            for (var i = 0; i < indices.length; i++) {
                w_tryGet(function () {
                    var pr = w_itemByIndex(doc, indices[i]);
                    refs.push({ placed: pr, clipGroup: w_findEnclosingClipGroup(pr) });
                    return 1;
                }, 0);
            }
            var success = 0, failed = 0;
            var removedGroupIds = {};
            for (var k = 0; k < refs.length; k++) {
                try {
                    if (refs[k].clipGroup && clipMode === "group") {
                        /* 同じクリップグループの画像は、グループを消した時点で一緒に消えている / Images in an already removed clip group went with it */
                        var groupId = w_tryGet(function () { return String(refs[k].clipGroup.uuid); }, "");
                        if (groupId && removedGroupIds[groupId]) { success++; continue; }
                        refs[k].clipGroup.remove();
                        if (groupId) removedGroupIds[groupId] = true;
                    }
                    else { refs[k].placed.remove(); }
                    success++;
                } catch (eRm) {
                    failed++;
                }
            }
            app.redraw();
            return "OK\n" + w_jsonStr({ success: success, failed: failed });
        } catch (e2) {
            return "ERR\n" + e2;
        }
    }

    /* アクティブドキュメントの親フォルダー fsName を返す。未保存は body 空 */
    function w_docFolder() {
        try {
            if (app.documents.length === 0) return "NODOC";
            var doc = app.activeDocument;
            var f = w_tryGet(function () { return doc.fullName; }, null);
            if (!f || !f.parent || !f.parent.exists) return "OK\n";
            return "OK\n" + f.parent.fsName;
        } catch (e) {
            return "ERR\n" + e;
        }
    }

    /* 文字列をクリップボードへコピー（一時 TextFrame + app.copy）*/
    function w_copyText(text) {
        try {
            if (text === null || text === undefined) text = "";
            text = String(text);
            if (app.documents.length === 0) return "ERR\nnodoc";
            var doc = app.activeDocument;
            var prev = w_tryGet(function () { return [].slice.call(doc.selection); }, null);
            var tmp = null;
            try {
                tmp = doc.textFrames.add();
                tmp.contents = text;
                doc.selection = null;
                tmp.selected = true;
                app.copy();
                tmp.remove();
                tmp = null;
                w_tryGet(function () { doc.selection = null; return 1; }, 0);
                if (prev && prev.length) {
                    for (var i = 0; i < prev.length; i++) {
                        w_tryGet(function () { prev[i].selected = true; return 1; }, 0);
                    }
                }
                return "OK";
            } catch (e) {
                w_tryGet(function () { if (tmp) tmp.remove(); return 1; }, 0);
                return "ERR\n" + e;
            }
        } catch (e2) {
            return "ERR\n" + e2;
        }
    }

    // worker 関数は全てここに登録（追加漏れ＝委譲側だけ無言で壊れる）
    var WORKER_FUNCS = [
        w_jsonStr, w_tryGet, w_safeExists, w_safeProp, w_readU16BE, w_readU32BE, w_readIccDesc,
        w_readPngImageInfo, w_readJpegImageInfo, w_readPsdImageInfo, w_readImageInfo,
        w_lastPathSep, w_pathBaseName, w_formatFileSize, w_getEffectivePPI, w_parseXmpDate,
        w_isLinkOutOfDate, w_resolveLinkStatus, w_getScaleInfo, w_getDimensionsPt, w_getArtboardNumber,
        w_collectXmpLinkedRefs, w_decodeName, w_xmpNameKey, w_resolveXmpRef, w_getPlacedItemFileName,
        w_getPlacementFileBasics, w_getPlacementGeometry, w_getPlacementImageMeta, w_buildPlacementEntry,
        w_rasterIndexBase, w_itemByIndex, w_docKey, w_itemSig, w_checkGuard, w_rasterColorSpaceText, w_buildEmbeddedEntry, w_collectEmbeddedEntries,
        w_getEmbeddedManifestNames, w_getManifestNamesInRasterOrder, w_embeddedNameCache, w_getEmbeddedNamesInRasterOrder,
        w_getLinkGroupKey, w_assignFileCounts, w_dedupeByFile, w_collectLinkInfo, w_pickSinglePlacedItem,
        w_zoomToSelection, w_fitViewToArtboard, w_findEnclosingClipGroup,
        w_findSelectedItemIndex, w_analyze, w_currentIndex, w_select, w_fitArtboard, w_openLinksPanel,
        w_relinkPairs, w_collectRasterItems, w_nameEmbeddedRaster,
        w_findClippingPath, w_clipCoversItems, w_releaseEmbeddedGroup, w_embed, w_exitIsolationMode, w_unwrapSingleItemGroup,
        w_unembedConfig, w_placeParameters, w_buildTextValue,
        w_buildParameterBlock, w_buildActionSource,
        w_unlockForSelection, w_restoreLocks, w_findSelectionBlocker,
        w_isSameArtItem, w_relinkByAction, w_isSameFile, w_resolveCollectDestination, w_getLinksFolder,
        w_collectLink, w_getEmbeddedSourceFile, w_getImageNameFromItem, w_getManifestFileNames,
        w_fillNamesFromManifest, w_toSafeBaseName, w_buildExportNameMap, w_isSupportedColorSpace,
        w_getAccumulatedRotation, w_getScaleAndRotation, w_getNonOverwritingFilePath,
        w_getLinearPart, w_multiplyLinear, w_invertLinear, w_toTransformMatrix, w_isSameLinear, w_setLinearPart,
        w_getItemCenter, w_restorePlacedTransform,
        w_createExportDocument, w_exportDocumentAsPSD, w_exportEmbeddedImageAsPSD, w_unembed,
        w_verify, w_probeDelete, w_del, w_docFolder, w_copyText
    ].concat(TEMPORARY_ACTION_WORKER_FUNCS);

    // =========================================
    // パレット側データ状態 / Palette-side data state
    // =========================================

    // worker から受け取ったシリアライズ済みデータ（DOM 参照は保持しない）
    var allPlacementEntries = [];
    var uniqueFileEntries = [];
    var artboardNames = [];
    var preIndex = -1;
    // 一覧を読んだドキュメントの識別子と、添字ごとのアイテムの目印（操作の前に worker が照合する）
    var loadedDocKey = "";
    var itemSigByIndex = {};
    // 下部ステータス表示（showPalette で代入）
    var statusText = null;
    // 直近のステータス文言。statusText 生成前（初回 loadData）のメッセージを取りこぼさないため保持する
    var lastStatusMessage = "";

    function setStatus(msg) {
        lastStatusMessage = msg;
        if (statusText) statusText.text = msg;
    }

    // worker が返す statusCode / センチネルをローカライズ済み表示へ変換（破壊的）
    function localizeEntry(e) {
        var disp = statusDisplay(e.statusCode);
        e.status = disp.status;
        if (e.statusIcon === undefined || e.statusIcon === null || e.statusIcon === "") e.statusIcon = disp.statusIcon;
        e.isLinkOk = disp.isLinkOk;
        if (e.fileName === UNKNOWN_NAME) e.fileName = getLabel('label.fileNameUnknown');
        /* worker は pt で返す。幅・高さを mm に換算し、表示用の文字列も作る / The worker returns pt; convert width/height to mm and build the display text */
        var hasSize = (typeof e.widthPt === "number") && (typeof e.heightPt === "number");
        e.widthMm = hasSize ? ptToUnit(e.widthPt, UNITS[1]) : null;
        e.heightMm = hasSize ? ptToUnit(e.heightPt, UNITS[1]) : null;
        e.widthText = hasSize ? e.widthMm.toFixed(1) : "---";
        e.heightText = hasSize ? e.heightMm.toFixed(1) : "---";
    }

    // 保持しているデータ状態をすべて初期化（読み込み失敗時に古い内容を残さない）
    function clearLoadedData() {
        allPlacementEntries = [];
        uniqueFileEntries = [];
        artboardNames = [];
        preIndex = -1;
        loadedDocKey = "";
        itemSigByIndex = {};
    }

    // 解析を委譲してデータを読み込む。成功なら true / 失敗なら false / 実行中なら null
    function loadData() {
        if (isBusy) return null;
        isBusy = true;
        try {
            /* 画像ファイルを1つずつ読むので、配置が多いと時間がかかる / Reads every image file, so it takes time with many placements */
            var parsed = parseWorkerResult(delegate("$.global.__LIM.analyze()", 60));
            if (parsed.marker === "NODOC") {
                clearLoadedData();
                setStatus(getLabel('status.noDocument'));
                return false;
            }
            if (parsed.marker !== "OK") {
                clearLoadedData();
                setStatus(getLabel('status.loadFailed') + "（" + parsed.body + "）");
                return false;
            }
            var data = tryGet(function () { return eval("(" + parsed.body + ")"); }, null);
            if (!data) {
                clearLoadedData();
                setStatus(getLabel('status.loadFailed'));
                return false;
            }
            allPlacementEntries = data.entries || [];
            uniqueFileEntries = data.unique || [];
            artboardNames = data.artboards || [];
            preIndex = (typeof data.preIndex === "number") ? data.preIndex : -1;
            loadedDocKey = data.docKey || "";
            itemSigByIndex = {};
            for (var i = 0; i < allPlacementEntries.length; i++) {
                localizeEntry(allPlacementEntries[i]);
                itemSigByIndex[String(allPlacementEntries[i].itemIndex)] = allPlacementEntries[i].itemSig;
            }
            for (var j = 0; j < uniqueFileEntries.length; j++) localizeEntry(uniqueFileEntries[j]);
            if (allPlacementEntries.length === 0) setStatus(getLabel('status.noPlaced'));
            else setStatus(labelValueText('status.loaded', withUnit(allPlacementEntries.length, 'label.items')));
            return true;
        } finally {
            isBusy = false;
        }
    }

    // 委譲呼び出しに添える照合用の引数（一覧を読んだドキュメントの識別子と、添字ごとのアイテムの目印）
    function buildGuardExpr(indices) {
        var sigParts = [];
        for (var i = 0; i < indices.length; i++) {
            var itemSig = itemSigByIndex[String(indices[i])];
            sigParts.push(jsString((itemSig === undefined || itemSig === null) ? "" : itemSig));
        }
        return "{docKey:" + jsString(loadedDocKey) + ",sigs:[" + sigParts.join(",") + "]}";
    }

    // worker の結果を counts オブジェクトへ。STALE は { stale: true }、失敗は null
    function parseCountsResult(res) {
        if (res.marker === "STALE") return { stale: true };
        if (res.marker !== "OK") return null;
        return tryGet(function () { return eval("(" + res.body + ")"); }, null);
    }

    // カンバスで単独選択されている画像の itemIndex を取得。一覧と別のドキュメント・変更後なら stale が true
    function delegateCurrentIndex() {
        var result = { index: -1, stale: false };
        if (isBusy) return result;
        isBusy = true;
        try {
            var res = parseWorkerResult(delegate("$.global.__LIM.currentIndex()"));
            if (res.marker !== "OK") return result;
            var data = tryGet(function () { return eval("(" + res.body + ")"); }, null);
            if (!data) return result;
            if (data.docKey !== loadedDocKey) {
                result.stale = true;
                return result;
            }
            if (typeof data.index === "number") result.index = data.index;
            return result;
        } finally {
            isBusy = false;
        }
    }

    // カンバス選択＆ズームを委譲。一覧と別のドキュメント・変更後なら false
    function delegateSelect(indices) {
        if (isBusy) return true;
        isBusy = true;
        try {
            var res = parseWorkerResult(delegate("$.global.__LIM.select(" + jsIntArray(indices) + "," + buildGuardExpr(indices) + ")"));
            return res.marker !== "STALE";
        } finally {
            isBusy = false;
        }
    }

    // アートボードへのフィットを委譲（ab0 は 0 始まり）
    function delegateFitArtboard(ab0) {
        if (isBusy) return;
        isBusy = true;
        try {
            parseWorkerResult(delegate("$.global.__LIM.fitArtboard(" + parseInt(ab0, 10) + ")"));
        } finally {
            isBusy = false;
        }
    }

    // ［リンク］パネルを開く委譲
    function delegateOpenLinksPanel() {
        if (isBusy) return;
        isBusy = true;
        try {
            parseWorkerResult(delegate("$.global.__LIM.openLinksPanel()"));
        } finally {
            isBusy = false;
        }
    }

    // 書き換えを伴う委譲のタイムアウト（秒）。埋め込みや再リンクは画像が大きいと時間がかかる
    var MUTATION_TIMEOUT_SEC = 300;

    // [index, path] ペア配列を worker 呼び出し式へ
    function pairsExpr(pairs) {
        var parts = [];
        for (var i = 0; i < pairs.length; i++) {
            parts.push("[" + parseInt(pairs[i][0], 10) + "," + jsString(pairs[i][1]) + "]");
        }
        return "[" + parts.join(",") + "]";
    }

    // 再リンク（ペア一括）を委譲。counts オブジェクト / { stale: true } / null
    function delegateRelinkPairs(pairs) {
        var pairIndices = [];
        for (var i = 0; i < pairs.length; i++) pairIndices.push(pairs[i][0]);
        return parseCountsResult(parseWorkerResult(delegate(
            "$.global.__LIM.relinkPairs(" + pairsExpr(pairs) + "," + buildGuardExpr(pairIndices) + ")", MUTATION_TIMEOUT_SEC)));
    }

    // 埋め込み変換を委譲。counts オブジェクト / { stale: true } / null
    function delegateEmbed(indices) {
        return parseCountsResult(parseWorkerResult(delegate(
            "$.global.__LIM.embed(" + jsIntArray(indices) + "," + buildGuardExpr(indices) + ")", MUTATION_TIMEOUT_SEC)));
    }

    // 埋め込み解除を委譲。PSD 書き出しとアクション実行を含むためタイムアウトを長く取り、リトライしない
    function delegateUnembed(indices, collect) {
        return parseCountsResult(parseWorkerResult(delegateOnce(
            "$.global.__LIM.unembed(" + jsIntArray(indices) + "," + (collect ? "true" : "false") + "," + buildGuardExpr(indices) + ")", MUTATION_TIMEOUT_SEC)));
    }

    // 委譲の失敗をステータス用の文言にする（理由が分かれば添える）
    function actionFailedText() {
        return getLabel('status.actionFailed') + (lastBridgeError ? "（" + lastBridgeError + "）" : "");
    }

    // worker が返す失敗理由コードを表示用テキストへ（未知のコードはそのまま返す）
    function unembedReasonText(code) {
        var key = 'reason.' + code;
        var text = getLabel(key);
        return (text === key) ? String(code) : text;
    }

    // 拡張子変更ダイアログ（参照フォルダー＋拡張子を選ぶモーダル）
    // 戻り値: { referenceFolder, primaryExt, fallbackExt } or null
    function showChangeExtensionDialog() {
        var extdialog = new Window("dialog", getLabel('dialog.changeExt'));
        setupWindow(extdialog);

        var folderPanel = extdialog.add("panel", undefined, getLabel('panel.destFolder'));
        setupPanel(folderPanel);

        var btnChooseFolder = folderPanel.add("button", undefined, getLabel('button.chooseFolder'));
        btnChooseFolder.alignment = ["left", "top"];

        var folderLabel = folderPanel.add("statictext", undefined, getLabel('label.extensionReferenceFolderPlaceholder'));
        folderLabel.alignment = ["fill", "top"];
        folderLabel.preferredSize = [300, 20];

        var extPanel = extdialog.add("panel", undefined, getLabel('panel.extension'));
        setupPanel(extPanel);

        var referenceFolder = null;
        var btnOK = null;

        btnChooseFolder.onClick = function () {
            var selectedFolder = Folder.selectDialog(getLabel('label.selectExtensionReferenceFolder'));
            if (!selectedFolder) return;
            referenceFolder = selectedFolder;
            folderLabel.text = selectedFolder.fsName;
            if (btnOK) btnOK.enabled = true;
            safeRelayout(extdialog);
        };

        var radios = [];
        var radioRow = extPanel.add("group");
        radioRow.orientation = "row";
        radioRow.alignment = ["fill", "top"];
        radioRow.alignChildren = ["fill", "top"];

        function addRadioColumn(parent) {
            var col = parent.add("group");
            col.orientation = "column";
            col.alignment = ["fill", "top"];
            col.alignChildren = ["left", "top"];
            col.preferredSize.width = 110;
            return col;
        }

        function addRadio(parent, label, ext, alt, isDefault) {
            var radioBtn = parent.add("radiobutton", undefined, label);
            if (isDefault) radioBtn.value = true;
            var entry = { ui: radioBtn, ext: ext, alt: alt || "" };
            radios.push(entry);
            radioBtn.onClick = function () {
                for (var i = 0; i < radios.length; i++) {
                    if (radios[i].ui !== radioBtn) radios[i].ui.value = false;
                }
                radioBtn.value = true;
            };
        }

        var radioColumns = [
            [
                { label: "png", ext: ".png" },
                { label: "jpg / jpeg", ext: ".jpg", alt: ".jpeg" },
                { label: "psd", ext: ".psd", isDefault: true }
            ],
            [
                { label: "tiff", ext: ".tif", alt: ".tiff" },
                { label: "webp", ext: ".webp" },
                { label: "avif", ext: ".avif" }
            ],
            [
                { label: "gif", ext: ".gif" },
                { label: "ai", ext: ".ai" },
                { label: "pdf", ext: ".pdf" }
            ]
        ];
        for (var colIdx = 0; colIdx < radioColumns.length; colIdx++) {
            var column = addRadioColumn(radioRow);
            for (var entryIdx = 0; entryIdx < radioColumns[colIdx].length; entryIdx++) {
                var spec = radioColumns[colIdx][entryIdx];
                addRadio(column, spec.label, spec.ext, spec.alt || null, !!spec.isDefault);
            }
        }

        function findSelectedRadioSpec() {
            for (var radioIdx = 0; radioIdx < radios.length; radioIdx++) {
                if (radios[radioIdx].ui.value) return radios[radioIdx];
            }
            return null;
        }

        var buttonRow = addButtonRow(extdialog);
        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel('button.cancel'), { name: "cancel" });
        btnOK = buttonRow.rightGroup.add("button", undefined, "OK", { name: "ok" });
        btnOK.enabled = false;
        btnCancel.onClick = function () { extdialog.close(0); };
        btnOK.onClick = function () { if (!referenceFolder) return; extdialog.close(1); };
        alignRightOnlyButtonRow(buttonRow);

        prepareDialogWindow(extdialog, launchScriptName + "_changeExt");
        if (extdialog.show() !== 1) return null;
        var selected = findSelectedRadioSpec();
        if (!selected) return null;
        return { referenceFolder: referenceFolder, primaryExt: selected.ext, fallbackExt: selected.alt };
    }

    // クリップグループ内削除の確認＋モード選択。戻り値: 'image' / 'group' / null
    function askDeleteModeWithConfirm(targetCount) {
        var deleteDialog = new Window("dialog", getLabel('dialog.clipGroupDelete'));
        setupWindow(deleteDialog);

        var msgText = getLabel('message.confirmDeleteLinks') + "\n" +
            kvLine('label.target', targetCount, 'label.items') + "\n\n" +
            getLabel('message.clipGroupDelete');
        var msg = deleteDialog.add("statictext", undefined, msgText, { multiline: true });
        msg.preferredSize.width = 360;

        var buttonRow = addButtonRow(deleteDialog);
        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel('button.cancel'), { name: "cancel" });
        var btnDeleteImageOnly = buttonRow.rightGroup.add("button", undefined, getLabel('button.deleteImageOnly'));
        var btnDeleteWithGroup = buttonRow.rightGroup.add("button", undefined, getLabel('button.deleteWithClipGroup'), { name: "ok" });

        btnCancel.onClick = function () { deleteDialog.close(0); };
        btnDeleteImageOnly.onClick = function () { deleteDialog.close(1); };
        btnDeleteWithGroup.onClick = function () { deleteDialog.close(2); };
        alignRightOnlyButtonRow(buttonRow);

        prepareDialogWindow(deleteDialog, launchScriptName + "_clipGroupDelete");
        var dialogResult = deleteDialog.show();
        if (dialogResult === 1) return 'image';
        if (dialogResult === 2) return 'group';
        return null;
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

    // ファイルビューアで表示（再利用パーツ） / Show in file viewer (reusable)

    /**
     * Path Finder（起動中のとき）か Finder で、フォルダーを開くかファイルを選択して表示する。
     * 補助アプリ /Applications/OpenInFileViewer.app に一時ファイルでパスを渡して起動する。
     * 補助アプリは illustrator-scripts の helpers/OpenInFileViewer.applescript から作る
     * @param {File|Folder} targetItem - 開くフォルダーか、選択して表示するファイル
     * @returns {boolean} 補助アプリを起動できたら true。無い・起動できない・macOS 以外のときは false
     */
    function openInFileViewer(targetItem) {
        /* 定数は巻き上げで未定義にならないよう関数内に置く / Kept local so hoisting never leaves them undefined */
        var viewerAppPath = "/Applications/OpenInFileViewer.app";
        var pathFilePath = "/tmp/open_in_file_viewer_path.txt";

        if ($.os.indexOf("Mac") === -1) return false;
        /* .app は実体がディレクトリなので Folder でも確かめる / An .app is a directory, so check it as a Folder too */
        if (!new Folder(viewerAppPath).exists && !new File(viewerAppPath).exists) return false;

        var pathFile = new File(pathFilePath);
        var written = false;
        try {
            pathFile.encoding = "UTF-8";
            pathFile.lineFeed = "Unix";
            if (pathFile.open("w")) {
                /* fsName で ~ ではなく絶対パスを渡す / fsName gives the absolute POSIX path */
                written = pathFile.write(targetItem.fsName);
            }
        } catch (e) {
        } finally {
            try { pathFile.close(); } catch (closeError) {}
        }
        return written && new File(viewerAppPath).execute();
    }

    // ファイルビューアで表示（再利用パーツ）ここまで / End of the reusable file viewer

    // =========================================
    // パレット構築 / Build palette
    // =========================================

    function showPalette() {
        var MAIN_LISTBOX_SIZE = [450, 190];
        var FOLDER_LISTBOX_SIZE = [450, 120];

        var palette = new Window("palette", getLabel('dialog.main'), undefined, { resizeable: false });
        setupWindow(palette);
        palette.preferredSize.width = 450;

        // 多重起動防止：既存パレットがあれば閉じる
        ignoreError(function () {
            if ($.global.__LIM_paletteWindow && $.global.__LIM_paletteWindow !== palette) {
                $.global.__LIM_paletteWindow.close();
            }
        });
        $.global.__LIM_paletteWindow = palette;

        var sourceEntries = uniqueFileEntries;
        var filteredEntries = sourceEntries;
        var suppressCanvasOnce = false;
        var pendingSelectionItemIndex = -1;

        // ボタン操作の再入防止。BridgeTalk の同期送信中も ScriptUI のイベントは回るため、
        // 委譲を伴うハンドラはこれで包んで二重実行を防ぐ（内部の isBusy とは別レイヤー）。
        var isActionRunning = false;
        function guardAction(handler) {
            return function () {
                if (isActionRunning) return;
                isActionRunning = true;
                try {
                    return handler.apply(this, arguments);
                } finally {
                    isActionRunning = false;
                }
            };
        }

        var topRow = palette.add("group");
        topRow.orientation = "row";
        topRow.alignChildren = ["fill", "top"];
        topRow.spacing = COLUMN_SPACING;

        var leftCol = topRow.add("group");
        leftCol.orientation = "column";
        leftCol.alignChildren = ["fill", "top"];

        var sortDropdown, ascRadio, descRadio;
        var currentVisibleSpecs = [];

        function createSortPanel(parent) {
            var sortPanel = parent.add("panel", undefined, getLabel('panel.sort'));
            setupPanel(sortPanel, 6);
            var sortKeyRow = sortPanel.add("group");
            sortKeyRow.orientation = "row";
            sortKeyRow.alignChildren = ["left", "center"];
            sortKeyRow.add("statictext", undefined, labelText('sort.by'));
            sortDropdown = sortKeyRow.add("dropdownlist", undefined, []);
            var orderRow = sortPanel.add("group");
            orderRow.orientation = "row";
            orderRow.alignChildren = ["left", "center"];
            ascRadio = orderRow.add("radiobutton", undefined, getLabel('sort.asc'));
            descRadio = orderRow.add("radiobutton", undefined, getLabel('sort.desc'));
            descRadio.value = true;
        }
        createSortPanel(leftCol);

        var optPanel = leftCol.add("panel", undefined, getLabel('panel.sameFile'));
        setupPanel(optPanel, 6);
        var dedupCheck = optPanel.add("checkbox", undefined, getLabel('checkbox.dedup'));
        dedupCheck.value = true;
        dedupCheck.helpTip = (uiLang === 'ja')
            ? "ON：同じリンクファイルを1行にまとめます。\nOFF：配置ごとに個別表示します。"
            : "ON: Group same linked files into one row.\nOFF: Each placement is listed separately.";
        var countColCheck = optPanel.add("checkbox", undefined, getLabel('checkbox.displayFileCount'));
        countColCheck.value = true;

        // 選択時にズーム表示：「同一ファイル」パネルの直下にグループで配置（左右中央揃え）
        var showOnCanvasGroup = leftCol.add("group");
        showOnCanvasGroup.orientation = "row";
        showOnCanvasGroup.alignChildren = ["center", "center"];
        showOnCanvasGroup.alignment = ["fill", "top"];
        var showOnCanvasCheck = showOnCanvasGroup.add("checkbox", undefined, getLabel('checkbox.showOnCanvas'));
        showOnCanvasCheck.value = true;

        var otherPanel = topRow.add("group");
        otherPanel.orientation = "column";
        otherPanel.alignChildren = ["fill", "top"];

        var otherTopRow = otherPanel.add("group");
        otherTopRow.orientation = "row";
        otherTopRow.alignChildren = ["fill", "top"];

        var sizeColCheck, unitCheck, dimScalePpiCheck, colorSpaceColCheck;

        function createDisplayOptionsPanel(parent) {
            var optionPanel = parent.add("panel", undefined, getLabel('panel.displayColumn'));
            setupPanel(optionPanel, 6);
            var sizeRow = optionPanel.add("group");
            sizeRow.orientation = "row";
            sizeRow.alignChildren = ["left", "center"];
            sizeColCheck = sizeRow.add("checkbox", undefined, getLabel('checkbox.displaySize'));
            unitCheck = optionPanel.add("checkbox", undefined, getLabel('checkbox.unit'));
            dimScalePpiCheck = optionPanel.add("checkbox", undefined, getLabel('checkbox.displayDimScalePpi'));
            colorSpaceColCheck = optionPanel.add("checkbox", undefined, getLabel('checkbox.displayColorSpace'));
            sizeColCheck.value = false;
            unitCheck.value = true;
            unitCheck.enabled = sizeColCheck.value;
            dimScalePpiCheck.value = false;
            colorSpaceColCheck.value = false;
        }
        createDisplayOptionsPanel(otherTopRow);

        var okCheck, brokenCheck, updateCheck, embeddedCheck;

        function createStatusFilterPanel(parent) {
            var filterPanel = parent.add("panel", undefined, getLabel('panel.status'));
            setupPanel(filterPanel, 6);
            var statusGroup = filterPanel.add("group");
            statusGroup.orientation = "column";
            statusGroup.alignChildren = ["left", "top"];
            statusGroup.spacing = 6;
            okCheck = statusGroup.add("checkbox", undefined, getLabel('checkbox.filterOk'));
            brokenCheck = statusGroup.add("checkbox", undefined, getLabel('checkbox.filterBroken'));
            updateCheck = statusGroup.add("checkbox", undefined, getLabel('checkbox.filterUpdate'));
            embeddedCheck = statusGroup.add("checkbox", undefined, getLabel('checkbox.filterEmbedded'));
            okCheck.value = true;
            brokenCheck.value = true;
            updateCheck.value = true;
            embeddedCheck.value = true;
        }
        createStatusFilterPanel(otherTopRow);

        var abFilterDropdown, abPrevBtn, abNextBtn;
        // 再構築中の onChange 発火を抑止（selection への代入でも onChange が走るため）
        var suppressArtboardChange = false;

        // アートボードドロップダウンの項目・ディム状態を現在のデータから作り直す。
        // 選べる項目を選んでいた場合は選択を維持し、そうでなければ「すべて」に戻す。
        function populateArtboardDropdown() {
            var prevIndex = abFilterDropdown.selection ? abFilterDropdown.selection.index : 0;
            var artboardsWithImages = {};
            for (var entryIdx = 0; entryIdx < allPlacementEntries.length; entryIdx++) {
                var abNum = allPlacementEntries[entryIdx].artboardNum;
                if (abNum !== null) artboardsWithImages[abNum] = true;
            }
            var artboardSep = (uiLang === 'ja') ? '：' : ': ';

            suppressArtboardChange = true;
            try {
                abFilterDropdown.removeAll();
                abFilterDropdown.add("item", getLabel('label.artboardAll'));
                for (var artboardIndex = 0; artboardIndex < artboardNames.length; artboardIndex++) {
                    var artboardName = artboardNames[artboardIndex] || "";
                    abFilterDropdown.add("item", (artboardIndex + 1) + artboardSep + (artboardName || getLabel('label.artboardFallback') + (artboardIndex + 1)));
                }

                var enabledCount = 0;
                for (var di = 0; di < artboardNames.length; di++) {
                    var isEnabled = !!artboardsWithImages[di + 1];
                    abFilterDropdown.items[di + 1].enabled = isEnabled;
                    if (isEnabled) enabledCount++;
                }

                var keepPrev = (prevIndex > 0 && prevIndex < abFilterDropdown.items.length && abFilterDropdown.items[prevIndex].enabled);
                abFilterDropdown.selection = keepPrev ? prevIndex : 0;
                abPrevBtn.enabled = (enabledCount > 1);
                abNextBtn.enabled = (enabledCount > 1);
            } finally {
                suppressArtboardChange = false;
            }
        }

        function createArtboardFilterPanel(parent) {
            var abPanel = parent.add("panel", undefined, getLabel('panel.artboard'));
            setupPanel(abPanel);
            abPanel.orientation = "row"; /* ドロップダウンと◀▶を横に並べる / dropdown and arrows in a row */
            abPanel.alignChildren = ["left", "center"];
            abPanel.alignment = ["fill", "top"];

            abFilterDropdown = abPanel.add("dropdownlist", undefined, []);
            abFilterDropdown.preferredSize.width = 200;

            abPrevBtn = abPanel.add("button", undefined, "");
            abPrevBtn.preferredSize = [22, 22];
            abPrevBtn.helpTip = getLabel('label.prevArtboardTip');
            attachArrowDraw(abPrevBtn, -1);
            abNextBtn = abPanel.add("button", undefined, "");
            abNextBtn.preferredSize = [22, 22];
            abNextBtn.helpTip = getLabel('label.nextArtboardTip');
            attachArrowDraw(abNextBtn, 1);

            populateArtboardDropdown();
        }
        createArtboardFilterPanel(otherPanel);

        var listHolder = palette.add("group");
        listHolder.orientation = "column";
        listHolder.alignChildren = ["fill", "top"];

        var listBox = null;
        var selectedFilePath = "";
        var selectedEntry = null;
        var restoreListSelectionByItemIndex = null;

        function getColumnSpec() {
            var cols = [];
            cols.push({ key: "statusIcon", title: "", width: 30 });
            cols.push({ key: "fileName", title: getLabel('column.fileName'), width: 210 });
            if (sizeColCheck.value) {
                cols.push({ key: "fileSize", title: unitCheck.value ? getLabel('column.fileSizeMb') : getLabel('column.fileSize'), width: 65 });
            }
            if (countColCheck.value) {
                cols.push({ key: "fileCount", title: getLabel('column.fileCount'), width: 45 });
            }
            if (dimScalePpiCheck.value) {
                cols.push({ key: "widthText", title: getLabel('column.widthMm'), width: 60 });
                cols.push({ key: "heightText", title: getLabel('column.heightMm'), width: 60 });
                cols.push({ key: "scaleText", title: getLabel('column.scale'), width: 60 });
                cols.push({ key: "ppiText", title: getLabel('column.ppi'), width: 50 });
            }
            if (colorSpaceColCheck.value) {
                cols.push({ key: "colorSpace", title: getLabel('column.colorSpace'), width: 160 });
            }
            var shouldShowArtboardColumn = !abFilterDropdown.selection || abFilterDropdown.selection.index === 0;
            if (shouldShowArtboardColumn) {
                cols.push({ key: "artboards", title: getLabel('column.artboards'), width: 70 });
            }
            return cols;
        }

        function createListBox() {
            if (listBox) {
                ignoreError(function () { listHolder.remove(listBox); });
            }
            var columns = getColumnSpec();
            var titles = [], widths = [];
            for (var colIdx = 0; colIdx < columns.length; colIdx++) {
                titles.push(columns[colIdx].title);
                widths.push(columns[colIdx].width);
            }
            listBox = listHolder.add("listbox", undefined, [], {
                numberOfColumns: titles.length,
                showHeaders: true,
                columnTitles: titles,
                columnWidths: widths,
                multiselect: false
            });
            listBox.preferredSize = MAIN_LISTBOX_SIZE;
            listBox.alignment = ["fill", "fill"];
        }

        function getStatusSortValue(statusCode) {
            if (statusCode === "broken") return 1;
            if (statusCode === "update") return 2;
            if (statusCode === "ok") return 3;
            if (statusCode === "embedded") return 4;
            return 9;
        }
        var SORT_SPECS = [
            { key: 'fileName', labelKey: 'sort.fileName', preferDesc: false, getValue: function (i) { return i.fileName; }, isVisible: function () { return true; } },
            { key: 'fileSize', labelKey: 'sort.fileSize', preferDesc: true, getValue: function (i) { return i.fileSizeBytes; }, isVisible: function () { return sizeColCheck.value; } },
            { key: 'fileCount', labelKey: 'sort.fileCount', preferDesc: true, getValue: function (i) { return i.fileCount; }, isVisible: function () { return countColCheck.value; } },
            { key: 'artboard', labelKey: 'sort.artboard', preferDesc: false, getValue: function (i) { return (i.artboardNum === null) ? null : i.artboardNum; }, isVisible: function () { return !abFilterDropdown.selection || abFilterDropdown.selection.index === 0; } },
            { key: 'width', labelKey: 'sort.width', preferDesc: true, getValue: function (i) { return i.widthMm; }, isVisible: function () { return dimScalePpiCheck.value; } },
            { key: 'height', labelKey: 'sort.height', preferDesc: true, getValue: function (i) { return i.heightMm; }, isVisible: function () { return dimScalePpiCheck.value; } },
            { key: 'scale', labelKey: 'sort.scale', preferDesc: true, getValue: function (i) { return i.scalePct; }, isVisible: function () { return dimScalePpiCheck.value; } },
            { key: 'ppi', labelKey: 'sort.ppi', preferDesc: true, getValue: function (i) { return i.ppi; }, isVisible: function () { return dimScalePpiCheck.value; } },
            { key: 'status', labelKey: 'sort.status', preferDesc: false, getValue: function (i) { return getStatusSortValue(i.statusCode); }, isVisible: function () { return true; } },
            { key: 'colorSpace', labelKey: 'sort.colorSpace', preferDesc: false, getValue: function (i) { return i.colorSpace || ""; }, isVisible: function () { return colorSpaceColCheck.value; } }
        ];

        function rebuildSortDropdown() {
            var prevKey = null;
            if (sortDropdown.selection && currentVisibleSpecs.length > 0) {
                var ps = currentVisibleSpecs[sortDropdown.selection.index];
                if (ps) prevKey = ps.key;
            }
            currentVisibleSpecs = [];
            for (var si = 0; si < SORT_SPECS.length; si++) {
                if (SORT_SPECS[si].isVisible()) currentVisibleSpecs.push(SORT_SPECS[si]);
            }
            sortDropdown.removeAll();
            var nextIdx = 0;
            for (var vi = 0; vi < currentVisibleSpecs.length; vi++) {
                sortDropdown.add("item", getLabel(currentVisibleSpecs[vi].labelKey));
                if (prevKey && currentVisibleSpecs[vi].key === prevKey) nextIdx = vi;
            }
            if (currentVisibleSpecs.length > 0) sortDropdown.selection = nextIdx;
        }

        function getSortValue(info, sortBy) {
            var spec = currentVisibleSpecs[sortBy];
            if (!spec) return info.fileName;
            return spec.getValue(info);
        }

        function isMissing(v) {
            return v === null || v === undefined || (typeof v === "number" && isNaN(v));
        }

        function padNumber(value, digits) {
            var text = String(value);
            while (text.length < digits) text = "0" + text;
            return text;
        }

        // 並べ替えの値を、文字列として比べて同じ順になるキーにする（降順は値を反転する）
        function buildSortValueKey(value, desc) {
            if (typeof value === "number") {
                /* 整数部11桁＋小数3桁にそろえる（toFixed の有効桁は約15桁）/ 11 integer digits and 3 decimals; toFixed keeps about 15 significant digits */
                var shifted = desc ? (5e10 - value) : (5e10 + value);
                return padNumber(shifted.toFixed(3), 15);
            }
            var text = String(value);
            if (!desc) return text + "\u0002";
            /* 文字コードを反転し、末尾に最大の文字を置く（短い方が後ろに並ぶ）/ Invert each code unit and end with the largest one, so the shorter string comes last */
            var inverted = "";
            for (var i = 0; i < text.length; i++) inverted += String.fromCharCode(0xFFFF - text.charCodeAt(i));
            return inverted + "\uFFFF";
        }

        // 比較関数を使わずに並べ替える（ExtendScript の比較関数つき sort() は並びが狂うことがある）。
        // 値の無い行は昇順・降順とも末尾、同じ値は index の昇順
        function sortEntriesByKey(entries, sortBy, desc) {
            var sortKeys = [];
            for (var i = 0; i < entries.length; i++) {
                var value = getSortValue(entries[i], sortBy);
                var valueKey = isMissing(value) ? "1" : "0" + buildSortValueKey(value, desc);
                sortKeys.push(valueKey + "\u0001" + padNumber(entries[i].index, 10) + "\u0001" + padNumber(i, 8));
            }
            sortKeys.sort();
            var sorted = [];
            for (var k = 0; k < sortKeys.length; k++) {
                var key = sortKeys[k];
                sorted.push(entries[parseInt(key.substring(key.length - 8), 10)]);
            }
            return sorted;
        }

        function rebuildList() {
            var selectionItemIndexToRestore = pendingSelectionItemIndex;
            pendingSelectionItemIndex = -1;
            if (selectionItemIndexToRestore < 0 && selectedEntry && selectedEntry.itemIndices && selectedEntry.itemIndices.length > 0) {
                selectionItemIndexToRestore = selectedEntry.itemIndices[0];
            }

            var sortBy = sortDropdown.selection ? sortDropdown.selection.index : 0;
            var desc = descRadio.value;

            var selectedArtboardIndex = abFilterDropdown.selection ? abFilterDropdown.selection.index : 0;
            var hasArtboardFilter = selectedArtboardIndex > 0;
            var targetArtboardNumber = selectedArtboardIndex;
            var allowOk = okCheck.value;
            var allowBroken = brokenCheck.value;
            var allowUpdate = updateCheck.value;
            var allowEmbedded = embeddedCheck.value;
            var hasStatusFlt = !(allowOk && allowBroken && allowUpdate && allowEmbedded);

            if (hasStatusFlt || hasArtboardFilter) {
                filteredEntries = [];
                for (var sourceIdx = 0; sourceIdx < sourceEntries.length; sourceIdx++) {
                    var entry = sourceEntries[sourceIdx];
                    if (hasStatusFlt) {
                        var statusCode = entry.statusCode;
                        if (statusCode === "ok" && !allowOk) continue;
                        if (statusCode === "broken" && !allowBroken) continue;
                        if (statusCode === "update" && !allowUpdate) continue;
                        if (statusCode === "embedded" && !allowEmbedded) continue;
                    }
                    if (hasArtboardFilter) {
                        var matchesArtboard = entry.artboardSet
                            ? !!entry.artboardSet[targetArtboardNumber]
                            : (entry.artboardNum === targetArtboardNumber);
                        if (!matchesArtboard) continue;
                    }
                    filteredEntries.push(entry);
                }
            } else {
                filteredEntries = sourceEntries.slice();
            }

            filteredEntries = sortEntriesByKey(filteredEntries, sortBy, desc);

            var columns = getColumnSpec();
            var useUnifiedSize = unitCheck.value;
            listBox.removeAll();
            for (var rowIdx = 0; rowIdx < filteredEntries.length; rowIdx++) {
                var info = filteredEntries[rowIdx];
                var firstKey = columns[0].key;
                var firstText = info[firstKey];
                var row = listBox.add("item", (firstText === undefined || firstText === null) ? "" : String(firstText));
                for (var colIdx = 1; colIdx < columns.length; colIdx++) {
                    var key = columns[colIdx].key;
                    var cellText;
                    if (key === "fileSize") {
                        cellText = useUnifiedSize ? formatFileSize(info.fileSizeBytes) : formatFileSizeAuto(info.fileSizeBytes);
                    } else if (key === "fileCount") {
                        cellText = String(info.fileCount);
                    } else {
                        cellText = info[key];
                    }
                    row.subItems[colIdx - 1].text = (cellText === undefined || cellText === null) ? "" : cellText;
                }
            }

            if (restoreListSelectionByItemIndex) {
                restoreListSelectionByItemIndex(selectionItemIndexToRestore);
            }
            /* ［一括埋め込み解除］は一覧の中身で使えるかが変わる / Unembed All depends on what the list shows */
            if (unembedAllBtn) updateUnembedAllState();
        }

        function onSortChange() {
            var idx = sortDropdown.selection ? sortDropdown.selection.index : 0;
            var spec = currentVisibleSpecs[idx];
            if (spec && spec.preferDesc) {
                descRadio.value = true;
                ascRadio.value = false;
            }
            rebuildList();
        }

        function onDedupClick() {
            pendingSelectionItemIndex = (selectedEntry && selectedEntry.itemIndices && selectedEntry.itemIndices.length > 0)
                ? selectedEntry.itemIndices[0]
                : -1;
            sourceEntries = dedupCheck.value ? uniqueFileEntries : allPlacementEntries;
            rebuildList();
        }

        function applyArtboardFilter() {
            if (suppressArtboardChange) return;
            var selectedArtboardIndex = abFilterDropdown.selection ? abFilterDropdown.selection.index : 0;
            if (selectedArtboardIndex > 0) {
                delegateFitArtboard(selectedArtboardIndex - 1);
            }
            createListBox();
            bindListBoxEvents();
            rebuildSortDropdown();
            palette.layout.layout(true);
            rebuildList();
        }

        function stepArtboard(direction) {
            var itemCount = abFilterDropdown.items.length;
            if (itemCount <= 1) return;
            var currentIdx = abFilterDropdown.selection ? abFilterDropdown.selection.index : 0;
            var next = currentIdx;
            for (var step = 0; step < itemCount; step++) {
                next = next + direction;
                if (next < 1) next = itemCount - 1;
                else if (next >= itemCount) next = 1;
                if (abFilterDropdown.items[next].enabled) {
                    abFilterDropdown.selection = next;
                    applyArtboardFilter();
                    return;
                }
            }
        }

        function recreateListBoxAndRebuildList() {
            createListBox();
            bindListBoxEvents();
            rebuildSortDropdown();
            palette.layout.layout(true);
            rebuildList();
        }

        function onSizeColClick() {
            unitCheck.enabled = sizeColCheck.value;
            recreateListBoxAndRebuildList();
        }

        var pathPanel, pathStaticText, fullPathCheck, dropboxCheck, fileNameCheck;

        function createPathPanel(parent) {
            pathPanel = parent.add("panel", undefined, getLabel('panel.path'));
            setupPanel(pathPanel);

            var pathRow = pathPanel.add("group");
            pathRow.orientation = "row";
            pathRow.alignChildren = ["fill", "center"];

            pathStaticText = pathRow.add("statictext", undefined, getLabel('label.pathPlaceholder'), { multiline: true });
            pathStaticText.alignment = ["fill", "fill"];
            pathStaticText.preferredSize = [450, 20];
            pathStaticText.helpTip = getLabel('label.pathHelpTip');

            var pathOptRow = pathPanel.add("group");
            pathOptRow.orientation = "row";
            pathOptRow.alignment = "fill";
            pathOptRow.alignChildren = ["fill", "center"];

            var pathOptLeft = pathOptRow.add("group");
            pathOptLeft.orientation = "row";
            pathOptLeft.alignChildren = ["left", "center"];
            pathOptLeft.alignment = ["left", "center"];
            fullPathCheck = pathOptLeft.add("checkbox", undefined, getLabel('checkbox.fullPath'));
            if (DROPBOX_PREFIXES.length > 0) {
                dropboxCheck = pathOptLeft.add("checkbox", undefined, getLabel('checkbox.dropbox'));
                dropboxCheck.value = true;
            } else {
                dropboxCheck = { value: false, enabled: false };
            }
            fileNameCheck = pathOptLeft.add("checkbox", undefined, getLabel('checkbox.fileName'));
            fullPathCheck.value = false;
            fileNameCheck.value = false;

            var pathOptSpacer = pathOptRow.add("group");
            pathOptSpacer.alignment = ["fill", "fill"];

            var pathOptRight = pathOptRow.add("group");
            pathOptRight.orientation = "row";
            pathOptRight.alignChildren = ["right", "center"];
            pathOptRight.alignment = ["right", "center"];
        }
        createPathPanel(palette);

        function requireSelectedEntry(handler) {
            return function () {
                if (!selectedEntry) {
                    setStatus(getLabel('message.selectItem'));
                    return;
                }
                return handler.apply(this, arguments);
            };
        }

        function buildDisplayedPath(absPath) {
            if (!absPath || absPath === "---") return absPath;
            var displayPath = fileNameCheck.value ? absPath : toFolderOnly(absPath);
            if (fullPathCheck.value) return displayPath;
            return formatDisplayPath(displayPath, true, dropboxCheck.value);
        }

        function updateSelectedEntryDisplay(info) {
            selectedEntry = info;
            selectedFilePath = info.filePath;
            pathStaticText.text = buildDisplayedPath(info.filePath);
            updateActionButtonStates();
            highlightFolderFor(info.filePath);
        }

        function handleListSelectionChange() {
            if (listBox.selection === null) return;
            var info = filteredEntries[listBox.selection.index];
            updateSelectedEntryDisplay(info);
            if (suppressCanvasOnce) {
                suppressCanvasOnce = false;
                return;
            }
            if (showOnCanvasCheck.value) selectPlacedItemsOnCanvas(info);
        }

        function bindListBoxEvents() {
            if (!listBox) return;
            listBox.onChange = handleListSelectionChange;
        }

        restoreListSelectionByItemIndex = function (itemIndexToRestore) {
            if (itemIndexToRestore < 0 || !filteredEntries || filteredEntries.length === 0) return;
            for (var i = 0; i < filteredEntries.length; i++) {
                var entry = filteredEntries[i];
                if (!entry || !entry.itemIndices) continue;
                for (var j = 0; j < entry.itemIndices.length; j++) {
                    if (entry.itemIndices[j] === itemIndexToRestore) {
                        suppressCanvasOnce = true;
                        updateSelectedEntryDisplay(entry);
                        try {
                            var targetItem = listBox.items[i];
                            listBox.selection = targetItem;
                            if (typeof listBox.revealItem === "function") {
                                listBox.revealItem(targetItem);
                            }
                        } catch (e) {
                            ignoreError(function () { listBox.selection = i; });
                        }
                        return;
                    }
                }
            }
        };

        function updatePathDisplay() {
            if (!selectedFilePath) return;
            pathStaticText.text = buildDisplayedPath(selectedFilePath);
        }

        function onPathOptionChange() {
            updatePathDisplay();
            populateFoldersList();
        }

        createListBox();
        bindListBoxEvents();
        rebuildSortDropdown();
        for (var initSi = 0; initSi < currentVisibleSpecs.length; initSi++) {
            if (currentVisibleSpecs[initSi].key === 'fileCount') {
                sortDropdown.selection = initSi;
                break;
            }
        }
        rebuildList();

        function updateFullPathEnable() {
            fullPathCheck.enabled = !dropboxCheck.value;
            if (!fullPathCheck.enabled) fullPathCheck.value = false;
        }

        function onDropboxClick() {
            updateFullPathEnable();
            onPathOptionChange();
        }

        function onFileNameClick() {
            updatePathDisplay();
            pathPanel.layout.layout(true);
            palette.layout.layout(true);
        }
        updateFullPathEnable();

        function bindPaletteEvents() {
            sortDropdown.onChange = onSortChange;
            ascRadio.onClick = rebuildList;
            descRadio.onClick = rebuildList;
            dedupCheck.onClick = onDedupClick;
            okCheck.onClick = rebuildList;
            brokenCheck.onClick = rebuildList;
            updateCheck.onClick = rebuildList;
            embeddedCheck.onClick = rebuildList;
            abFilterDropdown.onChange = applyArtboardFilter;
            abPrevBtn.onClick = function () { stepArtboard(-1); };
            abNextBtn.onClick = function () { stepArtboard(1); };
            unitCheck.onClick = recreateListBoxAndRebuildList;
            sizeColCheck.onClick = onSizeColClick;
            countColCheck.onClick = recreateListBoxAndRebuildList;
            dimScalePpiCheck.onClick = recreateListBoxAndRebuildList;
            colorSpaceColCheck.onClick = recreateListBoxAndRebuildList;
            fullPathCheck.onClick = onPathOptionChange;
            dropboxCheck.onClick = onDropboxClick;
            fileNameCheck.onClick = onFileNameClick;
        }
        bindPaletteEvents();

        // エントリが埋め込み画像（rasterItems 由来）かどうか
        function isEmbeddedEntry(entry) {
            return !!(entry && entry.kind === "raster");
        }

        // --- アクションボタン行（M1 では削除/リネーム/再リンク/コピーはスタブ）---
        var actionBtnRow = pathPanel.add("group");
        actionBtnRow.orientation = "row";
        actionBtnRow.alignment = ["fill", "top"];
        actionBtnRow.alignChildren = ["fill", "center"];

        var actionBtnLeft = actionBtnRow.add("group");
        actionBtnLeft.orientation = "row";
        actionBtnLeft.alignChildren = ["left", "center"];
        actionBtnLeft.alignment = ["left", "center"];

        var actionBtnSpacer = actionBtnRow.add("group");
        actionBtnSpacer.alignment = ["fill", "fill"];

        var actionBtnRight = actionBtnRow.add("group");
        actionBtnRight.orientation = "row";
        actionBtnRight.alignChildren = ["right", "center"];
        actionBtnRight.alignment = ["right", "center"];

        var openFileBtn = actionBtnRight.add("button", undefined, getLabel('button.open'));
        openFileBtn.preferredSize = [50, 24];
        openFileBtn.onClick = requireSelectedEntry(function () {
            var absPath = selectedEntry.filePath;
            if (!absPath || absPath === "---") { setStatus(getLabel('message.noValidPath')); return; }
            var fileToOpen = new File(absPath);
            if (!fileToOpen.exists) { setStatus(getLabel('message.linkFileNotFound') + absPath); return; }
            fileToOpen.execute();
        });

        var deleteLinkBtn = actionBtnRight.add("button", undefined, getLabel('button.delete'));
        deleteLinkBtn.preferredSize = [50, 24];
        deleteLinkBtn.onClick = requireSelectedEntry(guardAction(handleDeleteSelected));

        var renameLinkBtn = actionBtnRight.add("button", undefined, getLabel('button.rename'));
        renameLinkBtn.preferredSize = [70, 24];
        renameLinkBtn.onClick = requireSelectedEntry(guardAction(handleRenameSelected));

        var copyFileNameBtn = actionBtnLeft.add("button", undefined, getLabel('button.copyFileName'));
        copyFileNameBtn.onClick = requireSelectedEntry(guardAction(handleCopyFileName));

        var reloadOneBtn = actionBtnRight.add("button", undefined, getLabel('button.relinkSelected'));
        reloadOneBtn.preferredSize = [94, 24];
        reloadOneBtn.onClick = requireSelectedEntry(guardAction(handleRelinkSelected));

        // --- 埋め込み／埋め込み解除行（アクションボタン行と同じく、対象はリストで選択中の画像）---
        var embedRow = pathPanel.add("group");
        embedRow.orientation = "row";
        embedRow.alignment = "fill";
        embedRow.alignChildren = ["left", "center"];

        var embedBtn = embedRow.add("button", undefined, getLabel('button.embed'));
        embedBtn.helpTip = (uiLang === 'ja')
            ? "選択中のリンクを埋め込み画像に変換します。\nPSD はクリップグループ外のときグループ解除します。"
            : "Embed the selected link.\nPSD files are ungrouped unless they are inside a clip group.";
        embedBtn.onClick = requireSelectedEntry(guardAction(handleEmbedSelected));

        var unembedBtn = embedRow.add("button", undefined, getLabel('button.unembed'));
        unembedBtn.helpTip = (uiLang === 'ja')
            ? "選択中の埋め込み画像をリンク画像に戻します。\n元ファイルが不明な場合は「Links」フォルダーへ PSD を書き出してリンクします。"
            : "Turn the selected embedded image back into a link.\nWhen the original file is unknown, a PSD is exported into the \"Links\" folder.";
        unembedBtn.onClick = requireSelectedEntry(guardAction(handleUnembedSelected));

        var unembedAllBtn = embedRow.add("button", undefined, getLabel('button.unembedAll'));
        unembedAllBtn.helpTip = (uiLang === 'ja')
            ? "一覧に表示中の埋め込み画像（ステータス・アートボードの絞り込みに従う）を、まとめてリンク画像に戻します。\n元ファイルが不明な場合は、［リンク］パネルと同じファイル名で「Links」フォルダーへ PSD を書き出します。"
            : "Turn every embedded image shown in the list (after the status and artboard filters) back into a link.\nWhen the original file is unknown, a PSD named as in the Links panel is exported into the \"Links\" folder.";
        unembedAllBtn.onClick = guardAction(handleUnembedAll);

        var collectAfterRelinkCheck = embedRow.add("checkbox", undefined, getLabel('checkbox.collectAfterRelink'));
        collectAfterRelinkCheck.value = true;
        collectAfterRelinkCheck.helpTip = (uiLang === 'ja')
            ? "埋め込み解除後、リンク先をドキュメントと同階層の「Links」フォルダーへコピーします。"
            : "After unembedding, copy the linked file into the \"Links\" folder next to the document.";

        function updateRelinkButtonLabel() {
            var placementCount = (selectedEntry && selectedEntry.itemIndices) ? selectedEntry.itemIndices.length : 0;
            var useBatchLabel = dedupCheck.value && placementCount > 1;
            var nextLabel = useBatchLabel ? getLabel('button.relinkAll') : getLabel('button.relinkSelected');
            var nextWidth = 94, nextHeight = 24;
            reloadOneBtn.text = nextLabel;
            reloadOneBtn.preferredSize = [nextWidth, nextHeight];
            reloadOneBtn.size = [nextWidth, nextHeight];
            ignoreError(function () {
                reloadOneBtn.bounds = [reloadOneBtn.bounds[0], reloadOneBtn.bounds[1], reloadOneBtn.bounds[0] + nextWidth, reloadOneBtn.bounds[1] + nextHeight];
            });
            safeRelayout(actionBtnRight, actionBtnRow, pathPanel, palette);
        }

        // ［一括埋め込み解除］と［再リンク後に収集］の使える・使えないを、選択中の画像と一覧の中身で決める
        function updateUnembedAllState() {
            var hasEmbeddedInList = (collectEmbeddedIndicesInList().length > 0);
            unembedAllBtn.enabled = hasEmbeddedInList;
            // ［再リンク後に収集］は埋め込み解除のオプションなので、どちらも使えないときは一緒にディムにする
            collectAfterRelinkCheck.enabled = isEmbeddedEntry(selectedEntry) || hasEmbeddedInList;
        }

        function updateActionButtonStates() {
            var hasSelection = (selectedEntry !== null);
            // 埋め込み画像はリンク元ファイルを持たないため、ファイル操作系は対象外
            var canUseLinkFile = hasSelection && !isEmbeddedEntry(selectedEntry);
            var canUnembed = hasSelection && isEmbeddedEntry(selectedEntry);
            embedBtn.enabled = canUseLinkFile;
            unembedBtn.enabled = canUnembed;
            updateUnembedAllState();
            reloadOneBtn.enabled = canUseLinkFile;
            renameLinkBtn.enabled = canUseLinkFile;
            openFileBtn.enabled = canUseLinkFile;
            deleteLinkBtn.enabled = hasSelection;
            copyFileNameBtn.enabled = hasSelection;
            updateRelinkButtonLabel();
        }
        updateActionButtonStates();

        // --- リンクフォルダ一覧 ---
        var linkedFolderPaths = [];
        function rebuildFolderList() {
            var linkedFolderMap = {};
            linkedFolderPaths = [];
            for (var fi = 0; fi < allPlacementEntries.length; fi++) {
                var filePath = allPlacementEntries[fi].filePath;
                if (filePath && filePath !== "---") {
                    var linkedFolderPath = pathParent(filePath);
                    if (linkedFolderPath && !linkedFolderMap[linkedFolderPath]) {
                        linkedFolderMap[linkedFolderPath] = true;
                        linkedFolderPaths.push(linkedFolderPath);
                    }
                }
            }
            linkedFolderPaths.sort();
        }
        rebuildFolderList();

        var folderCountLabel = pathPanel.add("statictext", undefined, getLabel('label.linkedFolders') + " (" + withUnit(linkedFolderPaths.length, 'label.items') + ")");
        var foldersListBox = pathPanel.add("listbox", undefined, [], { multiselect: false });
        foldersListBox.preferredSize = FOLDER_LISTBOX_SIZE;
        foldersListBox.alignment = ["fill", "fill"];

        function populateFoldersList() {
            foldersListBox.removeAll();
            for (var ii = 0; ii < linkedFolderPaths.length; ii++) {
                foldersListBox.add("item", formatDisplayPath(linkedFolderPaths[ii], !fullPathCheck.value, dropboxCheck.value));
            }
        }
        populateFoldersList();

        // ドキュメントから再読込してリストを更新（[更新] ボタン・将来のミューテーション後に使用）
        function refreshFromDoc() {
            var ok = loadData();
            if (ok === null) return; /* 別の委譲が実行中：現在の表示を壊さない */
            updateEmptyStateVisibility();
            populateArtboardDropdown();
            if (!ok) {
                sourceEntries = [];
                filteredEntries = [];
                if (listBox) listBox.removeAll();
                selectedEntry = null;
                selectedFilePath = "";
                pathStaticText.text = getLabel('label.pathPlaceholder');
                rebuildFolderList();
                folderCountLabel.text = getLabel('label.linkedFolders') + " (" + withUnit(linkedFolderPaths.length, 'label.items') + ")";
                populateFoldersList();
                updateActionButtonStates();
                return;
            }
            sourceEntries = dedupCheck.value ? uniqueFileEntries : allPlacementEntries;

            if (selectedEntry) {
                var anchor = (selectedEntry.itemIndices && selectedEntry.itemIndices.length > 0) ? selectedEntry.itemIndices[0] : -1;
                var rematched = null;
                if (anchor >= 0) {
                    for (var srcIdx = 0; srcIdx < sourceEntries.length; srcIdx++) {
                        var candidateEntry = sourceEntries[srcIdx];
                        for (var idxIdx = 0; idxIdx < candidateEntry.itemIndices.length; idxIdx++) {
                            if (candidateEntry.itemIndices[idxIdx] === anchor) { rematched = candidateEntry; break; }
                        }
                        if (rematched) break;
                    }
                }
                selectedEntry = rematched;
                selectedFilePath = rematched ? rematched.filePath : "";
                pathStaticText.text = selectedFilePath ? buildDisplayedPath(selectedFilePath) : getLabel('label.pathPlaceholder');
                updateActionButtonStates();
            }

            rebuildFolderList();
            folderCountLabel.text = getLabel('label.linkedFolders') + " (" + withUnit(linkedFolderPaths.length, 'label.items') + ")";
            populateFoldersList();
            /* アートボード絞り込みが解除されると列構成が変わるためリストごと作り直す */
            recreateListBoxAndRebuildList();
            if (selectedEntry) highlightFolderFor(selectedEntry.filePath);
        }

        foldersListBox.onDoubleClick = function () {
            if (foldersListBox.selection === null) return;
            var idx = foldersListBox.selection.index;
            try {
                var folderPath = linkedFolderPaths[idx];
                var ff = new Folder(folderPath);
                if (ff.exists && !openInFileViewer(ff)) ff.execute();
            } catch (e) {
                setStatus(getLabel('message.openFolderFailed') + e.message);
            }
        };

        // --- フォルダ操作行（M1 では再リンク/拡張子変更/収集はスタブ）---
        var folderActionRow = pathPanel.add("group");
        folderActionRow.orientation = "row";
        folderActionRow.alignment = "fill";
        folderActionRow.alignChildren = ["fill", "center"];

        var folderActionLeft = folderActionRow.add("group");
        folderActionLeft.orientation = "row";
        folderActionLeft.alignChildren = ["left", "center"];
        folderActionLeft.alignment = ["left", "center"];

        var openFolderBtn = folderActionLeft.add("button", undefined, getLabel('button.openFolder'));
        openFolderBtn.onClick = function () {
            if (foldersListBox.selection === null) { setStatus(getLabel('message.selectLinkedFolder')); return; }
            try {
                var folderPath = linkedFolderPaths[foldersListBox.selection.index];
                var folderToOpen = new Folder(folderPath);
                if (folderToOpen.exists && !openInFileViewer(folderToOpen)) folderToOpen.execute();
            } catch (e) {
                setStatus(getLabel('message.openFolderFailed') + e.message);
            }
        };

        var folderActionSpacer = folderActionRow.add("group");
        folderActionSpacer.alignment = ["fill", "fill"];

        var folderActionRight = folderActionRow.add("group");
        folderActionRight.orientation = "row";
        folderActionRight.alignChildren = ["right", "center"];
        folderActionRight.alignment = ["right", "center"];

        var reloadFolderBtn = folderActionLeft.add("button", undefined, getLabel('button.relinkFolder'));
        reloadFolderBtn.onClick = guardAction(handleRelinkFolder);
        reloadFolderBtn.enabled = false;

        var changeExtensionBtn = folderActionLeft.add("button", undefined, getLabel('button.changeExtension'));
        changeExtensionBtn.onClick = guardAction(handleChangeExtension);
        changeExtensionBtn.enabled = false;

        var collectLinksBtn = folderActionRight.add("button", undefined, getLabel('button.collectLinks'));
        collectLinksBtn.onClick = guardAction(handleCollectLinks);

        foldersListBox.onChange = function () {
            var hasSelection = (foldersListBox.selection !== null);
            reloadFolderBtn.enabled = hasSelection;
            openFolderBtn.enabled = hasSelection;
            changeExtensionBtn.enabled = hasSelection;
        };

        function highlightFolderFor(absPath) {
            if (!absPath || absPath === "---") { foldersListBox.selection = null; return; }
            var folder = pathParent(absPath);
            if (!folder) return;
            for (var folderIdx = 0; folderIdx < linkedFolderPaths.length; folderIdx++) {
                if (linkedFolderPaths[folderIdx] === folder) {
                    ignoreError(function () {
                        foldersListBox.selection = foldersListBox.items[folderIdx];
                        if (typeof foldersListBox.revealItem === "function") {
                            foldersListBox.revealItem(foldersListBox.items[folderIdx]);
                        }
                    });
                    return;
                }
            }
            foldersListBox.selection = null;
        }

        function selectPlacedItemsOnCanvas(info) {
            if (!info) return;
            if (!delegateSelect(info.itemIndices)) setStatus(getLabel('status.staleDocument'));
        }

        // 一覧を読んだときとドキュメントが変わっていた：読み込み直して知らせる
        function handleStaleResult() {
            selectedEntry = null;
            selectedFilePath = "";
            refreshFromDoc();
            updateActionButtonStates();
            setStatus(getLabel('status.staleReloaded'));
        }

        // 書き換えの委譲結果を受けて一覧を読み直す。結果（件数）を表示してよければ true
        function reloadAfterMutation(counts) {
            if (counts && counts.stale) { handleStaleResult(); return false; }
            /* refreshFromDoc の送信で lastBridgeError が消えるので先に控える / Keep the error text before refreshFromDoc clears it */
            var failedText = counts ? "" : actionFailedText();
            refreshFromDoc();
            if (!counts) { setStatus(failedText); return false; }
            return true;
        }

        // 一覧の添字が今のドキュメントを指しているかを確かめる（ファイルを書き換える前に使う）。合わなければ知らせて false
        function verifyLoadedTargets(indices) {
            var verified = parseWorkerResult(delegate("$.global.__LIM.verify(" + jsIntArray(indices) + "," + buildGuardExpr(indices) + ")"));
            if (verified.marker === "OK") return true;
            if (verified.marker === "STALE") handleStaleResult();
            else if (verified.marker === "NODOC") setStatus(getLabel('status.noDocument'));
            else setStatus(actionFailedText());
            return false;
        }

        // ---- ミューテーション系ハンドラ（File 操作はパレット側、リンク差替/削除は worker 委譲）----

        function handleDeleteSelected() {
            var indices = selectedEntry.itemIndices || [];
            if (indices.length === 0) return;
            var probe = parseWorkerResult(delegate("$.global.__LIM.probeDelete(" + jsIntArray(indices) + "," + buildGuardExpr(indices) + ")"));
            if (probe.marker === "NODOC") { setStatus(getLabel('status.noDocument')); return; }
            if (probe.marker === "STALE") { handleStaleResult(); return; }
            if (probe.marker !== "CLIP" && probe.marker !== "PLAIN") { setStatus(actionFailedText()); return; }
            var clipMode = 'image';
            if (probe.marker === "CLIP") {
                clipMode = askDeleteModeWithConfirm(indices.length);
                if (clipMode === null) return;
            } else {
                var confirmMessage = getLabel('message.confirmDeleteLinks') + "\n" + kvLine('label.target', indices.length, 'label.items');
                if (!confirm(confirmMessage, true)) return;
            }
            var counts = parseCountsResult(parseWorkerResult(delegate(
                "$.global.__LIM.del(" + jsIntArray(indices) + "," + jsString(clipMode) + "," + buildGuardExpr(indices) + ")", MUTATION_TIMEOUT_SEC)));
            selectedEntry = null;
            selectedFilePath = "";
            if (!reloadAfterMutation(counts)) return;
            updateActionButtonStates();
            setStatus(getLabel('message.deleteDone') + "／" + kvLine('label.success', counts.success, 'label.items') + "／" + kvLine('label.failed', counts.failed, 'label.items'));
        }

        function handleRenameSelected() {
            var absPath = selectedEntry.filePath;
            if (!absPath || absPath === "---") { setStatus(getLabel('message.noValidPath')); return; }
            var oldFile = new File(absPath);
            if (!oldFile.exists) { setStatus(getLabel('message.linkFileNotFound') + absPath); return; }
            var oldName = getRealFileName(oldFile);
            var oldFolder = oldFile.parent;
            var newName = promptNewFileName(oldName);
            if (newName === null) return;
            if (newName === oldName) { setStatus(getLabel('message.nameUnchanged')); return; }
            if (/[\/\\]/.test(newName)) { setStatus(getLabel('message.invalidFileName')); return; }
            var newFile = new File(oldFolder.fsName + "/" + newName);
            /* ［同一ファイルをまとめる］がオフでも、同じファイルを使う配置をすべて張り替える（残すとリンク切れになる）/ Relink every placement of the file, even when Group Same Files is off; the rest would break */
            var pairs = [];
            for (var i = 0; i < allPlacementEntries.length; i++) {
                var placement = allPlacementEntries[i];
                if (placement.kind !== "raster" && placement.filePath === absPath) pairs.push([placement.itemIndex, newFile.fsName]);
            }
            /* 名前を変える前に、一覧が今のドキュメントのものか確かめる / Before renaming, check that the list is still the current document's */
            var pairIndices = [];
            for (var j = 0; j < pairs.length; j++) pairIndices.push(pairs[j][0]);
            if (!verifyLoadedTargets(pairIndices)) return;
            if (!prepareRenameOverwrite(oldFile, newFile)) return;
            var renamed = tryGet(function () { return oldFile.rename(newName); }, false);
            if (!renamed) { setStatus(getLabel('message.renameFailed')); return; }
            var counts = delegateRelinkPairs(pairs);
            if (!reloadAfterMutation(counts)) return;
            setStatus(labelValueText('message.renameDone', oldName + " → " + newName) + "／" + kvLine('label.success', counts.success, 'label.items'));
        }

        function handleCopyFileName() {
            var name = selectedEntry.fileName || "";
            var res = parseWorkerResult(delegate("$.global.__LIM.copyText(" + jsString(name) + ")"));
            if (res.marker === "OK") setStatus(labelValueText('message.copyFileNameDone', name));
            else setStatus(getLabel('message.copyFileNameFailed'));
        }

        function handleRelinkSelected() {
            var idxs = selectedEntry.itemIndices || [];
            if (idxs.length > 1) {
                var confirmMessage = getLabel('message.confirmBatchRelink') + "\n" + kvLine('label.target', idxs.length, 'label.items');
                if (!confirm(confirmMessage)) return;
            }
            var picked = File.openDialog(getLabel('label.selectNewLinkFile'));
            if (!picked) return;
            var pairs = [];
            for (var i = 0; i < idxs.length; i++) pairs.push([idxs[i], picked.fsName]);
            var counts = delegateRelinkPairs(pairs);
            if (!reloadAfterMutation(counts)) return;
            setStatus(getLabel('message.relinkDone') + "／" + kvLine('label.success', counts.success, 'label.items') + "／" + kvLine('label.failed', counts.failed, 'label.items'));
        }

        function handleEmbedSelected() {
            if (isEmbeddedEntry(selectedEntry)) return; /* 既に埋め込み済み */
            var idxs = selectedEntry.itemIndices || [];
            if (idxs.length === 0) { setStatus(getLabel('message.selectItem')); return; }
            if (idxs.length > 1) {
                var confirmMessage = getLabel('message.confirmBatchEmbed') + "\n" + kvLine('label.target', idxs.length, 'label.items');
                if (!confirm(confirmMessage)) return;
            }
            var counts = delegateEmbed(idxs);
            if (!reloadAfterMutation(counts)) return;
            setStatus(getLabel('message.embedDone') + "／" + kvLine('label.success', counts.success, 'label.items') + "／" + kvLine('label.failed', counts.failed, 'label.items'));
        }

        function handleUnembedSelected() {
            if (!isEmbeddedEntry(selectedEntry)) return; /* 対象は埋め込み画像のみ */
            var idxs = selectedEntry.itemIndices || [];
            if (idxs.length === 0) { setStatus(getLabel('message.selectItem')); return; }
            runUnembed(idxs);
        }

        // 一覧に表示中（絞り込み後）の埋め込み画像の itemIndex をすべて集める
        function collectEmbeddedIndicesInList() {
            var idxs = [];
            for (var i = 0; i < filteredEntries.length; i++) {
                var entry = filteredEntries[i];
                if (!isEmbeddedEntry(entry)) continue;
                var entryIndices = entry.itemIndices || [];
                for (var j = 0; j < entryIndices.length; j++) idxs.push(entryIndices[j]);
            }
            return idxs;
        }

        function handleUnembedAll() {
            var idxs = collectEmbeddedIndicesInList();
            if (idxs.length === 0) { setStatus(getLabel('message.noEmbeddedInList')); return; }
            var confirmMessage = getLabel('message.confirmUnembedAll') + "\n" + kvLine('label.target', idxs.length, 'label.items');
            if (!confirm(confirmMessage)) return;
            runUnembed(idxs);
        }

        // 埋め込み解除を実行して一覧を読み直し、結果を表示する
        function runUnembed(idxs) {
            var counts = delegateUnembed(idxs, collectAfterRelinkCheck.value);
            selectedEntry = null;
            selectedFilePath = "";
            if (!reloadAfterMutation(counts)) return;
            setStatus(getLabel('message.unembedDone')
                + "／" + kvLine('label.success', counts.success, 'label.items')
                + "／" + kvLine('label.skipped', counts.skipped, 'label.items')
                + "／" + kvLine('label.failed', counts.failed, 'label.items'));
            var details = counts.details || [];
            if (details.length > 0) {
                var lines = [getLabel('message.unembedFailedDetail'), ""];
                for (var i = 0; i < details.length; i++) {
                    lines.push(details[i].name + "：" + unembedReasonText(details[i].code));
                }
                alert(lines.join("\n"));
            }
        }

        function handleRelinkFolder() {
            if (foldersListBox.selection === null) { setStatus(getLabel('message.selectLinkedFolder')); return; }
            var oldFolder = linkedFolderPaths[foldersListBox.selection.index];
            var newFolder = Folder.selectDialog(getLabel('label.selectAltFolder'));
            if (!newFolder) return;
            var pairs = [], total = 0, missing = 0;
            for (var k = 0; k < allPlacementEntries.length; k++) {
                var ent = allPlacementEntries[k];
                if (!ent.filePath || ent.filePath === "---") continue;
                if (pathParent(ent.filePath) === oldFolder) {
                    total++;
                    var nf = new File(newFolder.fsName + "/" + pathBaseName(ent.filePath));
                    if (nf.exists) pairs.push([ent.itemIndex, nf.fsName]);
                    else missing++;
                }
            }
            var counts = delegateRelinkPairs(pairs);
            if (!reloadAfterMutation(counts)) return;
            setStatus(getLabel('message.relinkDone') + "／" + kvLine('label.target', total, 'label.items') + "／" + kvLine('label.success', counts.success, 'label.items') + "／" + kvLine('label.failed', (counts.failed + missing), 'label.items'));
        }

        function handleChangeExtension() {
            if (foldersListBox.selection === null) { setStatus(getLabel('message.selectLinkedFolder')); return; }
            var sourceFolderPath = normalizeFolderPathForCompare(linkedFolderPaths[foldersListBox.selection.index]);
            var extPrefs = showChangeExtensionDialog();
            if (!extPrefs) return;
            var pairs = [], total = 0, skipped = 0, failed = 0;
            for (var i = 0; i < allPlacementEntries.length; i++) {
                var entry = allPlacementEntries[i];
                if (!entry || !entry.filePath || entry.filePath === "---") continue;
                if (normalizeFolderPathForCompare(pathParent(entry.filePath)) !== sourceFolderPath) continue;
                total++;
                /* fileName は worker 側でデコード済み */
                var sourceFileName = entry.fileName || pathBaseName(entry.filePath);
                var baseName = splitFileName(sourceFileName).base;
                if (!baseName) { failed++; continue; }
                var repl = findReplacementFileByExtension(extPrefs.referenceFolder, baseName, extPrefs.primaryExt, extPrefs.fallbackExt);
                if (!repl) { failed++; continue; }
                if (repl.fsName === entry.filePath) { skipped++; continue; }
                pairs.push([entry.itemIndex, repl.fsName]);
            }
            var counts = delegateRelinkPairs(pairs);
            if (!reloadAfterMutation(counts)) return;
            failed += counts.failed;
            setStatus(getLabel('message.changeExtDone') + "／" + kvLine('label.target', total, 'label.items') + "／" + kvLine('label.success', counts.success, 'label.items') + "／" + kvLine('label.skipped', skipped, 'label.items') + "／" + kvLine('label.failed', failed, 'label.items'));
        }

        function handleCollectLinks() {
            var df = parseWorkerResult(delegate("$.global.__LIM.docFolder()"));
            if (df.marker === "NODOC") { setStatus(getLabel('status.noDocument')); return; }
            if (df.marker !== "OK" || !df.body) { setStatus(getLabel('message.docNotSaved')); return; }
            /* ファイルをコピーする前に、一覧が今のドキュメントのものか確かめる（別のドキュメントの Links へコピーしない）/ Check before copying, so files never go into another document's Links folder */
            var linkedIndices = [];
            for (var v = 0; v < allPlacementEntries.length; v++) {
                if (allPlacementEntries[v].filePath && allPlacementEntries[v].filePath !== "---") linkedIndices.push(allPlacementEntries[v].itemIndex);
            }
            if (!verifyLoadedTargets(linkedIndices)) return;
            var linksFolder = new Folder(df.body + "/Links");
            if (!linksFolder.exists && !linksFolder.create()) { setStatus(getLabel('message.createLinksFolderFailed')); return; }
            var pairs = [], total = 0, copied = 0, skipped = 0, failed = 0;
            var destPathBySource = {}; /* 同じファイルの2つ目以降の配置は同じコピー先へ / later placements of a file reuse its destination */
            for (var k = 0; k < allPlacementEntries.length; k++) {
                var ent = allPlacementEntries[k];
                if (!ent.filePath || ent.filePath === "---") continue;
                total++;
                var srcFile = new File(ent.filePath);
                if (!srcFile.exists) { failed++; continue; }
                var destFile = new File(linksFolder.fsName + "/" + getRealFileName(srcFile));
                if (destFile.fsName === srcFile.fsName) { skipped++; continue; }
                if (destPathBySource.hasOwnProperty(srcFile.fsName)) {
                    skipped++;
                    pairs.push([ent.itemIndex, destPathBySource[srcFile.fsName]]);
                    continue;
                }
                destFile = resolveCollectDestination(linksFolder, srcFile);
                if (destFile.exists) {
                    skipped++;
                } else {
                    if (!srcFile.copy(destFile.fsName)) { failed++; continue; }
                    copied++;
                }
                destPathBySource[srcFile.fsName] = destFile.fsName;
                pairs.push([ent.itemIndex, destFile.fsName]);
            }
            var counts = delegateRelinkPairs(pairs);
            if (!reloadAfterMutation(counts)) return;
            failed += counts.failed;
            setStatus(getLabel('message.collectLinksDone') + "／" + kvLine('label.target', total, 'label.items') + "／" + kvLine('label.copied', copied, 'label.items') + "／" + kvLine('label.skipped', skipped, 'label.items') + "／" + kvLine('label.failed', failed, 'label.items'));
        }

        openFolderBtn.enabled = false;

        // --- 下部：ボタン行 + ステータス表示 ---
        var btnGroup = palette.add("group");
        btnGroup.orientation = "row";
        btnGroup.alignment = "fill";
        btnGroup.alignChildren = ["fill", "center"];

        var openLinksPanelBtn = btnGroup.add("button", undefined, getLabel('button.openLinksPanel'));
        openLinksPanelBtn.alignment = ["left", "center"];
        openLinksPanelBtn.onClick = function () {
            delegateOpenLinksPanel();
            palette.close();
        };

        var spacer = btnGroup.add("group");
        spacer.alignment = ["fill", "fill"];

        var reloadBtn = btnGroup.add("button", undefined, getLabel('button.reload'));
        reloadBtn.alignment = ["right", "center"];
        reloadBtn.helpTip = (uiLang === 'ja') ? "ドキュメントから再読み込み" : "Reload from document";
        reloadBtn.onClick = guardAction(function () { refreshFromDoc(); });

        statusText = palette.add("statictext", undefined, "", { truncate: "middle" });
        statusText.alignment = ["fill", "bottom"];
        // loadData が出した理由（未オープン／読み込み失敗）を優先し、無い場合だけ件数表示にフォールバック
        if (lastStatusMessage) statusText.text = lastStatusMessage;
        else if (allPlacementEntries.length === 0) setStatus(getLabel('status.noPlaced'));
        else setStatus(labelValueText('status.loaded', withUnit(allPlacementEntries.length, 'label.items')));

        // 実行前に選択していた PlacedItem があれば対応行を初期選択（カンバスは触らない）
        function applyInitialSelection() {
            if (typeof preIndex !== "number" || preIndex < 0) return;
            for (var rowIdx = 0; rowIdx < filteredEntries.length; rowIdx++) {
                var ent = filteredEntries[rowIdx];
                var found = false;
                for (var indexIdx = 0; indexIdx < ent.itemIndices.length; indexIdx++) {
                    if (ent.itemIndices[indexIdx] === preIndex) { found = true; break; }
                }
                if (found) {
                    suppressCanvasOnce = true;
                    selectedEntry = ent;
                    selectedFilePath = ent.filePath;
                    pathStaticText.text = buildDisplayedPath(ent.filePath);
                    updateActionButtonStates();
                    highlightFolderFor(ent.filePath);
                    try {
                        var targetItem = listBox.items[rowIdx];
                        listBox.selection = targetItem;
                        if (typeof listBox.revealItem === "function") listBox.revealItem(targetItem);
                    } catch (e) {
                        ignoreError(function () { listBox.selection = rowIdx; });
                    }
                    break;
                }
            }
        }
        applyInitialSelection();

        // 空状態（ドキュメント未オープン／配置画像0件）は簡易表示にする。
        // オプション各パネル・リスト・パス欄を隠し、メッセージと［リンク］パネル／更新ボタン行だけ残す。
        // ScriptUI は visible = false でもレイアウト上の高さを保持するため、
        // maximumSize.height を 0 に潰して初めてウィンドウが縮む。
        function setSectionCollapsed(section, collapsed) {
            if (!section) return;
            if (section.__limMaxHeight === undefined) {
                section.__limMaxHeight = tryGet(function () { return section.maximumSize.height; }, 10000);
            }
            section.visible = !collapsed;
            ignoreError(function () {
                section.maximumSize.height = collapsed ? 0 : section.__limMaxHeight;
            });
        }

        function updateEmptyStateVisibility() {
            var isEmpty = (allPlacementEntries.length === 0);
            setSectionCollapsed(topRow, isEmpty);
            setSectionCollapsed(listHolder, isEmpty);
            setSectionCollapsed(pathPanel, isEmpty);
            ignoreError(function () {
                palette.layout.layout(true);
                palette.layout.resize();
            });
        }
        updateEmptyStateVisibility();

        // Esc で閉じる（× でも閉じられる）
        palette.addEventListener("keydown", function (k) {
            if (k.keyName === "Escape" || k.keyName === "Esc") { palette.close(); }
        });

        // カンバス側で選択した画像に一覧の行を合わせる。
        // Illustrator は選択変更を通知しないため、パレットがアクティブになった時点で取りに行く。
        function syncSelectionFromCanvas() {
            if (isActionRunning || isBusy) return;
            var current = delegateCurrentIndex();
            if (current.stale) { setStatus(getLabel('status.staleDocument')); return; }
            var canvasIndex = current.index;
            if (canvasIndex < 0) return;
            if (selectedEntry && selectedEntry.itemIndices) {
                for (var i = 0; i < selectedEntry.itemIndices.length; i++) {
                    if (selectedEntry.itemIndices[i] === canvasIndex) return; /* すでに一致：触らない */
                }
            }
            restoreListSelectionByItemIndex(canvasIndex);
        }
        palette.onActivate = function () { syncSelectionFromCanvas(); };

        palette.onClose = function () {
            $.global.__LIM_paletteWindow = null;
            return true;
        };

        palette.center();
        addVersionFooter(palette);
        palette.show();
    }

    // =========================================
    // メインエントリ / Main entry
    // =========================================

    // 多重起動防止：既存パレットがあれば閉じてから新規表示
    ignoreError(function () {
        if ($.global.__LIM_paletteWindow) {
            $.global.__LIM_paletteWindow.close();
            $.global.__LIM_paletteWindow = null;
        }
    });

    // 初回データ読み込み（ドキュメント未オープンでもパレットは開き、[更新] で再取得できる）
    loadData();
    showPalette();

})();
