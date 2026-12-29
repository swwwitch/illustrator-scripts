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
Script-ID=com.swwwitch.illustrator.AiSelectParagraph
Meta-Default-language=ja
Name=段落を選択
Name[en]=Select the paragraph under the cursor
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.0.5
Release-Date=2026-07-16
Tags=text,テキスト
X-com.swwwitch-Script-Name=AiSelectParagraph
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiSelectParagraph.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AiSelectParagraph.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/AiSelectParagraph.jsx
Description-BEGIN
[ja]
テキストにカーソルを置いた状態で実行すると、その段落全体を選択します。
同じ段落内で文字列を選択している場合も、その段落全体に広げます。
[en]
Selects the whole paragraph the text cursor is sitting in.
A selection already inside a paragraph is expanded to cover the whole paragraph.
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
    "Version": "1.0.5",
    "Name": "段落を選択",
    "X-com.swwwitch-Script-Name": "AiSelectParagraph",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiSelectParagraph.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AiSelectParagraph.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/AiSelectParagraph.jsx"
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
    // ユーザー設定 / User Settings
    // =========================================

    /**
     * 段落末尾の改行（\r）を選択範囲に含めるか / Include the trailing return in the selection
     * true: 改行まで選択。改行だけの空段落も選択できます / select through the return; an empty paragraph can be selected
     * false: 改行の手前まで選択。空段落は選択できません / stop before the return; an empty paragraph cannot be selected
     * 強制改行（\u0003）は改行として扱わないため、この設定の影響を受けません
     * A forced line break (\u0003) is never treated as a return, so it ignores this setting
     * @type {boolean}
     */
    var INCLUDE_PARAGRAPH_RETURN = true;

    /* 段落区切りの改行コード / The return character that delimits a paragraph */
    var PARAGRAPH_RETURN_CHAR = "\r";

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
        alert: {
            noDocument: { ja: "ドキュメントを開いてください。", en: "Please open a document." },
            noTextCursor: { ja: "テキストにカーソルを置いてください。", en: "Please place the text cursor inside a text object." },
            multipleParagraphs: {
                ja: "段落をまたいでいます。1つの段落内にカーソルを置いてください。",
                en: "The selection spans multiple paragraphs. Place the cursor within a single paragraph."
            },
            emptyParagraph: { ja: "この段落には選択できる文字がありません。", en: "This paragraph has no selectable characters." }
        }
    };

    // =========================================
    // 選択の取得 / Selection Lookup
    // =========================================

    /**
     * テキスト編集中の TextRange を取得する / Get the text range being edited
     * オブジェクト選択時は配列が返るため、TextRange 以外は対象外とする
     * A selected object comes back as an array, so anything but a TextRange is rejected
     * @returns {TextRange|null} テキスト編集中の TextRange、なければ null / the range, or null
     */
    function getActiveTextRange() {
        var docSelection = app.activeDocument.selection;
        /* テキスト編集中のみ selection が配列ではなく TextRange になる */
        /* The selection is a TextRange (not an array) only while editing text */
        return (docSelection && docSelection.typename === "TextRange") ? docSelection : null;
    }

    // =========================================
    // 段落範囲の算出 / Paragraph Range
    // =========================================

    /**
     * 指定位置が属する段落の開始インデックスを求める / Get the start index of the paragraph at a position
     * 直前の改行の次の文字が段落の先頭。改行が無ければストーリーの先頭
     * The paragraph starts after the preceding return, or at the story head when there is none
     * @param {string} storyText - ストーリー全文 / full story text
     * @param {number} position - 走査の起点 / position to scan back from
     * @returns {number} 段落の開始インデックス / start index of the paragraph
     */
    function getParagraphStartIndex(storyText, position) {
        /* ストーリー先頭なら探す必要がない / Nothing to scan at the story head */
        if (position <= 0) return 0;

        /* 直前の改行を後方へ探し、その次の文字を段落の先頭とする（見つからなければ -1 + 1 = 0） */
        /* Scan back for the preceding return and take the next character (not found gives -1 + 1 = 0) */
        return storyText.lastIndexOf(PARAGRAPH_RETURN_CHAR, position - 1) + 1;
    }

    /**
     * 選択が段落をまたいでいるか判定する / Check whether the selection spans paragraphs
     * 開始位置と終了位置それぞれの段落先頭を比べる（文字列の切り出しには依存しない）
     * Compares the paragraph head of the start position with that of the end position
     * @param {string} storyText - ストーリー全文 / full story text
     * @param {TextRange} activeTextRange - 現在のテキスト選択 / current text selection
     * @returns {boolean} またいでいれば true / true when it spans paragraphs
     */
    function spansMultipleParagraphs(storyText, activeTextRange) {
        /* 文字列選択中は終了位置の1文字手前で判定する。TextRange.end は排他的なため、 */
        /* 段落末尾の改行まで選んだだけで次段落の先頭とみなされてしまう */
        /* For a selection, judge one character before the end: TextRange.end is exclusive, so */
        /* selecting through the trailing return would otherwise land on the next paragraph's head */
        var endPosition = activeTextRange.end > activeTextRange.start ? activeTextRange.end - 1 : activeTextRange.end;

        /* 両端それぞれの段落先頭を求める / Find the paragraph head for each end of the selection */
        var startParagraphHead = getParagraphStartIndex(storyText, activeTextRange.start);
        var endParagraphHead = getParagraphStartIndex(storyText, endPosition);

        /* 先頭が違えば別の段落にまたがっている / Different heads mean the selection crosses paragraphs */
        return startParagraphHead !== endParagraphHead;
    }

    /**
     * カーソル位置が属する段落の範囲を求める / Get the range of the paragraph at the cursor
     * 段落先頭を求め、そこから最初の改行までを範囲とする。カーソルのみでも文字列選択中でも同じ段落を返す
     * Finds the paragraph head, then runs to the first return after it; a caret and a selection resolve alike
     * 呼び出し前に spansMultipleParagraphs() が同一段落であることを保証している前提
     * Assumes spansMultipleParagraphs() has already confirmed the selection stays in one paragraph
     * @param {string} storyText - ストーリー全文 / full story text
     * @param {TextRange} activeTextRange - 現在のテキスト選択 / current text selection
     * @returns {Object} { start: 開始インデックス, end: 排他的な終了インデックス } / { start, exclusive end }
     */
    function getParagraphRange(storyText, activeTextRange) {
        /* 段落先頭から最初の改行を探す。選択の終了位置から探すと、改行まで選択済みのときに */
        /* その改行を飛び越えて次段落の改行を拾ってしまう */
        /* Scan from the paragraph head: scanning from the selection end would skip past a return */
        /* that is already selected and pick up the next paragraph's one */
        var paragraphStartIndex = getParagraphStartIndex(storyText, activeTextRange.start);
        var trailingReturnIndex = storyText.indexOf(PARAGRAPH_RETURN_CHAR, paragraphStartIndex);

        /* 改行が見つからない＝最終段落なのでストーリー末尾までが範囲 */
        /* No return found means the last paragraph, so the range runs to the end of the story */
        if (trailingReturnIndex === -1) return { start: paragraphStartIndex, end: storyText.length };

        /* 設定に応じて末尾の改行を1文字分だけ含める / Extend by one to include the trailing return when set */
        return {
            start: paragraphStartIndex,
            end: INCLUDE_PARAGRAPH_RETURN ? trailingReturnIndex + 1 : trailingReturnIndex
        };
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * ストーリー内の指定範囲を選択する / Select the given range within a story
     * story.textRange の start/end を書き換えてから select する
     * Rewrites start/end of story.textRange, then selects it
     * @param {Story} targetStory - 対象ストーリー / target story
     * @param {number} startIndex - 開始インデックス / start index
     * @param {number} endIndex - 排他的な終了インデックス / exclusive end index
     * @returns {void}
     */
    function selectStoryRange(targetStory, startIndex, endIndex) {
        /* ストーリー全体の範囲を取得し、選択したい範囲へ狭める / Take the whole story range and narrow it to the target */
        var targetTextRange = targetStory.textRange;
        targetTextRange.start = startIndex;
        targetTextRange.end = endIndex;

        /* 選択を反映して画面を更新 / Apply the selection and refresh the screen */
        targetTextRange.select();
        app.redraw();
    }

    /**
     * カーソルのある段落を選択する / Select the paragraph containing the cursor
     * ガードを通過したあと段落範囲を求め、空でなければ選択する
     * Derives the paragraph range after the guards, and selects it unless it is empty
     * @returns {void}
     */
    function selectCurrentParagraph() {
        /* ドキュメントが無ければ何もできない / Nothing to do without a document */
        if (app.documents.length === 0) {
            alert(getLabel("alert.noDocument"));
            return;
        }

        /* テキスト編集中でなければ対象の段落が決まらない / Without a text cursor there is no paragraph to act on */
        var activeTextRange = getActiveTextRange();
        if (!activeTextRange) {
            alert(getLabel("alert.noTextCursor"));
            return;
        }

        /* 全文は story.textRange.contents で取得（story.contents は存在しない） */
        /* Read the full text via story.textRange.contents (story.contents does not exist) */
        var targetStory = activeTextRange.story;
        var storyText = targetStory.textRange.contents;

        /* 段落をまたぐ選択は対象を特定できない / A selection spanning paragraphs has no single target */
        if (spansMultipleParagraphs(storyText, activeTextRange)) {
            alert(getLabel("alert.multipleParagraphs"));
            return;
        }

        /* 空段落は INCLUDE_PARAGRAPH_RETURN が false のときだけ選択対象が無くなる */
        /* An empty paragraph has nothing to select only when INCLUDE_PARAGRAPH_RETURN is false */
        var paragraphRange = getParagraphRange(storyText, activeTextRange);
        if (paragraphRange.end <= paragraphRange.start) {
            alert(getLabel("alert.emptyParagraph"));
            return;
        }

        selectStoryRange(targetStory, paragraphRange.start, paragraphRange.end);
    }

    selectCurrentParagraph();

})();
