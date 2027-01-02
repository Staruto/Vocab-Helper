# VocabHelper 3.20.0

A modern TypeScript TUI for vocabulary memorization.

## Features

- Multiple configurable workbooks
- List, add, view, edit, and delete vocabulary entries
- Search in one workbook, or in every workbook of the same language
- Custom meaning and optional fields
- Permanent language preset fields with independent activation and list visibility
- Workbook tag types with optional list and practice badges
- Prioritized practice with learning statistics
- Pictures in place of the meaning, for words that you have one for
- Normalized SQLite storage
- Previewed labeled-text imports into the open workbook, from a UTF-8 file or pasted text
- Exports of one word to the clipboard, or of a whole workbook to a file, as the same text

## Requirements

- Node 24 LTS or newer
- npm

Japanese audio uses Windows SAPI by default on Windows. VOICEVOX, AivisSpeech, and Azure Speech can be configured and checked on Windows, macOS, and Linux. English audio uses Phonon. Playback requires Windows, and so does copying a word with `/export`. Generated WAV files, except those of Windows SAPI, are cached in the operating system cache directory.

VOICEVOX and [AivisSpeech](https://aivis-project.com/speech/) are local engines: install and run them separately, and follow the license terms for the selected speaker/model. [Phonon](https://github.com/gradium-ai/xn-ptts) is a local program that the app starts for each text; see [English speech](#english-speech). Azure Speech usage is subject to Microsoft's service terms and the selected voice's availability.

## Run

```powershell
npm install
npm run dev
```

Build:

```powershell
npm run build
npm run start
```

## Project structure

```text
src/
  index.tsx       Entry point
  domain/         Vocabulary rules: attributes, presets, import parsing, search, calendar
  data/           SQLite schema, migrations, and repository
  state/          State transitions and effects for the list, editor, and practice
  tts/            Playback, cache, and engine status; engines live in providers/
  ui/             App shell, shared helpers, components/, display/, and screens/
pictures/         Your pictures of words, and the list of them (not in the repository)
test/             Tests by area, in the same folders as src/; screens/ runs the real TUI in a child process
```

Every page shows its keys with `HintBar` from `ui/components/hint-bar.tsx`: one gray italic line below the page, such as `↑↓ choose · Enter open · Esc back`, lined up with the content. Screens only list the keys that work right now; the bar shortens them for narrow terminals and always keeps the last one.

Page titles come from `PageTitle` in `ui/components/page-title.tsx`, which also has `TitleText` for headings at the left edge. All colors are named in `ui/theme.ts`, so changing one there changes it on every page.

A selected row has a dark violet background and a bold violet name, and its other texts keep their colors. Lists use `ChoiceRow` from `ui/components/choice-row.tsx`, and settings use `SettingRow` from `ui/components/setting-rows.tsx`. Rows with several colors take `SELECTED_ROW_COLOR` as their background and pass their own colors through `selectedRowTextColor`, which lightens the ones that would be hard to read. Two lists differ: the vocabulary table has no `>` marker, and import records keep a bright bar, because every row there already has a dark background.

Run the tests that fit the change:

| When | Command | Runs |
| --- | --- | --- |
| After a small change | `npm run test:quick` | Everything except the page tests, in a few seconds |
| After changing a page | `npm run test:screen -- star` | The page tests whose path contains `star`; `settings` runs all settings pages. Without a name, it lists the page tests |
| Before a commit | `npm run check` | Build, type check, and all tests |

`npm test` runs all tests without building. The page tests take most of the time, because each one starts the real app and presses keys. Test files run at the same time, but the tests inside one file wait for each other, so split a page's tests into more files when they get slow. `test/run.ts` picks the files, and ends any test that runs longer than 90 seconds.

## Creating a workbook

In the workbook menu, **+ New workbook** asks one question per page. Only the name has to be typed; the rest is filled in, and can stay as it is. The line under the title shows the pages and where you are. Enter goes on to the next page, and on the pages with a list of parts Right does. Left goes back, and **Ctrl+S** jumps to the last page from anywhere.

- **Name**: two workbooks may have the same name, but a yellow line tells you.
- **Language**: one of the seven [preset languages](#language-preset-attributes), another language, or not a language, such as a topic. It gives the workbook its fields and tags, starts with the language of the workbook you opened last, and is the only answer that can't be changed later.
- **Copy**: takes the fields, tags, daily goal, and the import, test, list order, and longer waits settings of a workbook of the same language, but not its words or progress. Choose **Don't copy** to start with the usual setup. This page is skipped when no workbook has that language.
- **Meanings**, **Fields**, and **Tags**: lists that work like those in [Settings](#settings), to rename, add, delete, show, or hide parts.
- **Create**: everything you chose, with the daily goal. Enter on a row changes it, and **Create** or Ctrl+S makes the workbook and opens it, ready for `/add` or `/import`.

Terminals at least 110 columns wide show a preview beside the question: the columns of the word list, and what every word has. Changes are kept while you try other languages or workbooks. Esc leaves, and asks first if you have typed or changed something.

To change a workbook later, select it in the menu and press **Ctrl+E**. That opens its [Settings](#settings), where **General** has its name, and Esc returns to the menu.

## Vocabulary list ordering

Workbooks open with command input focused. Up moves from command input to search, then to the last vocabulary row on the current page. Up/Down navigates rows in screen order; Down after the last row returns to search and then command input. Navigation stops at the top and bottom, and empty lists skip row selection. Esc in an empty search box returns to command input. The selected row has a dark violet background and its word keeps its tier color; with **Tier-colored selection** (`/setting` → **Appearance**), the background is a dark shade of the tier color instead; Enter opens its details, and `/` starts a new command for it, replacing any unfinished one. The word stays selected while you type, and clearing or cancelling the command goes back to it. Ctrl+T stars the selected word and Ctrl+R marks it with △, to review it soon or to learn a new word first (see [Starred words](#starred-words), [Review soon](#review-soon), and [Learn first](#learn-first)). Del deletes it with its test history after you confirm with **Y**, like `/delete`. The hints below the command input show the keys that work at that moment. Left/Right changes pages while preserving the selected row's position where possible. In a nonempty text input, Left/Right moves the caret instead.

The first line shows the workbook's name in the center and today's progress on the right. The word count and list order are beside the page number, right of the search box; during a search, the number of matches replaces them. Narrow terminals shorten or leave out this information before the name or the page number. The ID has its own column, tags appear in teal at the right end of the vocabulary column, and only the word itself takes the tier color. The other columns are equally wide, whichever fields are shown.

Results of an action, questions, and errors appear above the command input: questions in yellow and errors in red. The next key press clears them. Terminals below 20 rows show them in place of the key hints.

Pages hold up to 20 entries and shrink to fit shorter terminals, so the title, column headers, and selected row stay visible down to 14 rows. Resizing keeps the selected entry on the visible page. Command suggestions and the list-order picker may temporarily cover part of the page. The selected word stays in view.

The other pages also fit terminals down to 14 rows. Long lists follow the selection. The workbook menu is a centered list that gives up its blank rows before it scrolls; below 20 rows it shows one line per workbook, without the word counts. Entry details, also during a test, and data-loss warnings scroll with Up/Down when they do not fit. Short terminals drop blank rows and secondary headings, and the TTS section also hides its Cache area. A test question cuts a long meaning, and its answer a long text, only when they have no room for all of it.

With the command input focused, Esc first clears any typed text and closes the suggestions. Otherwise it clears an active search, wherever the focus is, or returns to the workbook menu when there is none. `/help` opens a full-page command list; Up/Down scrolls it when it does not fit, and Esc or Enter closes it.

The search box filters the list as you type and highlights the matching text in every shown column. It looks through the shown fields and tags. Enter goes to the first result. `/search` moves to the box, and `/search <text>` searches directly.

When other workbooks of the same language have matches too, a line below the box says how many and where, such as `3 more matches in Japanese N5`. **Tab** lists them after the matches of this workbook, and the **Workbook** column then replaces the IDs. Their values appear in the columns of the open workbook: preset fields go together, other fields need the same name, and the primary meaning takes the place of a primary meaning with another name. Everything works on these words as on your own, in the workbook they belong to: Enter opens them, and their stars, marks, edits, and deletions are saved there. Esc from their details returns to the same search. Tab again leaves the other workbooks out, and so does clearing the search with Esc. In an empty search box, Tab chooses this before you type. Terminals below 20 rows leave out the line, and show the Tab key only when there is something to find.

Returning from details restores your search and its workbooks, drafts, page, focus, and original row selection, even after browsing other entries in details. If editing moves that entry in the list order, its new page is shown; if it no longer matches the search, the first row on the saved page is selected (or the nearest remaining page). Reopening a workbook starts fresh. Search and list-order changes reset selection to the first result on the first page.

Run `/list` to choose **Added: oldest first**, **Added: newest first**, **Error count: ascending**, or **Error count: descending** in the command palette area. Up/Down selects, Enter saves and refreshes, and Esc cancels. The current order is selected initially; confirming it refreshes the list too.

Use `/list add asc`, `/list add desc`, `/list error asc`, or `/list error desc` to apply an order directly. Each workbook remembers its order across restarts; the default is oldest first, using vocabulary IDs. Unpracticed entries (Test Count 0) appear first for descending error count and last for ascending error count. Error-count ties use ascending ID. Ordering preserves the active search, resets to the first page, and also applies to Previous/Next navigation in details.

## Adding, viewing, and editing entries

Use `/add` to open a blank **New Vocabulary** draft in the text editor, with a line for every field and the caret on the vocabulary. Only the vocabulary is required; all meanings, active optional attributes, and tags are optional. The primary meaning is shown on the workbook homepage by default; use Space in attribute settings to show or hide its column. Nothing is written until you confirm saving. Esc or Ctrl+S offers **Save Changes**, **Discard Changes**, or **Continue Editing** when the draft has changes. An unchanged blank draft or discarded draft returns to the vocabulary list. Saving opens the new entry in detail view; validation or save errors keep the draft available for correction.

When the word you type is already in this workbook, or in another workbook of the same language, a yellow line shows where it is, with its reading and meaning. Nothing stops you from saving a real exception, such as a second word with the same spelling, but the exit prompt then starts on **Continue Editing**. Changing the word of a saved entry works the same way.

Press Enter on a word to open its details, or use `/view`. The word is the title, with the previous and next words at both sides; Left/Right opens them. Below it come the reading and tags, the meanings with the primary one in bold, the examples, the related words, your own fields, and one line about the [review](#practice). If the word's tests have several [types of questions](#test-types), another line shows whether each one was right the last time. Empty fields are left out, and so is a reading that only repeats a word written in kana. Ctrl+E enters edit mode, which has a line for every field. `/edit` opens details directly in edit mode, and `/delete` deletes the word and its test history after you confirm with **Y**. `/view`, `/edit`, and `/delete` act on the selected word, or on the one whose ID you add, as in `/edit 12`.

Related words that you have in a workbook are underlined. Tab selects one, Shift+Tab goes the other way, and Enter opens it. Esc returns to the word you came from, and from there to the list. A word can open from any workbook of the same language, with the open workbook first; the title then names the other workbook, and Left/Right moves through that one. When a related word is written with its reading, only an entry with that reading opens: `{十分}(じゅうぶん, enough)` does not open 十分 (じゅっぷん), and stays plain if you do not have the other one.

`/add` and edit mode use the editor of `/import paste`, for one word: each line is `Label: value`, in the [import format](#import) and in any order. Terminals at least 110 columns wide show the word beside it, as its page will look.

**Paste a whole word** anywhere, and it replaces the text, so the field names that are already there are never in the way. That includes a word without some of its fields: as in an import, a field without a line loses its value, and the line below the editor starts with what the draft **Clears**. Pasting only some fields, such as `Example Sentence 2: ...`, replaces those lines and keeps the rest. Any other text goes in at the caret.

A yellow number with `*` marks a line whose value changed. Enter goes to the next line when its field is still empty. On the line of a tag type, Enter opens a checkbox picker instead of typing the names: Up/Down selects, Space toggles, Enter writes the tags to the line, and Esc cancels. Ctrl+S in the picker keeps the selections and requests exit. **Ctrl+T** adds a line for every field that has none, and **Ctrl+U** clears the text. All tag types have a line, including hidden types.

Unknown fields and tags are reported below the editor and left out when you save. A line without a colon, a field that appears twice, and a second word stop the save. Whenever there is such a problem, the exit prompt starts on **Continue Editing**.

Esc or Ctrl+S exits edit mode to view mode. When changes exist, choose **Save Changes (Preserve Test Data)**, **Save Changes (Reset Test Data)**, **Discard Changes**, or **Continue Editing** with Up/Down and Enter; Esc continues editing. Failed saves preserve the draft and display the error. The preserve option is selected initially. Preserving keeps Test Count, Error Count, Last Tested, and Next Deadline; resetting clears them and returns the entry to the gray tier. Daily practice totals and history remain unchanged with either option.

## Settings

Open `/setting` to see **General  Attributes  Tags  Import  Test  Appearance  TTS** across the top. Left/Right changes sections while this row has focus. Down or Enter moves into the section, and Esc returns to the tabs, as does Up from the first row. Lists stop at the ends and scroll when they are long. The line under a list describes the focused row, and the footer lists the keys that apply to it.

- **General** holds the workbook's name, its daily goal, and whether words you keep getting right [wait longer](#longer-waits) (on by default).
- **Attributes** lists the vocabulary, meanings, language preset, and optional fields, with each one's list column and status.
- **Tags** lists each tag type with its tags. The last row of a type, such as **+ Add Part of Speech**, adds a tag to it and stays selected for the next one, and **+ Add tag type** adds a type. `/tag` opens this section directly.
- **Import** holds how `/import` starts: the source (File or Paste), the default import file, and whether changed words keep or reset their test data.
- **Test** holds the [mode](#learn-and-review) of the workbook's tests, which [types of questions](#test-types) they ask, and how many words `/test` takes (15 at first). `/test` shows all of them again before it starts, to change them for one session.
- **Appearance** holds the app-wide display options: tier colors, tier-colored selection (off by default, and only in effect with tier colors on), stars and review marks in the list (both on by default), and homepage progress.
- **TTS** holds the app-wide speech settings: whether speech is on, which engine speaks Japanese, and the settings of that engine and of Phonon, which speaks English. Turning **Text-to-speech** off grays out the other rows.

The same keys work in every section: **Enter** edits or renames, **Space** or Left/Right switches a value or shows and hides a list column, and **D** or Del deletes after you confirm with **Y**. Enter on a **+ Add** row adds an item. In Attributes, **P** makes a meaning the primary one and **I** activates or deactivates a language preset attribute. While editing text, Enter keeps the edit, Ctrl+U clears it, and Esc cancels it.

Every change is staged, and a section with changes shows `*`. **Ctrl+S** saves all sections and stays on the page. Esc from the tabs leaves Settings, offering **Save changes**, **Discard changes**, or **Continue editing** when something is unsaved. Saving validates every changed section and commits them together; removals of populated attributes or assigned tags require typing `yes`. The settings of the TTS engines are part of this too.

In **TTS**, Left/Right on **Engine** goes through the Japanese engines, and the rows below it follow. So to change the settings of another engine, choose it, change them, and go back to the engine you want before you save. Windows SAPI is listed on Windows, requires an installed Japanese speech voice, and has no settings. An engine that is not set up can be chosen, but the app only saves the choice once the engine has what it needs. The app remembers your choice across restarts, and asks for another engine if the saved one is unsupported on your platform.

- **Status** shows whether the engine answers, and Enter checks it again. **Unchecked** means setup is complete and the saved settings have yet to be verified. The app checks the local engines when it starts with TTS on and when you turn TTS on, and checks an engine when you save changes to it. Fresh synthesis also updates the status.
- **Voice** opens the list of voices that the engine has now. Azure takes the name of a voice instead.
- **Test voice** plays a fixed sample with the settings on the page, saved or not, and bypasses the cache.
- An empty **Endpoint**, **Program**, or Azure **Voice** goes back to its default.

The engines:

- **VOICEVOX** defaults to `http://127.0.0.1:50021` and `1.0×` speed. With the engine running, **Voice** lists its characters, and then the styles of one. The choice belongs to the current endpoint. Speed is adjustable from `0.5×` to `2.0×`. Its dictionary reads some words in another way, such as 角 as かく. When that differs from the word's Kana attribute, the app asks the engine again with kana, so `P` and the example sentences use your reading. AivisSpeech works the same way. Other engines do not tell how they read a text.
- **AivisSpeech** sounds more like a person than VOICEVOX. It defaults to `http://127.0.0.1:10101`, and has the same fields as VOICEVOX with its own values. Add voices from [AivisHub](https://hub.aivis-project.com/) in AivisSpeech first; then **Voice** lists them.
- **Azure Speech** requires a region such as `japaneast` and defaults to the Japanese voice `ja-JP-NanamiNeural`. Set `VOCAB_HELPER_AZURE_SPEECH_KEY` in the app's environment before launching it to enable synthesis. The line under the list shows whether the key is set while **Region** is selected. Without the key you can save the region and voice, but not choose the engine.
- **Phonon** needs the path of its program, unless `ptts` is on your `PATH`, and defaults to the American voice Harper. **Voice** lists its English voices, each with what it sounds like.

Engine preferences are stored in `tts-voicevox.json`, `tts-aivisspeech.json`, `tts-azure.json`, and `tts-phonon.json` under `%LOCALAPPDATA%\VocabHelper` on Windows, `~/Library/Application Support/VocabHelper` on macOS, and `$XDG_CONFIG_HOME/vocabhelper` or `~/.config/vocabhelper` on Linux. SQLite stores the TTS toggle and the Japanese engine selection.

### English speech

Phonon is free, runs on the CPU without a server, and needs Windows 10 or newer and a CPU with AVX2.

1. Download `ptts-<version>-x86_64-pc-windows-msvc.zip` from [Phonon's releases](https://github.com/gradium-ai/xn-ptts/releases) and unpack it into a folder that stays.
2. In `/setting` → **TTS**, go down to **Program** under **English**, press Enter, and paste the path of `ptts.exe`. Quotes around it are fine.
3. Press Enter to keep it and Ctrl+S to save. The check speaks a short text, and the first one downloads the model (about 65 MB). After that, Phonon works offline; only a voice that you have not used before is downloaded.

## Language preset attributes

Japanese, English, German, Chinese, Korean, Spanish, and French workbooks automatically include Example Sentence 1–5, Common Collocations, and Similar Words. Japanese also includes 読み方 (kana) and the optional Verb Pair field. All preset fields start active. In a new workbook only the kana has a list column; the others are hidden from the list.

Choose which preset fields are active on the **Fields** page when you [create a workbook](#creating-a-workbook). Later, open `/setting` → **Attributes** → **Language Preset**, between Meanings and Optional. Use Up/Down to select, **I** to toggle activation, **Space** to toggle list visibility, and **Enter** to rename. Inactive attributes are gray, with `-` in place of their list column setting, which is kept. While renaming, I types normally. Preset fields cannot be added or removed. Settings changes use the shared save/discard prompt.

Inactive fields are omitted from entry prompts, details, list columns, search, and import destinations. Their stored values and visibility preferences survive edits and imports and become available again when reactivated. Active fields still follow their separate visibility setting for list columns and search.

Existing supported-language workbooks are upgraded automatically, including workbooks created with presets disabled. Existing preset identities and matching optional-field names are promoted without losing values or learning history. Missing fields are added active and hidden. The default Kana label becomes 読み方 (kana); customized names remain unchanged. Import labels use the current displayed names.

### Example Sentences

In any Example Sentence 1-5 preset, surround keywords with `{...}` and translations with `(...)`. Entry details, also during a test, list the sentences under **Examples**, numbered with the keys that play them. Keywords display in cyan bold and translations in auxiliary gray italics, with both kinds of brackets hidden. For example, `She lives {near the station}. (translation)` highlights the keyword and puts the translation on its own line below. A sentence without `{...}` highlights the word where it appears exactly as you saved it, except a single kana. Multiple and adjacent pairs are supported; surrounding text keeps its normal style. Empty pairs disappear. Unmatched or nested groups stay literal while independent valid pairs still format. In a [Sentence question](#test-types), the highlighted word is the blank.

This works with `/add`, `/edit`, and `/import`, including renamed presets. The original text, including braces, is kept for editing. Workbook list columns keep their compact display.

### Similar Words and Verb Pair

In `/add`, `/edit`, or an import field, enter `{word} (explanation)`. Explanations are optional: `{word}` also works. Separate multiple items with a space, `,`, `;`, `/`, or their Japanese forms. An explanation can start with the word's reading in kana. In a verb pair, 自動詞 or 他動詞 comes next, and a usage can follow a colon at the end:

```text
Similar Words: {閉じる}(とじる, to shut things like books and eyes) {終わる}(to end)
Verb Pair: {閉まる}(しまる, 自動詞, to close by itself: ドアが閉まる)
```

Entry details, also during a test, show one item per line, with the parts lined up: 自 or 他, the word in cyan bold, its reading in gray, the explanation, and the usage. All parts are optional. A missing reading comes from the word's own entry, if you have one. In details, words that you have in a workbook are [links](#adding-viewing-and-editing-entries).

A verb pair starts with the word itself, so both verbs are together, with one of its collocations as the usage. Naming the pair in one of the two entries is enough: the other one shows it too, with the meaning and first collocation of the verb that names it. Nothing of this is written into your entries.

Braces and enclosing parentheses are hidden. Separators inside words or explanations are preserved, and explanations may contain balanced parentheses. Renaming the preset does not change this behavior; imports use its current label. Existing plain text and values that do not fully match the format display unchanged. Workbook list columns keep their compact display.

### Common Collocations

Write a translation in parentheses after a phrase, and separate phrases with `、`, `,`, `;`, or ` / `:

```text
Common Collocations: 頭を下げる(to bow)、値段を下げる(to lower the price)
```

Entry details, also during a test, show one phrase per line, with its translation beside it in gray italics. Translations are optional, and all separators look the same. Separators inside parentheses, and a `/` without spaces as in `until/till`, belong to the text around them. A verb pair borrows only the phrase, without its translation.

## Import

Run `/import` inside an open workbook. It starts with the source set under `/setting` > `Import`: **File** opens the workbook's default import file, or a text editor when there is none, and **Paste** always opens the editor. `/import paste` goes straight to the editor, and `/import <path>` opens a specific UTF-8 `.txt` file. Left/Right on the **Source** row switches between **File** and **Paste**. Paths may contain spaces and may be wrapped in quotes. Set, replace, or clear the default file under `/setting` > `Import`; saved paths are validated and stored as absolute paths. If the default can no longer be loaded, the app reports the error and returns to path entry.

In the editor, type or paste records in the format below; the counts under it update as you write. **Ctrl+T** adds a blank record with every field name of the workbook, where Enter moves on to the next empty field. **Ctrl+U** clears the text, and **Ctrl+P** opens the preview, where **E** returns to the selected record's text. Esc leaves the screen but keeps the text until you import it, return to the workbook menu, or exit the app. The terminal may show its own warning before a multi-line paste.

The preview shows what each record will do before anything is written:

- **File** loads another file when you type a path and press Enter. **Remember file** makes the open file the workbook default when you import, and is hidden when it already is. **Test data** keeps or resets the learning record of every changed word, and is skipped when no saved word changes. It starts with the choice from `/setting` > `Import`; changing it, or the source, here applies to this import only.
- The filters count the **New**, **Changed**, and **Unchanged** words, and the records with **Problems**, which include words that another workbook already has. Left/Right switches filters.
- Each record shows its word and status on a background color: green for **New**, yellow for **Changed**, and red for **Changed, clears**, which means the update removes a stored value or tag. Records that write nothing have no background, and `!` marks a problem.
- The selected record's changes appear like a code diff: the stored value on a red `-` line and the new one on a green `+` line, with the words that differ highlighted unless most of the value was rewritten. Fields that lose data come first, under **Clears**. Problems show their line number and reason. Terminals at least 110 columns wide show this beside the list; narrower ones show it below the list, which then also has the primary meaning. Press Enter to see everything; terminals below 20 rows show only the first line until you do.
- **Space** leaves a record out or includes it again, Left/Right changes pages, **R** reloads the file after you edit it and keeps your choices, **Ctrl+S** imports, and Esc cancels.

Each line uses `Workbook label: value`, and blank lines separate entries. Labels match the workbook's displayed attribute and tag-type names, in any order. Both `:` and `：` work after a label, and both `,` and `、` separate tags, unless they are part of a tag's own name. Upper and lower case are treated alike in labels and tags unless that would match more than one name.

Unknown fields and tags are reported, with the closest name when there is one, and ignored. Records that are missing the vocabulary, repeat a field, or contain a line without a colon are skipped. New words are added, except those that another workbook of the same language already has: they are marked with that workbook's name and start left out, and **Space** includes them. A record for an existing word replaces its meanings, active optional fields, and tags, so **a field or tag line missing from the file or pasted text clears the stored value**. When an import repeats a word, the later record wins. Words with the same spelling are told apart by their reading, so 十分 (じゅっぷん) and 十分 (じゅうぶん) stay two words, whether they are saved or both in the import. A single record with another reading than the saved word corrects that reading. Vocabulary matches even when characters such as `が` are encoded differently, and the stored spelling is kept.

```text
Japanese: 連休
English: consecutive holidays / long weekend
Part of Speech: 名詞

Japanese: 休暇
English: vacation
```

Saving through `/edit` lets you preserve test data or reset its test count, error count, last-tested time, and next-test deadline. Resetting returns the entry to the gray, untested tier. Updates through `/import` offer the same choice in the preview. When resetting is chosen, changes to vocabulary, meanings, optional fields, or assigned tags trigger the reset. Identical edits and imports preserve the test record.

## Export

`/export` copies the selected word to the clipboard, and `/export 12` the word with that ID. The text has the [import format](#import), with the labels and tags of the word's own workbook, so it can be pasted into `/add`, edit mode, `/import paste`, or another app. Empty fields are left out. The word's ID, its marks, and its test history stay in the app.

`/export all` saves every word of the open workbook to a new `.txt` file in the same format, in the order the words were added. The file goes to your **Downloads** folder and is named after the workbook and the day, such as `Japanese N5 2027-01-02.txt`. `/export all <file>` chooses the name and place instead; the path may contain spaces, and a relative one starts from the folder where the app runs. An existing file is never replaced. `/import <file>` reads the words back, into this workbook or into another one with the same labels and tags. It is not a backup of your progress: marks, test history, and settings are only in the database.

## Practice

The workbook menu lists each workbook with today's count and progress bar. Below the name are its number of words, how many are due **to review** (tested words whose next test day has come), and how many are **new** (never tested). The line under the title adds up the reviews of all workbooks. **Space** opens a [preview](#workbook-preview) of the selected workbook. Inside a workbook, today's count and progress bar are at the right end of the first line, and narrow terminals leave out the bar. Without a goal, only the count is shown. Toggle the homepage progress through `/setting` → **Appearance** → **Workbook homepage progress** (↑↓ selects, Space toggles, Ctrl+S saves). This app-wide preference is saved and defaults to on. Set or clear a workbook's daily goal through `/setting` → **General** → **Daily goal**. Goals are optional positive whole numbers; an empty value means no goal. Tracking works even without a goal, and totals can exceed the goal.

Daily practice counts each word once per completed session, excluding retries. Practicing the same word in another completed session counts again. Cancelled or failed sessions add nothing; a successful save retry counts the session once. Sessions count on their local completion day, including sessions that cross midnight. The home page refreshes when you return and checks for a new day every 30 seconds while open.

Daily totals persist across restarts and entry edits, imports, and deletions. Tracking starts with this feature; past totals cannot be reconstructed from existing learning statistics. New and existing workbooks start with no goal.

Run `/test` to begin a practice session. Its first page shows the [mode](#learn-and-review), the [types of questions](#test-types) that are on, how many words of this session get each type, and the number of words. These choices come from `/setting` → **Test**. Up/Down selects a row, Left/Right changes it for this session only, and Enter starts from any row. `/test [count]` leaves this page out and starts at once with that number of words.

The test asks one word at a time, with its meaning, or with [a sentence or its sound](#test-types), and has the answer line below. The line under the title has one segment for each word: green for right the first time, red for wrong, yellow for wrong first but corrected in a retry round, violet for the word being asked, and gray for the words to come. At the end it only tells right from wrong the first time, in green and red. For workbooks with multiple meanings, press Tab to show the next meaning, wrapping through the workbook's meaning order. Empty meanings display as `-`. Switching preserves your typed answer. Every new question starts on the primary meaning, including retry questions.

The answer appears below the question: the word with its reading, another of its meanings, and an example sentence, or its collocations when it has no example. An empty line stands before the example, and long texts go on in the next line. It appears at once when you are right. When you are wrong, Tab or Backspace lets you type again, and Enter shows the answer. After that, Tab opens the full details, Enter goes on, and the keys that play the word and its examples work as in entry details.

Words that you miss come back in retry rounds until each one is right. Then the results show how many words were right the first time, also for each type of question if there were several, today's progress, and the missed words with their next test, each in the color of its tier after this test (with **Tier colors** on). Enter opens the details of a missed word, and **Another test** starts a session with the same choices at once.

Learning results are saved together when you advance past the final correct answer, after all retries finish. Test Count includes every answer; correct initial answers lower Error Count, wrong answers raise it (up to 3), and correct retries leave it unchanged. Before the end of a test, Esc asks if you want to leave it, because its answers would be lost. **Continue the test** is selected first, so Enter or another Esc takes you back to the question and the answer that you were typing. Ctrl+C asks too, and quits the app when you press it again. If saving fails, Enter retries saving, and Esc asks before it discards the results.

Last tested is the local calendar day of completion. The next deadline is that day plus 15, 7, 4, or 1 days for final Error Counts of 0, 1, 2, or 3; starred entries wait 60 days instead of 15, and entries answered correctly several sessions in a row [wait longer](#longer-waits) too. The [mode](#learn-and-review) decides which words a session takes, and it asks them in random order. The **Review** line in entry details shows the tier, the next test or since when it is due, how many sessions in a row went right, and the day of the last test. During a test it leaves out the next test, which is only set when the session ends. The title in edit mode also shows Test Count and Error Count.

### Learn and Review

Each test has a mode, which decides the words that it takes:

- **Learn** takes new words first: those [marked to learn first](#learn-first), and then the others in the order you added them. When there are fewer than the test has room for, words to review fill it up.
- **Review** takes only words that you have tested before. New words wait for a Learn test.
- **Auto** takes as many new words a day as the workbook's daily goal, in the same order, and then only words to review. With a goal of 30 and 15 words per test, the first two tests of the day ask new words, and the next ones are reviews. When the goal is reached within a test, reviews fill up the rest of it: with a goal of 40, the third test has 10 new words and 5 reviews.

Auto counts the words that had their first test that day, in any mode. To learn more after that, change the test to Learn. Without a daily goal, Auto works like Learn.

`/setting` → **Test** holds the usual mode of a workbook, which is Learn at first. `/test` starts with it and can change it for one session, and `/test [count]` uses it as it is. In a Learn or Auto test, the first page also shows how many of its words are new. Without new words, every mode takes the same words.

Words to review come in this order: those [marked to review soon](#review-soon) whose day has come, then those due today or earlier, then future ones to fill the session, with future starred words and then marked words still waiting last. Higher Error Count takes priority within due and future groups, with random ties.

### Test types

A test asks for every word once, in one of these ways:

| Type | Question |
|---|---|
| Meaning | The word's meaning and tags |
| Sentence | One of the word's example sentences with a blank for the word, and its translation. A word that has no example with the word in it uses its collocations |
| Listening | The sound of the word, and four meanings to choose from. For Japanese workbooks, with [Text-to-speech](#settings) turned on. Off at first |

A new word starts with its meaning. Its next tests use the types that it has not had yet, in random order. After that, a type that you missed comes back until it is right, and then comes the type that the word has gone longest without. Turn types off and on in `/setting` → **Test**; at least one stays on. New words start with Meaning also when it is off; a [Review](#learn-and-review) test leaves them out. A type that has nothing to show for a word is left out for that word, and when none is left, the meaning steps in. There is one Error Count, streak, and deadline per word, whatever the types.

In a sentence, the blank takes the word itself, its form in the sentence, or a little more of the sentence: 建つ, 建っ, and 建って all fit `駅前にビルが______て、`. Tab shows the word's meanings below the translation, one after the other, and then hides them again. Without a translation, the meaning is there from the start. Once the answer is out, the sentence has its word, and the word's reading, tags, and other meanings appear below. When a word has several sentences, each test and each retry round shows another one.

A Listening question plays the word, and then shows the meanings. Press 1–4, or choose with Up/Down and Enter; the last row, 0, is for a word that you don't know. P plays it again. The wrong meanings belong to words of the workbook that sound like it, and they change from test to test. Words that sound the same, or that share a meaning with it, are left out. After the answer, each meaning shows its word, and its reading where the page is wide enough. When you can't listen, Tab asks for the word by its meaning instead, and so does the app when the sound fails. That counts as a Meaning question, so the word keeps its turn for Listening.

Writing the word only in kana is **Not counted**: the page says so, and you can type again without a mistake. Any other word is a mistake, even one that sounds the same or means almost the same. When you know the word that was asked, Tab or Backspace takes the mistake back.

### Pictures

Words can have pictures. When a word has one, a Meaning question shows the picture in place of the meaning, and Tab shows the meaning below it. The answer always shows both. The picture is also beside the fields on the word's page, in windows at least 123 columns wide. **Ctrl+O** opens it in the system's photo viewer.

The terminal draws the pictures as [Sixel](https://en.wikipedia.org/wiki/Sixel) images. Windows Terminal can do this since version 1.22. The app asks the terminal when it starts, and in one that cannot, or in a window with fewer than 35 rows, every question shows its meaning as usual. The same happens while the image library `sharp` is missing, which `npm install` adds. Set the environment variable `VOCAB_HELPER_PICTURES` to `off` to turn pictures off, or to `on` if your terminal shows Sixel but does not say so.

The pictures themselves are not in the repository. They stay on your computer in `pictures/`, beside the database, and git ignores that folder. The environment variable `VOCAB_HELPER_PICTURES_PATH` names another folder, for example to share one between two copies of the app. Without the folder, every question shows its meaning.

To add a picture, put a photo or an SVG drawing in the folder, and name its word in `pictures.json` there:

```json
[
  { "language": "JP", "word": "凧", "file": "tako.jpg" }
]
```

`language` is the vocabulary language of the workbook. `author`, `source`, and `license` are optional, to remember where a photo comes from. The database knows nothing about the pictures.

### Starred words

Star the words you are almost certain to get right. A starred word waits 60 days instead of 15, and shows `★` after the word in the list and after its tier in the details, in a lighter green than other green words. To hide the `★` in the list, turn off `/setting` → **Appearance** → **Stars in the list**; the lighter green and the star in the details stay. Only green words (tested, with Error Count 0) can be starred.

- On the selected row of the vocabulary list, or in entry details, Ctrl+T adds or removes the star. The next deadline is counted again from Last tested, so removing a star can make the word due at once.
- During practice, Ctrl+T works after a correct first answer, on the question or in its details, if that answer leaves the word with Error Count 0. The star is saved with the session's results, so cancelling the session discards it.

To help you decide, the app counts how many sessions in a row you answered each word correctly on the first try. From 3 on, practice shows the count after a correct answer and suggests a star; from 5 on, it says that you know the word well. The Review line in entry details shows the count too, with the same advice. The app never adds a star by itself. With [longer waits](#longer-waits) on, it no longer suggests a star from 5 on, because the word already waits as long as a starred one.

Any wrong answer in a completed session removes the star. It does not return on its own when Error Count reaches 0 again, but you can add it back. An answer you undo with Tab or Backspace does not count. Resetting test data also removes the star; edits and imports that preserve test data keep it.

### Longer waits

A word that you answer correctly on the first try in several sessions in a row waits longer for its next test, without a star:

| Correct in a row | Next test |
|---|---|
| 1 or 2 | 15 days |
| 3 or 4 | 30 days |
| 5 or more | 60 days, like a starred word |

A wrong answer starts the count again. So does marking the word to [review soon](#review-soon), because you were not sure of it. To keep every word without a star at 15 days, turn off `/setting` → **General** → **Longer waits**. Each workbook has its own setting. Changing it moves the next deadline of the words it applies to, counted from Last tested, so turning it off can make some of them due at once. Starred words and words marked to review soon keep their deadlines.

### Review soon

Mark a word when you got it right by luck, or notice in the list that you no longer remember it. The mark sets its next deadline to 2 days later, so the test does not just check short-term memory. A marked word keeps its tier color and shows `△` after the word in the list and after its tier in the details. To hide the `△` in the list, turn off `/setting` → **Appearance** → **Review marks in the list**; the details still show it. Any tested word without a star can be marked. On a new word, the same key means [learn first](#learn-first).

- On the selected row of the vocabulary list, or in entry details, Ctrl+R adds or removes the mark. Removing it restores the normal deadline, counted from Last tested. Starring a marked word replaces the mark.
- During practice, Ctrl+R works after a correct first answer, on the question or in its details. The mark is saved with the session's results, so cancelling the session discards it.

From its deadline on, a marked word comes before all other words to review in `/test`. Only new words come before it, in a [Learn](#learn-and-review) test. If more marked words are ready than the session holds, the oldest marks go first. Until then it is picked only when everything else has been used, even if it was already due.

Completing a session with the word removes the mark, whether you were right or wrong, and the usual intervals apply again. Resetting test data also removes the mark; edits and imports that preserve test data keep it.

### Learn first

Mark a new word when you want to learn it before the others. New words otherwise wait in the order you added them, so after a large import a word that you meet today can be hundreds of words away. Marked ones jump this queue: a [Learn or Auto](#learn-and-review) test takes them before all other new words, and several marked words keep the order you added them. Auto still stops at the daily goal, and Review takes no new words, marked or not.

On the selected row of the vocabulary list, or in entry details, Ctrl+R adds or removes the mark. It is the same `△` as for [review soon](#review-soon), and the same setting hides it in the list. The word's first completed test removes it. Edits and imports keep it, also when they reset test data, because a new word has none.

## Workbook preview

In the workbook menu, press **Space** to preview the selected workbook: words to review, new words, current and longest streak, how well you know the words, and the practice calendar. Up/Down moves to another workbook while the preview stays open, and Space or Esc closes it. The [practice profile](#practice-profile) explains the bar and the calendar. It also marks days well above the goal, which the preview does not.

The preview sits beside a shorter list, which shows each workbook's name, total words, and today's progress. Terminals below 101 columns show only the preview, with those two facts in it. Terminals too short for everything leave out the calendar first, then the bar.

## Practice profile

Run `/profile` inside a workbook to see how it is going. Under the title are the workbook's words and today's progress, and then four parts:

- **How well you know them**: the words by tier, each with its color: light green for starred words, green for no mistakes, yellow for 1-2, red for 3, and grey for words never tested. A starred word is counted only as starred.
- **Right the first time**: how often each [type of question](#test-types) was right the first time in the last 30 days. A word counts once per session. Of the tests before version 3.16.0, only the last one of each word is known, and it counts as Meaning.
- **Coming up for review**: how many words are waiting now, and a chart of how many come due on each of the next 14 days. A word that you miss comes back sooner, so later days can still grow.
- **Days you practiced**: the current and longest streak, and the practice calendar.

**Space** hides the chart, which gives the calendar the whole width of the page: a full year from 113 columns on. Space again brings the chart back. The page remembers your choice, for all workbooks. The key is listed below the page only where the terminal has room for a difference.

**Tab** shows the next workbook's profile, and Shift+Tab the previous one. Esc returns to the word list of the open workbook.

From 104 columns on, the parts stand in two columns. Narrower terminals show one below the other. Terminals too short for everything leave out the chart first, then the calendar, and the two lines about reviews and streaks last.

The Monday–Sunday calendar ends this week and shows as many weeks as fit, up to 53. A grey `·` means no recorded practice, a yellow square means practice below that day's saved goal, and a green square means the goal was reached. Light green means at least 1.5 times that day's goal, such as 45 words for a goal of 30. Without a goal, any practice is green. Past days retain their saved goals. Changing or clearing the goal updates today's color only; future practice days record the goal in effect when first saved. On upgrade to v3.6.0, existing recorded days use the workbook's current goal as their saved goal, preserving their appearance at upgrade time. Future days are blank. History exists only since daily tracking began; missing dates show no recorded practice.

Current and longest streaks count consecutive local calendar days with any practice, regardless of goal completion. If today has no practice yet, the current streak may end yesterday. Longest streak uses all recorded history, including dates outside the visible calendar.

## Database

- Default database path: repo-root `vocab.db`
- Override with `VOCAB_HELPER_DB_PATH`
- Numeric IDs are stable and are intentionally not recycled after deletion. Gaps are normal.
- Normalized databases created by VocabHelper 3.0.0 or newer are upgraded automatically.
- Version 3.19.0 upgrades the database to schema 26, which stores the mode of each workbook's tests. It is Learn for existing workbooks. Databases upgraded to schema 26 require VocabHelper 3.19.0 or newer.
- Version 3.18.0 upgrades the database to schema 24, which stores whether the practice profile shows the chart of coming reviews. Databases upgraded to schema 24 require VocabHelper 3.18.0 or newer.
- Version 3.16.0 upgrades the database to schema 23, which stores the type and result of every test, and the types and number of words of each workbook's tests. Earlier tests of a word count as Meaning tests; only the last one is known. Sentence questions are on for existing workbooks. Databases upgraded to schema 23 require VocabHelper 3.16.0 or newer.
- Version 3.14.0 upgrades the database to schema 22, which stores whether each workbook uses longer waits. It is on for existing workbooks. Databases upgraded to schema 22 require VocabHelper 3.14.0 or newer.
- Version 3.12.0 upgrades the database to schema 21, which stores stars, review-soon marks, whether the list shows each of them, and a count of consecutive sessions answered correctly on the first try. Sessions from before the upgrade were not counted, so an older word with Error Count 0 starts at 1: its last session must have gone right. Databases upgraded to schema 21 require VocabHelper 3.12.0 or newer.
- Version 3.11.0 upgrades the database to schema 16, which stores the default import source and test data choice for each workbook. Existing workbooks start with File and Keep, as before. Databases upgraded to schema 16 require VocabHelper 3.11.0 or newer.
- Version 3.10.0 upgrades the database to schema 13, which stores the app-wide TTS engine and playback toggle separately. It preserves saved engines and carries forward a legacy Disabled choice as playback off with Windows Japanese SAPI remembered. Databases upgraded to schema 13 require VocabHelper 3.10.0 or newer.
- Version 3.9.0 upgrades the database to schema 11, making the primary meaning optional.
- Version 3.8.0 upgrades the database to schema 10, adding a saved list order for each workbook. Existing workbooks default to oldest first; vocabulary content, learning statistics, and practice history are preserved. No manual migration is required. Older app versions reject schema 10 databases, so opening an upgraded database requires version 3.8.0 or newer.
- On first launch of v3.4.2, tested entries with missing deadlines are repaired automatically using the local calendar date of Last tested and the current Error Count. Existing deadlines and other learning data are preserved; never-tested entries remain unscheduled. Historical deadlines may already be overdue.
- Legacy Python and hybrid database formats are no longer supported.

