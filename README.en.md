# Certificate / Award Quick Print 1.3.2

Excel roster + Word template → one-click batch generation of 16K award certificates (DOCX / PDF), landscape or portrait (landscape by default). **Preview the print result first to check the layout, background and seal position**, then print directly. Single-file EXE — the target machine needs no Python.

> The user interface is in Chinese. Chinese button and menu names are given in brackets after the English ones so you can find them on screen.

## 1. Three steps to a certificate

1. Double-click `dist\证书奖状速打_1.3.2.exe` (the file name stays Chinese: "certificate/award quick print").
2. In the left panel click **Import Excel roster** (导入 Excel 名单) and choose the roster file (on first run the dialog opens in the EXE folder).
3. Confirm **Template** (模板), **Orientation** (方向, landscape by default), **Background** (背景) and **Seal** (印章) at the top → click **Preview** (预览效果) to check the layout (in the preview, tick "Show background image" to include or drop the background; **drag the seal on the preview to the right place and it is remembered the moment you release the mouse**) → then **Export DOCX / Export PDF / Print** (导出 DOCX / 导出 PDF / 打印). Export PDF first asks whether to merge everything into one PDF or to write one PDF per student; Print first opens a dialog for printer and copies.

Output goes wherever you choose; one certificate per page, paginated in roster order.

If you are new to the workflow, open **Help → Workflow** (帮助 → 使用流程): the same steps plus the pitfalls are listed in the window. **Help → About** (帮助 → 关于) — or the **About** button at the right end of the licence bar — opens a separate window laid out like the other tools in the family: pale-blue header, "Features and limits", "Three steps", "Registration prices" (1 year ¥30 / 2 years ¥50 / 3 years ¥60 / lifetime ¥100), "Licence on this machine" (status + machine code + copy) and "Contacts" (QQ 87807564, WeChat shuiyueju8, e-mail singliang@163.com, each line copyable with one click). The content scrolls, Esc closes the window, and if an activation succeeds while it is open it refreshes itself.

## 2. Requirements

| Item | Requirement | Notes |
|---|---|---|
| OS | Windows 10 / 11, 64-bit | Single-file EXE, no Python needed |
| DOCX export | No external dependency at all | Pure Python generation, never calls Office / WPS |
| PDF export, printing, preview | Needs a **full WPS Office with a COM interface** installed locally (WPS365 slim / personal builds do not register COM and report "found WPS but COM is not registered") | The free edition is enough; the basic export/print interfaces work. With several builds installed, point the program at the right `wps.exe` in **Config → WPS program** |
| Bitness | 32- and 64-bit WPS both work | The program calls COM across processes, so bitness need not match |

**When WPS is not detected**: PDF and Print buttons are greyed out, DOCX export works normally. Export DOCX first, then open it in WPS and "Save as PDF".

## 3. Interface

- **Top bar**: template dropdown (every `.docx` in the template folder; the one used last time is opened at start-up) + **Upload Word template** (copied into the template folder, duplicates get a numeric suffix) + **Export Excel template** (generates a fill-in import template from the placeholders) + **Preview** + **Orientation** dropdown (landscape / portrait, landscape by default, written to the config immediately on change). **Placeholders are scanned automatically when a template is selected or uploaded**, so there is no separate "scan placeholders" button; if a template was edited outside the program (placeholders added or removed) without switching templates, press **F5** to rescan.
- **Page-setup row (under the top bar)**: **Background** = first item "(no background)" + the images in the background folder (same idea as the template dropdown: click an image in the folder and it takes effect and becomes the default background; the main window and the preview share `[template] background_image`) + a **Browse background image** button next to it (an image from another folder is **copied into the background folder**, and immediately appears in the dropdown) + **Seal** = first item "(no seal)" + images in the seal folder + a **Browse seal** button (likewise copied into the seal folder and usable at once). There is no extra "default" entry in either dropdown: if the image recorded in the config is in the list, it is simply the selected item.
- **Left column**: Import Excel roster, Export DOCX, Export PDF (asks merged or one-per-student first), Print (opens "Print settings": printer + copies, remembered for next time), Load sample (reads `程序目录\示例\示例名单.xlsx` first, otherwise the copy built into the EXE), Clear, and at the very bottom **Open export folder** (opens the current default export folder, i.e. the one used last time; the program folder if you have never exported). Under "Data: N rows" there is a **background thumbnail** — whichever image the top background dropdown has selected is shown in the bottom-left corner (scaled to fit, max 132×92); selecting "(no background)" shows the grey text "no background".
- **Right side "Roster column ↔ template placeholder"**: a standard two-row table — the row headers at the left are "Template placeholder" and "Roster header" (the lower row is slightly taller), and **each placeholder is one column** to the right: upper row `{{placeholder}}`, lower row the roster field it maps to. Scroll sideways with Shift+wheel when there are many columns; **move the pointer to the right edge of a cell (it turns into a left-right arrow) and drag to resize that column**, and the width survives a new roster import. **Green = header and placeholder have the same name**, **red = mismatch or the roster has no such column**, **grey = no roster imported yet**; **right-click the column** (either row) for a menu that maps it to any roster column (the same-name one is ticked, plus "Restore same name as placeholder").
- **Right side "Roster data"**: the imported table, one row per certificate.
- **Status bar**: operation feedback / config path on the left, WPS detection result on the right.
- **Preview button** (right of the template dropdown): no save dialog; it renders a preview straight from the current template and the row selected in the roster (or the first row). See "Print preview" below.

### Print preview

**Add background…** lets you browse for any image as the background (it does not have to be in the background folder); once chosen it is ticked as "Show background image", rendered behind the text again, and its full path is written to `[template] background_image` in `config.ini`.

**Browse background image** next to the main-window dropdown is the same thing through a different door: the chosen image is **copied into the background folder**, selected in the dropdown, and written to `[template] background_image`, and export/print and preview all use it; if you change the image inside the preview and close the window, the main dropdown follows automatically.

**That image becomes the default background**: the next start-up selects it in the dropdown, and from then on generation and preview use it even without picking it again. To go back to the background built into the template, clear "Default background image" in the settings (or delete the `background_image` line in the ini) and restart — the first item falls back to the template background. To drop the background entirely, untick "Show background image" in the preview window (export and print always render template + background image; the main window has no separate background switch). If the image recorded in `config.ini` is deleted, the program falls back to the template's own background without an error.

You do not have to edit the ini by hand: **Config → Default settings → Template & page → "Default background image"** shows which image is recorded, with **Browse…** to choose another and **Clear** to empty it; saving writes it back.

Clicking **Preview** opens the "Print preview" window (about 2–5 s, includes the WPS→PDF conversion):

- **Record** dropdown: the first 30 characters of each roster row as "no. name — award"; switching re-renders instantly. Select a row in the main data table first and the preview shows that row.
- **Page** `◀ 1/n ▶`: flip through pages (a multi-record batch is generally n pages, one per record); **Zoom** offers "Fit to window" plus 50 %–200 %, `Ctrl+wheel` zooms quickly, the wheel scrolls.
- **Show background image (behind text)** checkbox: **ticked by default**. When ticked, the image selected in the "Background image" dropdown is **forced underneath the page content** (`behindDoc`, after clearing the template's own background so that two layers never stack) — exactly what you need to check background margins and the position of the gold frame; when unticked the background is removed completely and only the text layout remains. Both states re-render, and the status bar says "Background: xxx (behind text)" or "Background: hidden".
- **Regenerate**: after changing template/orientation/background, re-render without closing the window. **Open PDF**: hands the temporary PDF to the system default reader (handy for checking pagination before printing). With a seal, a fresh "with seal" PDF is generated at the current position first, so you can check the print alignment.
- **Seal row**: `☑ Show seal` + `Size [40] mm` + `Choose seal…`. The seal is drawn on top of the page image; **hold it and drag into place, release and the position is written to `config.ini`** (`[seal] x / y`); changing the size is remembered too (`[seal] size_mm`). The preview DOCX carries no seal, so dragging, paging and switching records stay fast without repeated WPS conversions.
- The preview never writes to your export folder; its files live in `%TEMP%\cert_app_tmp\preview\` and you can delete them once the program is closed.
- Preview needs WPS to convert to PDF: without WPS you are offered to open the preview DOCX in WPS/Word directly; when a freshly restarted WPS makes COM temporarily unreachable, the program re-checks once (with a 1.5 s retry), so you do not need to restart the software.

### Two ways to save a PDF

**Export PDF** first opens a small dialog asking how the PDF should be stored; your choice is remembered (`[export] pdf_mode` in `config.ini`):

- **Merge into one PDF (one page per person)**: every certificate goes into a single PDF in roster order — good for batch printing, archiving, or posting to a group chat. You then pick the location and file name as before.
- **One PDF per student (file name carries the name)**: each student gets a separate file named like `奖状-001-张三.pdf` (the sequence number is the roster position padded to 3 digits, the name comes from the "Name" column; with an empty name only the number remains). You then pick one folder and all files go into it; the folder opens automatically when the export finishes.

The split path calls WPS only once: one merged PDF is generated, then split page by page — fast even for dozens of people, and the content is identical to the merged version (background, seal, position). If the template content overflows one page and "PDF pages ≠ number of people", the program automatically switches to "generate each certificate separately, then batch-convert", so nobody's certificate ends up in somebody else's file.

To change the default, use **Config → Default settings → Export & print → PDF export mode**: the dialog then preselects it (and you can still change it per export; the change is remembered too).

## 4. Excel roster format

- `.xlsx` / `.xls` / `.csv` are supported (CSV encoding UTF-8 / GBK and tab separation are detected automatically).
- The first row is the header, matched **fuzzily in Chinese or English**, for example:
  - Name: 姓名 / 名字 / 获奖人 / 学生姓名 / name
  - Class: 班级 / 班别 / 班次 / 所在班级 / class (optional, needed only if the template uses `{{班级}}`)
  - Award: 奖项 / 奖项名称 / 荣誉称号 / 荣誉 / award
  - Issuer: 颁发单位 / 颁奖单位 / 发证单位 / 学校 / issuer
  - Date: 日期 / 颁发日期 / date (also supported as three separate columns 年 / 月 / 日)
- **Column names are no longer restricted (tolerant import since 1.2.8)**: any header is fine (`获奖人`, `荣誉`, `活动`, …). Import no longer demands the "name / award" columns; whatever is missing shows up red in the mapping table and can be fixed by right-clicking it or by renaming the header.
- **Issuer and date are not validated**: when missing they fall back to defaults — issuer = **default issuer** (`[template] default_issuer`, factory value 天台县外国语学校, editable in **Config → Template & page**; **an empty cell counts as missing**), date = **today**.
- Empty rows and rows such as 合计 / 总计 / 小计 / 备注 (total / subtotal / remark) are skipped automatically.
- Long numbers such as certificate or student numbers are read as text and never turn into 1.23E+12.
- **For a team of several people**, put them in the same row (names joined with "、") instead of several rows, or you will get duplicate certificates.
- Sample file: `示例\示例名单.xlsx` (**Load sample** reads it directly; if the folder is missing the copy packed into the EXE is used).

## 5. Templates and placeholders

A template is a 16K Word certificate with variables written where the values belong:

```
奖　状
{{姓名}}同学：
在本学期各项活动中表现优异，荣获“{{奖项}}”。
特发此状，以资鼓励。
                                    {{颁发单位}}
                                    {{日期}}
```

- Placeholders: `{{姓名}} {{班级}} {{奖项}} {{颁发单位}} {{日期}}`, aliases `{{name}} {{class}} {{award}} {{issuer}} {{date}}`; the date can also be split into `{{年}} {{月}} {{日}}`. `{{班级}}` takes the matching roster column (header 班级 / 班别 / class are all recognised).
- **Placeholders come only from the template; which column they read is decided by the roster header (changed in 1.2.8)**:
  - The mapping table rows are **generated only from the `{{占位符}}` found in the current template** — no preset system fields any more. It is laid out **as two horizontal rows**: the first cell on the left is the row header ("Template placeholder" on top, "Roster header" below), then one column per placeholder with `{{placeholder}}` above and the roster field below.
  - **The default is a same-name mapping**: `{{活动}}` looks for a roster column called 活动 and turns green when found; with no roster imported that column stays grey as "(unmapped)", except date and issuer (built from year/month/day, or the default issuer).
  - After a roster is imported the table is re-aligned: **same name turns green**, **a mismatch or a missing column turns red**; in that case **right-click the column** and pick a roster header (the current one is ticked, plus "Restore same name as placeholder"), and the choice is stored in `[placeholder] mapping_json` in `config.ini` (internally `c:column name` / `f:field`; old configs with bare field names such as `name` are still read).
  - Header aliases (获奖人 / 奖项名称 / 指导老师) are used as a first fallback, but because the *name* differs that row still turns red and can be remapped by right-clicking.
  - When you load a table with different headers, mappings whose column no longer exists are re-matched automatically (and fall back to "(unmapped)" rather than silently emitting empty values).
- **Formatting follows the template**: set a placeholder to SimHei 20 pt, red, bold in Word/WPS and the export is SimHei 20 pt, red, bold. The program only replaces text and never touches font formatting.
- Placeholders split by Word into several runs (`{{姓` + `名}}`) are still replaced correctly: the value is written into the run where the placeholder starts and **other text on the same line (such as 「同学：」) stays in its own run with font, size and colour untouched**.
- **Placeholders that have no matching field** (e.g. `{{活动}}`): only the text is kept on export, `{{ }}` is removed, and no braces appear on the printed certificate; the pre-export message lists these names and you can **right-click** them in the mapping table to assign a column.
- A placeholder mapped to a field whose value is empty (empty cell, or all three date cells empty) renders as blank, again with no `{{ }}` left over.
- Placeholders in headers, footers, tables and text boxes are scanned and replaced too.
- **16K size and orientation**: the paper is **standard 16K by default** (portrait 185×260 mm, landscape 260×185 mm; switch to large 16K in **Config → Template & page → Paper size**: portrait 195×270 mm, landscape 270×195 mm). **Landscape is the default**; switch with the **Orientation** dropdown at the top.
  - **Two built-in templates, landscape and portrait**: switching orientation while a built-in template is in use swaps in the matching one (`default_template.docx` ↔ `default_template_纵向.docx`) and the status bar says "switched to the built-in portrait template".
  - With your own template, if its orientation matches the selected one the template page is kept; if not (a landscape template with portrait selected, say), the page size is rewritten to the selected orientation and the content is **centred vertically** on the page so it does not cling to the top half; the status bar and the export message state "output as ××, template was ××".
  - If the template itself is not 16K (A4, say) you get "template is not 16K, output as ××, please check the layout for distortion".
- **Built-in template folder**: `程序目录\templates\` (next to the EXE; the project root's `templates` in development). On first run it is seeded with `default_template.docx` (landscape 270×195 mm) and `default_template_纵向.docx` (portrait 195×270 mm). Body text is KaiTi 16 pt, the title 42 pt bold, and the placeholders `{{姓名}} {{奖项}} {{颁发单位}} {{日期}}` already carry their formatting. Missing files are added; files you edited are never overwritten.
  - Packaging works the same way: `build.spec` takes the templates from this `templates\` folder into the EXE, so **the version you put in `templates\` is the version shipped inside the bundle**; `tools\build_assets.py` writes the regenerated templates back into the same folder (it overwrites files of the same name — back up your edits first).
  - To move it: set `template_dir = D:\奖状模板` (absolute path) under `[paths]` in `config\config.ini`; start-up, template upload and the dropdown then use that folder only.
  - Templates left by older versions in `%APPDATA%\奖状套打\templates` are **migrated** to the new folder on first run (same-name files are skipped, never overwritten).
  - When the program sits somewhere unwritable such as `Program Files`, it falls back to the old `%APPDATA%\奖状套打\templates` instead of failing to create a folder.
- To change fonts: open the template in WPS → restyle the placeholders → save → **Upload Word template** in the program; exports then use the new formatting.

## 6. Background

Whether a background is applied is decided by the **Background** dropdown in the main window, and export, print and preview all obey it:

- **The first item "(no background)" is the default**: nothing is added and even the template's own background image is removed (only the picture element is deleted; text and formatting are not touched at all), so neither the DOCX nor the PDF has a background.
- **The remaining items are the images in the background folder**: clicking one takes effect immediately and records it in `[template] background_image` in `config.ini`, so it is selected again next start-up — if that image is in the list it is simply the selected item, **no extra "default" entry is created**. Images from elsewhere are imported with **Browse background image** (a copy is placed in the background folder). If the recorded image is not in the background folder (the file was moved, say), no entry is invented: the dropdown shows "(no background)" and you simply pick or browse again.
- **The remaining items**: every image in `[paths] background_dir` (when empty, `程序目录\背景`, and if that folder is missing the program folder). **All images in the folder are listed**; whichever you pick is used.
- **When an image is selected**: it is inserted into the header as "behind text, filling the page" (`wp:anchor + wrapNone + behindDoc`), scaled at its original ratio and centre-cropped, never squashed; a background built into the template is kept as is.
- **Images of a different orientation**: a 270:195 image for a landscape page, a 195:270 image for a portrait page. The sample folder ships both `背景-金框.png` (landscape) and `背景-金框-纵向.png` (portrait); when the ratio differs too much the export message says "centre-cropped, consider a background of the same orientation".
- **The checkbox in the preview**: it starts out following the main dropdown; unticking it there only deletes picture elements (header pictures, floating pictures in the body), leaves text and formatting untouched, and does not affect export or print.
- The background folder is `[paths] background_dir` (when empty, `程序目录\背景` first, otherwise the program folder) and accepts png / jpg / jpeg / bmp / gif / tif / tiff.

## 7. Seal

The seal is "one floating element shared by the whole document". Like the background it is only really written into the document on export/print, while in the preview it is drawn on top of the page image at the same place — what you see is what you get.

- **The first item "(no seal)" is the default**: nothing is added; the exported DOCX / PDF and the print carry no seal.
- **The remaining items are the images in the seal folder (`[paths] seal_dir`)**: one click uses it and writes `[seal] image` plus `[seal] enabled=true`; the seal recorded in the config is selected automatically when present, with no extra "default" entry. Seals from elsewhere are imported with **Browse seal** (a copy goes into the seal folder). With nothing recorded or the image deleted, the status bar says "Seal: none (exported DOCX / PDF and printing carry no seal)". An empty seal folder means `程序目录\印章` first, the program folder otherwise.
- **Position**: drag the seal in the preview window and the release saves `[seal] x` / `[seal] y` (the centre as a fraction of page width/height). Fractions rather than millimetres keep the seal in the same relative spot when you change paper size or orientation; a seal dragged to the edge is pulled back inside the page and never prints off the paper.
- **Size**: **40 mm (4 cm)** wide by default, height follows the seal's own ratio; change it in the "Size" box on the preview row (10–150 mm) — saved to `[seal] size_mm` — or in **Config → Template & page → Seal width**.
- **Implementation**: the seal is inserted in the header with `wp:anchor + wrapNone + behindDoc="0"`, so every page carries the same seal, floating above the text and outside the layout (it never pushes the body text around); school names, dates and other text still show below the seal.
- **Transparency**: a transparent PNG is used as is; a white-background scan or photo has its paper white turned into transparency automatically (ink amount estimated from the darkest channel), with only the surrounding blank trimmed — colours unchanged and no white square on the paper.
- **Formats**: png / jpg / bmp / gif / tif; a transparent PNG is recommended (cleanest red edges).

## 8. Config file and the Config menu

Location: `config\config.ini` **next to the EXE**, created on first run, safe to edit by hand; **a deleted key is restored with its default on the next start**.

You can skip the text editor entirely: menu **Config** (配置) or `Ctrl+,` → **Default settings…**, three tabs covering the usual defaults; **Save** writes them back to config.ini in one go and they take effect immediately.

| Config menu item | What it does |
|---|---|
| Default settings… (Ctrl+,) | Paths / Template & page / Export & print, with "Restore defaults" (changes the widgets only; nothing is written until you save) |
| Open config file | Opens config.ini in the system default editor |
| Restore default config… | Every default back to the factory value (placeholder mappings and imported data are untouched) |
| Exit | Closes the program (window size is written back to the ini) |

What the settings window can change: default Excel roster folder, **default export location** (empty = program folder), template folder, background folder, **seal folder**, "default template" (the dropdown reads the docx files in the template folder), default issuer, default background image (browse / clear), **default seal image (browse / clear) and seal width (40 mm by default)**, paper size (standard 16K by default), default orientation, forced uniform font (name + size), default export format, print copies, WPS engine switch, manual WPS program path, task delay, whether to keep temporary DOCX files, initial main-window size. A non-existent template folder prompts you to create it; font size, copies, delay, seal width and window size are range-checked and illegal values are rejected on the spot without being written.

| Section | Key | Meaning |
|---|---|---|
| paths | excel_dir / export_dir / template_dir / background_dir / seal_dir | `excel_dir` / `export_dir` are "import folder / default export location" and are **updated automatically after every import or export to the folder you last chose** (the last folder is the default folder); empty = program folder (current directory); absolute paths allowed. **Empty template folder = `程序目录\templates`**; **empty background folder = `程序目录\背景` (program folder if absent)**; **empty seal folder = `程序目录\印章` (program folder if absent)** |
| template | default_template / last_template / include_background / force_font / font_name / font_size | Default template name, **full path of the template opened last time** (preferred at start-up, falls back to the default template when invalid), background on by default, forced uniform font (off by default) |
| template | default_issuer / background_image | **Default issuer** (used when the roster lacks the column or the cell is empty), **full path of the default background image** (used by "(default background)" and the preview's "Add background…") |
| page | spec / orientation / force_spec | `std_16k` (standard 16K, default) or `big_16k` (large 16K); `orientation` = `landscape` (default) / `portrait`; `force_spec` is obsolete — orientation and size always follow the settings |
| seal | image / enabled / size_mm / x / y | **Full path of the default seal image**, whether to seal (`false` = no seal, nothing on export/print), seal width in mm (40 by default), seal centre position (fractions of page width `x` / page height `y`, written back when dragged in the preview) |
| export | default_format / pdf_mode | DOCX / PDF / BOTH; **`pdf_mode` = `merge` (one merged PDF) / `split` (one PDF per student)**, remembered after you choose once |
| print | copies / keep_temp | Default copies, whether to keep temporary docx files |
| wps | enabled / task_delay_ms / allow_word_fallback | Auto detection, task delay in ms, whether to fall back to Word COM (off by default) |
| ui | window_width / window_height | Window size (written back on close) |
| placeholder | mapping_json | Placeholder → value source, maintained by the UI: `c:column` (a column of the imported table) / `f:field` (built-in field; date fields compose year/month/day, the issuer uses the default when the column is missing) |
| app | version | **Config-file version**, written automatically at start-up/save with the current EXE version, so you can tell which build wrote it |

An EXE in a read-only place (a CD, an unwritable `Program Files`) does not crash: the status bar says "config cannot be saved, defaults used for this session" and everything else keeps working.

## 9. FAQ

| Symptom | Cause and fix |
|---|---|
| PDF / Print buttons are grey | WPS not detected. After installing WPS, tick "WPS Office compatible with third-party systems" in the WPS configuration tool → Advanced → Compatibility, then restart the program |
| "WPS Office is not installed" | The program checks the registry, `App Paths` and the usual install folders (including WPS365 personal `C:\Users\<user>\AppData\Local\Kingsoft\WPS Office\<version>\office6\wps.exe`). If you just installed or upgraded WPS, wait for it to finish and click "Detect again"; for a non-default drive, point **Config → WPS engine** at `wps.exe` manually |
| "WPS COM is not enabled" | Click "Detect again / Regenerate" (a 1.5 s retry is built in); 32- and 64-bit both work |
| "Found WPS but COM is not registered" | You have the WPS365 slim/personal build, which ships no automation interface. Install the full WPS Office package from the official site, or point **Config → Export & print → WPS program** at the full build's `office6\wps.exe` |
| Several WPS builds installed, unsure which one is used | The status bar shows the `wps.exe` actually registered for COM; to force one, pick the exe in **Config → Export & print → WPS program** and detection reruns after saving |
| Printing produces blank pages | This program prints through WPS COM only and never uses `win32print.WritePrinter` (which sends PCL only and always prints blank Word pages). If pages are still blank, check the default printer and WPS's own print test |
| "The file cannot be written" on save | The target docx/pdf is open in WPS / Word; close it and export again |
| The background dropdown defaults to "(no background)" | That has been the default since 1.1.8: export and print carry no background. For a background, switch the dropdown to "(default background)" or a specific image |
| Where is the template folder | `程序目录\templates` by default; change it in **Config → Default settings… → Paths → Template folder** or with `[paths] template_dir` in `config.ini` |
| Which version wrote the config | Open `config\config.ini`: `[app] version` at the end is the last program version that ran (written automatically, no hand editing) |
| Exported fonts do not follow the template | The placeholders in the template have no formatting of their own (they inherit the body style); style them in the template and upload it again |
| 「同学：」 on the same line took the name's calligraphy font | Fixed in 1.1.7: a placeholder spanning several runs no longer merges the whole paragraph, so fixed text stays in its own run with its formatting. If it still happens, redo that line in the template (select the whole line in WPS, reset the font) and use the current EXE |
| The date always becomes today | The roster has no date column, or the cell is empty, and the template uses `{{日期}}`: that is the designed default. Add a date column (header 日期 / 颁发日期 / date all work) |
| The table has 班级 but the placeholder is unmapped / blank | Class support arrived in 1.1.6: header 班级 / 班别 / 班次 / 所在班级 / class, template `{{班级}}`; update the EXE if you are on an older build |
| Want 华文中宋 / 隶书 for the title | Such fonts are not guaranteed on every PC and missing glyphs are substituted with SimSun, so the look is unpredictable. Restyle the template in WPS and upload it, or fix the appearance by exporting to PDF |
| Antivirus flags the EXE | A common false positive for PyInstaller single-file bundles; add an exclusion, or build with `--onedir` |
| "Not 16K" message | The template page is not 16K (portrait 195×270 / 185×260 mm); the program outputs at the selected orientation and warns. Best to convert the template to 16K in the matching orientation |
| Portrait selected, content sits high or low | A real portrait template (195×270 mm) is the safest; with a landscape template switched to portrait the content is centred vertically but the spacing stays as the template defined it |
| A corner of the background pattern is cut off | The background orientation does not match the page (landscape image on a portrait page). Use an image of the same orientation — the sample folder has both |
| Start-up takes two or three seconds | The single-file EXE unpacks on first run (including the PDF rendering component, ~40 MB); normal |
| The preview window is all grey | It is rendering (the WPS→PDF step takes 2–5 s); watch the status bar. If it says "WPS COM is not enabled", click "Regenerate" |
| The background changed back after a restart / has no effect | The background is stored in `[template] background_image`: choosing one with "Add background…" in the preview overwrites it. For a permanent one, pick it in **Config → Template & page → Default background image** and save |
| The dropdown sits on "(default background)" but shows no background | That image was deleted or renamed. Pick another, or click "Clear" to use the template background |
| The seal dropdown only has "(no seal)" and "(default seal)" | The seal folder has no images. Put seal PNGs into `程序目录\印章`, or choose "(browse for a seal…)" in the dropdown |
| The exported file has no seal | The dropdown sits on "(no seal)". Switch to "(default seal)" or a concrete image; if that image was deleted the status bar warns that nothing is sealed — pick another |
| Seal position is wrong / needs a nudge | Click **Preview**, **hold and drag the seal** on the page image, release to save; the next opening and the PDF export use that position. The position is stored as page fractions, so it stays in the same relative spot when you switch orientation |
| Seal too large / too small | 4 cm wide by default. Change it in the "Size" box of the preview row (10–150 mm) or in **Config → Template & page → Seal width**; preview and export follow after saving |
| A white-background seal prints a white square | Since 1.2.4 white is turned into transparency automatically (alpha estimated from ink, blank border trimmed). If it still looks white, use a PNG with an alpha channel |
| The seal covers the signature / date | The seal floats above the text (that is what makes it look stamped). Drag it a little aside or make it smaller |
| The printed seal looks pale | Printers differ a lot on large red areas; check the colour in the exported PDF — if it is fine there, it is a printer setting (try photo / high-quality mode) |
| Wanted one PDF per student but found only one | In the first step of **Export PDF** choose "one PDF per student", then pick a folder; "merge into one" produces a single file |
| The split file names are not what I want / want class-based names | Currently `奖状-序号-姓名.pdf`. Class or award based naming can be added on request |
| One student's split PDF contains two names | The template does not fit one person per page (content overflow) and the split already fell back to per-person generation; compress the template to one page |
| Output alternates "one page with text, one blank" | 1.2.6 changed the pagination (no more empty paragraph with a page break) and strips the template's own section breaks / page-break-before / trailing empty paragraphs. If it still happens, look for the status message "the template has N section breaks…"; otherwise the template content exceeds one page (a "pages > people" warning appears) — reduce font size or line spacing in WPS |
| Split export is slow | Normally one WPS conversion is enough (seconds to tens of seconds even for dozens of people); if the "per-person generation" fallback kicked in, time grows linearly with the headcount |
| Somebody's issuer cell is empty | An empty cell counts as unfilled and the **default issuer** is applied; to keep it blank write "无" in the sheet or change the default |
| "Load sample" cannot find the sample roster | Neither the program folder nor the EXE has the xlsx. Put `示例\示例名单.xlsx` next to the exe, or use **Import Excel roster** to pick a file |
| The template opened at start-up is not the one I want | Start-up opens **the template used last time** (`[template] last_template`). Select the one you want in the top dropdown and it is remembered; or change the default template in **Default settings** |

Logs: `%TEMP%\cert_app.log` (rotated at 1 MB); self-test report: `%TEMP%\cert_app_selftest.txt`.

## 10. Development and packaging

`setup_env.ps1` is the script itself (`setup_env.bat` is only a double-click wrapper). **Python 3.12 throughout**; the interpreter is searched in this order: `-PythonPath` → `D:\Python\Python312\python.exe` → `D:\python\python3.12\python.exe` → a 3.12 under the user profile / `C:\` → `py -3.12`. If none is found it stops and asks for 3.12 rather than pretending 3.13/3.14 will do. An existing `.venv` is reused by default, dependencies only topped up.

Code layout:

```
main.py                 entry point: config init → global exception hook → UI; --selftest
app_version.py          single source of the version (used by main / config_manager / build.spec)
config_manager.py       reads and writes config.ini, fills in missing keys, read-only fallback, writes [app] version
path_util.py            EXE folder, resource_path, writability checks
excel_parser.py         roster parsing, fuzzy header matching, default values
template_manager.py     template seeding / listing / placeholder scan / page-size checks
placeholder_replacer.py run-level placeholder replacement (core) + background add/remove + seal insertion
seal_manager.py         seal loading (white → transparent, trimming, mm scaling, disk cache)
pdf_export.py           the two PDF modes: per-person file names, page splitting
word_generator.py       template copy isolation, multi-page merge, background switch, seal insertion (pure Python)
wps_engine.py           WPS detection, DOCX→PDF, printing (COM)
ui.py                   main window (including the Config menu)
preview_window.py       print preview (DOCX→PDF→PNG, background layer switch, seal overlay and dragging)
pdf_mode_dialog.py      the "Export PDF" mode dialog (merged / one per student)
settings_dialog.py      the "Default settings" window
templates\default_template.docx        built-in 16K landscape template (270×195 mm)
templates\default_template_纵向.docx   built-in 16K portrait template (195×270 mm)
excel_template.py       generates the import-template xlsx from the placeholders (Export Excel template)
app.ico                 icon
build.spec              packaging configuration
setup_env.ps1/bat       one-click .venv + dependencies (double-click setup_env.bat)
tools\                  asset generation and verification scripts (build_assets / make_samples / verify_visual / ui_smoke / qa_edge / qa_settings / qa_preview)
示例\                   sample roster and background images
```

Key implementation points (read before touching the code):

1. Placeholder replacement only changes `run.text`, **never** `paragraph.text = ...` / `cell.text = ...`, or the template formatting is lost.
2. When a placeholder spans runs, **rebuild by run index**: the value goes into the run where the placeholder starts, the other runs only drop the brace fragments they cover, and fixed text such as 「同学：」 stays in its own run with its formatting (the pre-1.1.7 "write the whole paragraph back into the first run" polluted fonts).
3. Every record loads a fresh `Document(template)` copy instead of reusing one doc (more robust than deepcopy).
4. Multi-page merge: the body of each following document (minus `sectPr`) is prefixed with a page break and appended to the main document.
5. PDF: `ExportAsFixedFormat(pdf, 17)` first, falling back to `SaveAs(FileFormat=17)`; a batch uses one Dispatch and a single `Quit()` + `gc.collect()` at the end.
6. Packaging must use `--collect-data docx`, otherwise `PackageNotFoundError`; templates and the icon go through `--add-data` + `resource_path()`.
7. When the target file is locked (open in Word/WPS) check writability first and give the user a clear message instead of a low-level traceback.
8. All slow operations in the UI (generation, PDF, printing) run on background threads and WPS detection runs asynchronously at start-up, so the window never freezes white.
9. Page orientation: `template_manager.target_size(spec, orientation)` swaps the 16K width and height; `word_generator._set_page_size()` writes `section.orientation`, the width/height pair and `w:vAlign=center` together (vertical centring must be inserted in OOXML order — appending it to the end of `sectPr` does not work).
10. Seal: `seal_manager.prepare()` produces RGBA (white → transparent, trim, disk cache) and `placeholder_replacer.insert_seal()` puts it in the header as `wp:anchor + wrapNone + behindDoc="0"`, **always after the background** (`strip_background()` deletes every drawing in the header). Position is stored as page fractions, size in millimetres (1 mm = 36000 EMU). In the preview the seal is a Pillow overlay on the page image (one PhotoImage, dragging redraws only that), the preview DOCX is forced to `with_seal=False`, and a sealed PDF is generated only for "Open PDF". Dragging needs `grab_set()` plus a window-level `<ButtonRelease-1>` fallback, otherwise releasing outside the window leaves the seal glued to the mouse.
11. Packaging: `build.spec`'s `excludes` **must not** exclude `PIL` any more (preview and seal use Pillow since 1.2.4), and `hiddenimports` needs `PIL.Image` / `PIL.ImageTk` / `PIL._tkinter_finder`.
12. PDF export: `pdf_export.split_pdf()` splits with pymupdf `insert_pdf(from_page=i, to_page=i)` — one WPS conversion for all the pieces; when pages ≠ people it raises `PageCountMismatch` and `ui._split_per_record()` switches to per-person generation (one DOCX each) with a batch conversion, never a blind page cut.
13. Pagination ("one page per certificate"): pages are separated with the paragraph property `w:pageBreakBefore` (`word_generator._page_break_before()`) instead of an empty paragraph holding a page break — that row takes height, so a nearly full template pushes it onto the next page and leaves blank pages. Element present ≠ active: `<w:pageBreakBefore w:val="0"/>` is the off state and the built-in templates still contain such leftovers, so check `w:val` and remove it from an existing element to actually switch it on. Before merging, the template paragraphs also lose their `w:sectPr` (section break), effective page-break-before and trailing blank paragraphs (`_strip_section_breaks()` / `_strip_page_break_before()` / `_trim_trailing_blank()`), and the main document is cleaned the same way with a single summary warning.

## 11. Licensing and registration (10-day trial)

Since 1.3.0 the software is licensed: **the first launch starts a 10-day trial** with every feature available; once it expires, or on another computer, you activate with a **registration code** requested with **this machine's machine code**. Verification is entirely offline.

- The **licence bar** is the top row of the main window: blue = trial ("N of 10 trial days left"), green = licensed (expiry date and days left; lifetime shows "永久"/lifetime), orange = expired. Two buttons on the right, **Enter registration code** and **About**; the machine code now lives in the **About** window under "Licence on this machine" (with a copy button), and **Config → Machine code…** still re-collects it.
- **After the trial expires** the window still opens and rosters still import; only **Preview / Export DOCX / Export PDF / Print** report "activation required" and jump to the registration window.
- The **machine code** looks like `DA6C-863B-E008-96A5`, a digest of **hardware and system identifiers** (mainboard/BIOS, CPU, system volume serial, Windows installation ID). It never reads document content and is never uploaded. The "Enter registration code" window also shows five **sub-fingerprints**: after a hardware change, as long as three of them still match, the code stays valid without reissue.
- A **registration code** is one alphanumeric blob, one per machine, bound to this machine code and the product id `CertiSpeed`, carrying an expiry and a signature; change any character or move to another PC and verification fails.
- **Activation**: click **Enter registration code** → paste the whole blob into box ③ → click **Activate**; the bar turns green at once and the licence applies from the next start. Customer name / contact in box ② are required for **Save registration info**, which writes `证书奖状速打注册信息_<machine code>.json` for the issuer.
- **New machine / reinstall**: the machine code changes, so a new code must be issued; **renewal** is just a new code activated over the old one — rosters, templates and settings are unaffected.
- The **trial record** is cross-checked in three places on this machine (`trial_state.json` and a copy in `license.json` under `%APPDATA%\CertiSpeed\`, plus `config\.trial_state` next to the single-file EXE); turning the system clock back does not extend the trial.
- The complete user-facing guide is `软件注册说明.md` (trial rules, machine code, activation, moving machines, FAQ, support).

## 12. Version history

- 1.3.2 (2026-12-30): the **"Machine code" button at the right of the licence bar became "About"**, opening the new **About window** (`about_dialog.py`, 700×830, scrollable, Esc closes, single instance reused): pale-blue header + "Features and limits" (seven items) + "Three steps" + "Registration prices" (1/2/3 years and lifetime, ¥30/50/60/100) + "Licence on this machine" (colour-coded status + machine code + copy) + "Contacts" (QQ / WeChat / e-mail, copy per line and copy all), refreshing itself when an activation or a machine-code re-collection happens while open. The **Preview** button also gained a small magnifier icon (`assets/preview.png`, packed into the exe, falling back to plain text when missing). The window no longer lists program / config / template folders — those stay in the **Config** menu.
- 1.3.1 (2026-12-30): the portable trial marker was renamed **`.trial_state`** (the old `.certispeed_trial` is still read), and that file together with `%APPDATA%\CertiSpeed\trial_state.json` is **set read-only + hidden** after writing; program updates clear the attributes before writing, so trial timing and activation are unaffected.
- 1.3.0 (2026-12-30): **10-day trial and registration-code licensing** — a 10-day full-feature trial from the first launch, a new **licence bar** at the top of the main window (blue = trial / green = licensed / orange = expired, with "Enter registration code" and "About" buttons — "Machine code" until 1.3.2 — and the same two entries under the **Config** menu); a registration code is a signed, per-machine text bound to the **machine code** and the product id `CertiSpeed`, verified offline with a built-in public key, with sub-fingerprint tolerance for hardware changes; Preview / Export DOCX / Export PDF / Print are gated by the licence and offer the registration window when unlicensed or expired; the registration window has three parts — machine code, customer info, registration code — with copyable machine code and sub-fingerprints and a JSON export for the issuer; trial state is cross-checked in several places taking the earliest/latest record, so setting the clock back does not extend it. Added `license_manager.py`, `license_dialog.py`, the offline issuer tool `tools\keygen.py` (not shipped in the EXE), the issuance ledger `tools\licdb.py` and the `软件注册说明.md` guide.
- 1.2.16 (2026-12-30): **faster preview**. Converting to PDF used to start and stop WPS every time (3–4 s); now the WPS instance stays alive on a background thread and starts only once, bringing each conversion to about 0.3 s; WPS is pre-warmed at start-up when detected; preview results are cached by a fingerprint of "template + roster + background image + paper/font", so unchanged parameters reuse the previous PDF, and ticking/unticking "Show background image" or switching back to a used background is instant. The first render shows "generating preview…" in the centre of the canvas. Measured with 6 records and a 3.2 MB background: 4.4 s first time, 0.3 s afterwards.
- 1.2.15 (2026-12-30): a **background thumbnail** was added under "Data: N rows" in the left column — the selected background is shown bottom-left as soon as the dropdown changes; "(no background)" shows the grey text "no background", an unreadable image shows red "image unreadable". The same release fixed **preview showing only one page**: it used to render only the current record with the page counter stuck at 1/1, and now renders the whole batch at once — 6 records give 1/6…6/6 and the **Record** dropdown follows when you flip pages.
- 1.2.14 (2026-12-30): **the "default" entry disappeared from the dropdowns** — no extra default item and no "★ " prefix; the image recorded in the config is **simply the selected item** when present. An image that is not in the background/seal folder gets no entry (the dropdown shows "(no background)" / "(no seal)"). Same-name images (other extensions or subfolders) get numeric suffixes so each stays individually selectable. The hint next to the dropdown became "click an image in the folder to use it; browse to import from elsewhere". **An empty background folder now means `程序目录\背景`** (same rule as seals), and every image in that folder is listed.
- 1.2.13 (2026-12-30): **the recorded default is highlighted in the background and seal dropdowns** with a "★ " prefix (e.g. "★ 背景-金框.png"), so you see at a glance which image is the default; the hint became "★ = the entry recorded in the config; browse to import images from elsewhere".
- 1.2.12 (2026-12-30): **background and seal now work like the template dropdown** — the dropdown only lists images from the folder (first items "(no background)" / "(no seal)") and the neighbouring **Browse background image / Browse seal** buttons handle other folders: the chosen image is **copied into that folder** and selected at once; the "(default background)", "(default seal)" and "(browse for an image…)" items are gone; the selected image is written straight into the config. The top **"Scan placeholders"** button was removed as well (selecting or uploading a template already scans), and a template edited outside the program is rescanned with **F5**.
- 1.2.11 (2026-12-30): **mapping-table columns can be resized** — move the pointer to the right edge of a cell until it becomes a left-right arrow and drag (minimum 60 px); the widths survive a new roster import and a repaint of the table, and stop being auto-distributed once adjusted.
- 1.2.10 (2026-12-30): the lower row header "Roster field (header)" became "**Roster header**", and that row was **made taller** (upper row 30 px, lower row 38 px) so long headers are not cramped.
- 1.2.9 (2026-12-30): **the mapping table became a standard two-row table** — the left cells are the row headers "Template placeholder" / "Roster field (header)", then one column per placeholder (`{{姓名}}` above, the roster field below); **grid lines are 1 px light grey**, cell content is centred, many columns scroll sideways (Shift+wheel); the mapping area no longer pads itself with blank space, and the freed height goes to the roster data table.
- 1.2.8 (2026-12-30): **the mapping table became "roster column ↔ template placeholder" with red/green marks** — placeholders are generated only from the template, mapped by default to the **same-named** roster header (green when equal, red when it differs or the column is missing, grey before an import); **right-clicking the column** picks any roster column (including "Restore same name as placeholder"); double-clicking cycles / opens the menu to clear; **Export Excel template** columns now equal the template placeholders exactly (no more forced required columns); import no longer demands name/award columns; the left button "Export DOCX (no WPS needed)" became "Export DOCX".
- 1.2.7 (2026-12-30): **placeholder mapping switched to "match the imported table's headers"** — on opening a template the placeholders first map to the built-in fields by name (name/award/class/date…), and after a table is imported they align to actual columns (shown as "column: 姓名", "column: 辅导教师"); **any custom column (辅导教师, 年级, 组别…) gets a value as long as the template uses a same-named placeholder**; double-clicking "mapped field" now opens a **candidate menu** (every header of the imported table + the date built-in + built-in fields as a fallback) instead of cycling blindly; when a roster with different headers is loaded, mappings whose column no longer exists are re-matched; mappings are stored internally as `c:column` / `f:field`, and bare field names from old configs (`name`) are still readable.
- 1.2.6 (2026-12-30): **fixed the alternating "page with text, blank page" output** — the "empty paragraph carrying only a page break" between records is gone (that row takes height, so a nearly full template pushed it to the next page and the next record started a page later again); instead the first paragraph of each record gets **page-break-before** (`w:pageBreakBefore`); the template's own section breaks, effective page-break-before settings and trailing empty paragraphs are stripped on the way, and a template problem is reported in the status bar ("the template has X section breaks… flattened to one page per certificate"); if a PDF ends up with more pages than people, the message suggests reducing the template's font size or line spacing.
- 1.2.5 (2026-12-30): **PDF export can merge into one file or write one per student** — **Export PDF** first shows the choice (remembered, `[export] pdf_mode`); merged mode is still one multi-page PDF, split mode asks for a folder, writes files like `奖状-001-张三.pdf` and opens the folder. Splitting calls WPS once (merge, then split by page) with background and seal preserved; a template overflow falls back to per-person generation; **Config → Export & print** gained "PDF export mode" and the self-test a "PDF split (one per student)" item.
- 1.2.4 (2026-12-30): **seals added** — a page-setup row under the top bar with a **seal dropdown** beside **Background** ("(no seal)" / "(default seal)" / images in the seal folder / "(browse for a seal…)"), the selection written to `[seal] image` in `config.ini`; **in the print preview the seal sits on the page and can be dragged, with the position saved on release** (`[seal] x / y` as page fractions, so it stays in the same relative spot when the orientation changes); **40 mm wide by default** (`[seal] size_mm` = 40, 10–150 mm allowed, editable on the preview row and in **Config → Template & page**); exported DOCX / exported PDF / printing all seal, and "(no seal)" inserts nothing; white-background seals become transparent with the border trimmed (`seal_manager.py`, pure Pillow, disk-cached); the seal folder defaults to `程序目录\印章` (`[paths] seal_dir`); the self-test gained "seal insertion / no seal" and Pillow was added to the bundle.
- 1.2.3 (2026-12-30): **the background dropdown can browse for an image, and the selection becomes the default background** — a "(browse for an image…)" item at the end writes any location into `[template] background_image` and parks on "(default background)"; the main window and the preview's "Add background…" share the same key, and the main dropdown syncs when the preview changes the image and closes (`<Destroy>` event); cancelling leaves the config alone.
- 1.2.2 (2026-12-30): **printing can choose a printer** — **Print** first opens "Print settings" (printer dropdown + refresh + copies per page), then confirms "send to printer 'XX'"; printer and copies are stored in `[print] printer` / `[print] copies` and preselected next time. Switching goes through COM `ActivePrinter`, retrying with "name on port" when the direct set fails, and failing loudly instead of silently printing to the system default; `win32print` was added to the bundle.
- 1.2.1 (2026-12-30): **the folder you last picked is the default folder** — the redundant `last_excel_dir` / `last_export_dir` keys are gone: importing a roster writes its folder back to `[paths] excel_dir`, exporting DOCX / PDF / Excel template writes the folder back to `[paths] export_dir`, and the next import, export or "Open export folder" uses it directly; a missing folder is created as before (an emptied config falls back to the program folder).
- 1.2.0 (2026-12-30): **renamed to "证书/奖状速打"** — window title, About, `--version`, self-test header, config header comment and the export-template notes all use the new name; the packaged file name may not contain "/", so it became `dist\证书奖状速打_<version>.exe` (name and version taken from `APP_FILE_STEM` in `app_version.py` and `tools\version_info.txt`); the product name and file description in the EXE properties were updated too.
- 1.1.12 (2026-12-30): **remember the folder of the last imported Excel file** — `[paths] last_excel_dir` was added to `config.ini` (automatic), written when a roster file is picked so the next **Import Excel roster** opens that folder; an invalid folder falls back to the default Excel folder, and changing that default in the settings clears the record.
- 1.1.11 (2026-12-30): **"About" became an introduction to the software's strengths** (no program/config/template folders any more), keeping registration prices and contacts; the "Workflow" text was shortened to one sentence per step (seven steps, no sub-headings or long paragraphs), ending with "defaults are changed in Default settings".
- 1.1.10 (2026-12-30): the Help menu gained **"Workflow"** (seven steps from starting out to the output file, and where to find it); **"About"** gained registration prices (1 year ¥30 / 2 years ¥50 / 3 years ¥60 / lifetime ¥100; a year is 365 days, lifetime is issued for 100 years) and contacts (QQ 87807564, WeChat shuiyueju8, e-mail singliang@163.com).
- 1.1.9 (2026-12-30): the "Help → Where are the templates" entry was removed (the template folder is still visible and editable in "Help → About" and in the settings page).
- 1.1.8 (2026-12-30): **the background dropdown defaults to "(no background)"** — first item (no background), second item (default background = the image recorded in `config.ini`); with "no background" the exported DOCX/PDF carry no background and an image adds one; the preview's "Show background image" starts out following the main window; **`[app] version` was added to `config.ini`** (written automatically); **the packaged file name carries the version** (`dist\奖状套打软件_1.1.8.exe`, the version taken from `tools\version_info.txt`).
- 1.1.7 (2026-12-30): fixed the **fixed text on a line being overridden by the placeholder's font** (「同学：」 in 「{{班级}}{{姓名}}同学：」 taking the calligraphy font) — a placeholder spanning runs no longer merges the whole paragraph but rebuilds by run index; "forced uniform font" only touches the runs that actually received a value.
- 1.1.6 (2026-12-30): **the default paper became standard 16K** ([page] spec = std_16k, 185×260 mm; large 16K switchable in **Config → Template & page → Paper size**); added the **{{班级}} placeholder and "class" column detection** (header 班级 / 班别 / 班次 / class, the sample roster now has a class column); fixed the **roster date column not being recognised** (it always used today); the message when swapping large/standard 16K now says "the template is large 16K, output as standard 16K" instead of wrongly reporting "not 16K".
- 1.1.5 (2026-12-30): **the "include background" checkbox and its config were removed** (`[ui] with_background_default`); whether a background shows is now controlled solely by "Show background image" in the preview window, while export/print always render template + background image; **Config → Template & page** dropped "background by default" as well; the export-folder item on the Paths page became **"default export location"** (empty = program folder) and the left column gained **"Open export folder"**; the Config menu lost "Open config folder".
- 1.1.4 (2026-12-30): added the **default issuer** (`[template] default_issuer`, set in **Config → Template & page**, used when the roster lacks the column or the cell is empty); the **default background image** became a setting (`[template] background_image`, with browse/clear) and the first dropdown item became **"(default background)"** — the recorded image is used automatically until you pick one yourself, and the preview follows; **Load sample** can read the sample roster built into the EXE, so a single EXE is enough; long hints in the settings window wrap instead of widening the window and cutting text. Details in `CHANGELOG.md`.
- 1.1.3 (2026-12-30): **remember the template opened last time** (`[template] last_template` in `config.ini`, opened directly at the next start; if the file was deleted or renamed it falls back to `default_template` without an error).
- 1.1.2 (2026-12-30): **"Load sample data" now imports `示例\示例名单.xlsx` from the program folder** (same parser as **Import Excel roster**, the sample ships with the package and can be edited into a real roster); the self-test gained sample-roster validation.
- 1.1.1 (2026-12-29): added **Export Excel template** (an xlsx whose header row and instruction sheet come from the selected template's `{{placeholders}}`; the header is the field name recognised on import, name/award added when missing; unmapped placeholders generate no column and are listed in the result); the print preview gained **"Add background…"** (browse any image as background, ticked automatically and placed behind the text, path written to `[template] background_image` in `config.ini`); WPS detection now resolves the real `wps.exe` through `LocalServer32`.
- 1.1.0 (2026-12-29): added the **print preview** (template + roster → DOCX → WPS → PDF → page images, with record switching, paging, 50 %–200 % zoom, Ctrl+wheel; "Add background…" browses an image and writes it to the config; with "Show background image" ticked the selected background is forced behind the text, unticked removes it entirely); WPS detection supports **WPS365 / full build side by side** (registry + `App Paths` + the user folder `AppData\Local\Kingsoft\WPS Office\*\office6\wps.exe`, three routes and two retries; after a successful COM call it queries `LocalServer32` of `KWps.Application` and shows the effective wps.exe in the status bar, so a COM-less WPS365 is not mistaken for the engine), and the preview thread calls CoInitialize itself so "COM not enabled" is not misjudged; **Config → Export & print** gained "WPS program" (point it at a specific wps.exe for side-by-side installs or COM-less WPS365); the status bar shows the effective wps.exe; the self-test marks PDF items SKIP instead of FAIL when no usable WPS is present; the PDF rendering component is bundled in the EXE (larger file).
- 1.0.4 (2026-12-29): added the **Config menu** (`Ctrl+,` opens "Default settings" with three pages: Paths / Template & page / Export & print), saved straight back to config.ini and applied at once; plus open config file, open config folder, restore default config, about; font size / copies / delay / window size are range-checked; unmapped placeholders now "keep the text, leave no braces".
- 1.0.3 (2026-12-29): the template folder moved to **`templates\` in the program folder** (`[paths] template_dir` accepts a custom absolute path); old `%APPDATA%` templates are migrated on first run; an unwritable program folder falls back to the old location.
- 1.0.2 (2026-12-29): the built-in templates switched to **KaiTi** (body 16 pt, title 42 pt bold), closer to the traditional look of a primary-school certificate; both landscape and portrait templates updated.
- 1.0.1 (2026-12-29): page orientation became selectable (landscape / portrait, **landscape by default**) and is written to `[page] orientation`; a template that does not match the orientation is rewritten and vertically centred, and switching orientation swaps in the matching built-in template; added the portrait built-in `default_template_纵向.docx`, both seeded on first run; background images fill the page by original ratio with centre cropping and a ratio hint; the sample folder gained a portrait background.
- 1.0.0 (2026-12-29): Excel import, run-level placeholder replacement, multi-page 16K DOCX, background on/off, WPS PDF export and printing, automatic config generation with fallback, single-file EXE packaging.

## Contact

QQ 87807564 · WeChat shuiyueju8 · e-mail singliang@163.com

Issues and suggestions are welcome through the Gitee issue tracker of this repository; for registration and machine-code requests, send the JSON registration file or the machine code to the addresses above.
