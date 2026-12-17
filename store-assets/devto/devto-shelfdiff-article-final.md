---
title: 'Why Excel Breaks Barcodes in CSVs (and How to Write Text-Locked .xlsx Files)'
published: false
description: 'Opening barcode CSVs in Excel drops leading zeros or turns IDs into E+ notation. Learn zero-dependency .xlsx text cells, GS1 GTIN matching, and HID wedges.'
tags: android, kotlin, excel, csv
cover_image: https://raw.githubusercontent.com/kengo-oshima/shelfdiff/main/store-assets/devto/devto-cover-en.png
---

## Two Ways Opening a CSV in Excel Silently Breaks Barcodes

If you manage product catalogs, warehouse stocktakes, or POS exports, you have probably seen a spreadsheet turn perfectly valid barcodes into unusable garbage — often without throwing a single warning.

Because a `.csv` file is plain text with no column type metadata, double-clicking it in Excel hands every cell to Excel's **General** number parser. Any identifier made purely of digits gets coerced into a floating-point number, which produces **two distinct kinds of silent corruption**:

1. **Leading-zero loss (12-digit UPCs become 11-digit numbers).** A standard 12-digit UPC-A starting with `0` — such as `012345678905` — has its leading zero stripped and becomes `12345678905` (11 digits). Excel's General format displays integers up to 11 digits normally, so it does *not* jump out as scientific notation. The barcode simply stops matching on the next scan or lookup.
2. **Scientific notation (`E+`) and permanent digit loss (12+ digits).** Once an integer has 12 or more digits — such as a 12-digit UPC without a leading zero (`860198123456`) or a 13-digit EAN-13 — Excel switches to scientific notation (for example, `8.60198E+11`). If someone hits Save on that CSV, the formatted string overwrites the raw digits and the trailing digits (`123456`) are permanently gone.

*Behavior described here is based on how Excel typically parses unformatted CSV files; results can vary across spreadsheet applications and versions.*

### The Free Excel Workaround (If You Already Have a CSV)

If you only need to inspect an existing CSV safely in Excel without any extra tools, **do not double-click the file**. Instead:

1. Open a blank workbook in Excel.
2. Go to **Data → From Text/CSV** (Power Query).
3. Select the CSV, click **Transform Data** (or set data type detection to avoid auto-typing), and explicitly change the Barcode / UPC / SKU column data type to **Text** before clicking **Close & Load**.

That workaround works well when *you* are the one opening the file. The problem is what happens when you send an inventory export to a store manager, an operations teammate, or a vendor who just double-clicks the attachment.

When I started building an Android inventory stocktake tool, I realized you cannot rely on everyone remembering the Text Import Wizard every time they open a report. Disclosure: I'm an independent developer (BigIsland) and the creator of ShelfDiff, an Android inventory count app I introduce briefly at the end. Solving barcode integrity end to end meant tackling five concrete engineering problems:

1. **Exporting native `.xlsx` files with text-locked identifier cells — without pulling in a multi-megabyte spreadsheet library.**
2. **Detecting already-damaged input CSVs (`E+` notation and stripped 11-digit UPCs) before a stocktake begins.**
3. **Reconciling equivalent GS1 GTINs (UPC-A vs. EAN-13) without colliding custom leading-zero SKUs like `00123` and `123`.**
4. **Handling plain CSV exports cleanly (UTF-8 BOM and formula neutralization) while knowing when *not* to alter cell values.**
5. **Accepting Bluetooth and USB HID keyboard-wedge barcode scanners reliably without a camera or soft keyboard getting in the way.**

Below are the implementation patterns and trade-offs behind each of those five pieces.

---

## 1. Writing a Zero-Dependency Native `.xlsx` With Text-Locked Cells

Unlike CSV, an `.xlsx` workbook is an Office Open XML (OOXML) ZIP archive where every cell carries both an explicit **data type** and a **style index**. That means you can tell the spreadsheet application upfront: *this cell is text — do not parse it as a number.*

You do not need Apache POI or another heavy runtime dependency to generate clean `.xlsx` workbooks on mobile or JVM backends. Writing the required OOXML parts straight into a `java.util.zip.ZipOutputStream` takes a small amount of code and avoids bundling megabytes of XML bean classes into an app.

Four design choices keep the writer small and barcode-safe:

- **No `sharedStrings.xml` table.** Every string cell is written inline using `t="inlineStr"` (`<is><t xml:space="preserve">…</t></is>`). That eliminates a two-pass string-deduplication index and makes streaming rows straightforward.
- **Never emit `<f>` formula tags.** Because cell values are always written inside `<is><t>…</t></is>` and `<f>` is never generated, a product name or SKU starting with `=`, `+`, `-`, or `@` is stored strictly as literal text — no formula evaluation occurs on open, and no extra escaping characters alter the data.
- **Double-apply Excel's built-in text format (`numFmtId="49"`, `@`).** In `xl/styles.xml`, style index `1` sets `numFmtId="49"` with `applyNumberFormat="1"`. Applying that style both on each identifier cell (`s="1"`) *and* at the `<col>` definition level for identifier columns (Barcode, Name, Location) keeps columns text-formatted even on blank cells, while numeric columns (Expected, Counted, Variance) stay true integer cells (`<v>`) with `numFmtId="1"`.
- **Suppress the green "Number Stored as Text" warning triangle.** Adding `<ignoredErrors><ignoredError sqref="A1:C10000" numberStoredAsText="1"/></ignoredErrors>` across the identifier columns (Barcode, Name, Location) inside the worksheet prevents Excel from flagging every valid numeric barcode with a distracting warning indicator.

### Minimal Zero-Dependency `.xlsx` Writer in Kotlin

Here is a standalone, single-sheet Kotlin snippet showing the core OOXML package structure (`t="inlineStr"` + `numFmtId="49"`). In production, you will also want to strip XML 1.0 illegal control characters and lone surrogates, cap cells at Excel's 32,767-character limit, sanitize sheet names (max 31 characters, no `[]:*?/\`), add frozen headers (`pane ySplit="1"`), `autoFilter`, `<ignoredErrors>`, and stream rows over a `Sequence` rather than holding every row in memory:

```kotlin
import java.io.OutputStream
import java.util.zip.ZipEntry
import java.util.zip.ZipOutputStream

private fun xmlEscape(s: String) = buildString {
    for (c in s) when (c) {
        '&' -> append("&amp;"); '<' -> append("&lt;"); '>' -> append("&gt;")
        '"' -> append("&quot;"); '\'' -> append("&apos;")
        else -> append(c)
    }
}

private const val S_TEXT = 1  // cellXfs index 1 = numFmtId 49 ("@")

/** Identifier cells are always inline strings + text format: Excel has nothing to "guess". */
private fun textCell(ref: String, value: String) =
    """<c r="$ref" s="$S_TEXT" t="inlineStr"><is><t xml:space="preserve">${xmlEscape(value)}</t></is></c>"""

private const val NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
private const val REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
private const val HDR = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"""

private val STYLES = """$HDR
<styleSheet xmlns="$NS"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>"""

fun writeMinimalXlsx(out: OutputStream, header: List<String>, rows: List<List<String>>) {
    ZipOutputStream(out).use { zip ->
        fun entry(name: String, body: String) {
            zip.putNextEntry(ZipEntry(name)); zip.write(body.toByteArray(Charsets.UTF_8)); zip.closeEntry()
        }
        entry("[Content_Types].xml", """$HDR
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>""")
        entry("_rels/.rels", """$HDR
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="$REL/officeDocument" Target="xl/workbook.xml"/></Relationships>""")
        entry("xl/_rels/workbook.xml.rels", """$HDR
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="$REL/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="$REL/styles" Target="styles.xml"/></Relationships>""")
        entry("xl/styles.xml", STYLES)
        entry("xl/workbook.xml", """$HDR
<workbook xmlns="$NS" xmlns:r="$REL"><sheets><sheet name="Detail" sheetId="1" r:id="rId1"/></sheets></workbook>""")

        fun col(i: Int): String = ('A' + i).toString()      // enough for < 26 columns
        val sb = StringBuilder("""$HDR
<worksheet xmlns="$NS"><sheetData>""")
        (listOf(header) + rows).forEachIndexed { r, cells ->
            sb.append("""<row r="${r + 1}">""")
            cells.forEachIndexed { c, v -> if (v.isNotEmpty()) sb.append(textCell("${col(c)}${r + 1}", v)) }
            sb.append("</row>")
        }
        sb.append("</sheetData></worksheet>")
        entry("xl/worksheets/sheet1.xml", sb.toString())
    }
}
```

### An Honest Caveat on Compatibility and Downstream Edits

The app's automated JVM test suite verifies the full workbook output by reading it back through Apache POI (kept strictly in test scope, never bundled in the app). That proves the OOXML structure, cell types, and number format IDs parse cleanly, but it is not a blanket guarantee across every desktop, mobile, and web version of Excel, Google Sheets, and LibreOffice. Also, locking a cell as text protects barcodes **when the file is opened** — if a user later re-types a cell under a different format, runs conversions on it, or re-saves the workbook as a plain CSV, downstream formatting can still change.

![Export screen showing Excel workbook (.xlsx) with a "Leading zeros protected" badge, a CSV (.csv) option warning that Excel may drop leading zeros on double-click, and a Pro-badged Variance audit report (PDF) card](https://raw.githubusercontent.com/kengo-oshima/shelfdiff/main/store-assets/devto/shelfdiff-02-export-xlsx-light.png)
*Figure 1: Export screen contrasting native `.xlsx` ("Leading zeros protected") with plain CSV ("Excel may drop leading zeros when you double-click a CSV"). Native `.xlsx` and CSV exports are included in the Free tier; the Variance audit PDF marked `PRO` is a paid Pro feature.*

---

## 2. Detecting Already-Damaged Input CSVs (`E+` and Stripped 11-Digit UPCs)

Protecting exports is only half the story. In real stocktakes, the expected-inventory CSV you *import* has often already passed through someone's spreadsheet once.

A defensive CSV/TSV importer needs two layers of protection before it builds an inventory session:

1. **Parsing resilience:**
   - **Encoding detection:** Check for UTF-8 and UTF-16 LE/BE BOMs first, try strict UTF-8 decoding next, and fall back to Windows-1252 when strict UTF-8 fails (with a manual encoding override if needed).
   - **Delimiter auto-detection:** Score `,`, `;`, and `\t` over the first 20 logical rows by counting consistent out-of-quote field splits, then parse with an RFC 4180 streaming parser that handles quoted line breaks and `""` escapes.
   - **5-row preview + manual column mapping:** Normalize header names to guess Barcode, Quantity, Name, and Location columns automatically, then show a 5-row preview so the user can override any mapping before importing.
   - **Explicit duplicate and quantity rules:** Let the user pick how duplicate codes are handled (`SUM`, `LAST`, or `ABORT`), optionally filter by location, and reject non-integer quantities like `1.5` instead of silently truncating them.

2. **Pre-flight barcode damage detection (warn, never silently mutate):**
   - **Scientific notation (`E+`) detection:** Match trimmed codes against `^[+-]?[0-9]+([.,][0-9]+)?[eE][+-]?[0-9]+$`. If a file contains values like `8.60198E+11`, the original trailing digits are already gone — automatic repair is impossible, so surface a clear count and warn the user to re-export the source file as text.
   - **Stripped 11-digit UPC detection:** Check whether a code is **exactly 11 digits** (pure numbers) *and* whether prepending a single `'0'` produces a 12-digit code that passes the **GS1 mod-10 check digit** calculation. When it does (for instance, `12345678905` → `012345678905`, where the mod-10 check digit is `5`), show a repair *suggestion* pointing to the source file rather than silently rewriting the imported data behind the user's back.

### Checking for `E+` Damage and 11-Digit UPC Candidates in Kotlin

```kotlin
private fun isDigits(s: String) = s.isNotEmpty() && s.all { it in '0'..'9' }

/** GS1 mod-10: valid for 8/12/13/14-digit numeric codes. */
fun hasValidCheckDigit(d: String): Boolean {
    if (!isDigits(d) || d.length !in intArrayOf(8, 12, 13, 14)) return false
    var sum = 0
    for (i in d.length - 2 downTo 0) {
        val posFromRight = d.length - 2 - i           // 0 = digit left of the check digit
        sum += (d[i] - '0') * if (posFromRight % 2 == 0) 3 else 1
    }
    return (10 - sum % 10) % 10 == d.last() - '0'
}

private val EXPONENT = Regex("^[+-]?[0-9]+([.,][0-9]+)?[eE][+-]?[0-9]+$")

/** "8.60198E+11": the original digits are gone for good, so we can only warn. */
fun looksLikeExponent(raw: String) = EXPONENT.matches(raw.trim())

/** 11 digits that become a valid UPC-A once the stripped leading zero is restored. */
fun upcRepairCandidate(raw: String): String? {
    val t = raw.trim()
    if (t.length != 11 || !isDigits(t)) return null
    val candidate = "0$t"
    return if (hasValidCheckDigit(candidate)) candidate else null
}

fun main() {
    println(looksLikeExponent("8.60198E+11"))      // true  -> warn, cannot repair
    println(upcRepairCandidate("12345678905"))     // 012345678905 (check digit 5 verified)
    println(upcRepairCandidate("12345678906"))     // null: checksum would not match
}
```

Why insist on the check-digit gate before even *suggesting* a repair? Because an arbitrary 11-digit internal warehouse ID could happen to exist in someone's catalog. Filtering by the GS1 mod-10 checksum cuts false positives by roughly 90% on arbitrary numeric IDs right away, and surfacing a warning instead of auto-mutating keeps the imported dataset auditable.

---

## 3. Reconciling GS1 GTINs Without Breaking Custom Leading-Zero SKUs

Once your stocktake starts, another classic barcode trap appears: **when should two differently formatted digit strings count as the same product?**

Consider a single store catalog containing all three of these codes:

- `012345678905` — a 12-digit UPC-A stored in your expected-stock CSV. Some barcode scanners transmit UPC-A as its 13-digit EAN-13 equivalent: `0012345678905`. Those *are* the same retail product.
- `00123` and `123` — two internal numeric SKUs. If your matching logic naively strips leading zeros or casts codes to `Long`, `00123` silently collides with `123`.
- `SD-0042` — an alphanumeric house SKU that might arrive in lowercase (`sd-0042`) or carrying a stray zero-width space copied from a web admin page.

You can support both worlds cleanly with a two-tier lookup index:

1. **String normalization (`normalize`) never strips leading zeros.** It trims whitespace, turns non-breaking spaces (`\u00A0`) into normal spaces, strips invisible formatting characters (zero-width spaces/joiners, BOM, soft hyphen), applies Unicode NFC normalization, and uppercases with `Locale.ROOT`.
2. **GTIN-14 canonicalization (`gtinKey`) is strictly opt-in by format and checksum.** Only pure-digit strings of length 8, 12, 13, or 14 that pass `hasValidCheckDigit()` receive a 14-digit left-zero-padded GTIN key. Non-GTIN codes return `null`. (For 8-digit UPC-E barcodes, expand to 12-digit UPC-A *only* when the scanner explicitly reports the symbology as UPC-E; otherwise 8-digit numeric codes stay EAN-8.)
3. **Exact match always wins; ambiguous GTINs never auto-match.** When looking up a scan, check the exact normalized map first. Only if that misses — and GTIN matching is enabled for the session — check the GTIN-14 index. If two different expected rows share the same GTIN-14 key, refuse to guess.

### Two-Tier Normalization and GTIN Matching in Kotlin

Reusing `hasValidCheckDigit` from Section 2:

```kotlin
import java.text.Normalizer
import java.util.Locale

/** Trim, strip invisible chars, NFC, upper-case. NEVER strips leading zeros. */
fun normalize(raw: String): String {
    val invisible = setOf('\u200B', '\u200C', '\u200D', '\u2060', '\uFEFF', '\u00AD')
    val cleaned = raw.map { if (it == '\u00A0') ' ' else it }.filter { it !in invisible }.joinToString("")
    return Normalizer.normalize(cleaned.trim(), Normalizer.Form.NFC).uppercase(Locale.ROOT)
}

/** 14-digit GTIN key, or null when the value is not a check-digit-valid GTIN. */
fun gtinKey(normalized: String): String? =
    normalized.takeIf { hasValidCheckDigit(it) }?.padStart(14, '0')   // validates length 8/12/13/14 too

class ExpectedIndex(expectedCodes: List<String>) {
    private val exact = expectedCodes.associateBy { normalize(it) }
    private val byGtin = expectedCodes.mapNotNull { c -> gtinKey(normalize(c))?.let { it to c } }
        .groupBy({ it.first }, { it.second })

    /** Exact (case-insensitive) match wins; GTIN equivalence only applies to valid GTINs. */
    fun match(scanned: String): String? {
        val n = normalize(scanned)
        exact[n]?.let { return it }
        val hits = gtinKey(n)?.let { byGtin[it] }.orEmpty().distinct()
        return hits.singleOrNull()          // 0 or >1 candidates -> no automatic match
    }
}

fun main() {
    val idx = ExpectedIndex(listOf("012345678905", "00123", "SD-0042"))
    println(idx.match("0012345678905"))   // 012345678905  (EAN-13 form of the UPC-A)
    println(idx.match("123"))             // null          ("00123" is a custom SKU, not a GTIN)
    println(idx.match("sd-0042"))         // SD-0042
}
```

With that boundary in place, `012345678905` and `0012345678905` both resolve to GTIN-14 `00012345678905` and match cleanly, while `00123` fails the GTIN length/checksum gate and can never accidentally merge with `123`.

![Variance review screen for the built-in 15-SKU Sample Audit before scanning, showing 15 items, 0 counted units, 0% match rate, and preserved leading-zero barcodes 000111108381, 085000001011, 012345678905, 041220010103 alongside custom SKU SD-0042](https://raw.githubusercontent.com/kengo-oshima/shelfdiff/main/store-assets/devto/shelfdiff-05-variance-review-light.png)
*Figure 2: Variance review screen for the built-in 15-SKU Sample Audit in its initial pre-scan state (0 units counted, so Match Rate is 0% and all 15 rows appear as Short). Notice leading-zero UPC-A barcodes (`000111108381`, `085000001011`, `012345678905`, `041220010103`) preserved alongside custom SKU `SD-0042`.*

---

## 4. When You Still Need CSV: UTF-8 BOM, Formula Guards, and Trade-Offs

Even when `.xlsx` is the safer default for Excel users, plain CSV still has its place — especially for scripts, ERP importers, and Unix pipelines.

When exporting a **variance report CSV** that humans might open in a spreadsheet tool, two practical details matter:

1. **Write a UTF-8 BOM (`EF BB BF`) and CRLF line endings.** Without the BOM, Excel on Windows frequently falls back to a local ANSI code page and mangles accented product names or non-ASCII shelf labels.
2. **Guard free-text columns against CSV formula injection.** Spreadsheet tools evaluate cells beginning with `=`, `+`, `-`, `@`, `\t`, or `\r` as formulas. Prefixing a leading apostrophe (`'`) on free-text columns (`Barcode`, `Name`, `Location`, `Notes`) neutralizes accidental or malicious formula execution when someone opens the report.

```kotlin
import java.io.ByteArrayOutputStream

private val FORMULA_PREFIX = charArrayOf('=', '+', '-', '@', '\t', '\r')

/** Spreadsheet apps treat a leading = + - @ as a formula: neutralise free text with a leading '. */
fun safeText(s: String?): String =
    if (s.isNullOrEmpty()) "" else if (s[0] in FORMULA_PREFIX) "'$s" else s

/** RFC 4180 quoting. */
fun csvLine(fields: List<String>, delimiter: Char = ','): String =
    fields.joinToString(delimiter.toString()) { f ->
        if (f.any { it == delimiter || it == '"' || it == '\n' || it == '\r' }) "\"" + f.replace("\"", "\"\"") + "\"" else f
    }

/** UTF-8 + BOM so Excel detects the encoding; CRLF line endings. */
fun reportCsv(header: List<String>, rows: List<List<String>>, textCols: Set<Int>): ByteArray {
    val out = ByteArrayOutputStream()
    out.write(byteArrayOf(0xEF.toByte(), 0xBB.toByte(), 0xBF.toByte()))
    val sb = StringBuilder(csvLine(header)).append("\r\n")
    for (r in rows) {
        sb.append(csvLine(r.mapIndexed { i, v -> if (i in textCols) safeText(v) else v })).append("\r\n")
    }
    out.write(sb.toString().toByteArray(Charsets.UTF_8))
    return out.toByteArray()
}
```

### The Trade-Off Worth Being Honest About

Formula neutralization in CSV is a compromise: **prepending `'` changes the actual string value.** If a warehouse genuinely uses a SKU starting with a hyphen like `-12345`, the report CSV writes `'-12345`.

Two practical lessons follow from that trade-off:

- **This is another reason native `.xlsx` is cleaner for reports.** Because the `.xlsx` writer uses `t="inlineStr"` and never emits `<f>` formula elements, `-12345` stays `-12345` without mutating the value or running a formula.
- **Never apply formula escaping blindly to machine-round-trip CSVs.** For example, when generating a manual-import Shopify inventory write-back CSV, every untouched column and row needs to stay byte-for-byte faithful to the original export — so formula escaping belongs *only* on human-facing variance report CSVs, never on write-back files meant for re-import.

---

## 5. Handling Bluetooth and USB HID Scanners Without a Camera

Phone cameras are convenient for quick cycle counts, but for hundreds of items in a stockroom, many operators pair a dedicated Bluetooth or USB barcode scanner. Most affordable handheld scanners work in **keyboard-wedge (HID) mode**: the OS sees them as an external physical keyboard typing characters rapidly, usually followed by `Enter` or `Tab`.

Building a clean HID mode on Android exposes several subtle edge cases:

- **Turn the camera completely off.** Running CameraX and an ML Kit analyzer while the user is using a handheld gun wastes battery and risks stray camera reads from nearby shelves.
- **Filter for hardware keyboard events without relying on a focused `EditText`.** Intercepting key events at the activity level while verifying the input device is a physical keyboard avoids fighting the soft keyboard (IME) or losing scans when focus shifts.
- **Handle scanners with no terminator and physical double-triggers.** Not every scanner sends `Enter` or `Tab` out of the box. Flushing the buffer after a short idle pause (default **100 ms**), rejecting noise shorter than **3 characters**, and applying a **150 ms same-code debounce** catches mechanical trigger bounce without slowing down fast scanning of consecutive identical units. (This physical debounce is separate from camera duplicate-frame cooldown.)
- **Be explicit about layout and protocol limits.** Android decodes hardware key events through the device's active keymap, so a **US keyboard layout is recommended** on the scanner (or matching the phone's layout if punctuation like `-` or `/` comes out garbled). Also, **Serial (SPP) scanners are not supported** — the scanner must be set to keyboard (HID) mode.

### Minimal HID Keyboard-Wedge Buffer in Kotlin

Call `poll(nowMs)` periodically from a timer or coroutine loop so that scanners configured without a trailing `Enter` or `Tab` still flush their final scan once `idleFlushMs` elapses, rather than waiting for the first character of the next scan:

```kotlin
class WedgeBuffer(
    private val idleFlushMs: Long = 100,   // no terminator? a pause ends the scan
    private val minLength: Int = 3,
    private val debounceMs: Long = 150,    // physical double-trigger guard, not a dedupe cooldown
) {
    private val buf = StringBuilder()
    private var lastCharAt = 0L
    private var lastCode: String? = null
    private var lastEmitAt = Long.MIN_VALUE / 2

    /** Returns finished codes (0..2) for one key event. */
    fun onChar(ch: Char, nowMs: Long): List<String> {
        val out = mutableListOf<String>()
        if (buf.isNotEmpty() && nowMs - lastCharAt > idleFlushMs) flush(out, nowMs)  // stale partial scan
        buf.append(ch); lastCharAt = nowMs
        return out
    }

    fun onEnter(nowMs: Long): List<String> = mutableListOf<String>().also { flush(it, nowMs) }

    /** Call periodically from a timer/loop to flush the final scan when no terminator is sent. */
    fun poll(nowMs: Long): List<String> {
        val out = mutableListOf<String>()
        if (buf.isNotEmpty() && nowMs - lastCharAt >= idleFlushMs) flush(out, nowMs)
        return out
    }

    private fun flush(out: MutableList<String>, now: Long) {
        val code = buf.toString(); buf.setLength(0)
        if (code.length < minLength) return
        if (code == lastCode && now - lastEmitAt < debounceMs) return
        lastCode = code; lastEmitAt = now
        out += code
    }
}
```

### Camera-Side Ergonomics When You Do Use the Phone Camera

When counting with the camera instead of a handheld scanner, a few small safeguards make a noticeable difference on dim back-room shelves:

- **One-tap torch toggle (not permanently on):** The LED torch is toggled manually, remembers its previous state between sessions by default, and automatically turns off after **5 minutes without a scan** (configurable) so it does not drain the battery if you set the phone down.
- **2-consecutive-frame confirmation on low-confidence 1D symbologies:** Common formats like EAN-13/8, UPC-A/E, Code 128, QR, and Data Matrix accept a single read, while lower-confidence 1D symbologies (Code 39, plus optional Code 93, ITF, and Codabar) require two consecutive identical frames before committing (and ITF codes shorter than 6 digits are discarded).
- **High-speed counting controls:** **`+1 Lock`** lets you scan one item to lock onto it and then tap `+1` (or hardware volume keys) to count stacked units; **`Batch Qty`** opens a quick quantity prompt; and **`Undo`** reverses the last increment via a compensating event (with Redo support).

![HID Mode scanning screen in dark theme showing the camera disabled, "Ready for Bluetooth / USB scanner — Scanners must be in keyboard (HID) mode", a 0 / 50 SKUs progress indicator, and +1, +1 Lock, Batch Qty, HID Mode, Manual Entry, and Review controls](https://raw.githubusercontent.com/kengo-oshima/shelfdiff/main/store-assets/devto/shelfdiff-04-hid-mode-dark.png)
*Figure 3: Dedicated HID Mode with the camera turned off, ready for Bluetooth or USB keyboard-wedge scanners alongside `+1`, `+1 Lock`, `Batch Qty`, and `Manual Entry` controls.*

---

## 6. The Tool I Built (Transparent Disclosure, Free vs. Pro & Privacy)

Full disclosure: I'm an independent developer (BigIsland), and all of the patterns above are implemented in an Android app I built called **ShelfDiff: Inventory Count** (Android only — there is no iOS version).

Here is the exact breakdown of what is free vs. paid:

- **Free:**
  - Import your **entire expected-stock CSV** with no row limit on the expected list
  - Count up to **50 unique SKUs per stocktake** and keep up to **2 active stocktakes**
  - Camera scanning and Bluetooth / USB HID keyboard-wedge scanning
  - Full variance review (Matched, Short, Over, Unknown)
  - Native **`.xlsx` export** (with text-locked identifier cells) and **UTF-8 BOM CSV export**
  - Built-in **15-SKU Sample Audit** (pre-loaded with valid UPC-A barcodes and leading-zero custom SKUs so you can test scanning, variance review, and `.xlsx` export on the Free tier right away)
- **Pro:**
  - Pro is a paid upgrade on Google Play (available as a one-time unlock; a yearly option may also be offered — see Google Play for current pricing).
  - Unlimited unique SKUs and unlimited active stocktakes
  - **Variance audit PDF** (US Letter / A4 with KPIs, discrepancies, unknown barcodes, and a sign-off block — intended as an operational field record, not an accounting or legal compliance certificate)
  - **Blind Count mode** (hides expected quantities, variance figures, and status colors while counting so staff count what is actually on the shelf)
  - **Manual-import Shopify inventory CSV write-back** (keeps your original headers, columns, and row order intact, updates only the `On hand (new)` column for rows matching the session's location, and leaves unscanned rows untouched by default unless you explicitly enable setting them to `0`. You import the file into Shopify yourself — ShelfDiff never connects to your store.)

### Privacy, in Plain Terms

ShelfDiff has no user accounts, no ads, and no analytics or crash-reporting SDK of my own. Stocktakes are stored locally on your phone, barcode recognition runs on-device, and counting, variance review, and exporting work offline without an internet connection.

It is not completely network-free or isolated from platform services, though: Google Play Billing handles Pro purchases and restores, the Google ML Kit barcode library bundles Google's own diagnostics transport, and Android's standard Auto Backup is enabled for app database backups — so I do not describe the app as "zero telemetry" or claim your data never leaves your phone. The app's privacy policy details what is involved.

**Google Play (Android only):** https://play.google.com/store/apps/details?id=com.oshima.shelfdiff

*ShelfDiff is an independent tool and is not affiliated with, endorsed by, or sponsored by Shopify or Microsoft. Shopify and Excel are trademarks of their respective owners.*

---

## Questions for Developers and Ops Folks Handling Barcodes in Spreadsheets

If you deal with inventory CSVs, barcode pipelines, or warehouse handhelds in your own projects, I would appreciate hearing your perspective in the comments:

1. **Worst spreadsheet/CSV import edge cases:** Beyond dropped leading zeros, `E+` scientific notation, and mixed encodings, what barcode or SKU parsing quirk has caused the most headaches in your ETL or stocktake workflow?
2. **HID scanner quirks in practice:** When supporting Bluetooth or USB keyboard-wedge scanners on mobile or desktop, which suffix characters, regional keyboard layouts, or double-scan behaviors trip up your input handling most often?
