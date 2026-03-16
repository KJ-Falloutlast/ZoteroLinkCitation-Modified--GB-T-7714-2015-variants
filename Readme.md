# ZoteroLinkCitation-Modified- GB/T 7714-2015-variants

A VBA macro for Microsoft Word that automatically creates hyperlinks from Zotero-generated in-text citations to their corresponding bibliography entries.

This customized version extends the original `ZoteroLinkCitation` workflow with **improved support for GB/T 7714-2015 citation style variants**, especially **numeric bilingual and derived Chinese CSL styles** that were previously not supported or were unstable when linking.

---

## Overview

The original macro works well for many common Zotero citation styles, but it has two limitations when used with customized **GB/T 7714-2015 numeric variants**:

1. Some derived CSL style IDs are rejected because the macro only recognizes a hard-coded list of base style IDs.
2. Bibliography matching relies mainly on **title text lookup**, which is fragile for bilingual or customized GB/T bibliography layouts.

This modified version solves those problems and makes the macro much more reliable for **GB/T 7714-2015 numeric family styles**.

---

## What We Changed

### 1. Added support for derived GB/T 7714-2015 style IDs
We introduced a **style normalization layer** so that derived or customized GB/T 7714-2015 styles are mapped to the corresponding built-in handler.

For example:

- `china-national-standard-gb-t-7714-2015-numeric-aulower-bilan`
- `GB-T-7714-2015-numeric-aulower-bilan-CE`

are normalized to:

- `china-national-standard-gb-t-7714-2015-numeric`

This means the macro can now process many **GB/T 7714-2015 numeric variants** without requiring separate hard-coded entries for each one.

---

### 2. Improved bibliography matching for GB/T 7714-2015 numeric styles
The original macro links citations by searching the bibliography using the **item title** extracted from Zotero CSL JSON.

That approach is fragile for customized GB/T bibliography layouts, especially when:

- the bibliography is bilingual,
- the title casing is modified,
- extra translated titles are added,
- author formatting differs from the base style,
- URL/DOI/output rules are changed.

To fix this, the modified macro now uses a **number-first lookup strategy** for GB/T 7714-2015 numeric styles:

- it first extracts the citation number from the in-text citation,
- then searches the bibliography by the label such as `[1]`, `[2]`, `[15]`,
- if number-based lookup fails, it falls back to title-based lookup.

This makes linking much more stable for numeric GB/T styles.

---

### 3. Extended the `Citation` data structure
We added a new field to store the bibliography number:

```vb
Type Citation
    BibPattern As String
    BibNumber As String
    Start As Long
    End As Long
End Type
```

This allows the macro to link numeric citations using the actual bibliography number instead of relying only on titles.

------

### 4. Fixed the VBA user-defined type parameter issue

During development, a VBA error occurred:

> User-defined type may not be passed ByVal

This was caused by passing the custom `Citation` type using `ByVal`.
The final version fixes this by changing those parameters to `ByRef` (or passing them without `ByVal`).

------

### 5. Added safer bookmark creation logic

The modified version generates more stable bookmark names for bibliography targets:

- numeric GB/T styles use predictable bookmark names such as `ZLC_BIB_12`
- title-based styles still use sanitized title-based bookmark names
- existing bookmarks with the same name are removed before re-adding them

This prevents duplicate bookmark name conflicts when the macro is run multiple times.

------

## Features

- Automatically detects all Zotero citation fields (`ZOTERO_ITEM`) and the bibliography field (`ZOTERO_BIBL`) in a Word document
- Creates hyperlinks from each in-text citation to the matching bibliography entry
- Supports merged citations such as:
  - `[1,2,3]`
  - `[4–6]`
  - `(Author, 2024; Author, 2025)`
- Handles JSON-based Zotero citation metadata
- Works with both Windows and macOS-compatible code paths already present in the original macro
- Supports repeated execution after document updates
- Preserves Word formatting unless a custom hyperlink text style is explicitly provided

------

## Supported Citation Styles

## Original Supported Styles

### Author-Year styles

- American Political Science Association
- American Psychological Association (APA) 7th edition
- American Sociological Association 6th/7th edition
- Chicago Manual of Style 17th edition (author-date)
- China National Standard GB/T 7714-2015 (author-date)
- Cite Them Right 12th edition - Harvard
- Elsevier - Harvard
- Molecular Plant

> In some author-year styles, only the year portion is linked by default, depending on the handler logic in the macro.

### Numeric styles

- American Chemical Society
- American Medical Association 11th edition
- China National Standard GB/T 7714-2015 (numeric)
- IEEE
- Nature
- Vancouver
- ACM SIG Proceedings
- ACM SIG Proceedings (long author list)

### Author-only styles

- Modern Language Association 9th edition

------

## Extended Support for GB/T 7714-2015 Variants

This customized version specifically improves support for **GB/T 7714-2015 variants**, especially those based on the **numeric** family.

### Fully targeted support

The final version is designed to support:

- `china-national-standard-gb-t-7714-2015-numeric`
- `china-national-standard-gb-t-7714-2015-numeric-aulower-bilan`
- `GB-T-7714-2015-numeric-aulower-bilan-CE`

### More broadly supported derived variants

In general, **derived GB/T 7714-2015 numeric styles** are supported as long as their style ID contains:

- `gb-t-7714-2015`
- or `china-national-standard-gb-t-7714-2015`

and also indicates either:

- `numeric`
- or `author-date`

The strongest improvement is for the **numeric family**, where bibliography matching is now based primarily on citation numbers.

### Why this matters

This is especially important for users who work with **customized Chinese CSL files** such as:

- bilingual bibliography output,
- adjusted author capitalization,
- translated titles,
- no DOI / no URL variants,
- modified field display rules.

These variants often fail under pure title-based matching, but they work much better with the new number-first linking strategy.

------

## Final Result

After the modifications, the macro now:

1. **recognizes derived GB/T 7714-2015 style IDs**, instead of rejecting them as unsupported;
2. **supports GB/T 7714-2015 numeric variants more reliably**;
3. **links bibliography entries by citation number first** for GB/T numeric styles;
4. **falls back to title-based matching** if needed;
5. **avoids VBA `ByVal` errors** with the custom `Citation` type;
6. remains compatible with the original supported styles.

In practice, this means that the macro can now be used successfully with:

- **GB/T 7714-2015 (numeric, bilingual)**
- **GB/T 7714-2015 (numeric, bilingual, author names not all uppercase)**
- **GB/T 7714-2015 numeric derived variants such as `...-aulower-bilan` and `...-CE`**

without requiring the user to downgrade back to the base style only.

------

## Recommended Usage

1. Open Microsoft Word
2. Press `Alt + F11` to open the VBA editor
3. Replace the original `ZoteroLinkCitation.bas` module with the modified version
4. Save the VBA project
5. Return to Word
6. Run:
   - `ZoteroLinkCitationAll`, or
   - `ZoteroLinkCitationAllNoPrompt`

------

## Requirements

- The document must contain Zotero-generated citation fields
- Citations must be stored as **Fields**, not bookmarks
- The document must already contain a Zotero bibliography field
- The macro should be run after citations and bibliography are updated

------

## Notes

- For GB/T 7714-2015 numeric styles, the modified macro is **more reliable because it links by bibliography number**, not only by title text.
- If a bibliography entry cannot be found by number, the macro still attempts title-based matching as a fallback.
- Running the macro multiple times is supported, and duplicate bookmark names are handled more safely in the final version.
- It is still recommended to save the document before running the macro, especially on large manuscripts.

------

## Summary

This customized `ZoteroLinkCitation` version is an enhanced solution for users who rely on **Chinese GB/T 7714-2015 CSL variants**, particularly **numeric bilingual styles** and their derived forms.

The key improvement is simple but important:

> **GB/T 7714-2015 numeric citations are now linked by bibliography number first, rather than by title only.**

That change makes the macro significantly more robust for real-world customized Zotero CSL workflows in Chinese academic writing.



This is the final modified version in word and reference

![Reference1](./Reference1.png)

![Reference2](./Reference2.png)
