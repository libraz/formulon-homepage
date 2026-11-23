---
description: 'Choose a Formulon Excel locale profile for a Mac or Windows host and see how it changes function names, separators, currency and text handling.'
---

# Locale Profiles

Excel behavior is not fully locale-neutral. Function names, separators, date parsing, width handling, currency, and text behavior can vary by platform and locale. Formulon therefore exposes named profiles instead of a single global compatibility mode.

::: info Glossary: compatibility profile
A named binding between an Excel 365 host and a locale, plus the oracle data that supports the compatibility claim. The profile drives locale-sensitive evaluation; applications and tests pin to a profile explicitly rather than relying on host-OS defaults.
:::

## Profiles today

Formulon ships 28 profile IDs: `{mac,win}-365-{ja_JP,en_US,de_DE,fr_FR,zh_CN,ko_KR,th_TH,es_ES,es_MX,pt_BR,ru_RU,zh_TW,it_IT,nl_NL}`. A new workbook uses `win-365-en_US` unless the application selects another profile. `Workbook.createForProfile(profileId)` (Python: `Workbook.create_for_profile`) also gives the new workbook the fonts, style names, and sheet names Excel uses in that locale; see [Workbook lifecycle](/workbook/lifecycle).

| Host | Profiles | Measurement status |
| --- | --- | --- |
| Mac Excel 365 | `mac-365-` followed by all 14 locale codes | All 14 are measured. `mac-365-ja_JP` is the primary formula and conditional-formatting oracle; the other 13 locales have their own formula goldens. |
| Windows Microsoft 365 | `win-365-` followed by all 14 locale codes | `win-365-ja_JP` is measured and is the workbook (PivotTable and print) oracle. The other 13 Windows profiles are estimates until a Windows capture replaces them. |

`formulon.getLocaleFacts(profileId)` (Python: `formulon.get_locale_facts(profile_id)`) exposes two measurement flags. `measured` describes the scalar locale facts; `collationMeasured` describes text ordering separately. The latter is true for all Mac profiles and false for every Windows profile, including `win-365-ja_JP`. Neither flag says whether a particular formula is implemented. Python uses `collation_measured`; the C record uses the same snake-case field.

## Locale facts

The following values are the current `getLocaleFacts()` data. The `array` column is `(column separator, row separator)`. Currency `prefix` / `suffix` describes the symbol position; `space` means one space is emitted between the symbol and the number. These scalar facts are shared by the Mac and Windows profile for a locale; the `measured` flag differs as described above.

| Locale | Decimal | Group | List | Array | Boolean names | Date order | Currency |
| --- | ---: | ---: | ---: | --- | --- | --- | --- |
| `ja_JP` | `.` | `,` | `,` | `, ;` | `TRUE` / `FALSE` | `ymd` | `¥`, prefix, 0 decimals |
| `en_US` | `.` | `,` | `,` | `, ;` | `TRUE` / `FALSE` | `mdy` | `$`, prefix, 2 decimals |
| `de_DE` | `,` | `.` | `;` | `. ;` | `WAHR` / `FALSCH` | `dmy` | `€`, suffix, space, 2 decimals |
| `fr_FR` | `,` | space | `;` | `. ;` | `VRAI` / `FAUX` | `dmy` | `€`, suffix, space, 2 decimals |
| `zh_CN` | `.` | `,` | `,` | `, ;` | `TRUE` / `FALSE` | `ymd` | `¥`, prefix, 2 decimals |
| `ko_KR` | `.` | `,` | `,` | `, ;` | `TRUE` / `FALSE` | `ymd` | `₩`, prefix, 0 decimals |
| `th_TH` | `.` | `,` | `,` | `, ;` | `TRUE` / `FALSE` | `dmy` | `฿`, prefix, 2 decimals |
| `es_ES` | `,` | `.` | `;` | `\ ;` | `VERDADERO` / `FALSO` | `dmy` | `€`, suffix, space, 2 decimals |
| `es_MX` | `.` | `,` | `,` | `, ;` | `VERDADERO` / `FALSO` | `dmy` | `$`, prefix, 2 decimals |
| `pt_BR` | `,` | `.` | `;` | `\ ;` | `VERDADEIRO` / `FALSO` | `dmy` | `R$`, prefix, space, 2 decimals |
| `ru_RU` | `,` | space | `;` | `; :` | `ИСТИНА` / `ЛОЖЬ` | `dmy` | `₽`, suffix, space, 2 decimals |
| `zh_TW` | `.` | `,` | `,` | `, ;` | `TRUE` / `FALSE` | `ymd` | `$`, prefix, 2 decimals |
| `it_IT` | `,` | `.` | `;` | `\ .` | `VERO` / `FALSO` | `dmy` | `€`, suffix, space, 2 decimals |
| `nl_NL` | `,` | `.` | `;` | `\ ;` | `WAAR` / `ONWAAR` | `dmy` | `€`, prefix, space, 2 decimals |

`getLocaleFacts()` also exposes localized error names in `errorNames`. The profile controls R1C1 letters, date and time names, and `TEXT()` format rules internally, but those fields are not part of the public `LocaleFacts` result. Do not infer any of them from the currency or separator table.

## Code pages and width rules

The locale profile also selects the code-page behavior of byte-counting and character-code functions. `DbcsCodepage` is the double-byte page used by `LENB`, `LEFTB`, `RIGHTB`, `MIDB`, `CHAR`, and `CODE`; the `CHAR` / `CODE` single-byte page is listed separately.

| Locale | DBCS page | `CHAR` / `CODE` byte page | Width folding |
| --- | --- | --- | --- |
| `ja_JP` | JIS X 0208 | CP932 | Mac rules on `mac-*`; Windows rules on `win-*` |
| `zh_CN` | GB2312 | DBCS high bytes are blank | none |
| `ko_KR` | KS X 1001 | DBCS high bytes are blank | Mac rules on `mac-*`; Windows rules on `win-*` |
| `zh_TW` | Big5 | DBCS high bytes are blank | none |
| Other locales | none | MacRoman on `mac-*`; Windows-1252 on `win-*`, except `th_TH` and `ru_RU` | Mac rules on `mac-*`; Windows rules on `win-*` |

For `th_TH`, the byte page is MacThai; for `ru_RU`, it is MacCyrillic. These are profile facts even on the corresponding `win-*` IDs. Chinese profiles keep width and kana distinctions in the paths where the source collator says they are distinct; the exact function strength is covered in [Text collation](./text-collation).

## Pivot labels

Pivot captions are also profile data. `␠` below marks the trailing space present in the stored prefix. `grand total` is the ordinary total caption and `hierarchy total` is the hierarchy caption.

| Locale | Grand total | Hierarchy total | Row prefix | Column prefix | Value prefix |
| --- | --- | --- | --- | --- | --- |
| `ja_JP` | `合計` | `総計` | `行フィールド␠` | `列フィールド␠` | `値␠` |
| `en_US` | `Total` | `Grand Total` | `Row Field␠` | `Column Field␠` | `Value␠` |
| `de_DE` | `Gesamt` | `Gesamtergebnis` | `Zeilenfeld␠` | `Spaltenfeld␠` | `Wert␠` |
| `fr_FR` | `Total` | `Total général` | `Champ de ligne␠` | `Champ de colonne␠` | `Valeur␠` |
| `zh_CN` | `总计` | `总计` | `行字段␠` | `列字段␠` | `值␠` |
| `ko_KR` | `합계` | `총합계` | `행 필드␠` | `열 필드␠` | `값␠` |
| `th_TH` | `ผลรวม` | `ผลรวมทั้งหมด` | `เขตข้อมูลแถว␠` | `เขตข้อมูลคอลัมน์␠` | `ค่า␠` |
| `es_ES`, `es_MX` | `Total` | `Total general` | `Campo de fila␠` | `Campo de columna␠` | `Valor␠` |
| `pt_BR` | `Total` | `Total Geral` | `Campo de linha␠` | `Campo de coluna␠` | `Valor␠` |
| `ru_RU` | `Итого` | `Общий итог` | `Поле строки␠` | `Поле столбца␠` | `Значение␠` |
| `zh_TW` | `總計` | `總計` | `列欄位␠` | `欄欄位␠` | `值␠` |
| `it_IT` | `Totale` | `Totale complessivo` | `Campo riga␠` | `Campo colonna␠` | `Valore␠` |
| `nl_NL` | `Totaal` | `Eindtotaal` | `Rijveld␠` | `Kolomveld␠` | `Waarde␠` |

## How a profile affects evaluation

The profile-controlled areas include:

- number, boolean, and error text and parsing: decimal and thousands separators, localized `TRUE` / `FALSE` names, and date order;
- `TEXT()` format letters, keywords, color names, and month and day names;
- text comparison, sorting, lookup, grouping, and coercion, including width and kana handling;
- R1C1 reference letters and `CELL()` codes;
- `FORMULATEXT()` function names and separators, including localized aliases where Excel has them;
- DBCS code pages and the single-byte `CHAR()` / `CODE()` pages;
- `GROUPBY()` / `PIVOTBY()` labels;
- environment-sensitive `INFO()` values;
- sheet-name rules: `History` in any case is refused on add and rename under `win-*` profiles and accepted under `mac-*`; and
- PivotTable labels and layout defaults.

Formulas are stored with English function names and invariant separators. The profile changes how formula text is interpreted and how results are rendered; it does not change the stored formula syntax.

`formulon.getFunctionMetadata(name)` (Python: `formulon.get_function_metadata(name)`) is locale-invariant and returns structural metadata. Use the profile-aware localization methods when the user-facing function name or formula text must change. The [workbook language guide](/workbook/language) covers that boundary and the [cell language-switching guide](/cell/language-switching) covers editor behavior.

::: warning Do not silently switch profiles
A workbook recalculated under a different profile can produce different results even when the formulas look the same. Persist the profile targeted by the application and assert it at startup.
:::

## Selecting and persisting a profile

`getProfileId()` / `setProfileId(profileId)` (Python: `get_profile_id()` / `set_profile_id(profile_id)`) read and select the profile; the argument has the type `ProfileId`, and an unknown id throws `FormulonError` with `StatusCode.InvalidArgument`.

```js run
import createFormulon from '@libraz/formulon';

const formulon = await createFormulon();
const wb = formulon.Workbook.createDefault();
try {
  const ws = wb.sheet(0);
  console.log(wb.getProfileId()); // win-365-en_US
  wb.setProfileId('mac-365-de_DE');
  console.log(wb.getProfileId()); // mac-365-de_DE
  // The formula text stays en-US; the results follow the profile.
  ws.setFormula('A1', '=SUM(1.5,2)');
  console.log(ws.getFormula('A1')); // =SUM(1.5,2)
  console.log(ws.getValue('A1')); // 3.5
  console.log(ws.getDisplayText('A1').text); // 3,5
} finally {
  wb.dispose();
}
```

```python run
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    print(wb.get_profile_id())  # win-365-en_US
    wb.set_profile_id("mac-365-de_DE")
    print(wb.get_profile_id())  # mac-365-de_DE
    # The formula text stays en-US; the results follow the profile.
    ws["A1"] = "=SUM(1.5,2)"
    print(ws.get_formula("A1"))  # =SUM(1.5,2)
    print(ws["A1"])  # 3.5
    print(ws.get_display_text("A1").text)  # 3,5
```

- The profile belongs to the workbook instance, not to a process-wide flag, so different workbooks in one process can target different profiles.
- Selecting a profile does not rewrite formula text: formulas are entered and read back in en-US, and the profile changes how they evaluate and how values display.
- The saved file does not carry the profile. Persist the selected ID in application state and pass it to `Workbook.load` (`{ profileId }`, Python `profile_id=`) when the file is opened again; the CLI's `--profile` is applied the same way when it loads the file.
- Loading under a profile keeps the workbook's cached values and stale marks, while `setProfileId` on a loaded workbook marks formulas dirty, so the next read recomputes under the new profile.

## Read next

- [Compatibility model](/compatibility/model) — why profiles exist.
- [Text collation](/compatibility/text-collation) — how comparisons, sorting, and lookup strength differ.
- [Workbook language](/workbook/language) — formula text and function-name localization.
- [Cell language switching](/cell/language-switching) — changing the editor language at runtime.
- [Oracle testing](/compatibility/oracle-testing) — how a profile is backed by data.

Source facts are defined by `src/excel_profile.h`, `src/excel_locale.h`, `src/excel_locale.cpp`, and the locale and collation oracle fixtures in the Formulon source tree.
