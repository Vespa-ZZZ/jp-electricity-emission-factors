# Japan Electricity Supplier CO₂ Emission Factors

Retrieve basic and adjusted CO₂ emission factors published for Japanese retail electricity suppliers and general transmission and distribution operators. The Actor discovers annual Excel workbooks from the official index, selects the latest listed revision for each requested year, and writes one dataset row per published supplier, menu or supplier-wide entry, and factor type.

## Input

Run locally with `npm ci` and `apify run`. The default input `{}` selects the most recent submission year with an official XLSX file and returns both factor types.

```json
{
  "submissionYears": [2026, 2025],
  "supplierCodes": ["A0002"],
  "factorTypes": ["basic", "adjusted"]
}
```

| Field | Behavior |
| --- | --- |
| `submissionYears` | Gregorian submission years as integers. An empty list selects the latest available XLSX year. A requested year without an XLSX link fails with the available years. PDF-only years are outside the supported range. |
| `supplierNames` | Optional partial Japanese supplier names, such as `イーレックス`. The Actor applies Unicode NFKC normalization and ignores leading or trailing corporate designations such as `株式会社`, `(株)`, `㈱`, and `有限会社`. Provide at least part of the supplier name. |
| `supplierCodes` | Optional retailer registration codes, such as `A0002`. |
| `factorTypes` | `basic` (基礎排出係数) and `adjusted` (調整後排出係数). An empty list selects both. |

Values within a filter are alternatives. When both supplier filters are provided, a row must match both. Matches ignore case, full-width variants, and leading or trailing whitespace. Dataset labels retain their published Japanese spelling.

If the filters return zero rows, the Actor logs a warning. For a name search, the warning can list up to five supplier names from the selected workbooks that contain a search term or appear within one after normalization.

## Output

```json
{
  "submissionYear": 2026,
  "performanceFiscalYear": 2024,
  "supplierCode": "A0002",
  "supplierName": "イーレックス(株)",
  "menuName": null,
  "factorType": "basic",
  "factor": 0.000422,
  "unit": "t-CO2/kWh",
  "revision": "rev4",
  "sourceUrl": "https://policies.env.go.jp/earth/ghg-santeikohyo/files/calc/r08_denki_coefficient_rev4.xlsx",
  "source": "出典：環境省・経済産業省「電気事業者別排出係数」。加工：jp-electricity-emission-factors"
}
```

- `performanceFiscalYear` is the Gregorian start year of the underlying Japanese fiscal year. For the 2026 submission, named menus use FY2025 and supplier-wide values and reference values use FY2024, as described in the workbook notes.
- `menuName` is `null` for unlabeled supplier-wide factors. The Actor retains the Japanese menu labels, including residual and reference entries. In the older layout, basic factors appear once per supplier and adjusted factors retain their published menu scope.
- `supplierCode` is `null` for general transmission and distribution operators, whose table gives row numbers only. Use `supplierNames` to select these rows. The workbook provides those factors for last-resort or isolated-island supply.
- Unavailable factor values are `null`. Published zeroes are `0`. A value followed by `※` keeps its published number, with the workbook explaining the use of a substitute factor. The standalone substitute factor, national average, and certificate correction multipliers are outside the supplier tables.
- `revision` comes from the workbook filename and is `null` for an unversioned file. Keep the source workbook and revision with any audit record.

## Use cases

- GHG accounting and sustainability SaaS can look up the applicable electricity supplier and tariff menu for Japanese Scope 2 market-based calculations.
- Auditors can trace a reported factor to the submission year, performance fiscal year, and workbook revision.
- AI agents can match a supplier and menu to the source workbook and return the published factor with attribution.

## Source and terms

Source credit (出典) is the *Electricity Supplier Emission Factors* (電気事業者別排出係数) published by Japan’s Ministry of the Environment and Ministry of Economy, Trade and Industry. The ministry website applies the Public Data License 1.0 (PDL1.0). Retain the dataset `source` and `sourceUrl` when reusing results. [Official index](https://policies.env.go.jp/earth/ghg-santeikohyo/calc.html) · [Ministry terms](https://www.env.go.jp/mail.html) · [PDL1.0](https://www.digital.go.jp/resources/open_data/public_data_license_v1.0)

The `jp-electricity-emission-factors` Actor extracts and reshapes the workbooks into dataset rows and provides an independent service unaffiliated with either ministry. For the 2023 rev4 distribution table, the Actor reads basic values from the unlabeled column beside the supplier name. For 2024 rev10, it reads the adjusted values one column to the right of their heading. Those mappings are limited to the specified workbook revisions.

Requests are sequential and spaced at least 2.2 seconds apart. Conditional requests reuse parsed data when the ministry sends cache validators. The Actor reports unrecognized source layouts as errors.

## 日本語概要

環境省・経済産業省の「電気事業者別排出係数」から、基礎・調整後排出係数を事業者・メニュー単位で取得します。既定では最新の提出年を選び、提出年と実績年度、改訂版、出典を各行に記録します。出典は両省の公表資料、抽出・整形は `jp-electricity-emission-factors` です。 [算定方法・排出係数一覧](https://policies.env.go.jp/earth/ghg-santeikohyo/calc.html)
