# Product

<!-- impeccable:product-schema 1 -->

## Platform

web

## Users

Administrative and human-resources reviewers who need to inspect employee form records, identify duplicates or recovered entries, and search across the available data.

## Product Purpose

Provide a fast, readable browser workspace for the employee form workbook, with record inspection, filtering, duplicate/recovery indicators, XLSX import, and CSV/JSON export.

## Operating Context

The primary data is a large Arabic workbook with 2,473 employee records and a second sheet containing 95 duplicate and recovery notes. The interface must work RTL and remain usable on desktop and mobile.

## Capabilities and Constraints

- Load the attached workbook by default.
- Allow importing another `.xlsx` workbook in the browser.
- Keep personal and employee data local in the browser; do not send it to a server.
- Support direct opening of static files and basic local-server hosting.
- Preserve all imported columns and expose key fields in the table and detail view.

## Evidence on Hand

- Attached workbook: `assets/employee-form.xlsx`
- Generated local data snapshot: `assets/data.js`
- Workbook sheets: `البيانات الموحدة`, `الملاحظات والتكرارات`

## Product Principles

- Data scanability outranks decorative presentation.
- Arabic and RTL are native, not adapted.
- Every record remains inspectable in full.
- Local processing keeps employee data private.
