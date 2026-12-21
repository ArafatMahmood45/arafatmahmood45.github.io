# Tallygrove Automation
[Open the public demo](https://arafatmahmood45.github.io/automation/)

GitHub Pages serves this folder from main. Open index.html locally to test without a server. Keep client records and business documents out of this public repository.

The sample has three stores. Change Market units from 30 to 40 to raise revenue from 3,420 to 3,920 and gross profit from 1,440 to 1,640. Set closing stock to 7 to remove the Market alert.

ExcelJS reads the first worksheet locally. Download the template for exact headers. Each row represents one date, store and SKU. Revenue equals units times price. Gross profit subtracts units times cost. Stock at or below the minimum triggers review. Matching duplicate totals count once. Conflicting duplicates block the report. Only the latest date is reported. The operator must check branch completeness and currency. Use fictional data only. No scheduled delivery, account storage, exchange conversion or tax calculation.

ExcelJS 4.4.0 is bundled under the included MIT license.
