# CGD company credit-card statement import

## Goal
Extend the existing CGD Cartao Credito PDF importer to accept the supplied company-statement layout, retaining support for formats that already work.

## Mapping
- Read actual transaction lines from both `Movimentos Conta Cartão` and `Movimentos - CARTAO VISA GOLD EMPRESA`, including continuation pages.
- Use `Data Trans.` as Data, the explicit `Data Valor` when supplied, and Data Trans. as Data Valor when it is absent, as requested.
- Preserve the movement description and the debit and credit columns. Include charges, fees, taxes and credits. Do not treat summaries, totals, headers, footers, or original-currency/exchange-rate annotations as independent transactions.
- Continue to show the existing import preview and retain the established row-key and duplicate handling. Do not automatically import the supplied statement or send emails.

## Approach
Extend the existing PDF extraction pipeline and its normalization, rather than introduce a separate import feature. Verify the parsed output and keep previous formats working. Use anonymized examples for automated tests; do not commit the supplied bank statement or personal details.
