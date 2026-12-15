LTIA ICT Dashboard + Analysis

Deploy index.html, excel-data-loader.js and dashboard-config.js together. Keep the existing dashboard-data branch and Excel source.

Documents and Analysis share the same in-memory records from LTIAExcelLoader and the same active filters. The loader reads the Package column: 5.10 = Vietur; 5.11 = ETC. If a Package cell is blank, it infers the owner from the document reference when possible. Resubmission is split into Vietur - Resubmission and ETC - Resubmission.

No external analytics dataset or paid API is used. The existing 15-second Excel refresh remains in place.
