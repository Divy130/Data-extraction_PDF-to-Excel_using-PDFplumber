Drop any Global Fund Annual Financial Report PDF here.

Then from the project root run:

    python -m pdf_to_excel

Every *.pdf in this folder is read with the `global_fund_2022_afr` extractor
and written as <same-name>.xlsx into ..\out\

The extractor assumes the same structure as the 2022 Annual Financial Report
(financial statements on pages 37-40). For PDFs with a different layout the
numbers will not line up — open the produced .xlsx and spot-check.
