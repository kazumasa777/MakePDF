@echo off
cd /d "%~dp0"

py -3 doc_preview_merger.py ^
  --root "sample\documents" ^
  --list "sample_document_list_sample.csv" ^
  --out "sample\merged_output.pdf" ^
  --dpi 200 ^
  --visio-mode auto ^
  --keep-work

pause
