# Xbench FP Remover

[![License: MITNC-1.0](https://img.shields.io/badge/License-MITNC--1.0-red.svg)](LICENSE)
[![Python](https://img.shields.io/badge/Python-3.x-blue.svg)](https://www.python.org/)
[![Xbench](https://img.shields.io/badge/Xbench-QA%20workflow-blueviolet.svg)](https://www.xbench.net/)

[中文](README.md) | English

Apply decisions from a reviewed Xbench report to a second workbook. You need **two files**. If nobody has reviewed the warnings yet, start with [Xbench FP Filter](https://github.com/freanocank/xbench-fp-filter).

## Clean a report on Windows

1. Open `Xbench误报清理工具.exe` in the packaged build. From a source checkout, use `run.bat` with Python 3.9 or newer.
2. Supply the reference workbook first. Its `Comments` column must identify the false positives.
3. Supply the report to clean. Open the new `_cleaned` file next to it and check the removal count. The two inputs stay unchanged.

The source text, target text and check type must all match. The tool also removes headings left without entries. It recognizes `误报` and `false positive` within comments, and `FP` or `FE` as separate tokens, ignoring case.

For illustrated instructions in Chinese, download the [PM guide](docs/Xbench误报清理工具_PM使用文档.html) and open the HTML file in a browser.

## File formats

- `.xlsx` works without Excel or WPS.
- `.xls` requires Excel or WPS with working COM support on Windows. Run `run.bat --diagnose-com` if writing fails.
- The macOS test helper converts legacy files through LibreOffice. Check the formatting after conversion.

## Command line

```bat
run.bat --ref "reviewed.xls" --input "report.xls"
```

An optional `--output` must use the input format and a path different from both inputs. See the [Chinese instructions](docs/操作指南.md) for packaging and troubleshooting.
