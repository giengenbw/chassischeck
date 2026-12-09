<p align="center">
  <img src="assets/logo.png" alt="chassischeck" width="128" />
</p>

<h1 align="center">chassischeck</h1>

<p align="center">Internal MAN chassis-code extract and compare scripts. The two Daimler files in this tree are empty.</p>

<p align="center">
  <a href="#readme-en"><img alt="English" src="https://img.shields.io/badge/English-EN-0F766E?style=for-the-badge" /></a>
  <a href="#readme-de"><img alt="Deutsch" src="https://img.shields.io/badge/Deutsch-DE-0F766E?style=for-the-badge" /></a>
  <a href="#readme-zh"><img alt="中文" src="https://img.shields.io/badge/%E4%B8%AD%E6%96%87-ZH-0F766E?style=for-the-badge" /></a>
</p>

<p align="center">
  <img alt="Python" src="https://img.shields.io/badge/Python-3-3776AB?style=flat-square&logo=python&logoColor=white" />
  <img alt="version" src="https://img.shields.io/badge/version-n%2Fa-0F172A?style=flat-square" />
  <img alt="status" src="https://img.shields.io/badge/status-internal-B45309?style=flat-square" />
</p>

<a id="readme-en"></a>

## English

### Overview

This repository collects local Python helpers for checking MAN chassis configuration codes against an FG-Prüfung extract. Scripts read fixed names in the current directory and write Excel next to themselves. They do not call SAP and do not take command-line arguments. There is no `requirements.txt` and no `LICENSE` file.

`daimler_to_pdf.py` and `darius_daimler.py` are present but contain no code (empty files). They do not extract Daimler PDFs.

### What it does

MAN path:

- `man_to_pdf.py` reads `man.pdf` starting at page index 5 (PDF page 6 through the end) and writes `man_Bestellunterlagen.xlsx` with columns `Code` and `Description`. The code pattern is `0P…`, `DE…`, `TD` plus digits, `ZS…`, `ZLS` plus digits, `ZW` plus digits, or `ZLA` plus digits. Markers `Technische Daten` and `Preiszusammenstellung` end extraction.
- `man_darius.py` reads `FG Prüfung Goch.pdf` and writes `FG Prüfung Goch_Codes.xlsx`. It keeps five-character codes and `-`, and remark words `OK`, `Entfall`, `NatZu`, and `hinzufügen`.
- `man_check.py` selects the first `.xlsx` whose name contains `Codes` and the first whose name contains `Bestellunterlagen` (sorted, skip `~$`). It reads by column position: Codes column A is the remark, column B is the code; Bestellunterlagen column A is the code list. `OK` or `hinzufügen` must be present; `Entfall` must be absent. Other remarks and non-five-character codes are `SKIP` or `WARNUNG`. Results are `PASS` or `FAIL`. Output: `man_check_output_<codes-stem>_vs_<bestell-stem>.xlsx` with sheets `Summary`, `Details`, and `FAIL_only`.
- `man_check_v2.py` uses the same `Codes` and `Bestellunterlagen` workbook keywords, and also opens a `.pdf` whose name contains `Bestellunterlagen`. If a required code is missing from the workbook, a text hit in that PDF can still count as a pass (`PASS_TEXT` versus `PASS_CODE`). Output: `man_check_output_<codes-stem>.xlsx` with `Summary`, `Details`, and `FAIL_only`.

When several names match, `man_check.py` prints the list and uses the first sorted file. `man_check_v2.py` uses the first sorted file without that warning.

### Repository layout

- `man_to_pdf.py` — `man.pdf` from page 6, columns `Code` and `Description`.
- `man_darius.py` — `FG Prüfung Goch.pdf` to `FG Prüfung Goch_Codes.xlsx`.
- `man_check.py` — position-based OK / Entfall check.
- `man_check_v2.py` — same keywords, plus a PDF text fallback.
- `daimler_to_pdf.py`, `darius_daimler.py` — empty files, not usable.

### Requirements

- Python 3 with `pdfplumber`, `pandas`, and `openpyxl` for the MAN scripts.
- Place `man.pdf` and `FG Prüfung Goch.pdf` in the working directory. Names must match, including the space in the FG file name.
- Close output workbooks before writing them again.

### Quick start

```bat
python -m pip install pdfplumber pandas openpyxl
python man_to_pdf.py
python man_darius.py
python man_check.py
```

Use `py` when `python` is not on `PATH`. Then open `Summary` and `FAIL_only`. `python man_check_v2.py` is optional and also needs a PDF whose file name contains `Bestellunterlagen`.

### Notes

- `PASS` only means the rule matched extracted text or cells. It is not an order release.
- `NatZu` is kept by `man_darius.py` but is not an OK/Entfall rule in `man_check.py`; those rows are `SKIP`.
- `man_to_pdf.py` ignores PDF pages 1–5. Codes that appear only there are omitted. This differs from copies that loop over `pdf.pages[0:]`.
- pdfplumber needs a text layer. A scan without text yields an empty or short workbook.
- Do not commit PDFs or Excel files that contain order, price, or customer data.
- This repository has no `LICENSE` file.

<a id="readme-de"></a>

## Deutsch

### Überblick

Dieses Repository sammelt lokale Python-Helfer, die MAN-Fahrgestellcodes mit einem FG-Prüfung-Auszug vergleichen. Die Skripte lesen feste Namen im aktuellen Verzeichnis und schreiben Excel daneben. Sie rufen SAP nicht auf und haben keine Kommandozeilenargumente. Eine `requirements.txt` und eine `LICENSE`-Datei fehlen.

`daimler_to_pdf.py` und `darius_daimler.py` sind vorhanden, enthalten aber keinen Code (leere Dateien). Sie extrahieren keine Daimler-PDFs.

### Funktionsumfang

MAN-Ablauf:

- `man_to_pdf.py` liest `man.pdf` ab Seitenindex 5 (PDF-Seite 6 bis zum Ende) und schreibt `man_Bestellunterlagen.xlsx` mit den Spalten `Code` und `Description`. Das Muster ist `0P…`, `DE…`, `TD` plus Ziffern, `ZS…`, `ZLS` plus Ziffern, `ZW` plus Ziffern oder `ZLA` plus Ziffern. `Technische Daten` und `Preiszusammenstellung` beenden die Extraktion.
- `man_darius.py` liest `FG Prüfung Goch.pdf` und schreibt `FG Prüfung Goch_Codes.xlsx`. Es behält fünfstellige Codes und `-` sowie die Bemerkungen `OK`, `Entfall`, `NatZu` und `hinzufügen`.
- `man_check.py` nimmt die erste `.xlsx` mit `Codes` im Namen und die erste mit `Bestellunterlagen` (sortiert, `~$` übersprungen). Gelesen wird nach Spaltenposition: In der Codes-Datei ist Spalte A die Bemerkung und Spalte B der Code; in den Bestellunterlagen ist Spalte A die Codeliste. `OK` oder `hinzufügen` muss vorhanden sein, `Entfall` darf nicht vorhanden sein. Andere Bemerkungen und Codes, die nicht fünf Zeichen lang sind, werden `SKIP` oder `WARNUNG`. Ergebnisse sind `PASS` oder `FAIL`. Ausgabe: `man_check_output_<Codes-Stamm>_vs_<Bestell-Stamm>.xlsx` mit `Summary`, `Details` und `FAIL_only`.
- `man_check_v2.py` verwendet dieselben Schlüsselwörter `Codes` und `Bestellunterlagen` für Arbeitsmappen und öffnet zusätzlich eine `.pdf`, deren Name `Bestellunterlagen` enthält. Fehlt ein erforderlicher Code in der Mappe, kann ein Texttreffer in dieser PDF noch als Treffer zählen (`PASS_TEXT` gegenüber `PASS_CODE`). Ausgabe: `man_check_output_<Codes-Stamm>.xlsx` mit `Summary`, `Details` und `FAIL_only`.

Bei mehreren Treffern gibt `man_check.py` die Liste aus und nimmt die erste sortierte Datei. `man_check_v2.py` nimmt die erste sortierte Datei ohne diese Meldung.

### Verzeichnisstruktur

- `man_to_pdf.py` — `man.pdf` ab Seite 6, Spalten `Code` und `Description`.
- `man_darius.py` — `FG Prüfung Goch.pdf` nach `FG Prüfung Goch_Codes.xlsx`.
- `man_check.py` — positionsbezogene Prüfung OK / Entfall.
- `man_check_v2.py` — dieselben Schlüsselwörter plus PDF-Text als Ausweichweg.
- `daimler_to_pdf.py`, `darius_daimler.py` — leere Dateien, nicht verwendbar.

### Voraussetzungen

- Python 3 mit `pdfplumber`, `pandas` und `openpyxl` für die MAN-Skripte.
- `man.pdf` und `FG Prüfung Goch.pdf` ins Arbeitsverzeichnis legen. Die Namen müssen stimmen, einschließlich des Leerzeichens im FG-Dateinamen.
- Ausgabe-Arbeitsmappen vor dem erneuten Schreiben schließen.

### Schnellstart

```bat
python -m pip install pdfplumber pandas openpyxl
python man_to_pdf.py
python man_darius.py
python man_check.py
```

`py` verwenden, wenn `python` nicht im `PATH` liegt. Danach `Summary` und `FAIL_only` öffnen. `python man_check_v2.py` ist optional und braucht zusätzlich eine PDF, deren Dateiname `Bestellunterlagen` enthält.

### Hinweise

- `PASS` bedeutet nur, dass die Regel zu extrahiertem Text oder zu Zellen passt. Das ist keine Bestellfreigabe.
- `NatZu` wird von `man_darius.py` übernommen, ist in `man_check.py` aber keine OK-/Entfall-Regel; diese Zeilen sind `SKIP`.
- `man_to_pdf.py` ignoriert die PDF-Seiten 1–5. Codes, die nur dort stehen, fehlen. Das unterscheidet sich von Kopien mit der Schleife `pdf.pages[0:]`.
- pdfplumber braucht eine Textebene. Ein Scan ohne Text ergibt eine leere oder kurze Arbeitsmappe.
- PDFs oder Excel-Dateien mit Bestell-, Preis- oder Kundendaten nicht committen.
- Eine `LICENSE`-Datei ist nicht vorhanden.

<a id="readme-zh"></a>

## 中文

### 概述

本仓库是一组本地 Python 辅助脚本，用于把 MAN 底盘配置码与 FG 检查提取结果进行核对。脚本读取当前目录中的固定文件名，并在旁边写出 Excel。不调用 SAP，也没有命令行参数。没有 `requirements.txt`，也没有 `LICENSE` 文件。

`daimler_to_pdf.py` 与 `darius_daimler.py` 存在，但没有任何代码（空文件）。它们不能提取 Daimler PDF。

### 功能

MAN 流程：

- `man_to_pdf.py` 从 `man.pdf` 的页索引 5 开始读取（PDF 第 6 页直到末页），写出 `man_Bestellunterlagen.xlsx`，列为 `Code` 与 `Description`。码格式为 `0P…`、`DE…`、`TD` 加数字、`ZS…`、`ZLS` 加数字、`ZW` 加数字或 `ZLA` 加数字。标记 `Technische Daten` 与 `Preiszusammenstellung` 会结束提取。
- `man_darius.py` 读取 `FG Prüfung Goch.pdf`，写出 `FG Prüfung Goch_Codes.xlsx`。保留五位码和 `-`，以及备注词 `OK`、`Entfall`、`NatZu`、`hinzufügen`。
- `man_check.py` 按名称排序，取第一个文件名含 `Codes` 的 `.xlsx` 和第一个含 `Bestellunterlagen` 的 `.xlsx`（跳过 `~$`）。按列位置读取：Codes 文件 A 列为备注、B 列为码；订购资料 A 列为码列表。`OK` 或 `hinzufügen` 必须存在；`Entfall` 不得存在。其他备注以及非五位码为 `SKIP` 或 `WARNUNG`。结果为 `PASS` 或 `FAIL`。输出：`man_check_output_<Codes 主名>_vs_<订购资料主名>.xlsx`，工作表 `Summary`、`Details`、`FAIL_only`。
- `man_check_v2.py` 对工作簿使用相同的 `Codes` 与 `Bestellunterlagen` 关键字，并另外打开文件名含 `Bestellunterlagen` 的 `.pdf`。若必需码不在工作簿中，PDF 文本命中仍可计为通过（`PASS_TEXT` 相对 `PASS_CODE`）。输出：`man_check_output_<Codes 主名>.xlsx`，含 `Summary`、`Details`、`FAIL_only`。

有多个匹配时，`man_check.py` 会打印列表并使用排序后的第一个文件。`man_check_v2.py` 直接使用排序后的第一个文件，没有该提示。

### 目录结构

- `man_to_pdf.py` — 从第 6 页读取 `man.pdf`，列为 `Code` 与 `Description`。
- `man_darius.py` — `FG Prüfung Goch.pdf` 转为 `FG Prüfung Goch_Codes.xlsx`。
- `man_check.py` — 按列位置做 OK / Entfall 检查。
- `man_check_v2.py` — 相同关键字，并可用 PDF 文本作后备。
- `daimler_to_pdf.py`、`darius_daimler.py` — 空文件，不能使用。

### 运行环境

- MAN 脚本需要 Python 3，以及 `pdfplumber`、`pandas`、`openpyxl`。
- 将 `man.pdf` 和 `FG Prüfung Goch.pdf` 放在工作目录。文件名必须一致，包括 FG 文件名中的空格。
- 再次写出前关闭输出工作簿。

### 快速开始

```bat
python -m pip install pdfplumber pandas openpyxl
python man_to_pdf.py
python man_darius.py
python man_check.py
```

若 `python` 不在 `PATH` 中，改用 `py`。然后打开 `Summary` 和 `FAIL_only`。`python man_check_v2.py` 为可选，还需要一份文件名含 `Bestellunterlagen` 的 PDF。

### 说明

- `PASS` 只表示规则与提取到的文字或单元格一致，不是订单放行。
- `man_darius.py` 会保留 `NatZu`，但 `man_check.py` 不把它当作 OK/Entfall 规则，这些行是 `SKIP`。
- `man_to_pdf.py` 忽略 PDF 第 1–5 页。只出现在这些页上的码不会被提取。这与使用 `pdf.pages[0:]` 的副本不同。
- pdfplumber 需要文本层。没有文字的扫描件会得到空表或很短的表。
- 不要提交含订单、价格或客户数据的 PDF 或 Excel。
- 本仓库没有 `LICENSE` 文件。
