# Auto Order Quotation

![Python](https://img.shields.io/badge/Python-3.12+-blue?logo=python)
![Streamlit](https://img.shields.io/badge/Streamlit-red?logo=streamlit)
![Local App](https://img.shields.io/badge/app-local-blue)
![Status](https://img.shields.io/badge/status-active-brightgreen)
![AI Assisted](https://img.shields.io/badge/AI-assisted-purple)

A local Python and Streamlit application designed to automate distributor purchasing workflows, quotation analysis, and invoice receiving validation.

## Overview

Pedido Distribuidor was built to support a real purchasing process based on spreadsheets, distributor quotations, and NF-e XML files.

The application reduces repetitive manual work by centralizing the complete workflow, from quotation generation to purchase consolidation and receiving validation.

Its main purpose is to increase reliability, reduce operational errors, and speed up purchasing decisions.

## What the Application Does

The application helps:

* import a base purchase spreadsheet;
* generate quotation templates for distributors;
* import supplier responses;
* automatically select the lowest price for each item;
* split purchase orders by distributor and region;
* generate the final purchase workbook;
* validate received items using NF-e XML files;
* identify pending items and inconsistencies.

## Why I Built This

This project originated from a practical need in my daily work.

Many purchasing activities depended heavily on manual Excel operations, such as comparing quotations, separating items by distributor, and validating deliveries. Besides being time-consuming, these processes increased the risk of errors and made information difficult to maintain.

As I started building small local tools to solve these problems, I realized that keeping everything only on my computer created another risk: losing both the applications and the accumulated knowledge.

I decided to organize these solutions on GitHub both as a backup strategy and as a portfolio project, documenting how I use automation and software development to solve real operational problems.

## Technologies

* Python
* Streamlit
* OpenPyXL
* XML ElementTree
* Unittest
* Batch scripts for local Windows execution

## Main Features

### Quotation Workflow

* Import base order spreadsheets.
* Generate quotation templates.
* Import distributor responses.
* Automatically consolidate the lowest prices.
* Detect missing quotations and relevant inconsistencies.

### Purchase Export

* Generate a final purchase workbook.
* Create distributor-specific worksheets.
* Export technical data for future receiving validation.
* Produce consolidated and raw pricing sheets.

### Receiving Validation

* Upload previously generated purchase spreadsheets.

* Upload multiple NF-e XML files.

* Validate received quantities.

* Detect:

  * fully received items;
  * partially received items;
  * pending items;
  * items without quotation;
  * price differences;
  * supplier differences;
  * unexpected items;
  * probable matching products.

* Export a receiving validation report.

## Project Structure

```text
.
├── app.py
├── pedido_app/
│   ├── config.py
│   ├── domain.py
│   ├── excel_io.py
│   ├── nfe_xml.py
│   ├── pricing.py
│   ├── receiving.py
│   ├── ui.py
│   └── whatsapp.py
├── tests/
│   ├── test_receiving.py
│   └── test_workflow.py
├── requirements.txt
├── run_app.bat
└── run_tests.bat
```

## Installation

Install the dependencies:

```powershell
pip install -r requirements.txt
```

The project can also be started using:

```powershell
run_app.bat
```

## Running the Application

Start the Streamlit application:

```powershell
streamlit run app.py
```

Or simply execute:

```powershell
run_app.bat
```

Then access the local URL displayed by Streamlit.

## Tests

Run:

```powershell
run_tests.bat
```

Or:

```powershell
python -m unittest discover -s tests -v
```

## Security and Privacy

This repository intentionally excludes:

* real spreadsheets;
* quotation files;
* NF-e XML files;
* logs;
* virtual environments;
* cache files;
* credentials;
* other sensitive business information.

Real operational data should remain outside version control.

## Future Improvements

* Improve the receiving interface.
* Add fictional sample files.
* Support manual item equivalence mappings.
* Create summary reports by distributor.
* Package the application into a simpler installer.

## AI-Assisted Development

This project was developed with support from AI/Codex as a development, review, and acceleration tool.

## What I Learned

Building this project allowed me to deepen my understanding of both software development and real-world operational workflows.

Some of the main lessons and skills reinforced during the project include:

* Designing applications around practical business problems rather than purely technical exercises.
* Structuring Python projects into modules to improve maintainability.
* Working with Excel files and automating spreadsheet-based processes.
* Parsing and validating NF-e XML files.
* Implementing automated tests with unittest.
* Building local interfaces with Streamlit.
* Organizing projects with Git and GitHub for version control and backup.
* Documenting applications for maintainability and portfolio purposes.
* Using AI-assisted development transparently as a productivity and acceleration tool.

The problem definition, workflow decisions, practical validation, and overall direction were led by me. AI was used to help structure, implement, review, and improve the solution while transforming a real operational need into a working local application.
