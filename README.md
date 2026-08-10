# Playwright Automation Scripts for Duck Creek Claims

## Overview

This repository contains Python Playwright automation scripts developed for the Duck Creek Claims application. The automation covers end-to-end First Notice of Loss (FNOL) workflows across multiple Property & Casualty (P&C) insurance lines using a data-driven approach.

## Features

- End-to-end FNOL automation
- Data-driven execution using Excel datasets
- Python + Playwright framework
- Support for multiple Lines of Business
- Reusable utility functions
- Dynamic frame and popup handling
- Automated participant and vehicle creation

## Implemented Scenarios

- BI (Bodily Injury)
- PIP (Personal Injury Protection)
- PD (Property Damage)
- Combined BI + PIP
- Combined BI + PIP + PD (In Progress)

## Project Structure

```
Playwright-Automation-Scripts
│
├── testdata/
│   ├── Claims_scenario_PIP_BI_PD.xlsx
│   ├── Datatable.xlsx
│   └── Regression_Suite.xlsx
│
├── test_fnol_PIPBIPD.py
├── requirements.txt
├── pytest.ini
└── README.md
```

## Technologies Used

- Python
- Playwright
- Pytest
- OpenPyXL
- Duck Creek Claims
- Excel Data-Driven Testing

## Execution

Install dependencies:

```bash
pip install -r requirements.txt
playwright install
```

Run the automation:

```bash
pytest -v -s test_fnol_PIPBIPD.py
```

## Notes

- Scripts use Excel-based test data.
- Existing inspected locators are reused.
- Automation follows the Duck Creek FNOL business workflow.

## Author

**Sathwika Dodla**
Software QA Engineer
Python | Playwright | Duck Creek Claims | Automation Testing
