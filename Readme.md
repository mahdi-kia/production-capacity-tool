# Production Capacity Calculator

A Python-based Excel workbook generator designed to calculate production capacity across multiple workstations.

## Overview

This tool automatically generates an Excel workbook containing synthetic production data for multiple product groups and workstations.

It calculates production-related performance indicators using standard production times and net shift duration.

## Features

- Generates synthetic product data.
- Supports multiple product groups.
- Supports 10 workstations.
- Calculates Base Relative Factor.
- Calculates Station Relative Factor.
- Calculates Overall Factor.
- Calculates Per-Person Production Capacity.
- Calculates Total Standard Time.
- Allows configurable net shift duration.
- Supports reproducible random data generation using a seed.
- Generates formatted Excel workbooks with formulas.

## Project Configuration

| Parameter | Default Value |
|---|---:|
| Number of workstations | 10 |
| Product groups | 2 |
| Products per group | 8 |
| Net shift duration | 450 minutes |
| Programming language | Python |
| Excel library | openpyxl |

## Requirements

- Python 3.9+
- openpyxl

## Installation

Clone the repository:

```bash
git clone https://github.com/YOUR_USERNAME/production-capacity-tool.git
```

Navigate to the project directory:

```bash
cd production-capacity-tool
```

Install dependencies:

```bash
pip install -r requirements.txt
```

## Usage

Generate an Excel workbook using default settings:

```bash
python production_capacity.py
```

Specify a custom output filename:

```bash
python production_capacity.py --output production_report.xlsx
```

Specify a custom shift duration:

```bash
python production_capacity.py --time 480
```

Generate reproducible synthetic data:

```bash
python production_capacity.py --seed 42
```

Combine options:

```bash
python production_capacity.py --output production_report.xlsx --time 480 --seed 42
```

## Calculations

The workbook includes the following calculations:

**Per-Person Capacity**

Net Shift Duration / Standard Time

**Station Relative Factor**

Product Station Time / Reference Product Station Time

**Base Relative Factor**

Product Station Time / Reference Product Total Standard Time

**Overall Factor**

Product Total Standard Time / Reference Product Total Standard Time

## Output

The generated Excel workbook contains:

- Shift Settings
- Production Data

All generated product names and production times are fictional and intended for demonstration and testing purposes.

## Disclaimer

This project is an illustrative production capacity calculation tool. Actual production planning should consider operational constraints, downtime, staffing, efficiency, and other manufacturing-specific factors.

