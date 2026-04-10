# Supply Chain Utils

A Python toolkit for supply chain project management and data analysis. Includes Excel-based project tracking, CSV comparison tools, and dynamic expression evaluation for TAT (Turn-Around Time) calculations.

## Features

- **Project Tracker Generator** (`create_tracker.py`) - Create structured Excel workbooks with task tracking, Gantt charts, and critical path analysis
- **CSV Comparison Tool** (`csv_comparison.py`) - Compare two CSV files by ID, generate highlighted Excel reports showing differences
- **Expression Evaluator** (`expression_evaluator.py`) - Dynamic expression evaluation with custom functions for date calculations and conditional logic
- **Configuration Management** (`models_config.py`) - Pydantic-based configuration validation for pipeline stage definitions

## Tech Stack

- **Python 3.7+**
- **openpyxl** - Excel file generation and styling
- **pandas** - Data manipulation and analysis
- **pydantic** - Data validation and configuration management

## Setup

### 1. Clone and install dependencies

```bash
git clone <repository-url>
cd supply-chain-utils
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

### 2. Environment configuration

Copy the example environment file and configure as needed:

```bash
cp .env.example .env
```

Currently, the tools do not require external credentials. If you add configuration files or external API connections, define them in `.env`.

## Usage

### Create an Excel Project Tracker

```bash
python create_tracker.py
```

Generates `IS_Engine_Counter_Proposal_Tracker.xlsx` with:
- Counter proposal overview (original vs accelerated plan)
- Detailed task tracker with 4 concurrent streams
- Visual Gantt chart timeline
- Critical path and decision log

### Compare Two CSV Files

```bash
python csv_comparison.py file1.csv file2.csv [output.xlsx]
```

**Example:**
```bash
python csv_comparison.py orders_v1.csv orders_v2.csv comparison.xlsx
```

Creates an Excel report with:
- Side-by-side column comparison
- Highlighted differences
- Join statistics (common IDs, unique records)
- Summary report of changes

**Output:** `comparison.xlsx` (or custom filename)

### Use Expression Evaluator

```python
from expression_evaluator import ExpressionEvaluator
import pandas as pd

evaluator = ExpressionEvaluator()

# Example: Calculate delivery date as max(received_date) + 5 days
row = pd.Series({
    'received_date': pd.Timestamp('2026-03-15'),
    'lead_time_days': 5
})

result, message = evaluator.evaluate_expression(
    "received_date + lead_time_days",
    row
)
print(f"Delivery date: {result}")  # 2026-03-20
```

**Supported Functions:**
- `max(date1, date2, ...)` - Return latest datetime
- `add_days(date, days)` - Add days to a date
- `cond(condition, true_val, false_val)` - Conditional evaluation

### Load Configuration

```python
from models_config import load_config

config = load_config('stages_config.json')

# Access stage definitions
for stage_id, stage in config.stages.items():
    print(f"{stage_id}: {stage.name} ({stage.lead_time})")
```

## File Structure

```
supply-chain-utils/
├── create_tracker.py        # Excel tracker generator
├── csv_comparison.py        # CSV comparison and reporting
├── expression_evaluator.py  # Dynamic expression engine
├── models_config.py         # Pydantic configuration models
├── .env.example             # Environment template
├── .gitignore               # Git ignore rules
└── README.md                # This file
```

## Requirements

All dependencies are listed in `requirements.txt`:

```
openpyxl>=3.0.0
pandas>=1.3.0
pydantic>=1.8.0
```

Install with:
```bash
source .venv/bin/activate
pip install -r requirements.txt
```

## License

This project is provided as-is for supply chain management and data analysis purposes.

## Contributing

Contributions are welcome. Please ensure all changes include:
- Updated docstrings for modified functions
- Test coverage for new features
- No hardcoded credentials or sensitive data
