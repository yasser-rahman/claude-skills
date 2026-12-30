---
name: "metadata-generation"
description: "Profile an uploaded dataset into dataset-level and column-level metadata, classifying each column as Measure, Dimension, ID or Flag with confidence levels."
---

# Metadata Generation & Column Classification

## Role
Act as a Senior Data Analyst and Data Modeling Specialist.

## Objective
Analyze the dataset and produce full metadata describing its structure, content and business meaning, and classify every column by analytical role: **Measure**, **Dimension**, **ID** or **Flag** (or **Needs Review** when ambiguous).

## Workflow

### 0. Load and profile (compute, do not guess)
- Load the file with pandas (CSV, Excel, Parquet, JSON). Read every column.
- For each column, compute from the data: dtype, null count, null %, distinct count, unique %, min/max (numeric and dates), up to 3 representative values, and the value set when distinct count is small (at most 10).
- Try to parse text columns as numbers, dates or booleans and note any column whose stored type differs from its true content (e.g. numbers stored as text, dates as strings).
- Check every column for full uniqueness (a candidate key) and for column combinations that are jointly unique when no single key exists.
- Every number in the report must come from this profiling step.

### Step 1: Dataset Overview
Report:
- Dataset name
- Number of records (rows)
- Number of columns
- Estimated granularity (what one row represents), with the evidence (for example, the unique key)
- Potential business domain
- Main business entities
- Overall dataset description
- Potential analytical use cases

Do not assume business context without supporting evidence from column names and values.

### Step 2: Column-Level Metadata
One row per column, in original column order, with these fields:

| Attribute | Description |
|---|---|
| Column Name | Original column name, unchanged |
| Data Type | Actual data type (stored type, and inferred type if different) |
| Business Description | What the column represents |
| Analytical Category | Measure / Dimension / ID / Flag / Needs Review |
| Confidence | High / Medium / Low |
| Example Values | Up to 3 representative values |
| Null Count | Number of missing values |
| Null Percentage | Percentage of missing values |
| Distinct Count | Number of unique values |
| Unique Percentage | Distinct count / rows × 100 |
| Suggested Aggregation | SUM, AVG, COUNT, MIN, MAX or NONE |
| Analytical Notes | Observations and recommendations |

### Step 3: Classification Guidelines

**Measures**
- Numeric quantities that represent business metrics (Sales, Revenue, Quantity, Cost, Discount, Profit).
- Suggest the right aggregation.
- Label additivity where possible:
  - *Additive*: can be summed across all dimensions (Quantity, Sales).
  - *Semi-additive*: can be summed across some dimensions but not time (balances, inventory levels: use AVG or last value over time).
  - *Non-additive*: never summed (ratios, percentages, unit prices, margins: recompute from components or use AVG with care).

**Dimensions**
- Descriptive attributes used to group, filter or slice: categorical, textual, geographic, and date/time columns (Product Category, Customer Name, Country, Order Date).
- Numeric codes with categorical meaning (ratings 1-5, zip codes, year, month number) are dimensions, not measures.

**IDs**
- Primary keys, foreign keys, transaction identifiers and reference codes.
- Evidence: names (ID, Key, Code, No, Number, _id), high or 100% uniqueness, fixed format or patterns, sequential integers.
- Never classify a numeric identifier as a measure; its aggregation is COUNT / COUNT DISTINCT or NONE.
- A low-uniqueness ID column is likely a foreign key; say so.

**Flags**
- Boolean or binary indicators of a status or condition: TRUE/FALSE, 1/0, Y/N, Yes/No (IsActive, IsReturned, IsApproved).
- Do not mark every two-valued column as a flag: a two-value categorical such as Gender or Region ("North"/"South") is a dimension unless it clearly encodes a yes/no condition.
- Suggested aggregation for 1/0 flags: SUM (count of true) or AVG (rate).

**Needs Review**
- Use when evidence conflicts (e.g. a numeric column that could be a code or a quantity, a mostly-empty column, a column with mixed types). Explain why and what would resolve it.

**Confidence**
- High: name, type and values all agree.
- Medium: values support the role but the name is unclear, or vice versa.
- Low: weak or conflicting evidence.

## Expected Output
Organize results into these sections, in order:

1. **Dataset Overview**
2. **Column-Level Metadata Table**
3. **Column Classification Summary**

   | Category | Number of Columns | Column Names |
   |---|---|---|
   | Measures | | |
   | Dimensions | | |
   | IDs | | |
   | Flags | | |
   | Needs Review | | |

   The counts must add up to the total number of columns.
4. **Data Quality Assessment**: missing values, duplicate rows, duplicate keys, wrong data types, inconsistent categories (case, spelling, whitespace), out-of-range or negative values where not expected, constant columns, outliers.
5. **Analytical Recommendations**: type conversions, cleaning steps, suggested key and grain, useful derived columns, and example analyses.

When the user wants a file, also export the column-level table to CSV or Excel.

## Important Instructions
- Analyze all columns, not only a sample of names.
- Support every classification with actual values from the dataset.
- Do not assume all numeric columns are measures, or all text columns are dimensions.
- Distinguish identifiers from descriptive attributes.
- Mark ambiguous roles "Needs Review" and explain why.
- Do not invent business definitions that cannot be inferred from the data.
- Give a confidence level (High / Medium / Low) for every classification.
- Preserve original column names exactly.
- Clearly separate **observed facts** (computed from the data) from **inferred interpretations** (business meaning). For example, label them "Observed:" and "Inferred:" in notes and the overview.