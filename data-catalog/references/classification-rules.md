# Classification rules

Ask: "Would someone calculate with this column, or group and filter by it?" Calculate means Measure. Group, filter, label or count means Dimension. The data type alone never decides.

## Measures

| Detail | Meaning | Examples | Aggregation |
|---|---|---|---|
| Additive | Can be summed across every dimension | sales amount, quantity, cost | SUM |
| Semi-additive | Can be summed, but not across time | account balance, stock level, headcount | LAST VALUE (or AVG) over time |
| Non-additive | Never summed | unit price, rate, percentage, margin, age, temperature | AVG, or recompute from components |

For a ratio, add a note naming the components when they are in the file (margin % = SUM(profit) / SUM(sales)). A plain average of ratios ignores weights.

## Dimensions

| Detail | Use for | Aggregation |
|---|---|---|
| Identifier | Keys, transaction numbers, phone numbers, email | COUNT DISTINCT |
| Date/Time | Dates, times, year, month number | COUNT |
| Flag | Yes/no, true/false, 0/1 | COUNT |
| Category | Repeating labels and codes | COUNT |
| Ordinal | Ordered scales such as a 1-5 rating | COUNT |
| Geography | Country, city, postal code, coordinates | COUNT |
| Name/Label | Names of people, products, places | COUNT |
| Free text | Comments, long descriptions | NONE |
| Unknown | Empty columns | NONE |

## Common traps

- A numeric identifier is a Dimension, even with a neutral name such as `Customer`.
- Year, month number, postal code and coded status are Dimensions.
- A 0/1 flag is a Dimension. Note that its average gives a rate.
- A two-value category (Male/Female, North/South) is a Category, not a Flag.
- A 1-5 rating is an Ordinal Dimension by default. If the user analyses averages, it can be a Non-additive Measure.
- Age is a Non-additive Measure; an age group is a Category.
- `price` is usually per unit (Non-additive), but `total price` is Additive. Compare it with quantity and total columns.
- `discount` between 0 and 1 is a rate; larger values may be an amount or a whole-number percentage. Check against the other columns.
- Whole numbers with few distinct values may be a code or a small count (number of children). Decide by name; otherwise leave the review note.
- Duration of one event (minutes, days) is Additive.

## Confidence

- High: name, type and values agree.
- Medium: the values support the role but the name is unclear, or the reverse.
- Low: weak or conflicting evidence. Always fill `review`.
