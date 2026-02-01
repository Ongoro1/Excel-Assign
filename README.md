# Excel-Assign
This Project Analyzes sales operation using excel with the intent being,cleaning the data,analyzing and visualizing it.
# Data cleaning
A staging table was created to avoid losing the original data.
## Duplicate Removal
Using control A, all data wsa selected and selected remove duplicates then okay, all duplicates that were found were removed.
## Fixing Data Types
Numeric Fields were converted to numbers.
Date fields were converted to dates.
## Missing Values Handling.
Missing fieds were handled using the find and replace by excel Missing salesperson were replaced with "unassigned",Channels were replaced with "Unspecified" while cities were replaced with "Unknown".
## Flagging and Correcting Suspicious Values.
UnitPrice (negative prices) - All negative prices were converted to their absolute values (-30.66 converted to 30.66).
Discounts (>30%) - Discount percentages exceeding 30% were capped at 30% using Excel formulas.
## Date Validation
Required Date values than were earlier than Ordered date were flagged as errors and they were corrected to ordered date plus 7 days,Leadtime date was then calculated usingthe reuired corrected date.
## Calculated Columns.
| Metric       | Formula in excel                                                       |
| ------------ | -----------------------------------------------------------------------|
| GrossRevenue | `UnitPrice × Quantity × (1 − DiscountPct)`, `=N2*P2*(1-Q2)`            |
| CostOfGoods  | `UnitCost × Quantity`, `=L2*R2`                                        |
| GrossProfit  | `GrossRevenue − CostOfGoods`, `=V2-W2`                                 |
| MarginPct    | `IF(GrossRevenue=0,0,GrossProfit/GrossRevenue)`, `=IF(V2=0, 0, X2/V2)` |
## Standardize Dimensions.
To create a standardized Month(MMMM-YYYY) From Order Date, the Format cells option was used and the orderdate was customized to the required format
For the quarter,The folowing formula was used `=IF(MONTH(B2)<=3,"Q1", IF(MONTH(B2)<=6, "Q2", IF(MONTH(B2)<=9, "Q3", "Q4")))` 
