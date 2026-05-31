# Excel Formula Reference

The workbook keeps the original raw tabs separate from the cleaned reporting layer. Key calculated fields are summarized below.

| Area | Calculated field | Formula pattern | Purpose |
| --- | --- | --- | --- |
| Collections | Numeric amount | `=IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE(E2,"INR ",""),",","")),0)` | Standardizes currency text |
| Collections | PTP monitoring | `=IF(K2="","No PTP",IF(AND(ISNUMBER(K2),ISNUMBER(D2),K2<D2),"PTP Before Due Date",IF(AND(ISNUMBER(K2),K2<'00_Project_Control'!$B$3,Q2=0),"PTP Breached","PTP Active")))` | Flags promise-to-pay exceptions |
| Customer | KYC next due date | `=IFERROR(EDATE(P2,IF(O2="High",24,IF(O2="Medium",96,IF(O2="Low",120,96)))),"")` | Applies a risk-based renewal interval |
| Customer | KYC status | `=IF(Q2="","MISSING",IF(Q2<='00_Project_Control'!$B$3,"EXPIRED",IF(Q2<='00_Project_Control'!$B$3+30,"DUE SOON","VALID")))` | Identifies renewal workload |
| Loan | DPD bucket | `=IF(X2<=0,"CURRENT",IF(X2<=30,"SMA-0",IF(X2<=60,"SMA-1",IF(X2<=90,"SMA-2","NPA"))))` | Classifies delinquency |
| Loan | Simplified stage | `=IF(X2<=30,"STAGE-1",IF(X2<=90,"STAGE-2","STAGE-3"))` | Supports portfolio staging |
| Model | LTV | `=IFERROR(E2/R2,0)` | Measures collateral coverage |
| Model | Provision amount | `=E2*V2` | Estimates simplified provision |
| Model | Risk score | `=(F2>90)*40+(F2>60)*20+(K2="EXPIRED")*15+(O2>0)*20+(M2>=2)*10+(Q2<600)*15+(S2>0.85)*10+(U2="Exception")*10` | Prioritizes exceptions |

## DPD Rules

| DPD bucket | Days past due | Asset class | Simplified stage | Provision rate |
| --- | --- | --- | --- | --- |
| CURRENT | `<= 0` | STANDARD | STAGE-1 | 1% |
| SMA-0 | `1-30` | STANDARD | STAGE-1 | 2% |
| SMA-1 | `31-60` | STANDARD | STAGE-2 | 5% |
| SMA-2 | `61-90` | STANDARD | STAGE-2 | 15% |
| NPA | `> 90` | NPA | STAGE-3 | 35% |
