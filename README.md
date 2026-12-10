# Global Study-Abroad Cost Analysis (Excel Dashboard)

Secondary research on what it really costs an international student to study abroad: tuition, rent, insurance and visa fees for 892 programs at 622 universities in 71 countries. The data is validated and cleaned, then shown in an interactive Excel dashboard.

**Tools:** MS Excel (AVERAGEIFS / COUNTIFS / SUMPRODUCT, INDEX-MATCH, MINIFS, RANK, data-validation drop-downs, charts)

## Workbook
| Sheet | Contents |
|---|---|
| `Dashboard` | KPI tiles, a **Country Explorer** (pick a country + level from drop-downs to get average tuition, rent, annual and total cost in USD and INR, plus the cheapest program), cost by study level, top-10 cheapest and most expensive countries with charts, and formula-driven key findings |
| `Country_Summary` | 71 countries: program and university counts, average tuition, rent, annual cost, total program cost (USD and INR), % tuition-free, cost rank |
| `Clean_Data` | 892 validated records, with calculated annual living cost, total program cost (USD/INR), cost per year and a tuition-free flag |
| `Data_Quality` | Validation log: each check, what it found and the action taken |
| `Raw_Data` | The original 907 records, plus helper columns for duplicate and exchange-rate checks |
| `Assumptions` | USD to INR rate (editable), months of rent, minimum sample size for rankings, and sources |

Everything is formula-driven: change the exchange rate or the data and the whole dashboard updates.

## Data validation
- 907 raw records; no missing values
- **30 records (15 pairs)** listed the same University + Program + Level with conflicting costs. Each pair was consolidated into one record by averaging, leaving **892 clean records**
- **21 records** had an exchange rate more than 10% off their country's average (e.g. Denmark 0.15 vs ~7.4 DKK/USD, an inverted rate). These were flagged, not used, because costs are already in USD
- 103 zero-tuition programs were checked and kept: they are real tuition-free public universities in Germany, the Nordics, Greece and elsewhere

## Key findings
- Average cost to study abroad is **$28,838/yr (about ₹26.8 lakh)**
- **Greece ($6,488/yr)** is the cheapest destination with 10+ programs; the **USA ($71,224/yr)** is the most expensive, about **11x** more
- The Big-4 (USA, UK, Canada, Australia) average **$52,917/yr**, while Germany averages **$12,454/yr**, **76% cheaper**
- Tuition is **58%** of total study cost and rent plus living costs are **39%**
- **11%** of programs are tuition-free

Total program cost = Tuition x Duration + Rent x 12 x Duration + Insurance x Duration + Visa fee.

## Data source
*Cost of International Education* dataset, Adil Shamim (Kaggle; github.com/adilshamim8/study_abroad). USD to INR rate is 92.9, from early December 2026.
