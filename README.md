Hotel Rate Benchmarking Model (Sample Data)

<img width="645" height="362" alt="image" src="https://github.com/user-attachments/assets/49133b6f-464b-4125-ae81-e4b241e9f2f7" />



An Excel model that compares a hotel's supplier API rate against competitor platforms, flags pricing gaps, and suggests a rate adjustment.

All data in this repository is fictional. Hotel names, rates and competitors are randomly generated for demonstration only. No company, supplier or customer data is used.

Business question

When the same hotel, stay date and room type is sold on several platforms, are our rates competitive? Which hotels are priced above the market and may be losing bookings, and which are priced below it and may be leaving margin on the table?

What the model does

For each of 52 sample hotels (across 6 cities), it compares our API rate with the rates on 6 competitor platforms and calculates:

Metric	Meaning
Lowest competitor rate	Cheapest rate among the 6 competitors
Average competitor rate	Market average for the same stay
Gap vs lowest %	How far above or below the cheapest competitor we are
Gap vs average %	How far above or below the market average we are
Price rank	1 = we are the cheapest, 7 = we are the most expensive
Status	Priced above market / Competitive / Priced below market
Suggested rate	Rate pulled back towards the market band when a hotel is outside it

Pricing rule

A single, adjustable threshold (default 5%) defines the "competitive band" around the market average:

Gap vs average above +5% → Priced above market
Gap vs average below -5% → Priced below market
Anything in between → Competitive

The threshold is a yellow input cell on the Summary sheet. Change it and every status, count, chart and suggested rate updates.

Workbook structure

Sheet	Content

README	Purpose, data note, pricing rule and colour code

Summary	Threshold input, headline numbers, status chart, city-level table

Rate Comparison	One row per hotel with all rates and formulas (filters and frozen headers included)

Colour code: blue = typed inputs, black = formulas.

Example formulas
excel
Lowest competitor     =MIN(G2:L2)
Average competitor    =AVERAGE(G2:L2)
Gap vs average %      =IFERROR(F2/N2-1,0)
Price rank            =1+COUNTIF(G2:L2,"<"&F2)
Status                =IF(P2>Summary!$C$4,"Priced above market",
                         IF(P2<-Summary!$C$4,"Priced below market","Competitive"))

Sample results (fictional data, 5% threshold)
52 hotels compared against 6 competitors each
18 hotels priced above market, 21 competitive, 13 priced below market
Average gap vs the market average: about +1.3%; vs the lowest competitor: about +7.7%
A city-level table shows where the above-market hotels are concentrated

These numbers only describe the randomly generated sample. They are not real market findings.

Skills demonstrated

*Competitor and market-rate benchmarking

*Excel formulas (MIN, AVERAGE, COUNTIF, COUNTIFS, AVERAGEIF, IFERROR, IF)

*Assumption-driven modelling with one adjustable input

*Conditional formatting, filters and a summary chart

*Turning a price gap into a clear action flag

How to use

*Download Hotel_Rate_Benchmarking_Sample.xlsx.

*Open the Summary sheet and change the threshold in the yellow cell.

*Overwrite any blue rate in Rate Comparison to see the status and suggested rate update.


Limitations

*Rates are randomly generated and only for one stay date and one room type.

*The suggested rate is a simple demonstration rule. A real pricing decision would also consider margin, commission, demand, occupancy, cancellation terms and rate 
parity agreements.

*Competitor rates are treated equally. A real model might weight competitors by market share or relevance.

Possible extensions

*Repeat the comparison across multiple stay dates and room types

*Add a margin and commission view, so a rate change shows its profit impact

*Rebuild the logic in SQL or Python to handle large rate files automatically

*Add a Power BI dashboard on top of the results


Author

Hardik Arya | Pricing Analyst, travel and hospitality , pricing and revenue analytics | LinkedIn: linkedin.com/in/hardik-arya-255a22392 | GitHub: hardikarya224-tech
