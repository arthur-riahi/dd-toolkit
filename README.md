# Exelmans-dd: due diligence automation plugin

Five algorithmic tools that automate the repetitive analyses of a financial due diligence: payroll, headcount, pay, aged balances and lease debt. I built them during my off-cycle internship in Transaction Services at Exelmans (Paris) and publish them here with the company's approval.

Examples are fictional. No client, target or employee data is included.

## The five tools

Each tool takes the raw documents sent by the target and returns an Excel workbook. Every figure is traced to its source, every calculation is a visible formula and every control is listed.

| Tool | Input | Output | Use |
|---|---|---|---|
| base-people | Payroll books, staff registers | One line per person, company and position, with a turnover block and a function mapping | Single base for all headcount and pay analyses, whatever the payroll software, country or currency |
| tableau-remuneration | Mapped people base | Pay by function: gross pay, FTEs, gross per FTE, employer charges | Pay analysis of the report, per company and for the group |
| tableau-effectifs | Mapped people base | Joiners, leavers, net, cumulative headcount, churn and turnover, by month and year | Shows how the workforce moved |
| balance-agee | Accounting file (FEC) | Balances by third party, top customers and suppliers, ageing, entry matching, controls | Measures payment delays, DSO and DPO |
| credit-bail | Lease contract PDFs | Outstanding lease debt per contract and closing date | Recovers lease debt missing from the accounts |

Shared rules (never invent a figure, visible formulas, systematic controls, common layout) are in `commun/regles-exelmans.md`.

## Use at Exelmans

The plugin was implemented internally by Exelmans as a whole and connected to the rest of the team's process through the company's shared GitHub. It is used on due diligence missions to produce the team's standard workbooks.

Typical order: people base, analyst review of the mapping, pay table, headcount table. The aged balance and the lease table are independent.

## Author

Arthur Riahi. [LinkedIn](https://www.linkedin.com/in/arthur-riahi)
