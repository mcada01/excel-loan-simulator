# Loan Simulator (Excel + VBA)

Excel loan simulator that calculates the monthly payment and builds the amortization schedule for a fixed-rate loan. Course project. The workbook is in Spanish.

![Loan simulator](screenshot.png)

## How to use it

1. Download [`loan-simulator.xlsm`](loan-simulator.xlsm), open it in Excel and enable macros.
2. Enter the amount (`C2`), the monthly interest rate (`C4`) and the term in months (`C6`, up to 120).
3. Click **Conocer el plan de pago** to build the schedule.

Click it again after changing any value.

## Buttons

| Button | What it does |
|---|---|
| Calcular la cuota que vas a pagar | Calculates the monthly payment |
| Conocer el plan de pago | Builds the amortization schedule: balance, interest and principal per month |
| Resumen del Crédito | Shows the payment, total paid and total interest |
| Abono Extra | Applies an extra principal payment, shortens the term and shows the interest saved |
| Comparar Plazos | Compares payment and interest against another term |
| Convertir Tasa | Converts an effective annual rate into a monthly rate |
| Limpiar | Clears the simulation |
| Exportar PDF | Saves the schedule as a PDF, one page wide |

## Code

The VBA code is in [`SimuladorPrestamos.bas`](SimuladorPrestamos.bas). The original module was lost when the workbook was saved without macros, so it was rebuilt with AI assistance (Claude) and checked against the original 12-month schedule.

## Tools

Microsoft Excel, VBA
