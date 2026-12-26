# How to calculate Cpk and Ppk in Excel

Cpk and Ppk use the same formula. The only difference is which standard deviation goes into it, and that's where most spreadsheets go wrong.

- **Ppk** uses the overall standard deviation of all your readings: `STDEV.S`.
- **Cpk** uses the spread inside small groups of parts made close together: the average range divided by a constant called d2.

Neither one uses `STDEV.P`.

## The formulas

Put one subgroup in each row. This example has 20 subgroups of 5 parts in `B5:F24`, the lower limit in `J5` and the upper limit in `J6`.

| What | Cell | Formula |
|---|---|---|
| Range of each subgroup | `G5`, then fill down to `G24` | `=MAX(B5:F5)-MIN(B5:F5)` |
| d2 for 5 parts | `J7` | `2.326` |
| Average | `J9` | `=AVERAGE(B5:F24)` |
| Average range | `J10` | `=AVERAGE(G5:G24)` |
| Within sigma | `J11` | `=J10/J7` |
| Overall sigma | `J12` | `=STDEV.S(B5:F24)` |
| **Cpk** | `J14` | `=MIN(J6-J9,J9-J5)/(3*J11)` |
| **Ppk** | `J16` | `=MIN(J6-J9,J9-J5)/(3*J12)` |

[cpk-ppk.xlsx](cpk-ppk.xlsx) has all of this set up. Replace the yellow cells with your own readings.

**Different subgroup size?** Change d2:

| Parts per subgroup | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 |
|---|---|---|---|---|---|---|---|---|---|
| d2 | 1.128 | 1.693 | 2.059 | 2.326 | 2.534 | 2.704 | 2.847 | 2.970 | 3.078 |

**No subgroups, just one column of readings?** With 100 readings in time order in `B5:B104`, the within sigma is the average change from one reading to the next, divided by 1.128:

```
=SUMPRODUCT(ABS(B6:B104-B5:B103))/(COUNT(B5:B104)-1)/1.128
```

## A worked example

The numbers are made up. A lathe turns pins to 8.000 ± 0.030 mm, so the limits are 7.970 and 8.030. Every hour someone measures five pins in a row, for 20 hours. The 100 readings are in [pin-diameters.csv](pin-diameters.csv).

| Step | Result |
|---|---|
| Average | 8.00284 mm |
| Distance to the nearer limit | 8.030 − 8.00284 = 0.02716 mm |
| Average range | 0.0125 mm |
| Within sigma | 0.0125 ÷ 2.326 = 0.00537 mm |
| Overall sigma | 0.00737 mm |
| **Cpk** | 0.02716 ÷ (3 × 0.00537) = **1.68** (from unrounded sigma) |
| **Ppk** | 0.02716 ÷ (3 × 0.00737) = **1.23** |

All 100 pins are inside the limits. But suppose the customer asks for 1.33: Cpk passes and Ppk fails.

**Why are they so far apart?** The average is moving. The first five subgroups average 7.9965 mm and the last five average 8.0088 mm, which is what tool wear can look like. Five pins made in a row never see that drift, so Cpk misses it. Ppk includes it.

The useful next step isn't arguing about which number to send. It's finding out why the diameter climbs.

## Four mistakes to check for

1. **Using `STDEV.S` and calling the answer Cpk.** That's Ppk. In this example you'd report 1.23 as Cpk when it's really 1.68.
2. **Using `STDEV.P` for either one.** It gives 1.23 here, almost the same as Ppk, so nobody notices. It treats your sample as every part you'll ever make.
3. **Sorting the readings first.** Sorting puts similar parts side by side, shrinks the ranges and inflates Cpk. Keep them in the order they were made.
4. **Skipping the control chart.** Capability only predicts the future if the process is stable. In this example, the averages of subgroups 1, 2, 19 and 20 fall outside the control limits (7.9956 to 8.0101 mm), so even the 1.68 isn't a promise.

## How sure can you be?

A Ppk from a small sample is a rough estimate. This formula gives an approximate 95% lower bound, with Ppk in `J16` and the number of parts in `J8`:

```
=J16-NORM.S.INV(0.95)*SQRT(1/(9*J8)+J16^2/(2*(J8-1)))
```

If you measure a Ppk of exactly 1.33, the true value could plausibly be as low as:

| Parts measured | 30 | 50 | 100 | 200 |
|---|---|---|---|---|
| Lower bound | 1.03 | 1.10 | 1.17 | 1.21 |

So 30 parts at 1.33 isn't strong evidence that a process meets 1.33. The formula assumes a stable process and roughly normal data.

## Which one should you report?

Report the one your customer's requirement names. If it doesn't say, send both, with the number of parts, the subgroup size and how you calculated sigma.

---

Prefer not to use Excel? The same math runs in your browser, with no login, in the [process capability calculator](https://autopsai.com/process-capability-calculator) from AutoOps AI. That's our company: we make manufacturing reporting software, and the calculator and this workbook are free.

Found a mistake? Open an issue. Licence: [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/).
