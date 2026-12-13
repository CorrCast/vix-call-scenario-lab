# VIX call scenario lab

**What happens when the index returns to 16?** In this scenario a strike-16 call falls from **7.27 to 4.54 points** between two visits to the same level. With rate and volatility fixed, 144.175 fewer days remain. The modeled premium falls 37.47%.

![Call premium along the original scenario and forward sensitivity at three volatility levels](preview.svg)

## Reproduce the analysis

Use Python 3.10 or later. Download [vix.py](vix.py) and run these commands in its folder.

```bash
python -m pip install matplotlib XlsxWriter
python vix.py
```

Each run replaces the following files in the current directory.

| Output | How to use it |
| --- | --- |
| VIX_Lab.xlsx | Edit blue cells in Inputs and Path. Review the three linked charts and the forward-by-volatility table. |
| VIX_Charts.png | Compare the price path, rising and falling legs, volatility sensitivity and time remaining. |
| scenarios.csv | Inspect all 168 default steps. Changes to the spreadsheet stay in Excel. |

## 01 · Reconstructing the Excel scenario

The original zero-yield Black-Scholes calculation uses a strike of 16, a continuously compounded 4.5% rate and 150% annualized volatility. The last input represents volatility of the modeled underlying. The index level itself starts at 16.

| Step | Level | Days left | Call points | Change from first premium |
| ---: | ---: | ---: | ---: | ---: |
| 0 | 16.0 | 227.76 | 7.27 | 0.00% |
| 79 | 55.5 | 155.67 | 41.04 | +464.76% |
| 158 | 16.0 | 83.59 | 4.54 | −37.47% |
| 167 | 11.5 | 75.37 | 1.85 | −74.54% |

Each step changes the level by half a point and removes 0.0025 years (0.9125 days). The series ends before expiry. The percentages measure changes in a single theoretical premium. They exclude position size, account cash, spreads and fees. The levels are hypothetical.

## 02 · Pricing from a forward

The original path uses the cost-of-carry proxy F = S × exp(rT). For a separate Black-76 scenario, enter an expiry-matched VIX forward or corresponding futures proxy in Inputs B8. The default 16 is illustrative. No live quotes are fetched. See [Cboe VIX products](https://www.cboe.com/tradable-products/vix).

The model discounts the expected European call payoff under a lognormal forward assumption. With a forward of 16, 90 days remaining and the same strike, rate and volatility, the call is **4.60 points**. The sensitivity table holds maturity fixed so the effect of changing volatility can be read across each row. A flat volatility assumption omits market skew and the model does not explicitly model jumps or mean reversion.

## Validation

Compared with the 168 cached Excel call values, the largest absolute difference was below 0.000004 index points. Python uses the standard normal CDF in place of the original polynomial approximation. The script checks expiry payoffs, zero volatility, price bounds, monotonicity and two reference premiums before generating files.
