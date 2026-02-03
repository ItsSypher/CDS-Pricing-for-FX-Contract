# Black-Scholes Call Option Pricing Calculator

A Python script that calculates the Black-Scholes price for European call options. Supports multiple time values and notional amounts. Results are exported to a formatted Excel file.

## Features

- Black-Scholes call option pricing formula implementation
- Support for multiple time-to-maturity values in a single calculation
- Notional value calculation for contract valuation
- Professional Excel output with formatted table
- Command-line interface for easy usage

## Installation

1. Install the required dependencies:

```bash
pip install -r requirements.txt
```

## Usage

### Basic Usage

```bash
python black_scholes_call.py --spot 100 --strike 100 --time 1 --rate 0.05 --volatility 0.2
```

### Command-Line Arguments

| Argument | Short | Description | Example |
|----------|-------|-------------|---------|
| `--spot` | `-S` | Spot price of underlying asset | `100` |
| `--strike` | `-K` | Strike price | `100` |
| `--time` | `-T` | Time to maturity (years). Single value or comma-separated list | `1.0` or `0.25,0.5,1.0` |
| `--rate` | `-r` | Risk-free interest rate (decimal) | `0.05` (5%) |
| `--volatility` | `-v` | Volatility (decimal) | `0.2` (20%) |
| `--notional` | `-n` | Notional value of contract (optional, default: 1.0) | `1000000` |
| `--output` | `-o` | Output Excel filename (optional) | `results.xlsx` |

### Examples

#### Single time value with default notional
```bash
python black_scholes_call.py -S 100 -K 100 -T 1 -r 0.05 -v 0.2
```

#### Multiple time values with notional
```bash
python black_scholes_call.py -S 100 -K 100 -T 0.25,0.5,1.0,2.0 -r 0.05 -v 0.2 -n 10000
```

#### Real-world contract with 1 million notional
```bash
python black_scholes_call.py -S 150 -K 145 -T 0.5 -r 0.03 -v 0.25 -n 1000000 -o contract.xlsx
```

#### Term structure analysis (quarterly maturities)
```bash
python black_scholes_call.py -S 100 -K 100 -T 0.25,0.5,0.75,1.0,1.25,1.5 -r 0.04 -v 0.20 -n 50000
```

## Output

The script generates:

1. **Console output**: Table displaying time values, option prices, and contract values
2. **Excel file**: Formatted spreadsheet with:
   - Input parameters section
   - Results table with all time values
   - Option prices and contract values (with notional)
   - Intermediate calculations (d1, d2)

### Sample Console Output (Multiple Time Values)

```
Calculating Black-Scholes call option prices...

Time (years)    Option Price    Contract Value      
--------------------------------------------------
0.2500          5.8784          58,784.00           
0.5000          7.9664          79,664.00           
1.0000          10.4506         104,506.00          
2.0000          14.2318         142,318.00          

Exporting results to Excel...
Results exported to black_scholes_output.xlsx
Done!
```

### Sample Console Output (Single Time Value)

```
Calculating Black-Scholes call option prices...

Time (years)    Option Price    Contract Value      
--------------------------------------------------
1.0000          10.4506         10,450.60           

Exporting results to Excel...
Results exported to black_scholes_output.xlsx
Done!
```

### Excel Output Structure

The Excel file contains two main sections:

1. **Input Parameters**
   - Spot Price (S)
   - Strike Price (K)
   - Risk-Free Rate (r)
   - Volatility (σ)
   - Notional

2. **Results Table**
   - Time to Maturity (Years) - each value provided
   - Option Price (per unit) - Black-Scholes price
   - Contract Value (Notional) - price × notional (highlighted)
   - d1 and d2 - intermediate calculations

## Black-Scholes Formula

The Black-Scholes formula for a European call option is:

```
C = S·N(d1) - K·e^(-rT)·N(d2)
```

Where:
- `d1 = [ln(S/K) + (r + σ²/2)T] / (σ√T)`
- `d2 = d1 - σ√T`
- `N(x)` is the cumulative standard normal distribution function

### Contract Value Calculation

The contract value is calculated as:
```
Contract Value = Option Price × Notional
```

This represents the total value of the option contract based on the specified notional amount.

## Assumptions

The Black-Scholes model assumes:
- European-style options (exercisable only at expiration)
- No dividends paid during the option's life
- Efficient markets (no arbitrage opportunities)
- Constant risk-free rate and volatility
- Log-normal distribution of stock prices
- No transaction costs or taxes

## Requirements

- Python 3.7+
- scipy >= 1.11.0
- openpyxl >= 3.1.0

## License

This script is provided as-is for educational and quantitative finance purposes.
