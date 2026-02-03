#!/usr/bin/env python3
"""
Black-Scholes Call Option Pricing Calculator

This script calculates the Black-Scholes price for a European call option
and computes the option Greeks (Delta, Gamma, Vega, Theta, Rho).
Results are exported to an Excel file with formatted output.
"""

import argparse
import math
from typing import Dict, List

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from scipy.stats import norm


def black_scholes_call(
    S: float, K: float, T: float, r: float, sigma: float
) -> Dict[str, float]:
    """
    Calculate Black-Scholes call option price and Greeks.

    Parameters:
    -----------
    S : float
        Current spot price of the underlying asset
    K : float
        Strike price of the option
    T : float
        Time to maturity (in years)
    r : float
        Risk-free interest rate (as decimal, e.g., 0.05 for 5%)
    sigma : float
        Volatility of the underlying asset (as decimal, e.g., 0.2 for 20%)

    Returns:
    --------
    dict
        Dictionary containing:
        - price: Call option price
        - delta: Sensitivity to underlying price change
        - gamma: Rate of change of delta
        - vega: Sensitivity to volatility change (per 1% change)
        - theta: Time decay (per day)
        - rho: Sensitivity to interest rate change (per 1% change)
        - d1, d2: Intermediate calculations
    """

    # Calculate d1 and d2
    d1 = (math.log(S / K) + (r + 0.5 * sigma**2) * T) / (sigma * math.sqrt(T))
    d2 = d1 - sigma * math.sqrt(T)

    # Standard normal CDF and PDF
    N_d1 = norm.cdf(d1)
    N_d2 = norm.cdf(d2)
    phi_d1 = norm.pdf(d1)

    # Call option price
    call_price = S * N_d1 - K * math.exp(-r * T) * N_d2

    # Greeks
    delta = N_d1
    gamma = phi_d1 / (S * sigma * math.sqrt(T))
    vega = S * phi_d1 * math.sqrt(T) / 100  # Divided by 100 for 1% change
    theta = (
        -(S * phi_d1 * sigma) / (2 * math.sqrt(T)) - r * K * math.exp(-r * T) * N_d2
    ) / 365  # Per day
    rho = K * T * math.exp(-r * T) * N_d2 / 100  # Divided by 100 for 1% change

    return {
        "price": call_price,
        # 'delta': delta,
        # 'gamma': gamma,
        # 'vega': vega,
        # 'theta': theta,
        # 'rho': rho,
        "d1": d1,
        "d2": d2,
    }


def export_to_excel(
    params: Dict[str, any], results_list: List[Dict[str, float]], filename: str
) -> None:
    """
    Export Black-Scholes calculation results to a formatted Excel file.

    Parameters:
    -----------
    params : dict
        Input parameters (S, K, T_values, r, sigma, notional)
    results_list : list of dict
        List of calculation results from black_scholes_call() for each time value
    filename : str
        Output Excel filename
    """

    wb = Workbook()
    ws = wb.active
    ws.title = "Black-Scholes Results"

    # Define styles
    header_font = Font(bold=True, size=12)
    section_font = Font(bold=True, size=11)

    row = 1

    # Title
    ws.cell(row=row, column=1, value="Black-Scholes Call Option Pricing")
    ws.cell(row=row, column=1).font = Font(bold=True, size=14)
    row += 2

    # Input Parameters Section
    ws.cell(row=row, column=1, value="Input Parameters")
    ws.cell(row=row, column=1).font = section_font
    row += 1

    ws.cell(row=row, column=1, value="Spot Price (S)")
    ws.cell(row=row, column=2, value=params["S"])
    ws.cell(row=row, column=2).number_format = "0.00"
    row += 1

    ws.cell(row=row, column=1, value="Strike Price (K)")
    ws.cell(row=row, column=2, value=params["K"])
    ws.cell(row=row, column=2).number_format = "0.00"
    row += 1

    ws.cell(row=row, column=1, value="Risk-Free Rate (r)")
    ws.cell(row=row, column=2, value=params["r"])
    ws.cell(row=row, column=2).number_format = "0.00%"
    row += 1

    ws.cell(row=row, column=1, value="Volatility (σ)")
    ws.cell(row=row, column=2, value=params["sigma"])
    ws.cell(row=row, column=2).number_format = "0.00%"
    row += 1

    ws.cell(row=row, column=1, value="Notional")
    ws.cell(row=row, column=2, value=params["notional"])
    ws.cell(row=row, column=2).number_format = "#,##0.00"
    row += 2

    # Results Section - Table format
    ws.cell(row=row, column=1, value="Results")
    ws.cell(row=row, column=1).font = section_font
    row += 1

    # Table headers
    ws.cell(row=row, column=1, value="Time to Maturity (Years)")
    ws.cell(row=row, column=1).font = header_font
    ws.cell(row=row, column=2, value="Option Price (per unit)")
    ws.cell(row=row, column=2).font = header_font
    ws.cell(row=row, column=3, value="Contract Value (Notional)")
    ws.cell(row=row, column=3).font = header_font
    ws.cell(row=row, column=4, value="d1")
    ws.cell(row=row, column=4).font = header_font
    ws.cell(row=row, column=5, value="d2")
    ws.cell(row=row, column=5).font = header_font
    row += 1

    # Data rows
    for i, result in enumerate(results_list):
        ws.cell(row=row, column=1, value=params["T_values"][i])
        ws.cell(row=row, column=1).number_format = "0.0000"

        ws.cell(row=row, column=2, value=result["price"])
        ws.cell(row=row, column=2).number_format = "0.0000"

        ws.cell(row=row, column=3, value=result["price"] * params["notional"])
        ws.cell(row=row, column=3).number_format = "#,##0.00"
        ws.cell(row=row, column=3).font = Font(bold=True)

        ws.cell(row=row, column=4, value=result["d1"])
        ws.cell(row=row, column=4).number_format = "0.0000"

        ws.cell(row=row, column=5, value=result["d2"])
        ws.cell(row=row, column=5).number_format = "0.0000"

        row += 1

    # Auto-adjust column widths
    ws.column_dimensions["A"].width = 25
    ws.column_dimensions["B"].width = 25
    ws.column_dimensions["C"].width = 30
    ws.column_dimensions["D"].width = 15
    ws.column_dimensions["E"].width = 15

    # Save workbook
    wb.save(filename)
    print(f"Results exported to {filename}")


def main():
    """Main function to parse arguments and execute calculations."""

    parser = argparse.ArgumentParser(
        description="Calculate Black-Scholes call option price and Greeks",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  %(prog)s --spot 100 --strike 100 --time 1 --rate 0.05 --volatility 0.2
  %(prog)s -S 150 -K 145 -T 0.5 -r 0.03 -v 0.25 -n 1000000 -o my_output.xlsx
  %(prog)s -S 100 -K 100 -T 0.25,0.5,1.0,2.0 -r 0.05 -v 0.2 -n 10000
        """,
    )

    parser.add_argument(
        "-S",
        "--spot",
        type=float,
        required=True,
        help="Spot price of the underlying asset",
    )
    parser.add_argument(
        "-K", "--strike", type=float, required=True, help="Strike price of the option"
    )
    parser.add_argument(
        "-T",
        "--time",
        type=str,
        required=True,
        help="Time to maturity in years. Single value (e.g., 1.0) or comma-separated list (e.g., 0.25,0.5,1.0,2.0)",
    )
    parser.add_argument(
        "-r",
        "--rate",
        type=float,
        required=True,
        help="Risk-free interest rate as decimal (e.g., 0.05 for 5%%)",
    )
    parser.add_argument(
        "-v",
        "--volatility",
        type=float,
        required=True,
        help="Volatility as decimal (e.g., 0.2 for 20%%)",
    )
    parser.add_argument(
        "-n",
        "--notional",
        type=float,
        default=1.0,
        help="Notional value of the contract (default: 1.0)",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=str,
        default="black_scholes_output.xlsx",
        help="Output Excel filename (default: black_scholes_output.xlsx)",
    )

    args = parser.parse_args()

    # Validate inputs
    if args.spot <= 0:
        parser.error("Spot price must be positive")
    if args.strike <= 0:
        parser.error("Strike price must be positive")
    if args.volatility <= 0:
        parser.error("Volatility must be positive")
    if args.notional <= 0:
        parser.error("Notional must be positive")

    # Parse time values (can be single value or comma-separated list)
    try:
        time_values = [float(t.strip()) for t in args.time.split(",")]
    except ValueError:
        parser.error("Time values must be numeric. Use format: 1.0 or 0.25,0.5,1.0")

    # Validate time values
    for t in time_values:
        if t <= 0:
            parser.error("All time values must be positive")

    # Prepare parameters
    params = {
        "S": args.spot,
        "K": args.strike,
        "T_values": time_values,
        "r": args.rate,
        "sigma": args.volatility,
        "notional": args.notional,
    }

    # Calculate Black-Scholes for each time value
    print("\nCalculating Black-Scholes call option prices...")
    results_list = []

    for T in time_values:
        result = black_scholes_call(
            S=args.spot, K=args.strike, T=T, r=args.rate, sigma=args.volatility
        )
        results_list.append(result)

    # Display results
    print(f"\n{'Time (years)':<15} {'Option Price':<15} {'Contract Value':<20}")
    print("-" * 50)
    for i, (T, result) in enumerate(zip(time_values, results_list)):
        contract_value = result["price"] * args.notional
        print(f"{T:<15.4f} {result['price']:<15.4f} {contract_value:<20,.2f}")

    # Export to Excel
    print(f"\nExporting results to Excel...")
    export_to_excel(params, results_list, args.output)
    print("Done!")


if __name__ == "__main__":
    main()
