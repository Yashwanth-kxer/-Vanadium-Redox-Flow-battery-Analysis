import re
from io import BytesIO
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt

# Values transcribed from the user's Nafion 117 reference tables.
# Capacity and efficiency SD values are cycle-wise values transcribed from
# the supplied Nafion 117 reference tables. Error bars use symmetric +/- SD.
NAFION_117 = pd.DataFrame({
    "Cycle": list(range(1, 16)),
    "Discharging Capacity (Ah)": [1.60,1.58,1.57,1.55,1.53,1.50,1.48,1.46,1.43,1.40,1.38,1.35,1.33,1.31,1.29],
    "Capacity SD (Ah)": [0.05,0.07,0.08,0.09,0.11,0.13,0.14,0.16,0.17,0.18,0.18,0.19,0.20,0.21,0.21],
    "EE (%)": [69.01,68.93,68.85,68.69,68.60,68.46,68.35,68.21,67.97,67.66,67.83,67.51,67.58,67.34,67.19],
    "CE (%)": [97.10,97.15,97.23,97.17,97.23,97.26,97.31,97.36,97.25,97.07,97.54,97.35,97.70,97.59,97.63],
    "VE (%)": [71.07,70.95,70.82,70.69,70.56,70.39,70.24,70.07,69.90,69.72,69.54,69.36,69.17,69.01,68.83],
})
NAFION_EFFICIENCY_SD = {
    "EE (%)": [
        1.42, 1.43, 1.52, 1.68, 1.71,
        1.86, 1.97, 2.08, 2.05, 2.07,
        2.31, 2.26, 2.56, 2.43, 2.46,
    ],
    "CE (%)": [
        0.25, 0.27, 0.34, 0.25, 0.28,
        0.29, 0.24, 0.31, 0.44, 0.71,
        0.26, 0.56, 0.06, 0.40, 0.42,
    ],
    "VE (%)": [
        1.36, 1.51, 1.62, 1.73, 1.86,
        1.99, 2.10, 2.20, 2.32, 2.42,
        2.50, 2.57, 2.62, 2.70, 2.77,
    ],
}

def _find_channel_sheet(xls):
    for name in xls.sheet_names:
        if name.lower().startswith("channel-"):
            return name
    raise ValueError("No Channel-* sheet was found in the uploaded workbook.")

def _integrate(y, x):
    # np.trapezoid is available in current NumPy; trapz fallback supports older installs.
    fn = getattr(np, "trapezoid", None) or getattr(np, "trapz", None)
    if fn is None:
        raise RuntimeError("Your NumPy installation has no trapezoidal integration function. Upgrade NumPy.")
    return float(fn(y, x=x))

def process_raw_file(
    file_bytes,
    electrolyte_volume_ml=80.0,
    charge_steps=None,
    discharge_steps=None
):

    xls = pd.ExcelFile(BytesIO(file_bytes))

    sheet = next(
        (s for s in xls.sheet_names
         if s.lower().startswith("channel-")),
        None
    )

    if sheet is None:
        raise ValueError("No Channel-* sheet found.")

    df = pd.read_excel(xls, sheet_name=sheet)

    required = [
        "Cycle Index",
        "Step Index",
        "Test Time (s)",
        "Current (A)",
        "Voltage (V)"
    ]

    missing = [c for c in required if c not in df.columns]

    if missing:
        raise ValueError(f"Missing columns: {missing}")

    df = df[required].copy()

    for col in required:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    df = df.dropna(subset=required)

    # Positive current = charging
    # Negative current = discharging

    electrolyte_volume_L = electrolyte_volume_ml / 1000.0
    rows = []

    for cycle, g in df.groupby("Cycle Index"):

        g = g.sort_values("Test Time (s)")

        t = g["Test Time (s)"].to_numpy(dtype=float)
        current = g["Current (A)"].to_numpy(dtype=float)
        voltage = g["Voltage (V)"].to_numpy(dtype=float)

        if len(t) < 2:
            continue

        if np.any(np.diff(t) < 0):
            raise ValueError(
                f"Invalid time sequence in cycle {cycle}"
            )

        # Separate charging and discharging current
        charging_current = np.maximum(current, 0)
        discharging_current = np.maximum(-current, 0)

        # Instantaneous electrical power
        power = voltage * current

        charging_power = np.maximum(power, 0)
        discharging_power = np.maximum(-power, 0)

        # Integrate current and power
        Q_charge = _integrate(charging_current, t) / 3600
        Q_discharge = _integrate(discharging_current, t) / 3600

        E_charge = _integrate(charging_power, t) / 3600
        E_discharge = _integrate(discharging_power, t) / 3600

        # Calculate efficiencies
        EE = (
            E_discharge / E_charge * 100
            if E_charge > 0 else np.nan
        )

        CE = (
            Q_discharge / Q_charge * 100
            if Q_charge > 0 else np.nan
        )
        VE = (EE / CE) * 100 if (pd.notna(CE) and CE > 0) else np.nan

        charge_per_L = Q_charge / electrolyte_volume_L
        discharge_per_L = Q_discharge / electrolyte_volume_L

        charge_energy_per_L = E_charge / electrolyte_volume_L
        discharge_energy_per_L = E_discharge / electrolyte_volume_L

        rows.append({
            "Cycle": int(cycle),
            "Charging Capacity (Ah)": Q_charge,
            "Discharging Capacity (Ah)": Q_discharge,
            "Charge Energy (Wh)": E_charge,
            "Discharge Energy (Wh)": E_discharge,
            "Charge Capacity (Ah/L)": charge_per_L,
            "Discharge Capacity (Ah/L)": discharge_per_L,
            "Charge Energy (Wh/L)": charge_energy_per_L,
            "Discharge Energy (Wh/L)": discharge_energy_per_L,
            "EE (%)": EE,
            "CE (%)": CE,
            "VE (%)": VE,
        })

    if not rows:
        raise ValueError("No valid battery cycles found.")

    summary = pd.DataFrame(rows)

    # Identify step IDs for diagnostic display only
    charge_ids = sorted(
        df.loc[df["Current (A)"] > 0, "Step Index"].unique().tolist()
    )

    discharge_ids = sorted(
        df.loc[df["Current (A)"] < 0, "Step Index"].unique().tolist()
    )

    return {
        "summary": summary,
        "source_sheet": sheet,
        "charge_steps": charge_ids,
        "discharge_steps": discharge_ids,
        "suggested_code": str(sheet)
    }

def _fit_line(ax, x, y, color):
    x = np.asarray(x, dtype=float)
    y = np.asarray(y, dtype=float)
    mask = np.isfinite(x) & np.isfinite(y)
    x, y = x[mask], y[mask]

    if len(x) < 2:
        return None

    slope, intercept = np.polyfit(x, y, 1)
    pred = slope * x + intercept
    ss_res = float(np.sum((y - pred) ** 2))
    ss_tot = float(np.sum((y - np.mean(y)) ** 2))
    r2 = 1 - ss_res / ss_tot if ss_tot else 1.0
    xx = np.linspace(float(np.min(x)), float(np.max(x)), 100)
    ax.plot(xx, slope * xx + intercept, linestyle=":", color=color, lw=1.5)
    return f"y = {slope:.4f}x + {intercept:.4f}\nR² = {r2:.4f}"


def _plot_metric(
    ax,
    sample,
    metric,
    ylabel,
    sample_name="Uploaded sample",
    sample_color="#D9A300",
    nafion_color="#D66B36",
    show_nafion_error=True
):
    # Uploaded raw sample
# Exclude initial formation/conditioning cycle from graph
    sample_graph = sample[sample["Cycle"] > 1].copy()

    x = sample_graph["Cycle"].to_numpy(float)
    y = sample_graph[metric].to_numpy(float)

# Plot sample from Cycle 2 onwards
    if len(x) >= 2:

        ax.plot(
            x, y,
            "o",
            ms=5,
            color=sample_color,
            label=sample_name,
            zorder=4
    )

        # Regression excludes Cycle 1
        sample_eq = _fit_line(
            ax, x, y, sample_color
    )

    else:
        sample_eq = None

    # Nafion reference, limited to available cycle values
    ref = NAFION_117
    nx = ref["Cycle"].to_numpy(float)
    ny = ref[metric].to_numpy(float)
    if show_nafion_error:
        if metric == "Discharging Capacity (Ah)":
            err = ref["Capacity SD (Ah)"].to_numpy(float)
        else:
            err = np.asarray(NAFION_EFFICIENCY_SD[metric], dtype=float)

        if len(err) != len(ny):
            raise ValueError(f"Nafion SD length mismatch for {metric}")

        ax.errorbar(
            nx, ny, yerr=err, fmt="o", ms=4, capsize=3,
            elinewidth=0.9, color=nafion_color,
            label="Nafion 117", zorder=3
        )
    else:
        ax.plot(
            nx, ny, "o", ms=4, color=nafion_color,
            label="Nafion 117", zorder=3
        )

    nafion_eq = _fit_line(ax, nx, ny, nafion_color)
    ax.set_title(ylabel, fontsize=10, fontweight="bold")
    ax.set_xlabel("Cycle Number")
    ax.set_ylabel(ylabel)
    ax.grid(True, alpha=.25)
    ax.legend(loc="best", frameon=False, fontsize=8)
    

    # Automatically scale graph according to plotted data

    ax.relim()
    ax.autoscale_view()

# Keep cycle numbering readable
    ax.set_xlim(left=0)

# Add breathing space around plotted values
    ax.margins(x=0.05, y=0.12)

    # Compact coloured regression labels in upper-right, similar to the reference report.
    labels = [(sample_eq, sample_color), (nafion_eq, nafion_color)]
    for idx, (label, color) in enumerate(labels):
        if label:
            ax.text(
                .985, .97 - idx * .135, label,
                transform=ax.transAxes, ha="right", va="top",
                fontsize=7.1,
                bbox=dict(boxstyle="square,pad=.25", facecolor=color, alpha=.22, edgecolor="none")
            )

def build_comparison_figures(
    summary,
    show_nafion_error=True,
    sample_name="Uploaded sample"
):
    plt.rcParams.update({"font.family": "Arial", "font.size": 9})

    # Match the supplied report: two stacked wide graphs per page.
    page1, axes1 = plt.subplots(2, 1, figsize=(8.27, 11.69))
    _plot_metric(
        axes1[0],
        summary,
        "Discharging Capacity (Ah)",
        "Discharge Capacity (Ah)",
        sample_name=sample_name,
        show_nafion_error=show_nafion_error
    )
    _plot_metric(
        axes1[1],
        summary,
        "EE (%)",
        "Energy Efficiency (%)",
        sample_name=sample_name,
        show_nafion_error=show_nafion_error
    )
    page1.suptitle(
        f"{sample_name} vs Nafion 117",
        fontsize=15,
        fontweight="bold"
    )
    page1.tight_layout(pad=3.0, rect=[0, 0, 1, 0.96])

    page2, axes2 = plt.subplots(2, 1, figsize=(8.27, 11.69))
    _plot_metric(
        axes2[0],
        summary,
        "CE (%)",
        "Coulombic Efficiency (%)",
        sample_name=sample_name,
        show_nafion_error=show_nafion_error
    )
    _plot_metric(
        axes2[1],
        summary,
        "VE (%)",
        "Voltaic Efficiency (%)",
        sample_name=sample_name,
        show_nafion_error=show_nafion_error
    )
    page2.suptitle(
        f"{sample_name} vs Nafion 117",
        fontsize=15,
        fontweight="bold"
    )
    page2.tight_layout(pad=3.0, rect=[0, 0, 1, 0.96])

    return [page1, page2]