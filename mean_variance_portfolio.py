"""Mean-variance portfolio optimization with an out-of-sample test and a Word report."""

from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, field
from datetime import datetime, timezone
from io import BytesIO
from pathlib import Path
from types import MappingProxyType

import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph
from matplotlib.axes import Axes
from matplotlib.container import BarContainer
from matplotlib.figure import Figure
from matplotlib.patches import Patch
from matplotlib.ticker import FuncFormatter, LogLocator, NullFormatter, PercentFormatter
from scipy.optimize import minimize
from skfolio.datasets import load_sp500_dataset, load_sp500_index


@dataclass(frozen=True)
class Config:
    author: str = "YOUR NAME"
    title: str = "Mean-Variance Portfolio Optimization"
    folder: Path = Path(__file__).resolve().parent
    prices_file: str = "prices.csv"
    report_file: str = "Mean_Variance_Portfolio_Report.docx"

    tickers: tuple[str, ...] = (
        "AAPL", "MSFT", "JPM", "JNJ", "UNH", "PG", "KO", "HD", "XOM", "GE",
    )
    benchmark_column: str = "SP500"
    data_start: str = "2009-12-31"
    estimation_start: str = "2010-01-01"
    estimation_end: str = "2017-12-31"
    test_start: str = "2018-01-01"
    test_end: str = "2022-12-31"

    trading_days: int = 252
    risk_free_rate: float = 0.01
    tail_probability: float = 0.05

    solver_tolerance: float = 1e-12
    solver_iterations: int = 1000
    closed_form_tolerance: float = 1e-3
    sum_tolerance: float = 1e-8
    holding_threshold: float = 5e-4
    frontier_points: int = 150
    random_portfolios: int = 4000

    bootstrap_block: int = 21
    bootstrap_samples: int = 3000
    bootstrap_confidence: float = 0.95
    seed: int = 42

    equal_weight: str = "Equal weight"
    min_variance: str = "Min variance"
    max_sharpe: str = "Max Sharpe"
    benchmark: str = "S&P 500 (price)"
    colors: Mapping[str, str] = field(
        default_factory=lambda: MappingProxyType({
            "Equal weight": "#257de0",
            "Min variance": "#00b894",
            "Max Sharpe": "#f47230",
            "S&P 500 (price)": "#8a8a8a",
        })
    )
    ink_color: str = "#2b2f36"
    grid_color: str = "#e6e6e6"
    cloud_color: str = "#d3d7dd"
    heatmap_colors: str = "Blues"
    pale_alpha: float = 0.4
    fill_alpha: float = 0.25

    chart_fonts: tuple[str, ...] = ("Calibri", "Arial", "DejaVu Sans")
    chart_font_size: float = 9.5
    small_font_size: float = 8.5
    chart_title_size: float = 11
    chart_dpi: int = 220
    line_width: float = 1.5
    bar_width: float = 0.42
    label_offset: float = 5
    label_clearance: tuple[float, float] = (0.02, 0.015)
    cloud_marker: float = 4
    stock_marker: float = 22
    portfolio_marker: float = 85
    stock_tick_years: int = 5
    chart_width: float = 6.3
    chart_heights: Mapping[str, float] = field(
        default_factory=lambda: MappingProxyType({
            "stock growth": 3.4,
            "correlations": 3.7,
            "frontier": 4.2,
            "weights": 3.0,
            "risk": 3.9,
            "lines": 3.1,
            "drawdowns": 3.3,
            "sharpe": 3.0,
        })
    )
    axis_headroom: float = 1.2

    body_font: str = "Calibri"
    math_font: str = "Cambria Math"
    body_size: float = 11
    table_size: float = 9.5
    title_size: float = 24
    subtitle_size: float = 13
    heading_size: float = 15
    page_width_cm: float = 21.0
    page_height_cm: float = 29.7
    margin_cm: float = 2.5
    first_column_cm: float = 3.0
    paragraph_spacing: float = 7
    heading_spacing: float = 14
    line_spacing: float = 1.1
    cell_spacing: float = 2.0
    header_fill: str = "E9EDF2"
    border_color: str = "BFC5CD"

    metric_formats: Mapping[str, str] = field(
        default_factory=lambda: MappingProxyType({
            "CAGR": "{:.1%}",
            "Volatility": "{:.1%}",
            "Sharpe": "{:.2f}",
            "Sortino": "{:.2f}",
            "Max drawdown": "{:.1%}",
            "1-day VaR 95%": "{:.2%}",
            "1-day CVaR 95%": "{:.2%}",
            "Growth of $1": "{:.2f}",
        })
    )
    key_metrics: tuple[str, ...] = (
        "CAGR", "Volatility", "Sharpe", "Max drawdown", "Growth of $1",
    )

    @property
    def portfolios(self) -> tuple[str, ...]:
        return self.equal_weight, self.min_variance, self.max_sharpe

    @property
    def strategies(self) -> tuple[str, ...]:
        return *self.portfolios, self.benchmark

    @property
    def estimation_label(self) -> str:
        return f"{self.estimation_start[:4]}-{self.estimation_end[:4]}"

    @property
    def test_label(self) -> str:
        return f"{self.test_start[:4]}-{self.test_end[:4]}"


CONFIG = Config()


@dataclass(frozen=True)
class Estimates:
    expected_returns: pd.Series
    covariance: pd.DataFrame

    @property
    def volatilities(self) -> pd.Series:
        return pd.Series(np.sqrt(np.diag(self.covariance)), index=self.covariance.index)


@dataclass(frozen=True)
class SharpeInterval:
    difference: float
    lower: float
    upper: float

    @property
    def contains_zero(self) -> bool:
        return self.lower <= 0 <= self.upper


@dataclass(frozen=True)
class Study:
    prices: pd.DataFrame
    estimation_returns: pd.DataFrame
    estimates: Estimates
    weights: pd.DataFrame
    risk_contributions: pd.DataFrame
    frontier: pd.DataFrame
    test_returns: pd.DataFrame
    estimation_metrics: pd.DataFrame
    test_metrics: pd.DataFrame
    interval: SharpeInterval


def build_price_file(path: Path) -> None:
    stocks = load_sp500_dataset()[list(CONFIG.tickers)]
    index = load_sp500_index()[[CONFIG.benchmark_column]]
    prices = stocks.join(index, how="inner").loc[CONFIG.data_start:]
    prices.to_csv(path, index_label="Date")


def validate_prices(prices: pd.DataFrame) -> None:
    if prices.isna().any(axis=None):
        raise ValueError("Price data contains missing values.")
    if not (prices.index.is_monotonic_increasing and prices.index.is_unique):
        raise ValueError("Price dates must be sorted and unique.")
    if not (prices > 0).all(axis=None):
        raise ValueError("All prices must be positive.")


def load_prices() -> pd.DataFrame:
    path = CONFIG.folder / CONFIG.prices_file
    if not path.exists():
        build_price_file(path)
    prices = pd.read_csv(path, index_col="Date", parse_dates=True)
    prices = prices[[*CONFIG.tickers, CONFIG.benchmark_column]]
    validate_prices(prices)
    return prices


def split_periods(returns: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    estimation = returns.loc[CONFIG.estimation_start:CONFIG.estimation_end]
    test = returns.loc[CONFIG.test_start:CONFIG.test_end]
    if estimation.empty or test.empty:
        raise ValueError("The estimation and test periods must both contain data.")
    if estimation.index.max() >= test.index.min():
        raise ValueError("The estimation and test periods overlap.")
    return estimation, test


def estimate_inputs(stock_returns: pd.DataFrame) -> Estimates:
    return Estimates(
        expected_returns=stock_returns.mean() * CONFIG.trading_days,
        covariance=stock_returns.cov() * CONFIG.trading_days,
    )


def solve_weights(
    objective: Callable[[np.ndarray], float],
    gradient: Callable[[np.ndarray], np.ndarray],
    start: np.ndarray,
    long_only: bool = True,
    extra_constraints: Sequence[dict] = (),
) -> np.ndarray:
    fully_invested = {
        "type": "eq",
        "fun": lambda w: w.sum() - 1,
        "jac": np.ones_like,
    }
    result = minimize(
        objective,
        start,
        jac=gradient,
        method="SLSQP",
        bounds=[(0, 1)] * len(start) if long_only else None,
        constraints=[fully_invested, *extra_constraints],
        options={"ftol": CONFIG.solver_tolerance, "maxiter": CONFIG.solver_iterations},
    )
    if not result.success:
        raise RuntimeError(f"Optimizer did not converge: {result.message}")
    return result.x


def equal_weights(asset_count: int) -> np.ndarray:
    return np.full(asset_count, 1 / asset_count)


def minimize_variance(
    covariance: np.ndarray,
    long_only: bool = True,
    start: np.ndarray | None = None,
    extra_constraints: Sequence[dict] = (),
) -> np.ndarray:
    return solve_weights(
        lambda w: w @ covariance @ w,
        lambda w: 2 * covariance @ w,
        equal_weights(len(covariance)) if start is None else start,
        long_only,
        extra_constraints,
    )


def maximize_sharpe(
    excess_returns: np.ndarray, covariance: np.ndarray, long_only: bool = True
) -> np.ndarray:
    def negative_sharpe(w: np.ndarray) -> float:
        return -(w @ excess_returns) / np.sqrt(w @ covariance @ w)

    def gradient(w: np.ndarray) -> np.ndarray:
        volatility = np.sqrt(w @ covariance @ w)
        variance_term = (w @ excess_returns) * (covariance @ w) / volatility**3
        return variance_term - excess_returns / volatility

    return solve_weights(negative_sharpe, gradient, equal_weights(len(covariance)), long_only)


def check_closed_form(estimates: Estimates) -> None:
    covariance = estimates.covariance.to_numpy()
    excess = estimates.expected_returns.to_numpy() - CONFIG.risk_free_rate
    min_variance = minimize_variance(covariance, long_only=False)
    tangency = maximize_sharpe(excess, covariance, long_only=False)
    cases = {
        CONFIG.min_variance: (min_variance, np.ones_like(excess)),
        CONFIG.max_sharpe: (tangency, excess),
    }
    for name, (numerical, direction) in cases.items():
        analytical = np.linalg.solve(covariance, direction)
        analytical /= analytical.sum()
        if np.abs(numerical - analytical).max() > CONFIG.closed_form_tolerance:
            raise ValueError(f"{name}: optimizer does not match the closed-form weights.")


def check_weights(weights: pd.DataFrame) -> None:
    if not np.allclose(weights.sum(), 1, rtol=0, atol=CONFIG.sum_tolerance):
        raise ValueError("Portfolio weights do not sum to 1.")
    if (weights < 0).any(axis=None):
        raise ValueError("Portfolio weights must be non-negative.")


def optimize_portfolios(estimates: Estimates) -> pd.DataFrame:
    covariance = estimates.covariance.to_numpy()
    excess = estimates.expected_returns.to_numpy() - CONFIG.risk_free_rate
    weights = pd.DataFrame(
        {
            CONFIG.equal_weight: equal_weights(len(excess)),
            CONFIG.min_variance: minimize_variance(covariance),
            CONFIG.max_sharpe: maximize_sharpe(excess, covariance),
        },
        index=estimates.expected_returns.index,
    )
    check_weights(weights)
    return weights


def compute_risk_contributions(weights: pd.DataFrame, covariance: pd.DataFrame) -> pd.DataFrame:
    contributions = weights * (covariance @ weights)
    contributions /= contributions.sum()
    if not np.allclose(contributions.sum(), 1, rtol=0, atol=CONFIG.sum_tolerance):
        raise ValueError("Risk contributions do not sum to 1.")
    return contributions


def portfolio_statistics(weights: pd.DataFrame, estimates: Estimates) -> pd.DataFrame:
    expected = weights.T @ estimates.expected_returns
    volatility = np.sqrt((weights * (estimates.covariance @ weights)).sum())
    return pd.DataFrame({
        "Expected return": expected,
        "Volatility": volatility,
        "Sharpe": (expected - CONFIG.risk_free_rate) / volatility,
    })


def compute_frontier(estimates: Estimates, min_variance_weights: pd.Series) -> pd.DataFrame:
    expected = estimates.expected_returns.to_numpy()
    covariance = estimates.covariance.to_numpy()
    lowest = min_variance_weights.to_numpy()
    highest = np.eye(len(expected))[expected.argmax()]
    rows = []
    for step in np.linspace(0, 1, CONFIG.frontier_points):
        # This mix hits the target return exactly, so every start is feasible.
        start = (1 - step) * lowest + step * highest
        target = start @ expected
        on_target = {
            "type": "eq",
            "fun": lambda w, target=target: w @ expected - target,
            "jac": lambda w: expected,
        }
        weights = minimize_variance(covariance, start=start, extra_constraints=[on_target])
        rows.append((np.sqrt(weights @ covariance @ weights), target))
    return pd.DataFrame(rows, columns=["Volatility", "Expected return"])


def backtest_portfolio(stock_returns: pd.DataFrame, weights: pd.Series) -> pd.Series:
    months = stock_returns.index.to_period("M")
    value = (1 + stock_returns).groupby(months).cumprod() @ weights
    previous_value = value.groupby(months).shift(1).fillna(1.0)
    return value / previous_value - 1


def backtest_strategies(returns: pd.DataFrame, weights: pd.DataFrame) -> pd.DataFrame:
    stock_returns = returns[weights.index]
    results = {name: backtest_portfolio(stock_returns, weights[name]) for name in weights}
    results[CONFIG.benchmark] = returns[CONFIG.benchmark_column]
    return pd.DataFrame(results)


def sharpe_ratio(
    returns: pd.DataFrame | np.ndarray, axis: int = 0
) -> pd.Series | np.ndarray:
    excess = returns - CONFIG.risk_free_rate / CONFIG.trading_days
    return excess.mean(axis=axis) / returns.std(axis=axis, ddof=1) * np.sqrt(CONFIG.trading_days)


def sortino_ratio(returns: pd.DataFrame) -> pd.Series:
    excess = returns - CONFIG.risk_free_rate / CONFIG.trading_days
    downside_deviation = np.sqrt((excess.clip(upper=0) ** 2).mean())
    return excess.mean() / downside_deviation * np.sqrt(CONFIG.trading_days)


def compute_drawdowns(returns: pd.DataFrame) -> pd.DataFrame:
    wealth = (1 + returns).cumprod()
    return wealth / wealth.cummax().clip(lower=1) - 1


def compute_metrics(returns: pd.DataFrame) -> pd.DataFrame:
    growth = (1 + returns).prod()
    tail_return = returns.quantile(CONFIG.tail_probability)
    return pd.DataFrame({
        "CAGR": growth ** (CONFIG.trading_days / len(returns)) - 1,
        "Volatility": returns.std() * np.sqrt(CONFIG.trading_days),
        "Sharpe": sharpe_ratio(returns),
        "Sortino": sortino_ratio(returns),
        "Max drawdown": compute_drawdowns(returns).min(),
        "1-day VaR 95%": -tail_return,
        "1-day CVaR 95%": -returns[returns <= tail_return].mean(),
        "Growth of $1": growth,
    })


def lower_correlations(returns: pd.DataFrame) -> pd.DataFrame:
    correlations = returns.corr()
    return correlations.where(np.tril(np.ones(correlations.shape, dtype=bool), k=-1))


def bootstrap_sharpe_difference(returns: pd.DataFrame) -> SharpeInterval:
    pair = returns[[CONFIG.max_sharpe, CONFIG.equal_weight]].to_numpy()
    day_count = len(pair)
    block_count = int(np.ceil(day_count / CONFIG.bootstrap_block))
    generator = np.random.default_rng(CONFIG.seed)
    starts = generator.integers(day_count, size=(CONFIG.bootstrap_samples, block_count, 1))
    days = (starts + np.arange(CONFIG.bootstrap_block)) % day_count
    days = days.reshape(CONFIG.bootstrap_samples, -1)[:, :day_count]
    sampled = sharpe_ratio(pair[days], axis=1)
    tail = (1 - CONFIG.bootstrap_confidence) / 2
    lower, upper = np.quantile(sampled[:, 0] - sampled[:, 1], [tail, 1 - tail])
    observed = sharpe_ratio(pair)
    return SharpeInterval(float(observed[0] - observed[1]), float(lower), float(upper))


def apply_chart_style() -> None:
    plt.switch_backend("Agg")
    plt.rcParams.update({
        "font.family": list(CONFIG.chart_fonts),
        "font.size": CONFIG.chart_font_size,
        "axes.titlesize": CONFIG.chart_font_size,
        "axes.titleweight": "bold",
        "figure.titlesize": CONFIG.chart_title_size,
        "figure.titleweight": "bold",
        "figure.constrained_layout.use": True,
        "figure.facecolor": "white",
        "axes.facecolor": "white",
        "axes.edgecolor": CONFIG.ink_color,
        "axes.labelcolor": CONFIG.ink_color,
        "text.color": CONFIG.ink_color,
        "xtick.color": CONFIG.ink_color,
        "ytick.color": CONFIG.ink_color,
        "axes.spines.top": False,
        "axes.spines.right": False,
        "axes.grid": True,
        "axes.axisbelow": True,
        "grid.color": CONFIG.grid_color,
        "grid.linestyle": "-",
        "lines.linewidth": CONFIG.line_width,
        "legend.frameon": False,
        "savefig.dpi": CONFIG.chart_dpi,
    })


def format_dollars(value: float, _position: int | None = None) -> str:
    return f"${value:g}"


def new_figure(
    title: str, chart: str, rows: int = 1, columns: int = 1, shared: bool = False
) -> tuple[Figure, Axes | np.ndarray]:
    size = (CONFIG.chart_width, CONFIG.chart_heights[chart])
    figure, axes = plt.subplots(rows, columns, figsize=size, sharex=shared, sharey=shared)
    figure.suptitle(title)
    return figure, axes


def plot_stock_growth(study: Study) -> Figure:
    prices = study.prices[list(CONFIG.tickers)]
    growth = prices / prices.iloc[0]
    figure, axes = new_figure("Growth of $1 by stock", "stock growth", 2, 5, shared=True)
    for ax, ticker in zip(axes.flat, growth):
        ax.plot(growth[ticker], color=CONFIG.ink_color)
        ax.set_title(ticker)
        ax.set_yscale("log")
        ax.yaxis.set_major_locator(LogLocator(subs=(1, 2, 5)))
        ax.yaxis.set_major_formatter(FuncFormatter(format_dollars))
        ax.yaxis.set_minor_formatter(NullFormatter())
        ax.xaxis.set_major_locator(mdates.YearLocator(CONFIG.stock_tick_years))
        ax.xaxis.set_major_formatter(mdates.DateFormatter("%Y"))
    figure.supylabel("Value of $1 (log scale)", fontsize=CONFIG.chart_font_size)
    return figure


def plot_correlations(study: Study) -> Figure:
    lower = lower_correlations(study.estimation_returns[list(CONFIG.tickers)]).iloc[1:, :-1]
    figure, ax = new_figure("Correlation of daily returns", "correlations")
    image = ax.imshow(lower, cmap=CONFIG.heatmap_colors, vmin=0, vmax=1, aspect="auto")
    for (row, column), value in np.ndenumerate(lower.to_numpy()):
        if np.isfinite(value):
            color = "white" if value > image.norm.vmax / 2 else CONFIG.ink_color
            ax.text(column, row, f"{value:.2f}", ha="center", va="center", color=color)
    ax.set_xticks(range(lower.shape[1]), lower.columns)
    ax.set_yticks(range(lower.shape[0]), lower.index)
    ax.grid(False)
    ax.spines[:].set_visible(False)
    ax.tick_params(length=0)
    figure.colorbar(image, ax=ax, label="Correlation").outline.set_visible(False)
    return figure


def label_stocks(ax: Axes, volatilities: pd.Series, expected_returns: pd.Series) -> None:
    width, height = CONFIG.label_clearance
    for ticker, x, y in zip(volatilities.index, volatilities, expected_returns):
        blocked = (volatilities.sub(x).between(0, width, inclusive="right")
                   & expected_returns.sub(y).abs().lt(height)).any()
        offset = -CONFIG.label_offset if blocked else CONFIG.label_offset
        ax.annotate(ticker, (x, y), xytext=(offset, 0), textcoords="offset points",
                    ha="right" if blocked else "left", va="center",
                    fontsize=CONFIG.small_font_size)


def plot_frontier(study: Study) -> Figure:
    estimates = study.estimates
    generator = np.random.default_rng(CONFIG.seed)
    random_weights = pd.DataFrame(
        generator.dirichlet(np.ones(len(CONFIG.tickers)), CONFIG.random_portfolios).T,
        index=list(CONFIG.tickers),
    )
    cloud = portfolio_statistics(random_weights, estimates)
    portfolios = portfolio_statistics(study.weights, estimates)
    figure, ax = new_figure("Efficient frontier and capital market line", "frontier")
    ax.scatter(cloud["Volatility"], cloud["Expected return"], s=CONFIG.cloud_marker,
               color=CONFIG.cloud_color, label="Random portfolios")
    ax.plot(study.frontier["Volatility"], study.frontier["Expected return"],
            color=CONFIG.ink_color, label="Efficient frontier")
    line_end = estimates.volatilities.max()
    slope = portfolios.loc[CONFIG.max_sharpe, "Sharpe"]
    ax.plot([0, line_end], [CONFIG.risk_free_rate, CONFIG.risk_free_rate + slope * line_end],
            color=CONFIG.colors[CONFIG.max_sharpe], linestyle="--", label="Capital market line")
    ax.scatter(estimates.volatilities, estimates.expected_returns, s=CONFIG.stock_marker,
               color=CONFIG.ink_color, label="Single stocks", zorder=3)
    label_stocks(ax, estimates.volatilities, estimates.expected_returns)
    for name, row in portfolios.iterrows():
        ax.scatter(row["Volatility"], row["Expected return"], s=CONFIG.portfolio_marker,
                   color=CONFIG.colors[name], edgecolor="white", label=name, zorder=4)
    ax.set_xlim(0, line_end + 2 * CONFIG.label_clearance[0])
    ax.set_ylim(bottom=0)
    ax.set_xlabel("Annual volatility")
    ax.set_ylabel("Expected annual return")
    ax.xaxis.set_major_formatter(PercentFormatter(1, decimals=0))
    ax.yaxis.set_major_formatter(PercentFormatter(1, decimals=0))
    ax.legend(loc="upper left", fontsize=CONFIG.small_font_size)
    return figure


def label_bars(ax: Axes, bars: BarContainer, template: str) -> None:
    ax.bar_label(bars, fmt=lambda value: template.format(value), padding=2,
                 fontsize=CONFIG.small_font_size)


def plot_weights(study: Study) -> Figure:
    figure, axes = new_figure("Portfolio weights", "weights", 1, 3, shared=True)
    for ax, name in zip(axes, CONFIG.portfolios):
        bars = ax.barh(study.weights.index, study.weights[name], color=CONFIG.colors[name])
        label_bars(ax, bars, "{:.1%}")
        ax.set_title(name)
        ax.set_xlabel("Weight")
        ax.xaxis.set_major_formatter(PercentFormatter(1, decimals=0))
        ax.grid(False, axis="y")
    axes[0].set_xlim(0, study.weights.max(axis=None) * CONFIG.axis_headroom)
    axes[0].invert_yaxis()
    return figure


def plot_risk_contributions(study: Study) -> Figure:
    names = [CONFIG.min_variance, CONFIG.max_sharpe]
    figure, axes = new_figure("Weight and risk contribution", "risk", 1, 2, shared=True)
    positions = np.arange(len(study.weights))
    half_bar = CONFIG.bar_width / 2
    for ax, name in zip(axes, names):
        color = CONFIG.colors[name]
        weight_bars = ax.barh(positions - half_bar, study.weights[name], CONFIG.bar_width,
                              color=color, alpha=CONFIG.pale_alpha, label="Weight")
        risk_bars = ax.barh(positions + half_bar, study.risk_contributions[name], CONFIG.bar_width,
                            color=color, label="Risk contribution")
        label_bars(ax, weight_bars, "{:.1%}")
        label_bars(ax, risk_bars, "{:.1%}")
        ax.set_yticks(positions, study.weights.index)
        ax.set_title(name)
        ax.set_xlabel("Share of portfolio")
        ax.xaxis.set_major_formatter(PercentFormatter(1, decimals=0))
        ax.grid(False, axis="y")
        ax.legend(loc="lower right")
    largest = max(table[names].max(axis=None)
                  for table in (study.weights, study.risk_contributions))
    axes[0].set_xlim(0, largest * CONFIG.axis_headroom)
    axes[0].invert_yaxis()
    return figure


def plot_strategy_lines(
    data: pd.DataFrame, title: str, axis_label: str, formatter: FuncFormatter | PercentFormatter
) -> Figure:
    figure, ax = new_figure(title, "lines")
    for name in data:
        ax.plot(data[name], color=CONFIG.colors[name], label=name)
    ax.set_ylabel(axis_label)
    ax.yaxis.set_major_formatter(formatter)
    ax.xaxis.set_major_locator(mdates.YearLocator())
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%Y"))
    ax.legend(loc="upper left")
    return figure


def plot_test_growth(study: Study) -> Figure:
    return plot_strategy_lines((1 + study.test_returns).cumprod(),
                               "Growth of $1 in the test period", "Value of $1",
                               FuncFormatter(lambda value, _: f"${value:.2f}"))


def plot_drawdowns(study: Study) -> Figure:
    drawdowns = compute_drawdowns(study.test_returns)
    figure, axes = new_figure("Drawdowns in the test period", "drawdowns", 2, 2, shared=True)
    for ax, name in zip(axes.flat, drawdowns):
        color = CONFIG.colors[name]
        ax.fill_between(drawdowns.index, drawdowns[name], color=color, alpha=CONFIG.fill_alpha,
                        linewidth=0)
        ax.plot(drawdowns[name], color=color, linewidth=CONFIG.line_width / 2)
        ax.set_title(name)
        ax.yaxis.set_major_formatter(PercentFormatter(1, decimals=0))
        ax.xaxis.set_major_locator(mdates.YearLocator())
        ax.xaxis.set_major_formatter(mdates.DateFormatter("%Y"))
    figure.supylabel("Loss from previous peak", fontsize=CONFIG.chart_font_size)
    return figure


def rolling_volatility(returns: pd.DataFrame) -> pd.DataFrame:
    window = CONFIG.trading_days
    return (returns.rolling(window).std() * np.sqrt(window)).dropna()


def plot_rolling_volatility(study: Study) -> Figure:
    return plot_strategy_lines(rolling_volatility(study.test_returns),
                               f"Rolling {CONFIG.trading_days}-day volatility",
                               "Annual volatility", PercentFormatter(1, decimals=0))


def plot_sharpe_comparison(study: Study) -> Figure:
    figure, ax = new_figure("Sharpe ratio by period", "sharpe")
    positions = np.arange(len(CONFIG.strategies))
    colors = [CONFIG.colors[name] for name in CONFIG.strategies]
    half_bar = CONFIG.bar_width / 2
    before = ax.bar(positions - half_bar, study.estimation_metrics["Sharpe"], CONFIG.bar_width,
                    color=colors, alpha=CONFIG.pale_alpha)
    after = ax.bar(positions + half_bar, study.test_metrics["Sharpe"], CONFIG.bar_width,
                   color=colors)
    label_bars(ax, before, "{:.2f}")
    label_bars(ax, after, "{:.2f}")
    ax.set_xticks(positions, CONFIG.strategies)
    ax.set_ylabel("Annualized Sharpe ratio")
    ax.grid(False, axis="x")
    ax.margins(y=CONFIG.axis_headroom - 1)
    ax.legend(handles=[
        Patch(color=CONFIG.ink_color, alpha=CONFIG.pale_alpha,
              label=f"Estimation {CONFIG.estimation_label}"),
        Patch(color=CONFIG.ink_color, label=f"Test {CONFIG.test_label}"),
    ], loc="upper right")
    return figure


def math_text(text: str, upright: bool = False) -> str:
    style = '<m:rPr><m:sty m:val="p"/></m:rPr>' if upright else ""
    font = f'<w:rPr><w:rFonts w:ascii="{CONFIG.math_font}" w:hAnsi="{CONFIG.math_font}"/></w:rPr>'
    return f'<m:r>{style}{font}<m:t xml:space="preserve">{text}</m:t></m:r>'


def math_subscript(base: str, script: str) -> str:
    return (f"<m:sSub><m:e>{math_text(base)}</m:e>"
            f"<m:sub>{math_text(script)}</m:sub></m:sSub>")


def math_fraction(numerator: str, denominator: str) -> str:
    return f"<m:f><m:num>{numerator}</m:num><m:den>{denominator}</m:den></m:f>"


def math_root(content: str) -> str:
    return (f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>'
            f"<m:e>{content}</m:e></m:rad>")


def math_limit(operator: str, variable: str) -> str:
    return (f"<m:limLow><m:e>{math_text(operator, upright=True)}</m:e>"
            f"<m:lim>{math_text(variable)}</m:lim></m:limLow>")


def format_number(template: str, value: float) -> str:
    # A true minus sign keeps Word from breaking a line inside a negative number.
    return template.format(value).replace("-", "\N{MINUS SIGN}")


def format_percent(value: float) -> str:
    return format_number("{:.1%}", value)


def join_words(items: Sequence[str]) -> str:
    return " and ".join(filter(None, [", ".join(items[:-1]), items[-1]]))


def direction(difference: float) -> str:
    return "higher" if difference > 0 else "lower"


def interval_text(interval: SharpeInterval) -> str:
    bounds = (f"The {CONFIG.bootstrap_confidence:.0%} bootstrap interval for the Sharpe "
              f"difference, {CONFIG.max_sharpe} minus {CONFIG.equal_weight}, runs from "
              f"{format_number('{:.2f}', interval.lower)} to "
              f"{format_number('{:.2f}', interval.upper)}")
    if interval.contains_zero:
        return (f"{bounds}. It contains zero, so the test period does not show that either "
                "portfolio has the better risk-adjusted return.")
    better = CONFIG.max_sharpe if interval.lower > 0 else CONFIG.equal_weight
    return f"{bounds}. It excludes zero, and the difference favors {better}."


class Report:
    """Word document with consistent styles and numbered captions."""

    def __init__(self) -> None:
        self.document = Document()
        self.caption_counts = {"Table": 0, "Figure": 0}
        self._set_page()
        self._set_styles()
        self._set_properties()

    def _set_page(self) -> None:
        section = self.document.sections[0]
        section.page_width = Cm(CONFIG.page_width_cm)
        section.page_height = Cm(CONFIG.page_height_cm)
        section.left_margin = section.right_margin = Cm(CONFIG.margin_cm)
        section.top_margin = section.bottom_margin = Cm(CONFIG.margin_cm)
        footer = section.footer.paragraphs[0]
        footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
        self._add_field(footer, "PAGE", "1")

    def _set_styles(self) -> None:
        sizes = {
            "Normal": CONFIG.body_size,
            "Title": CONFIG.title_size,
            "Subtitle": CONFIG.subtitle_size,
            "Heading 1": CONFIG.heading_size,
            "Caption": CONFIG.table_size,
            "List Bullet": CONFIG.body_size,
        }
        for name, size in sizes.items():
            style = self.document.styles[name]
            # Theme font attributes override explicit font names in Word.
            style.element.get_or_add_rPr().get_or_add_rFonts().attrib.clear()
            style.font.name = CONFIG.body_font
            style.font.size = Pt(size)
            style.font.italic = False
            style.font.color.rgb = RGBColor.from_string(CONFIG.ink_color.lstrip("#").upper())
            style.paragraph_format.space_before = Pt(0)
            style.paragraph_format.space_after = Pt(CONFIG.paragraph_spacing)
            style.paragraph_format.line_spacing = CONFIG.line_spacing
        heading = self.document.styles["Heading 1"]
        heading.paragraph_format.space_before = Pt(CONFIG.heading_spacing)

    def _set_properties(self) -> None:
        properties = self.document.core_properties
        properties.author = properties.last_modified_by = CONFIG.author
        properties.title = CONFIG.title
        properties.comments = ""
        properties.created = properties.modified = datetime.now(timezone.utc)

    @staticmethod
    def _add_field(paragraph: Paragraph, instruction: str, shown: str) -> None:
        element = OxmlElement("w:fldSimple")
        element.set(qn("w:instr"), instruction)
        run = paragraph.add_run(shown)
        element.append(run._r)
        paragraph._p.append(element)

    def _add_caption(self, kind: str, text: str) -> Paragraph:
        self.caption_counts[kind] += 1
        caption = self.document.add_paragraph(f"{kind} ", style="Caption")
        self._add_field(caption, f"SEQ {kind} \\* ARABIC", str(self.caption_counts[kind]))
        caption.add_run(f". {text}")
        return caption

    def add_title_block(self) -> None:
        self.document.add_paragraph(CONFIG.title, style="Title")
        self.document.add_paragraph(
            f"Estimation {CONFIG.estimation_label}, Test {CONFIG.test_label}", style="Subtitle")
        self.document.add_paragraph(CONFIG.author)

    def add_heading(self, text: str) -> None:
        self.document.add_heading(text, level=1)

    def add_text(self, *paragraphs: str) -> None:
        for text in paragraphs:
            self.document.add_paragraph(text)

    def add_bullets(self, items: Mapping[str, str]) -> None:
        for lead, text in items.items():
            paragraph = self.document.add_paragraph(style="List Bullet")
            paragraph.add_run(f"{lead}. ").bold = True
            paragraph.add_run(text)

    def add_formula(self, *parts: str) -> None:
        paragraph = self.document.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph._p.append(parse_xml(
            f'<m:oMathPara {nsdecls("m", "w")}><m:oMathParaPr><m:jc m:val="center"/>'
            f'</m:oMathParaPr><m:oMath>{"".join(parts)}</m:oMath></m:oMathPara>'))

    def add_figure(self, figure: Figure, caption: str) -> None:
        stream = BytesIO()
        figure.savefig(stream, format="png")
        plt.close(figure)
        paragraph = self.document.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.keep_with_next = True
        picture = paragraph.add_run().add_picture(
            stream, width=Cm(CONFIG.page_width_cm - 2 * CONFIG.margin_cm))
        picture._inline.docPr.set("descr", caption)
        self._add_caption("Figure", caption).alignment = WD_ALIGN_PARAGRAPH.CENTER

    def add_table(
        self, caption: str, header: Sequence[str], rows: Sequence[Sequence[str]]
    ) -> None:
        self._add_caption("Table", caption).paragraph_format.keep_with_next = True
        table = self.document.add_table(rows=0, cols=len(header))
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        self._set_borders(table)
        for values in (header, *rows):
            self._add_row(table, values)
        for row in table.rows[:-1]:
            for cell in row.cells:
                cell.paragraphs[0].paragraph_format.keep_with_next = True
        self._emphasize_row(table, 0)
        table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
        for index, values in enumerate(rows, start=1):
            if len(values) == 1:
                table.cell(index, 0).merge(table.cell(index, len(header) - 1))
                self._emphasize_row(table, index)
        spacer = self.document.add_paragraph().paragraph_format
        spacer.space_after = Pt(0)
        spacer.line_spacing = Pt(CONFIG.paragraph_spacing)

    @staticmethod
    def _set_borders(table: Table) -> None:
        edges = "".join(
            f'<w:{edge} w:val="single" w:sz="4" w:space="0" w:color="{CONFIG.border_color}"/>'
            for edge in ("top", "bottom", "insideH"))
        borders = parse_xml(f'<w:tblBorders {nsdecls("w")}>{edges}</w:tblBorders>')
        # The schema requires borders before the layout element.
        table._tbl.tblPr.find(qn("w:tblLayout")).addprevious(borders)

    @staticmethod
    def _add_row(table: Table, values: Sequence[str]) -> None:
        row = table.add_row()
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        text_width = CONFIG.page_width_cm - 2 * CONFIG.margin_cm
        number_width = (text_width - CONFIG.first_column_cm) / (len(row.cells) - 1)
        for column, cell in enumerate(row.cells):
            cell.width = Cm(number_width if column else CONFIG.first_column_cm)
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.space_before = Pt(CONFIG.cell_spacing)
            paragraph.paragraph_format.space_after = Pt(CONFIG.cell_spacing)
            if column:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            if column < len(values):
                paragraph.add_run(values[column]).font.size = Pt(CONFIG.table_size)

    @staticmethod
    def _emphasize_row(table: Table, index: int) -> None:
        for cell in table.rows[index].cells:
            cell._tc.get_or_add_tcPr().append(parse_xml(
                f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" '
                f'w:fill="{CONFIG.header_fill}"/>'))
            for run in cell.paragraphs[0].runs:
                run.bold = True

    def save(self, path: Path) -> None:
        self.document.save(path)


def write_summary(report: Report, study: Study) -> None:
    metrics = study.test_metrics
    portfolios = metrics.loc[list(CONFIG.portfolios)]
    best_sharpe = portfolios["Sharpe"].idxmax()
    calmest = portfolios["Volatility"].idxmin()
    report.add_heading("1. Summary")
    report.add_text(
        "Do portfolio weights that were optimal in one period stay ahead of a simple equal "
        "split in the next? This report estimates mean-variance portfolios of "
        f"{len(CONFIG.tickers)} large US stocks on {CONFIG.estimation_label} data and tests "
        f"them, without re-estimation, on {CONFIG.test_label}.",
        f"{best_sharpe} had the highest test-period Sharpe ratio of the three portfolios, at "
        f"{metrics.loc[best_sharpe, 'Sharpe']:.2f}. {calmest} had the lowest volatility, at "
        f"{format_percent(metrics.loc[calmest, 'Volatility'])}. {interval_text(study.interval)}",
    )
    formats = CONFIG.metric_formats
    report.add_table(
        f"Key results in the test period, {CONFIG.test_label}",
        ["Portfolio", *CONFIG.key_metrics],
        [[name, *(format_number(formats[key], metrics.loc[name, key])
                  for key in CONFIG.key_metrics)]
         for name in CONFIG.strategies],
    )


def write_data(report: Report, study: Study) -> None:
    tickers = list(CONFIG.tickers)
    returns = study.estimation_returns[tickers]
    metrics = compute_metrics(returns)
    expected = study.estimates.expected_returns
    growth = study.prices[tickers].iloc[-1] / study.prices[tickers].iloc[0]
    pairs = lower_correlations(returns).stack().dropna()
    report.add_heading("2. Data")
    report.add_text(
        f"The assets are {join_words(tickers)}. The benchmark is the S&P 500 price index, "
        f"labelled {CONFIG.benchmark}. Daily prices come from the skfolio dataset and run "
        f"from {study.prices.index[0]:%d %B %Y} to {study.prices.index[-1]:%d %B %Y}.",
        f"The estimation period has {len(study.estimation_returns):,} daily returns and the test "
        f"period has {len(study.test_returns):,}. Stock prices are adjusted for dividends. The "
        "benchmark is not, so its returns are understated relative to the stocks.",
    )
    report.add_table(
        f"Summary statistics by stock in the estimation period, {CONFIG.estimation_label}",
        ["Stock", "Mean return", "Volatility", "Sharpe", "Max drawdown", "Worst day"],
        [[ticker, format_percent(expected[ticker]),
          format_percent(metrics.loc[ticker, "Volatility"]),
          f"{metrics.loc[ticker, 'Sharpe']:.2f}",
          format_percent(metrics.loc[ticker, "Max drawdown"]),
          format_percent(returns[ticker].min())] for ticker in tickers],
    )
    report.add_text(
        f"Mean returns are annualized daily averages. {expected.idxmax()} had the highest mean "
        f"return at {format_percent(expected.max())} and {expected.idxmin()} the lowest at "
        f"{format_percent(expected.min())}. This spread largely determines which stocks the Max "
        "Sharpe optimizer selects.")
    report.add_figure(plot_stock_growth(study),
                      "Growth of $1 for each stock over the full period, log scale")
    report.add_text(
        f"Over the full period, $1 grew to ${growth.max():.2f} in {growth.idxmax()} and to "
        f"${growth.min():.2f} in {growth.idxmin()}. The choice of stocks therefore has a "
        "large effect on every portfolio in this report.")
    report.add_figure(plot_correlations(study),
                      f"Correlation of daily returns, {CONFIG.estimation_label}")
    report.add_text(
        f"The average pairwise correlation is {pairs.mean():.2f}. The closest pair is "
        f"{join_words(pairs.idxmax())} at {pairs.max():.2f}, and the most distant is "
        f"{join_words(pairs.idxmin())} at {pairs.min():.2f}. Correlations below one are the "
        "source of diversification: combining the stocks removes part of their individual risk.")


def write_methodology(report: Report) -> None:
    portfolio_return = math_text("w′μ")
    portfolio_variance = math_text("w′Σw")
    sharpe = math_fraction(portfolio_return + math_text(" − ") + math_subscript("r", "f"),
                           math_root(portfolio_variance))
    constraints = (math_text("   subject to   ", upright=True) + math_text("1′w = 1,   w ≥ 0"))
    report.add_heading("3. Methodology")
    report.add_text(
        f"Expected returns μ are mean simple daily returns multiplied by {CONFIG.trading_days}. "
        "The covariance matrix Σ is the sample daily covariance multiplied by "
        f"{CONFIG.trading_days}. The annual risk-free rate is constant at "
        f"{CONFIG.risk_free_rate:.0%}. For a weight vector w, the expected portfolio return is:")
    report.add_formula(math_subscript("μ", "p"), math_text(" = "), portfolio_return)
    report.add_text("Portfolio variance combines the individual variances with all covariances:")
    report.add_formula(math_text("Var", upright=True), math_text("(w) = "), portfolio_variance)
    report.add_text("The Sharpe ratio is the expected excess return per unit of volatility:")
    report.add_formula(math_text("S(w) = "), sharpe)
    report.add_text("The Min variance portfolio solves:")
    report.add_formula(math_limit("min", "w"), math_text(" "), portfolio_variance, constraints)
    report.add_text("The Max Sharpe portfolio solves:")
    report.add_formula(math_limit("max", "w"), math_text(" "), sharpe, constraints)
    report.add_text(
        "Both problems are fully invested and long-only, and both are solved with sequential "
        "least squares programming. With short selling allowed, the same optimizer reproduces "
        "the closed-form solutions. The share of portfolio variance that comes from asset i is:")
    report.add_formula(
        math_subscript("RC", "i"), math_text(" = "),
        math_fraction(math_subscript("w", "i") + math_subscript("(Σw)", "i"), portfolio_variance))
    report.add_text(
        "In the backtest, weights are reset to target at the start of each month and drift with "
        "prices until the next reset. Within a month that starts after day m, portfolio value V "
        "follows the stock prices P:")
    report.add_formula(
        math_subscript("V", "t"), math_text(" = "), math_subscript("V", "m"), math_text(" "),
        math_subscript("∑", "i"), math_subscript("w", "i"), math_text(" "),
        math_fraction(math_subscript("P", "i,t"), math_subscript("P", "i,m")))
    report.add_text(
        "The target weights use estimation data only and never change during the test. No "
        "trading costs are charged. Sortino ratios use the downside deviation of daily excess "
        "returns over all days. VaR and CVaR are historical and stated as positive losses.")


def write_portfolios(report: Report, study: Study) -> None:
    weights = study.weights
    contributions = study.risk_contributions
    statistics = portfolio_statistics(weights, study.estimates)
    held = {name: column[column > CONFIG.holding_threshold].sort_values(ascending=False)
            for name, column in weights.items()}
    largest = {name: holdings.index[0] for name, holdings in held.items()}
    equal = statistics.loc[CONFIG.equal_weight]
    frontier_return = np.interp(equal["Volatility"], study.frontier["Volatility"],
                                study.frontier["Expected return"])
    gaps = contributions[CONFIG.max_sharpe] - weights[CONFIG.max_sharpe]
    over, under = gaps.idxmax(), gaps.idxmin()
    report.add_heading("4. Optimal portfolios")
    report.add_text(
        f"{CONFIG.max_sharpe} holds {len(held[CONFIG.max_sharpe])} of the {len(weights)} stocks, "
        f"led by {largest[CONFIG.max_sharpe]} at "
        f"{format_percent(held[CONFIG.max_sharpe].iloc[0])}. {CONFIG.min_variance} holds "
        f"{len(held[CONFIG.min_variance])}, led by {largest[CONFIG.min_variance]} at "
        f"{format_percent(held[CONFIG.min_variance].iloc[0])}. The table also shows what the "
        "estimation data implied for each portfolio.")
    report.add_table(
        f"Portfolio weights and estimated characteristics, {CONFIG.estimation_label}",
        ["Stock", *CONFIG.portfolios],
        [*([ticker, *map(format_percent, row)] for ticker, row in weights.iterrows()),
         ["Estimated characteristics"],
         ["Expected return", *map(format_percent, statistics["Expected return"])],
         ["Volatility", *map(format_percent, statistics["Volatility"])],
         ["Sharpe", *(f"{value:.2f}" for value in statistics["Sharpe"])]],
    )
    report.add_figure(plot_frontier(study),
                      "Efficient frontier, single stocks and portfolios, estimation period")
    report.add_text(
        f"At the volatility of {CONFIG.equal_weight}, {format_percent(equal['Volatility'])}, the "
        f"frontier offers an expected return of {format_percent(frontier_return)} instead of "
        f"{format_percent(equal['Expected return'])}. This gap is the in-sample gain from "
        "optimization. It relies on estimated means, which are the least certain input.")
    report.add_figure(plot_weights(study), "Portfolio weights")
    report.add_text(
        "The two largest positions make up "
        f"{format_percent(held[CONFIG.max_sharpe].iloc[:2].sum())} of {CONFIG.max_sharpe} and "
        f"{format_percent(held[CONFIG.min_variance].iloc[:2].sum())} of {CONFIG.min_variance}. "
        "Long-only optimization tends to concentrate, because stocks that do not improve the "
        "objective receive no weight at all.")
    report.add_figure(plot_risk_contributions(study), "Weight and risk contribution by stock")
    report.add_text(
        f"In {CONFIG.min_variance}, risk contributions equal weights. This is a property of the "
        "optimum: if one holding added more risk at the margin than another, shifting weight "
        "between them would lower variance.",
        f"In {CONFIG.max_sharpe}, {over} supplies "
        f"{format_percent(contributions.loc[over, CONFIG.max_sharpe])} of risk from a weight of "
        f"{format_percent(weights.loc[over, CONFIG.max_sharpe])}, while {under} supplies "
        f"{format_percent(contributions.loc[under, CONFIG.max_sharpe])} from "
        f"{format_percent(weights.loc[under, CONFIG.max_sharpe])}. Capital weights alone "
        "therefore do not show where the risk comes from.")


def write_performance(report: Report, study: Study) -> None:
    metrics = study.test_metrics
    growth = metrics["Growth of $1"].sort_values(ascending=False)
    drawdowns = compute_drawdowns(study.test_returns)
    deepest, mildest = drawdowns.min().idxmin(), drawdowns.min().idxmax()
    rolling = rolling_volatility(study.test_returns)
    peak = rolling.max()
    lowest_share = (rolling.idxmin(axis=1) == CONFIG.min_variance).mean()

    def metric_rows(table: pd.DataFrame) -> list[list[str]]:
        return [[metric, *(format_number(template, value) for value in table[metric])]
                for metric, template in CONFIG.metric_formats.items()]

    report.add_heading("5. Out-of-sample performance")
    report.add_text(
        f"The weights stay at their {CONFIG.estimation_label} targets throughout "
        f"{CONFIG.test_label}. The estimation block of the table is in-sample for the optimized "
        "portfolios, so only the test block measures how they perform on unseen data. "
        "Estimation values differ slightly from those in section 4 because weights drift within "
        "each month.")
    report.add_table(
        "Performance metrics in both periods",
        ["Metric", *CONFIG.strategies],
        [[f"Estimation {CONFIG.estimation_label}"], *metric_rows(study.estimation_metrics),
         [f"Test {CONFIG.test_label}"], *metric_rows(metrics)],
    )
    report.add_figure(plot_test_growth(study), "Growth of $1 in the test period")
    report.add_text(
        f"{growth.index[0]} finished highest, turning $1 into ${growth.iloc[0]:.2f}, and "
        f"{growth.index[-1]} finished lowest at ${growth.iloc[-1]:.2f}. The benchmark excludes "
        "dividends, so part of its distance to the portfolios is a difference in measurement, "
        "not performance.")
    report.add_figure(plot_drawdowns(study), "Drawdowns in the test period")
    report.add_text(
        f"{deepest} had the deepest drawdown, {format_percent(drawdowns[deepest].min())}, with "
        f"its low in {drawdowns[deepest].idxmin():%B %Y}. {mildest} had the smallest, "
        f"{format_percent(drawdowns[mildest].min())}, with its low in "
        f"{drawdowns[mildest].idxmin():%B %Y}. No portfolio avoided large losses, because all of "
        "them hold only stocks.")
    report.add_figure(plot_rolling_volatility(study),
                      f"Rolling {CONFIG.trading_days}-day volatility in the test period")
    report.add_text(
        f"Each point uses the previous {CONFIG.trading_days} test-period returns, so the lines "
        f"start after one year. {CONFIG.min_variance} had the lowest volatility of the four on "
        f"{lowest_share:.0%} of these days. Its own rolling volatility still peaked at "
        f"{format_percent(peak[CONFIG.min_variance])}, against an estimate of "
        f"{format_percent(study.estimation_metrics.loc[CONFIG.min_variance, 'Volatility'])} from "
        "the estimation period.")


def write_robustness(report: Report, study: Study) -> None:
    before, after = study.estimation_metrics["Sharpe"], study.test_metrics["Sharpe"]
    change = after - before
    interval = study.interval
    report.add_heading("6. Robustness")
    report.add_text(
        "Two checks show how far the results can be trusted: the change in Sharpe ratio between "
        f"periods, and a bootstrap of the difference between {CONFIG.max_sharpe} and "
        f"{CONFIG.equal_weight}.")
    report.add_figure(plot_sharpe_comparison(study),
                      "Sharpe ratio in the estimation period and the test period")
    report.add_text(
        f"The Sharpe ratio was lower in the test period for {(change < 0).sum()} of the "
        f"{len(change)} series. {CONFIG.max_sharpe} went from {before[CONFIG.max_sharpe]:.2f} to "
        f"{after[CONFIG.max_sharpe]:.2f}, and {CONFIG.equal_weight} from "
        f"{before[CONFIG.equal_weight]:.2f} to {after[CONFIG.equal_weight]:.2f}. The lead of "
        f"{CONFIG.max_sharpe} over {CONFIG.equal_weight} moved from "
        f"{before[CONFIG.max_sharpe] - before[CONFIG.equal_weight]:.2f} to "
        f"{interval.difference:.2f}.",
        f"The bootstrap draws {CONFIG.bootstrap_samples:,} samples of "
        f"{CONFIG.bootstrap_block}-day blocks from the test period, with the same dates for both "
        "portfolios. Blocks preserve short-term dependence in returns, and shared dates "
        "preserve the correlation between the portfolios.",
        interval_text(interval))


def write_conclusions(report: Report, study: Study) -> None:
    metrics = study.test_metrics
    volatility_gap = (metrics.loc[CONFIG.min_variance, "Volatility"]
                      - metrics.loc[CONFIG.equal_weight, "Volatility"])
    sharpe_gap = (metrics.loc[CONFIG.min_variance, "Sharpe"]
                  - metrics.loc[CONFIG.equal_weight, "Sharpe"])
    if study.interval.contains_zero:
        evidence = "The bootstrap interval is too wide to treat this as evidence of an advantage."
    else:
        evidence = "The bootstrap interval indicates that this is more than sampling noise."
    report.add_heading("7. Conclusions")
    report.add_text(
        f"{CONFIG.min_variance} had {direction(volatility_gap)} test-period volatility than "
        f"{CONFIG.equal_weight}, by {abs(volatility_gap) * 100:.1f} percentage points, and a "
        f"{direction(sharpe_gap)} Sharpe ratio, by {abs(sharpe_gap):.2f}.",
        f"{CONFIG.max_sharpe} had a {direction(study.interval.difference)} test-period Sharpe "
        f"ratio than {CONFIG.equal_weight}, by {abs(study.interval.difference):.2f}. {evidence}",
        f"{CONFIG.equal_weight} needs no estimates at all, which makes it a demanding reference "
        "point for any optimized portfolio.")


def write_limitations(report: Report) -> None:
    report.add_heading("8. Limitations")
    report.add_bullets({
        "Stocks selected with hindsight":
            "All companies were known to be large survivors when the list was made, which is "
            "likely to raise the returns of every portfolio.",
        "Benchmark without dividends":
            "The S&P 500 series is a price index, so comparisons with it favor the portfolios.",
        "A single test period":
            f"{CONFIG.test_label} is one market history. Another period could rank the "
            "portfolios differently.",
        "No trading costs":
            "Monthly resets would cost money in practice and reduce portfolio returns.",
        "Constant risk-free rate":
            f"A fixed rate of {CONFIG.risk_free_rate:.0%} ignores changes in interest rates and "
            "affects every Sharpe and Sortino ratio.",
    })


def write_references(report: Report) -> None:
    report.add_heading("References")
    report.add_text(
        "Markowitz, H. (1952). Portfolio Selection. The Journal of Finance, 7(1), 77-91.",
        "Sharpe, W. F. (1966). Mutual Fund Performance. The Journal of Business, 39(1), 119-138.",
        "skfolio. S&P 500 stock price and index datasets, loaded with load_sp500_dataset and "
        "load_sp500_index from skfolio.datasets. https://skfolio.org")


def write_report(study: Study, path: Path) -> None:
    apply_chart_style()
    report = Report()
    report.add_title_block()
    write_summary(report, study)
    write_data(report, study)
    write_methodology(report)
    write_portfolios(report, study)
    write_performance(report, study)
    write_robustness(report, study)
    write_conclusions(report, study)
    write_limitations(report)
    write_references(report)
    report.save(path)


def run_study() -> Study:
    prices = load_prices()
    estimation, test = split_periods(prices.pct_change().dropna())
    estimates = estimate_inputs(estimation[list(CONFIG.tickers)])
    check_closed_form(estimates)
    weights = optimize_portfolios(estimates)
    test_returns = backtest_strategies(test, weights)
    return Study(
        prices=prices,
        estimation_returns=estimation,
        estimates=estimates,
        weights=weights,
        risk_contributions=compute_risk_contributions(weights, estimates.covariance),
        frontier=compute_frontier(estimates, weights[CONFIG.min_variance]),
        test_returns=test_returns,
        estimation_metrics=compute_metrics(backtest_strategies(estimation, weights)),
        test_metrics=compute_metrics(test_returns),
        interval=bootstrap_sharpe_difference(test_returns),
    )


def print_results(study: Study, report_path: Path) -> None:
    print(study.weights.map("{:.1%}".format).T.to_string())
    print(f"\nTest period {CONFIG.test_label}")
    key_results = study.test_metrics[list(CONFIG.key_metrics)]
    print(key_results.to_string(formatters={
        name: CONFIG.metric_formats[name].format for name in CONFIG.key_metrics}))
    print(f"\nSharpe difference {CONFIG.bootstrap_confidence:.0%} interval: "
          f"{study.interval.lower:.2f} to {study.interval.upper:.2f}")
    print(f"Report: {report_path}")


def main() -> None:
    study = run_study()
    report_path = CONFIG.folder / CONFIG.report_file
    write_report(study, report_path)
    print_results(study, report_path)


if __name__ == "__main__":
    main()
