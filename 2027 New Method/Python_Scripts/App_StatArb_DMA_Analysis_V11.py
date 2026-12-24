"""Gross relative-return research; no execution or threshold simulation.
Dependencies: pandas, numpy, openpyxl, statsmodels. Run from any directory.
"""
from pathlib import Path
import pandas as pd
import numpy as np
from datetime import datetime, date, timedelta
from time import perf_counter
from statsmodels.tsa.stattools import coint
import warnings
from openpyxl.styles import Font, PatternFill, Border, Side
from openpyxl.formatting.rule import ColorScaleRule

# CONSTANTS
EXPLICIT_PAIRS = [
    ('XLY', 'VCR'),
    ('IYC', 'XLY'),
    ('IYC', 'VCR'),
    ('FDIS', 'XLY'),
    ('FDIS', 'VCR'),
    ('FDIS', 'IYC'),
    ('XLE', 'VDE'),
    ('XLE', 'IYE'),
    ('IYE', 'VDE'),
    ('FENY', 'XLE'),
    ('FENY', 'VDE'),
    ('FENY', 'IYE'),
    ('XLF', 'VFH'),
    ('XLF', 'IYF'),
    ('IYF', 'VFH'),
    ('FNCL', 'VFH'),
    ('FNCL', 'IYF'),
    ('XLF', 'FNCL'),
    ('XLV', 'VHT'),
    ('IYH', 'XLV'),
    ('IYH', 'VHT'),
    ('FHLC', 'XLV'),
    ('FHLC', 'VHT'),
    ('IYH', 'FHLC'),
    ('IYJ', 'XLI'),
    ('IYJ', 'VIS'),
    ('FIDU', 'VIS'),
    ('FIDU', 'IYJ'),
    ('XLI', 'VIS'),
    ('FIDU', 'XLI'),
    ('XLB', 'VAW'),
    ('IYM', 'VAW'),
    ('XLB', 'FMAT'),
    ('FMAT', 'VAW'),
    ('FMAT', 'IYM'),
    ('XLB', 'IYM'),
    ('IYK', 'XLP'),
    ('IYK', 'VDC'),
    ('FSTA', 'VDC'),
    ('FSTA', 'IYK'),
    ('XLP', 'VDC'),
    ('FSTA', 'XLP'),
    ('VGT', 'XLK'),
    ('XLK', 'IYW'),
    ('VGT', 'IYW'),
    ('XLK', 'FTEC'),
    ('VGT', 'FTEC'),
    ('IYW', 'FTEC'),
    ('XLC', 'VOX'),
    ('IYZ', 'XLC'),
    ('IYZ', 'VOX'),
    ('FCOM', 'XLC'),
    ('FCOM', 'VOX'),
    ('IYZ', 'FCOM'),
    ('XLU', 'VPU'),
    ('XLU', 'IDU'),
    ('IDU', 'VPU'),
    ('XLU', 'FUTY'),
    ('FUTY', 'VPU'),
    ('FUTY', 'IDU'),
]
ANALYSIS_PERIODS = [
    ('Full_History', '2018-01-01', '2026-11-30'),
    ('Recent_3Y', '2024-01-01', '2026-11-30'),
    ('Recent_2Y', '2025-01-01', '2026-11-30'),
    ('Recent_1Y', '2026-01-01', '2026-11-30'),
    ('Historical_2018_2020', '2018-01-01', '2020-12-31'),
    ('Historical_2021_2023', '2021-01-01', '2023-12-31'),
    ('Historical_2024_2026', '2024-01-01', '2026-11-30'),
]
INPUT_PATH = Path(__file__).resolve().parent
OUTPUT_PATH = INPUT_PATH / 'DMA_Research_V11'
PRICE_FILE = 'dec 5.csv'
DIVIDEND_FILE = 'ETF_Historical_Dividend_Database_Final.csv'
INST_FILE = '2026 Fin Inst Database.xlsx'
INST_SHEET = 'Equity Inputs'
SUMMARY_FILE = 'DMA_Research_Summary.xlsx'
DMA_WINDOWS = [3, 5, 10, 15, 20, 30, 40, 60, 90, 120, 180, 250]
FWD_RTN_WINDOWS = [1, 2, 3, 4, 5, 7, 9, 11, 13, 15, 20, 25, 30, 40, 50, 60]
GROUP_COLS = ('category1', 'category2', 'category3')
ZERO_DIVIDEND_SYMBOLS = set()  # explicitly approved non-payers
# Confirm these coverage dates for each run; first/last ex-date is not coverage.
DIVIDEND_COVERAGE_START = '2016-12-07'
DIVIDEND_COVERAGE_END = '2026-11-30'
MIN_OBS = 120
WRITE_PAIR_WORKBOOKS = True
RECENT_REFERENCE = 'Recent_2Y'
ROLLING_WINDOW = 252
ROLLING_STEP = 21
DMA_BANDS = [('Short', 3, 10), ('Medium', 15, 60), ('Long', 90, 250)]
PAIR_LIMIT = None  # optional smoke test
SIGNAL_PRICE_METHOD = 'cash'  # 'cash' or 'total_return'


def load_inputs():
    price_df = pd.read_csv(INPUT_PATH / PRICE_FILE, parse_dates=['date'])
    price_df = price_df.set_index('date').sort_index()
    if price_df.index.has_duplicates or price_df.index.hasnans:
        raise ValueError('Duplicate or missing price dates')
    price_df = price_df.apply(pd.to_numeric, errors='raise')

    div_df = pd.read_csv(INPUT_PATH / DIVIDEND_FILE,
                         usecols=['my_fi_name', 'ex_date', 'div_adjusted'],
                         parse_dates=['ex_date'])
    if div_df[['my_fi_name', 'ex_date']].isna().any().any():
        raise ValueError('Missing dividend symbol or date')
    if div_df.duplicated(['my_fi_name', 'ex_date']).any():
        raise ValueError('Duplicate distribution records')
    if not np.isfinite(div_df['div_adjusted']).all() or (div_df['div_adjusted'] < 0).any():
        raise ValueError('Invalid distribution amount')

    inst_df = pd.read_excel(INPUT_PATH / INST_FILE, sheet_name=INST_SHEET,
                            usecols=['my_fi_name', *GROUP_COLS])
    inst_df = inst_df.dropna(subset=['my_fi_name']).set_index('my_fi_name')
    if inst_df.index.has_duplicates:
        raise ValueError('Duplicate instrument classifications')
    inst_df = inst_df.loc[inst_df.index.intersection(price_df.columns)]
    missing = set(price_df.columns) - set(inst_df.index)
    if missing:
        raise ValueError(f'Missing instrument classifications: {sorted(missing)}')
    if inst_df[list(GROUP_COLS)].isna().any().any():
        raise ValueError('Incomplete instrument classification')
    return price_df, div_df, inst_df


def prepare_pair(price_df, div_df, sym1, sym2, analysis_end):
    end_date = min(analysis_end, DIVIDEND_COVERAGE_END)
    pair_df = price_df.loc[DIVIDEND_COVERAGE_START:end_date, [sym1, sym2]].copy()
    valid_prices = np.isfinite(pair_df) & pair_df.gt(0)
    valid = valid_prices.all(axis=1)
    if not valid.any():
        raise ValueError('No common prices')
    valid_dates = valid[valid].index
    pair_df = pair_df.loc[valid_dates[0]:valid_dates[-1]]
    if not (np.isfinite(pair_df) & pair_df.gt(0)).all().all():
        raise ValueError('Internal missing/nonpositive price')
    basics_df = pd.DataFrame(index=pair_df.index)
    for sym, label in [(sym1, 'sym1'), (sym2, 'sym2')]:
        symbol_div_df = div_df.loc[div_df.my_fi_name.eq(sym)]
        distributions = symbol_div_df.set_index('ex_date')['div_adjusted']
        if distributions.empty and sym not in ZERO_DIVIDEND_SYMBOLS:
            raise ValueError(f'No dividend coverage for {sym}')
        distributions = distributions.sort_index()
        distributions = distributions.loc[pair_df.index[0]:pair_df.index[-1]]
        unmatched = distributions.index.difference(pair_df.index)
        if len(unmatched):
            raise ValueError(f'{sym}: unmatched dividend dates {list(unmatched)}')
        close = pair_df[sym]
        div = distributions.reindex(pair_df.index, fill_value=0.0)
        cum_div = div.cumsum() - div.iloc[0]
        rtn = np.log((close + div) / close.shift(1))
        if SIGNAL_PRICE_METHOD == 'cash':
            value = close + cum_div
        elif SIGNAL_PRICE_METHOD == 'total_return':
            value = close.iloc[0] * np.exp(rtn.fillna(0).cumsum())
        else:
            raise ValueError('Unknown signal price method')
        basics_df[f'{label}_close'] = close
        basics_df[f'{label}_div'] = div
        basics_df[f'{label}_cum_div'] = cum_div
        basics_df[f'{label}_close_plus_div'] = close + div
        basics_df[f'{label}_signal_price'] = value
        basics_df[f'{label}_log_rtn'] = rtn
    basics_df['pkg_rtn'] = basics_df.sym1_log_rtn - basics_df.sym2_log_rtn
    return basics_df


def make_scalars(basics_df):
    scalar_df = basics_df[['sym1_signal_price', 'sym2_signal_price']].copy()
    scalar_df.columns = ['sym1_value', 'sym2_value']
    scalar_df['ratio'] = scalar_df.sym2_value / scalar_df.sym1_value
    for dma in DMA_WINDOWS:
        scalar_df[f'ma_{dma}'] = scalar_df.ratio.rolling(dma).mean()
        scalar_df[f'unit1_{dma}'] = scalar_df.sym1_value * scalar_df[f'ma_{dma}'].shift(1)
        scalar_df[f'signal_{dma}'] = np.log(scalar_df[f'unit1_{dma}'] / scalar_df.sym2_value)
    return scalar_df


def make_forward_returns(pkg_rtn):
    forward_df = pd.DataFrame(index=pkg_rtn.index)
    for horizon in FWD_RTN_WINDOWS:
        forward_df[f'fwd_{horizon}'] = pkg_rtn.rolling(horizon).sum().shift(-horizon)
    return forward_df


def regress(x, y, h):
    n = len(x)
    x_centered = x - x.mean()
    y_centered = y - y.mean()
    xx = x_centered @ x_centered
    yy = y_centered @ y_centered
    if xx <= 0 or yy <= 0:
        return None

    beta = (x_centered @ y_centered) / xx
    alpha = y.mean() - beta * x.mean()
    residuals = y - alpha - beta * x
    residual_ss = residuals @ residuals
    r2 = max(0.0, 1 - residual_ss / yy)
    signal_sd = x.std(ddof=1)
    sec = -beta * signal_sd

    # Newey-West slope variance, Bartlett weights; h-1 overlap lags.
    z = x_centered * residuals
    lag = min(h - 1, n - 1)
    meat = z @ z
    for k in range(1, lag + 1):
        weight = 1 - k / (lag + 1)
        meat += 2 * weight * (z[k:] @ z[:-k])
    se = np.sqrt(max(0.0, meat) * n / (n - 2)) / xx

    return dict(slope=beta, intercept=alpha, r2=r2,
                signed_r2=-np.sign(beta)*r2, signal_mean=x.mean(),
                signal_sd=signal_sd, sec=sec, sec_per_day=sec/h,
                residual_sd=np.sqrt(residual_ss/(n-2)),
                hac_t=beta/se if se > 0 else None)


def analyze_pair(group, sym1, sym2, basics_df, analysis_start):
    scalar_df = make_scalars(basics_df)
    signal_cols = [f'signal_{n}' for n in DMA_WINDOWS]
    forward_df = make_forward_returns(basics_df.pkg_rtn)
    analysis_df = pd.concat([basics_df[['pkg_rtn']], scalar_df[signal_cols], forward_df], axis=1)
    mask = analysis_df.notna().all(axis=1) & (analysis_df.index >= analysis_start)
    analysis_df.insert(0, 'in_sample', mask)
    sample_df = analysis_df.loc[mask]
    if len(sample_df) < MIN_OBS:
        raise ValueError(f'Only {len(sample_df)} common regression observations')
    stats = []
    for dma in DMA_WINDOWS:
        for h in FWD_RTN_WINDOWS:
            result = regress(sample_df[f'signal_{dma}'].to_numpy(), sample_df[f'fwd_{h}'].to_numpy(), h)
            if result is not None:
                stats.append(dict(pair=f'{sym1}_{sym2}', group=group, sym1=sym1, sym2=sym2,
                                  dma=dma, fwd_days=h, n_obs=len(sample_df),
                                  start=sample_df.index[0], end=sample_df.index[-1], **result))
    return scalar_df, analysis_df, pd.DataFrame(stats)


def pair_characteristics(group, sym1, sym2, basics_df, scalar_df, analysis_df):
    # Use exactly the common regression signal dates; no forward labels here.
    dates = analysis_df.index[analysis_df['in_sample']]
    returns = basics_df.loc[dates, ['sym1_log_rtn', 'sym2_log_rtn']]
    prices = np.log(basics_df.loc[dates, ['sym1_signal_price', 'sym2_signal_price']])
    # Engle-Granger with intercept, sym1 dependent, AIC lag selection.
    # The p-value is conditional on the usual I(1) assumptions.
    p_value = np.nan
    coint_note = 'I(1) assumption not independently tested'
    try:
        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter('always')
            _, p_value, _ = coint(prices.iloc[:, 0], prices.iloc[:, 1], trend='c', autolag='aic')
        if caught:
            coint_note += '; ' + '; '.join(str(w.message) for w in caught)
    except (ValueError, np.linalg.LinAlgError) as exc:
        coint_note = f'Cointegration unavailable: {exc}'
    common = dict(pair=f'{sym1}_{sym2}', group=group, sym1=sym1, sym2=sym2,
                  n_obs=len(dates), start=dates[0], end=dates[-1],
                  log_return_corr=returns.corr().iloc[0, 1],
                  coint_p_value=p_value, coint_note=coint_note,
                  daily_pkg_rtn_sd=basics_df.loc[dates, 'pkg_rtn'].std())
    rows = []
    for dma in DMA_WINDOWS:
        # The multiplier actually applied to today's price is yesterday's MA.
        scalar = scalar_df[f'ma_{dma}'].shift(1).loc[dates]
        signal = scalar_df.loc[dates, f'signal_{dma}']
        rows.append(dict(**common, dma=dma,
                         scalar_min=scalar.min(), scalar_max=scalar.max(),
                         scalar_range=scalar.max()/scalar.min()-1,
                         scalar_p05_p95_range=scalar.quantile(.95)/scalar.quantile(.05)-1,
                         signal_min=signal.min(), signal_max=signal.max(),
                         signal_range=signal.max()-signal.min(), signal_sd=signal.std(),
                         signal_p05_p95_range=signal.quantile(.95)-signal.quantile(.05)))
    return pd.DataFrame(rows)


def write_workbook(path, sheets):
    with pd.ExcelWriter(path, engine='openpyxl', date_format='yyyy-mm-dd', datetime_format='yyyy-mm-dd') as writer:
        for name, data in sheets.items():
            if name == 'Heatmap':
                write_heatmaps(writer, data)
                continue
            df = data if isinstance(data, pd.DataFrame) else pd.DataFrame(data)
            df.to_excel(writer, sheet_name=name, index=isinstance(df.index, pd.DatetimeIndex))
            ws = writer.sheets[name]
            ws.freeze_panes = 'B2'
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.font = Font(bold=True, color='FFFFFF')
                cell.fill = PatternFill('solid', fgColor='23445D')
            for column in ws.columns:
                header = str(column[0].value)
                ws.column_dimensions[column[0].column_letter].width = min(40, max(15, len(header)+2))
                if header in ('sec_bps', 'sec_per_day_bps', 'signal_sd_bps', 'hac_t'):
                    for cell in column[1:]:
                        cell.number_format = '0.00'
                if header in ('log_return_corr', 'coint_p_value', 'scalar_min', 'scalar_max'):
                    for cell in column[1:]:
                        cell.number_format = '0.000000'
                for cell in column[1:]:
                    if isinstance(cell.value, (datetime, date)):
                        cell.number_format = 'yyyy-mm-dd'
                if header in ('scalar_range', 'scalar_p05_p95_range', 'daily_pkg_rtn_sd') or header in ('r2','signed_r2','intercept','signal_mean','signal_sd','sec','sec_per_day','residual_sd','pkg_rtn') or (header.startswith('signal_') and header != 'signal_sd_bps') or (header.startswith('fwd_') and header != 'fwd_days') or header.endswith('_log_rtn'):
                    for cell in column[1:]:
                        cell.number_format = '0.0000%'


def write_heatmaps(writer, stats_df):
    metrics = [
        ('Signed R² (%)', 'signed_r2', 1, '0.00%', True),
        ('SEC (bps)', 'sec', 10000, '0.00', True),
        ('SEC/day (bps)', 'sec_per_day', 10000, '0.00', True),
        ('HAC t-stat (negative favors reversion)', 'hac_t', 1, '0.00', False),
    ]
    for i, (title, metric, multiplier, fmt, higher_is_better) in enumerate(metrics):
        matrix = stats_df.pivot(index='dma', columns='fwd_days', values=metric)
        matrix = matrix.reindex(index=DMA_WINDOWS, columns=FWD_RTN_WINDOWS) * multiplier
        matrix.index.name = 'DMA / Fwd'
        start = i * (len(DMA_WINDOWS) + 4)
        matrix.to_excel(writer, sheet_name='Heatmap', startrow=start+1)
        ws = writer.sheets['Heatmap']
        ws.cell(start+1, 1, title).font = Font(bold=True, size=13)
        for cell in ws[start+2]:
            cell.font = Font(bold=True, color='FFFFFF')
            cell.fill = PatternFill('solid', fgColor='23445D')
        cells = [cell for row in ws.iter_rows(min_row=start+3, max_row=start+2+len(DMA_WINDOWS), min_col=2, max_col=1+len(FWD_RTN_WINDOWS)) for cell in row]
        valid = [cell for cell in cells if isinstance(cell.value, (int, float)) and np.isfinite(cell.value)]
        for cell in cells:
            cell.number_format = fmt
        if valid:
            bound = max(abs(cell.value) for cell in valid) or 1
            ws.conditional_formatting.add(f'{cells[0].coordinate}:{cells[-1].coordinate}', ColorScaleRule(
                start_type='num', start_value=-bound, start_color='E99B9B' if higher_is_better else '27865B',
                mid_type='num', mid_value=0, mid_color='FFFFFF', end_type='num', end_value=bound,
                end_color='27865B' if higher_is_better else 'E99B9B'))
            best = (max if higher_is_better else min)(cell.value for cell in valid)
            edge = Side(style='medium', color='000000')
            for cell in valid:
                if cell.value == best:
                    cell.border = Border(left=edge, right=edge, top=edge, bottom=edge)
                    cell.font = Font(bold=True)
    ws.column_dimensions['A'].width = 24
    for cell in ws[2][1:]:
        ws.column_dimensions[cell.column_letter].width = 11
    ws.freeze_panes = 'B3'


def make_pair_summary(stats_df):
    # Keep every DMA, including those with no negative slope.
    best_rows = stats_df.groupby('dma')['signed_r2'].idxmax()
    columns = ['dma', 'fwd_days', 'signed_r2', 'sec', 'sec_per_day', 'hac_t']
    best_df = stats_df.loc[best_rows, columns].reset_index(drop=True)
    best_df['sec'] = best_df['sec'] * 10000
    best_df['sec_per_day'] = best_df['sec_per_day'] * 10000
    best_df = best_df.rename(columns={'sec': 'sec_bps', 'sec_per_day': 'sec_per_day_bps'})
    heatmap_df = stats_df.pivot(index='dma', columns='fwd_days', values='signed_r2')
    heatmap_df = heatmap_df.reindex(index=DMA_WINDOWS, columns=FWD_RTN_WINDOWS)
    return best_df, stats_df


def summarize(stats_df):
    best = []
    by_dma = []
    if stats_df.empty:
        return pd.DataFrame(), pd.DataFrame()

    for pair, pair_stats in stats_df.groupby('pair', sort=False):
        for dma, dma_stats in pair_stats.groupby('dma'):
            by_dma.append(dma_stats.loc[dma_stats.signed_r2.idxmax()].to_dict())

        result = pair_stats.loc[pair_stats.signed_r2.idxmax()].to_dict()
        result['selection_status'] = ('Candidate' if result['slope'] < 0
                                      else 'No negative slope')
        result['dma_at_lower_limit'] = result['dma'] == min(DMA_WINDOWS)
        result['dma_at_upper_limit'] = result['dma'] == max(DMA_WINDOWS)
        result['horizon_at_lower_limit'] = result['fwd_days'] == min(FWD_RTN_WINDOWS)
        result['horizon_at_upper_limit'] = result['fwd_days'] == max(FWD_RTN_WINDOWS)
        best.append(result)

    return pd.DataFrame(best), pd.DataFrame(by_dma)


def make_pair_overview(best_df, stats_df=None):
    columns = ['pair', 'dma', 'fwd_days', 'signed_r2', 'signal_sd_bps',
               'sec_bps', 'sec_per_day_bps', 'hac_t', 'selection_status']
    if best_df.empty:
        return pd.DataFrame(columns=columns)
    overview = best_df.copy()
    overview['selection_method'] = 'Max signed R²'
    if stats_df is not None and not stats_df.empty:
        alternatives = [overview]
        for metric, label in [('sec', 'Max SEC'), ('sec_per_day', 'Max SEC/day')]:
            selected = stats_df.loc[stats_df.groupby('pair')[metric].idxmax()].copy()
            selected['selection_method'] = label
            selected['selection_status'] = np.where(selected.slope < 0, 'Candidate', 'No negative slope')
            alternatives.append(selected)
        overview = pd.concat(alternatives, ignore_index=True)
    columns.insert(1, 'selection_method')
    overview['weak_hac'] = overview.hac_t.isna() | (overview.hac_t > -2)
    columns.append('weak_hac')
    for column in ['signal_sd', 'sec', 'sec_per_day']:
        overview[f'{column}_bps'] = overview[column] * 10000
    return overview[columns].sort_values('sec_bps', ascending=False).reset_index(drop=True)


def main():
    if not EXPLICIT_PAIRS:
        raise ValueError('Populate EXPLICIT_PAIRS before running')
    seen = set()
    for sym1, sym2 in EXPLICIT_PAIRS:
        key = tuple(sorted((sym1, sym2)))
        if sym1 == sym2 or key in seen:
            raise ValueError(f'Duplicate or self pair: {key}')
        seen.add(key)

    price_df, div_df, inst_df = load_inputs()
    period_stats = {}
    period_characteristics = {}
    cache = {}
    for period, start, end in ANALYSIS_PERIODS:
        key = (start, end)
        if key not in cache:
            cache[key] = run_period(price_df, div_df, inst_df, period, start, end)
        period_stats[period], period_characteristics[period] = cache[key]
    reference, _ = summarize(period_stats['Full_History'])
    recent, _ = summarize(period_stats[RECENT_REFERENCE])
    stability, fixed_results, recent_fixed, bands = [], [], [], []
    for period, stats in period_stats.items():
        if stats.empty:
            continue
        best, _ = summarize(stats)
        overview = make_pair_overview(best)
        overview.insert(0, 'period', period)
        stability.append(overview)
        for selected, destination in [(reference, fixed_results), (recent, recent_fixed)]:
            if not selected.empty:
                fixed = stats.merge(selected[['pair','dma','fwd_days']], on=['pair','dma','fwd_days'])
                fixed.insert(0, 'period', period)
                destination.append(fixed)
        band = best_by_band(stats)
        band.insert(0, 'period', period)
        bands.append(band)
    characteristics = []
    for period, frame in period_characteristics.items():
        frame = frame.copy()
        frame.insert(0, 'period', period)
        characteristics.append(frame)
    rolling = diagnostics(price_df, div_df, reference, recent)
    def combine(frames):
        return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
    write_workbook(OUTPUT_PATH / 'Historical_Stability.xlsx', {
        'Period_Best': combine(stability),
        'Fixed_Parameters': combine(fixed_results),
        'Recent_Fixed': combine(recent_fixed),
        'Best_by_Band': combine(bands),
        'Rolling_Stats': rolling,
        'Pair_Characteristics': combine(characteristics),
        'Period_Settings': pd.DataFrame(ANALYSIS_PERIODS, columns=['period','start','end']),
    })


def best_by_band(stats):
    rows = []
    for band, low, high in DMA_BANDS:
        subset = stats.loc[stats.dma.between(low, high)]
        for metric in ['signed_r2', 'sec', 'sec_per_day']:
            if not subset.empty:
                chosen = subset.loc[subset.groupby('pair')[metric].idxmax()].copy()
                chosen.insert(0, 'dma_band', band)
                chosen.insert(1, 'selection_metric', metric)
                rows.append(chosen)
    return pd.concat(rows, ignore_index=True) if rows else pd.DataFrame()


def diagnostics(price_df, div_df, reference, recent):
    from openpyxl.chart import LineChart, Reference
    rolling = []
    end = max(end for _, _, end in ANALYSIS_PERIODS)
    with pd.ExcelWriter(OUTPUT_PATH / 'Signal_Diagnostics.xlsx', engine='openpyxl') as writer:
        pd.DataFrame({'note':['Retrospective selected parameters; not out-of-sample.']}).to_excel(writer, sheet_name='Notes', index=False)
        for label, selected in [('Full', reference), ('Recent', recent)]:
            for row in selected.itertuples(index=False):
                basics = prepare_pair(price_df, div_df, row.sym1, row.sym2, end)
                scalars = make_scalars(basics)
                forwards = make_forward_returns(basics.pkg_rtn)
                data = pd.concat([scalars[f'signal_{row.dma}'], forwards[f'fwd_{row.fwd_days}']], axis=1).dropna()
                data.columns = ['signal', 'forward_return']
                data = data.loc[data.index >= min(start for _, start, _ in ANALYSIS_PERIODS)]
                name = f'{label}_{row.pair}'
                data.to_excel(writer, sheet_name=name)
                ws = writer.sheets[name]
                ws.freeze_panes = 'B2'
                ws.column_dimensions['A'].width = 15
                for cells in ws.iter_rows(min_row=2):
                    cells[0].number_format = 'yyyy-mm-dd'
                    for cell in cells[1:]:
                        cell.number_format = '0.0000%'
                for col, title, anchor in [(2, 'Package signal', 'E2'), (3, 'Forward package return', 'E20')]:
                    chart = LineChart()
                    chart.title = f'{title}: {row.dma} DMA / {row.fwd_days} days'
                    chart.y_axis.numFmt = '0.0%'
                    chart.add_data(Reference(ws, min_col=col, min_row=1, max_row=ws.max_row), titles_from_data=True)
                    chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=ws.max_row))
                    chart.x_axis.tickLblSkip = 252
                    chart.width, chart.height = 26, 9
                    ws.add_chart(chart, anchor)
                for stop in range(ROLLING_WINDOW, len(data)+1, ROLLING_STEP):
                    window = data.iloc[stop-ROLLING_WINDOW:stop]
                    result = regress(window.signal.to_numpy(), window.forward_return.to_numpy(), row.fwd_days)
                    if result is not None:
                        maturity = basics.index[basics.index.get_loc(window.index[-1])+row.fwd_days]
                        rolling.append(dict(reference=label, pair=row.pair, dma=row.dma, fwd_days=row.fwd_days,
                                            start=window.index[0], end=window.index[-1], label_maturity=maturity,
                                            n_obs=len(window), **result))
    return pd.DataFrame(rolling)


def run_period(price_df, div_df, inst_df, period, analysis_start, analysis_end):
    output_path = OUTPUT_PATH / period
    output_path.mkdir(parents=True, exist_ok=True)
    print(f'\n{period}: {analysis_start} to {analysis_end}', flush=True)
    all_stats = []
    all_characteristics = []
    errors = []
    pairs = EXPLICIT_PAIRS[:PAIR_LIMIT]

    for sym1, sym2 in pairs:
        name = f'{sym1}_{sym2}'
        group = 'Unknown'
        try:
            # Classification is descriptive only; it does not determine pairs.
            group1 = ' / '.join(map(str, inst_df.loc[sym1, list(GROUP_COLS)]))
            group2 = ' / '.join(map(str, inst_df.loc[sym2, list(GROUP_COLS)]))
            group = group1 if group1 == group2 else f'{group1} | {group2}'
            basics_df = prepare_pair(price_df, div_df, sym1, sym2, analysis_end)
            scalar_df, analysis_df, stats_df = analyze_pair(group, sym1, sym2, basics_df, analysis_start)
            if stats_df.empty:
                raise ValueError('No nondegenerate regressions')

            characteristics_df = pair_characteristics(group, sym1, sym2, basics_df, scalar_df, analysis_df)
            # Residual risk varies by horizon; retain it in All_Regressions.
            if WRITE_PAIR_WORKBOOKS:
                pair_best_df, heatmap_df = make_pair_summary(stats_df)
                sheets = {'Sheet1': basics_df, 'Sheet2': scalar_df,
                          'Analysis': analysis_df, 'Stats': stats_df,
                          'Best_by_DMA': pair_best_df, 'Heatmap': heatmap_df,
                          'Pair_Characteristics': characteristics_df}
                write_workbook(output_path / f'{name}.xlsx', sheets)

            all_stats.append(stats_df)
            all_characteristics.append(characteristics_df)
            print(f'{name}: {len(stats_df)} regressions', flush=True)
        except (ValueError, KeyError) as exc:
            errors.append(dict(pair=name, group=group, error=str(exc)))
            print(f'SKIPPED {name}: {exc}', flush=True)

    all_stats_df = pd.concat(all_stats, ignore_index=True) if all_stats else pd.DataFrame()
    characteristics_df = pd.concat(all_characteristics, ignore_index=True) if all_characteristics else pd.DataFrame()
    best_df, by_dma_df = summarize(all_stats_df)
    setting_names = ['PRICE_FILE', 'DIVIDEND_FILE', 'INST_FILE', 'INST_SHEET',
                     'DMA_WINDOWS', 'FWD_RTN_WINDOWS', 'ANALYSIS_PERIODS',
                     'DIVIDEND_COVERAGE_START', 'DIVIDEND_COVERAGE_END',
                     'SIGNAL_PRICE_METHOD', 'MIN_OBS', 'EXPLICIT_PAIRS',
                     'ZERO_DIVIDEND_SYMBOLS', 'WRITE_PAIR_WORKBOOKS', 'PAIR_LIMIT']
    settings_df = pd.DataFrame({'parameter': setting_names,
                                'value': [str(globals()[key]) for key in setting_names]})
    settings_df = pd.concat([settings_df, pd.DataFrame({'parameter': ['period', 'analysis_start', 'analysis_end'], 'value': [period, analysis_start, analysis_end]})], ignore_index=True)
    sheets = {'Pair_Overview': make_pair_overview(best_df, all_stats_df),
              'Best_by_Pair': best_df, 'Best_by_DMA': by_dma_df,
              'Best_by_Band': best_by_band(all_stats_df) if not all_stats_df.empty else pd.DataFrame(),
              'All_Regressions': all_stats_df, 'Pair_Characteristics': characteristics_df, 'Skipped_Pairs': pd.DataFrame(errors),
              'Settings': settings_df}
    write_workbook(output_path / SUMMARY_FILE, sheets)
    print(f'{len(pairs)} pairs requested; {len(best_df)} analyzed; '
          f'{len(all_stats_df)} regressions; {len(errors)} skipped')

    return all_stats_df, characteristics_df


if __name__ == '__main__':
    start_time = datetime.now()
    timer = perf_counter()
    print(f'Start time: {start_time:%Y-%m-%d %H:%M:%S}', flush=True)
    try:
        main()
    finally:
        print(f'End time: {datetime.now():%Y-%m-%d %H:%M:%S}', flush=True)
        print(f'Elapsed time: {timedelta(seconds=round(perf_counter() - timer))}', flush=True)
