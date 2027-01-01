r"""红利策略(高股息稳健策略)逐期名单回测引擎。

输入:input/ 下逐期名单 Excel(调仓日/股票代码/股票名称,由策略明细 HTML 提取生成)
     + HTML 期次日期骨架(唯一作用:补 2007-08-31 空名单期——该期 0 只股票,
     逐期名单 sheet 无行可表达;HTML 缺失时退化为 Excel 出现的日期)。
行情:cache/dividend.db(data_fetcher.update_dv_bars 拉取)。pct_chg 已含分红送转
     (=后复权口径,2026-12-31 实测除权日 daily.pct_chg 与 pro_bar hfq 一致),
     与原策略明细"收益按后复权价"同口径。

交易口径(详见 RULES.md「红利策略」):
- 每期名单视为当月末收盘调仓:退出股收盘全卖;新进股收盘买入;连续两期都在的
  留存股**不重复买卖**,只按等权目标市值(总权益÷持股数)加减仓再平衡。
- 每期等权(候选不足 15 只时等权分摊到当日全部名单股,全仓投入)。
- 费用:佣金单边万 0.641(免五);卖出腿加印花税,按历史税率表(config.DV_STAMP_TAX)。
- 停牌/退市:当日无行情 → 价值冻结(收益 0),调仓按冻结值成交(与原明细"未计停牌"
  简化一致);退市后无行情价值不再变动(已知简化,红利股退市极罕见)。

收益记账与主引擎同构:portfolio 列 date/n_stocks/account_return/fee/nav/drawdown,
nav *= (1+account_return−fee),费后可直接复用 fig_nav/fig_drawdown/区间重定基逻辑。
"""
import re
from pathlib import Path

import pandas as pd

import config
import data_fetcher as fetcher


# ====================== 输入解析 ======================
def load_periods(input_dir: Path,
                 ) -> tuple[list[str], dict[str, list[tuple[str, str]]], dict[tuple[str, str], float]]:
    """读逐期名单 Excel(+HTML 期次骨架) → (升序调仓日列表, {调仓日: [(ts_code, name)]},
    {(调仓日, ts_code): 股息率%})。

    Excel 缺行无法表达"某期 0 只股票",用 HTML phead 日期作骨架补齐(2007-08-31);
    (日期,代码) 重复行去重(保留首行,与限仓轮换合并口径一致)。
    注意:Excel/HTML 行序是代码升序(原明细表格按代码排序),**不是股息率降序**——
    top_n 截断必须用 yields 显式排序,不能按行序切。
    """
    path = input_dir / config.DV_INPUT_FILE
    if not path.exists():
        raise FileNotFoundError(f"未找到 {config.DV_INPUT_FILE}(input/ 目录)")
    df = pd.read_excel(path, sheet_name=config.DV_LIST_SHEET, dtype={"股票代码": str})
    df = df.dropna(subset=["调仓日", "股票代码"])
    df["调仓日"] = df["调仓日"].astype(str).str.slice(0, 10)
    df["股票代码"] = df["股票代码"].astype(str).str.split(".").str[0].str.zfill(6)
    df = df.drop_duplicates(subset=["调仓日", "股票代码"], keep="first")

    def _yield(v):
        s = str(v).strip()
        if s.endswith("%"):
            try:
                return float(s[:-1])
            except ValueError:
                return float("nan")
        try:
            return float(s)
        except ValueError:
            return float("nan")

    df["_y"] = df["股息率"].map(_yield)

    members: dict[str, list[tuple[str, str]]] = {}
    yields: dict[tuple[str, str], float] = {}
    for _, r in df.iterrows():
        code = fetcher.get_ts_code(r["股票代码"])
        members.setdefault(r["调仓日"], []).append((code, str(r["股票名称"])))
        yields[(r["调仓日"], code)] = float(r["_y"]) if pd.notna(r["_y"]) else float("-inf")

    # 期次日期骨架:HTML 有则用(含空名单期),否则用 Excel 出现的日期
    html_path = input_dir / config.DV_HTML_FILE
    if html_path.exists():
        text = html_path.read_text(encoding="utf-8")
        dates = sorted(set(re.findall(r'<div class="phead"><b>(\d{4}-\d{2}-\d{2})</b>', text)))
    else:
        dates = sorted(members)
    # Excel 里出现但 HTML 骨架没有的日期(手工补名单时)也纳入
    dates = sorted(set(dates) | set(members))
    return dates, members, yields


def apply_top_n(members: dict[str, list[tuple[str, str]]],
                yields: dict[tuple[str, str], float],
                top_n: int | None) -> dict[str, list[tuple[str, str]]]:
    """每期按股息率降序只取前 top_n 只(缺失股息率排最后;并列股息率按原行序)。

    top_n 为 None/0/负 = 不截断(原策略口径,全部名单股)。截断只影响买入名单,
    不影响期次骨架(空名单期照旧空仓)。行序不是股息率序(原明细按代码排序),
    必须显式按 yields 排序截断;并列时保持名单原行序(pandas 稳定排序同口径)。
    """
    if not top_n or top_n <= 0:
        return members
    out = {}
    for d, lst in members.items():
        order = {code: i for i, (code, _) in enumerate(lst)}
        ranked = sorted(lst, key=lambda cn: (-yields.get((d, cn[0]), float("-inf")),
                                             order.get(cn[0], 0)))
        out[d] = ranked[:top_n]
    return out


def all_codes(members: dict[str, list[tuple[str, str]]]) -> list[str]:
    """名单中出现的全部代码(行情拉取清单)。"""
    return sorted({c for lst in members.values() for c, _ in lst})


# ====================== 费率 ======================
def stamp_rate(date: str, table: list[tuple[str, float]] | None = None) -> float:
    """卖出印花税:取生效日 ≤ date 的最近一档(表按生效日升序)。"""
    if table is None:
        import importlib
        importlib.reload(config)
        table = config.DV_STAMP_TAX
    rate = 0.0
    for eff, r in sorted(table):
        if eff <= date:
            rate = float(r)
    return rate


# ====================== 回测引擎 ======================
def effective_periods(period_dates: list[str], start_date: str | None = None,
                      end_date: str | None = None) -> list[str]:
    """按**会计期**过滤期次(会计期 = 调仓日的下一个月,如 2024-12-31 调仓 → 2025-01):
    调仓日收盘建仓,此后一整个月的收益归属其**次月会计期**。

    - start_date: 首个生效会计期 ≥ 该日期所在月(选月中任意一天效果相同)——
      选 2025-01 即从 2024-12-31 调仓那期起算,2025 年 1 月收益完整计入
    - end_date:   最后生效会计期 ≤ 该日期所在月,其后期次不再建仓调仓
    - None/空 = 该侧不限。过滤为空时兜底保留边界一期(页面已 clamp,纯防御)。
    """
    if not period_dates:
        return []
    out = list(period_dates)
    if start_date:
        sm = pd.Period(str(start_date)[:10], "M")
        out = [d for d in out if pd.Period(d, "M") + 1 >= sm]
    if end_date:
        em = pd.Period(str(end_date)[:10], "M")
        out = [d for d in out if pd.Period(d, "M") + 1 <= em]
    if not out:                        # 越界兜底:start 过晚→末期起;end 过早→仅首期
        if end_date and pd.Period(str(end_date)[:10], "M") \
                < pd.Period(period_dates[0], "M") + 1:
            return [period_dates[0]]
        return [period_dates[-1]]
    return out


def run_dv_backtest(period_dates: list[str], members: dict[str, list[tuple[str, str]]],
                    px: pd.DataFrame, trade_dates: list[str],
                    commission: float,
                    stamp_table: list[tuple[str, float]],
                    start_date: str | None = None,
                    end_date: str | None = None
                    ) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """价值型记账回测。返回 (portfolio_daily, trades, period_summary)。

    start_date/end_date 均为**会计期**口径(生效规则见 effective_periods):
    - start_date: 首个生效调仓日收盘建仓、净值 1.0 重新开始;None = 首期起全区间
    - end_date: 最后生效期持有到其会计期末——下一调仓日收盘截断(当天计当日
      收益但**不再调仓**);None / 无后续调仓日 = 持有到行情最新日
    portfolio_daily: date/n_stocks/account_return/fee/nav/drawdown(与主引擎同构)
    trades:         调仓日每笔成交 date/code/name/action/amount/fee
                    (amount/fee 均为占当日收盘组合权益的比例)
                    action ∈ {新进买入, 等权加仓, 等权减仓, 退出卖出}
    period_summary: 每期一行 调仓日/会计期/持仓数/新进/留存/退出/换手率/买入额/
                    卖出额/费用/期收益(金额均为占当日收盘组合权益的比例);
                    会计期 = 调仓日次月;期收益首期以建仓前 1.0 为基(含建仓费)
    """
    all_pds = list(period_dates)
    period_dates = effective_periods(all_pds, start_date, end_date)
    empty_pf = pd.DataFrame(columns=["date", "n_stocks", "account_return", "fee",
                                     "nav", "drawdown"])
    if px is None or px.empty or not period_dates or not trade_dates:
        return empty_pf, pd.DataFrame(), pd.DataFrame()

    start = period_dates[0]
    # 序列终点 = 最后生效期的会计期末(下一调仓日,当天计收益不调仓),或行情最新日
    i_last = all_pds.index(period_dates[-1])
    next_pd = all_pds[i_last + 1] if i_last + 1 < len(all_pds) else None
    end = min(next_pd, px.index[-1]) if next_pd else px.index[-1]
    dates = [d for d in trade_dates if start <= d <= end]
    period_set = {d for d in period_dates if d <= end}
    if not dates:
        return empty_pf, pd.DataFrame(), pd.DataFrame()

    cash = 1.0              # 现金(调仓时全仓投入,目标市值=总权益÷持股数)
    holdings: dict[str, float] = {}    # ts_code -> 持仓市值(收盘口径)
    names: dict[str, str] = {}         # ts_code -> 最近一次名单名
    nav, peak = 1.0, 1.0
    equity_prev = 1.0                   # 上一交易日收盘总权益(现金+持仓)
    pf_rows, trade_rows, period_rows = [], [], []

    for date in dates:
        row = px.loc[date] if date in px.index else None

        # 1) 持仓市值演进到当日收盘(无行情=停牌/退市 → 收益 0,价值冻结)
        if holdings:
            for code in holdings:
                r = row.get(code) if row is not None else None
                if r is not None and not pd.isna(r):
                    holdings[code] *= 1.0 + float(r)
        equity = cash + sum(holdings.values())
        acc_ret = (equity / equity_prev - 1.0) if equity_prev > 0 else 0.0
        fee_frac = 0.0

        # 2) 调仓(该期为名单日):收盘成交
        if date in period_set:
            new_list = members.get(date, [])
            for c, nm in new_list:
                names[c] = nm
            new_set = {c for c, _ in new_list}
            exits = [c for c in holdings if c not in new_set]
            kept = [c for c, _ in new_list if c in holdings]
            adds = [c for c, _ in new_list if c not in holdings]
            n_new = len(new_list)
            s_rate = stamp_rate(date, stamp_table)

            # 2a) 退出股全卖(收盘冻结值成交)
            exit_fee = 0.0
            sell_amt, buy_amt = 0.0, 0.0
            eq0 = equity if equity > 0 else 1.0   # 展示口径分母:当日收盘组合权益
            for c in exits:
                v = holdings.pop(c)
                f = v * (commission + s_rate)
                exit_fee += f
                sell_amt += v
                trade_rows.append({"date": date, "code": c, "name": names.get(c, c),
                                   "action": "退出卖出",
                                   "amount": v / eq0, "fee": f / eq0})

            # 2b) 等权目标市值 = (总权益−全部费用)÷持股数;再平衡费用依赖目标,
            #     目标又依赖费用 → 不动点迭代 3 次收敛(费率万级,2 次即到机器精度)
            E = equity - exit_fee
            target, rebal_fee = 0.0, 0.0
            for _ in range(3):
                target = E / n_new if n_new else 0.0
                rebal_fee = 0.0
                for c in kept:
                    diff = target - holdings[c]
                    if diff > 0:
                        rebal_fee += diff * commission
                    elif diff < 0:
                        rebal_fee += (-diff) * (commission + s_rate)
                for _c in adds:
                    rebal_fee += target * commission
                E = equity - exit_fee - rebal_fee
            target = E / n_new if n_new else 0.0   # 用收敛后的 E 定最终目标(cash≈0)

            # 2c) 执行再平衡/新进(留存股只交易差额,不重复买卖)
            for c in kept:
                diff = target - holdings[c]
                if diff > 0:
                    f = diff * commission
                    buy_amt += diff
                    trade_rows.append({"date": date, "code": c, "name": names.get(c, c),
                                       "action": "等权加仓",
                                       "amount": diff / eq0, "fee": f / eq0})
                elif diff < 0:
                    f = (-diff) * (commission + s_rate)
                    sell_amt += -diff
                    trade_rows.append({"date": date, "code": c, "name": names.get(c, c),
                                       "action": "等权减仓",
                                       "amount": (-diff) / eq0, "fee": f / eq0})
                holdings[c] = target
            for c in adds:
                f = target * commission
                buy_amt += target
                trade_rows.append({"date": date, "code": c, "name": names.get(c, c),
                                   "action": "新进买入",
                                   "amount": target / eq0, "fee": f / eq0})
                holdings[c] = target

            fee_total = exit_fee + rebal_fee
            cash = equity - fee_total - n_new * target
            fee_frac = fee_total / equity if equity > 0 else 0.0
            period_rows.append({
                "调仓日": date, "持仓数": n_new, "新进": len(adds), "留存": len(kept),
                "退出": len(exits),
                "换手率": round((sell_amt + buy_amt) / (2 * equity), 6) if equity > 0 else 0.0,
                "买入额": round(buy_amt / eq0, 6), "卖出额": round(sell_amt / eq0, 6),
                "费用": round(fee_frac, 8)})

        # 3) 净值(与主引擎同口径:nav ×= 1 + account_return − fee)
        net = round(acc_ret - fee_frac, 8)
        if net:
            nav = round(nav * (1 + net), 6)
        peak = max(peak, nav)
        pf_rows.append({"date": date, "n_stocks": len(holdings),
                        "account_return": round(acc_ret, 6),
                        "fee": round(fee_frac, 8), "nav": nav,
                        "drawdown": round(nav / peak - 1, 6) if peak > 0 else 0.0})
        equity_prev = cash + sum(holdings.values())

    portfolio = pd.DataFrame(pf_rows)

    # 4) 期收益:该期调仓日收盘(费后净值)→ 下一调仓日收盘;末期至行情终点
    trades = pd.DataFrame(trade_rows,
                          columns=["date", "code", "name", "action", "amount", "fee"])
    per = pd.DataFrame(period_rows)
    if not per.empty:
        nav_at = portfolio.set_index("date")["nav"]
        rets = []
        pds = per["调仓日"].tolist()
        for i, d in enumerate(pds):
            # 首期基 = 建仓前 1.0(序列首日=建仓日,nav 已扣建仓费;以 1.0 为基把
            # 建仓费计入首期期收益——"这笔钱从建仓前到下一调仓日赚了多少")
            n0 = 1.0 if i == 0 else float(nav_at.get(d, 1.0))
            nd = nav_at.get(pds[i + 1]) if i + 1 < len(pds) else nav_at.iloc[-1] \
                if len(nav_at) else None
            rets.append(round(float(nd) / n0 - 1, 6) if (n0 and nd is not None) else None)
        per["期收益"] = rets
        # 会计期 = 调仓日次月(该期收益归属的自然月)
        per["会计期"] = (pd.PeriodIndex(pd.to_datetime(per["调仓日"]), freq="M")
                         + 1).astype(str)
        cols = ["调仓日", "会计期"] + [c for c in per.columns
                                       if c not in ("调仓日", "会计期")]
        per = per[cols]
    return portfolio, trades, per


def forward_estimate(mu_annual: float, sd_monthly: float, months: int = 60,
                     n_sims: int = 20000, seed: int = 2027) -> dict:
    """前瞻收益蒙特卡洛:月对数收益 ~ N(ln(1+μ)/12, σ月),n_sims 条路径。

    返回:期末/年化分位与达标概率、逐月分位带(扇形图)、逐年年末分位(表)、
    期末倍数分布(对数分箱,直方图)。纯参数化情景推演,与历史回测无关;
    σ月 由调用方传入(默认取策略 2010 后月度收益波动约 5.7%)。
    月对数收益正态近似:60~120 个月内误差可接受,几何均值 ≤ 算术均值自动
    体现波动拖累;真实月收益有肥尾,长年数下尾部概率估计偏保守。
    """
    import numpy as np
    rng = np.random.default_rng(seed)
    lr = rng.normal(np.log1p(mu_annual) / 12.0, sd_monthly, (n_sims, months))
    cum = np.exp(lr.cumsum(axis=1))          # 各月末资金倍数 (n_sims, months)
    tot = cum[:, -1]
    ann = tot ** (12.0 / months) - 1         # 年化(期末倍数折算)
    out = {"总月数": months, "模拟次数": n_sims}
    for label, arr in (("累计倍数", tot), ("年化", ann)):
        out[f"{label}_P10"] = float(np.percentile(arr, 10))
        out[f"{label}_中位"] = float(np.percentile(arr, 50))
        out[f"{label}_P90"] = float(np.percentile(arr, 90))
    out["年化≥15%概率"] = float((ann >= 0.15).mean())
    out["年化≥10%概率"] = float((ann >= 0.10).mean())
    out["亏损概率"] = float((tot < 1.0).mean())
    out["翻倍概率"] = float((tot >= 2.0).mean())
    # 逐月分位带(扇形图):P10/P25/P50/P75/P90,逐月累计倍数
    qs = (10, 25, 50, 75, 90)
    band = np.percentile(cum, qs, axis=0)
    out["逐月分位"] = {f"P{q}": [float(v) for v in band[i]]
                       for i, q in enumerate(qs)}
    # 逐年年末倍数分位 + 回本/翻倍概率(年末 = 第 12y 个月末)
    out["逐年"] = []
    for y in range(1, months // 12 + 1):
        col = cum[:, y * 12 - 1]
        out["逐年"].append({
            "年末": y,
            "P10": float(np.percentile(col, 10)),
            "中位": float(np.percentile(col, 50)),
            "P90": float(np.percentile(col, 90)),
            "回本概率": float((col >= 1.0).mean()),
            "翻倍概率": float((col >= 2.0).mean()),
        })
    # 期末倍数分布:对数分箱(倍数跨数量级,线性分箱低倍数段会挤成一堆)
    lo, hi = float(np.log10(tot.min())), float(np.log10(tot.max()))
    if hi <= lo:
        hi = lo + 1e-9
    edges = np.linspace(lo, hi, 61)
    counts, _ = np.histogram(np.log10(tot), bins=edges)
    out["直方图"] = {
        "中心": [float(v) for v in 10 ** (edges[:-1] + np.diff(edges) / 2)],
        "占比": [float(c) / n_sims for c in counts],
    }
    return out


def metrics(portfolio: pd.DataFrame, periods: pd.DataFrame) -> dict:
    """红利策略概览指标(年化按日历年,与原明细一致)。"""
    out = {"年化收益": None, "累计净值": None, "最大回撤": None, "区间": "—",
           "期数": 0, "月胜率": None, "均持仓": None}
    if portfolio is None or portfolio.empty:
        return out
    import datetime as dt
    d0 = dt.date.fromisoformat(portfolio["date"].iloc[0])
    d1 = dt.date.fromisoformat(portfolio["date"].iloc[-1])
    years = max((d1 - d0).days / 365.25, 1e-9)
    nav_end = float(portfolio["nav"].iloc[-1])
    out["累计净值"] = nav_end
    out["年化收益"] = nav_end ** (1.0 / years) - 1
    out["最大回撤"] = float(portfolio["drawdown"].min())
    out["区间"] = f"{portfolio['date'].iloc[0]} ~ {portfolio['date'].iloc[-1]}"
    out["均持仓"] = float(portfolio["n_stocks"].mean())
    if periods is not None and not periods.empty:
        r = periods["期收益"].dropna()
        out["期数"] = len(r)
        out["月胜率"] = float((r > 0).mean()) if len(r) else None
    return out
