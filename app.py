r"""股票推荐回测 Web 应用(Streamlit 唯一入口)。

运行: .venv\Scripts\python.exe -m streamlit run app.py
"""
from datetime import date, datetime, timedelta
import importlib
import json
from pathlib import Path

import pandas as pd
import streamlit as st
import plotly.graph_objects as go

import config
import data_fetcher as fetcher
import backtest
import dividend_strategy as dv
from config import (TS_TOKEN, DB_PATH, INPUT_DIR, OUTPUT_DIR, EXCEL_COLUMNS,
                    REGIME_FILE_NAME, DEFAULT_INPUT_FILE, BENCHMARKS, BENCHMARK_COMBO)
from indicators import benchmark_navs, body_return, daily_return
from rules import (make_fixed_hold_rule, make_hold_n_days, make_regime_rule,
                   make_slot_rule, prev_gain_discard, slot_capacity, target_keys)

st.set_page_config(page_title="股票交易系统", layout="wide",
                   initial_sidebar_state="expanded")

# ====================== 配色(红涨绿跌,中国股市惯例) ======================
# 注:红绿对色觉障碍者区分度低,但涨跌方向已由柱形上下位置 + 数值文本双重编码,
# 不依赖颜色单独传达含义(领域惯例优先)。
RED = "#C62828"        # 涨
GREEN = "#2E7D32"      # 跌
NEUTRAL = "#1F4E79"    # 净值曲线
MARKER = "#888888"     # 日期推进虚线
GRID = "rgba(0,0,0,0.08)"
GREEN_FILL = "rgba(46,125,50,0.25)"
BENCH_COLORS = ["#E65100", "#6A1B9A", "#2E7D32", "#B71C1C", "#00838F"]  # 基准曲线配色

# ====================== 回测算法(侧边栏可切换) ======================
ALGO_REGIME = "攻防转换"          # 仓位表攻防切换,持最近 y/z 条推荐(参数在 config.py)
ALGO_FIXED = "固定持有N日等权"     # 推荐起始日开盘买入,持有 N 个交易日,第 N+1 日开盘卖出,每日等权
ALGO_SLOT = "限仓轮换"            # 每只固定 W 成仓位(其余现金),FIFO 新老替换,持有 D 个交易日到期全卖


def _ensure_dirs():
    for d in (INPUT_DIR, OUTPUT_DIR, DB_PATH.parent):
        d.mkdir(parents=True, exist_ok=True)


# ====================== 输入解析 ======================
def parse_excel(source) -> dict:
    """读取输入 Excel(开头版格式)→ 推荐记录。source 为路径或上传文件对象。"""
    df = pd.read_excel(source, engine="openpyxl")
    name_col = EXCEL_COLUMNS["name"]
    date_col = EXCEL_COLUMNS["date"]
    missing = [c for c in EXCEL_COLUMNS.values() if c not in df.columns]
    if missing:
        raise ValueError(f"输入文件缺少必需列:{missing}")
    df = df.dropna(subset=[name_col, date_col]).copy()
    names = df[name_col].astype(str).str.strip()
    dates = pd.to_datetime(df[date_col], errors="coerce")
    dropped_dates = int(dates.isna().sum())
    df["_date"] = dates.dt.strftime("%Y-%m-%d")
    df = df[dates.notna()].reset_index(drop=True)
    names = names[dates.notna()].reset_index(drop=True)

    resolved = fetcher.resolve_names(names.tolist())
    rows, unmatched = [], []
    for i, name in enumerate(names):
        r = resolved.get(name)
        if r is None:
            unmatched.append(name)
            continue
        symbol, ts_code, _market, db_name = r
        rows.append({"ts_code": ts_code, "name": db_name,
                     "start_date": df["_date"].iloc[i]})
    return {"recs": pd.DataFrame(rows), "unmatched": unmatched,
            "dropped_dates": dropped_dates, "total": len(names)}


def parse_regime_file(path):
    """读仓位/防守文件(结构见 RULES.md):「仓位」sheet → 攻防区间;
    「防守」sheet → 防守列表,股票代码列有值直接推断代码,缺代码用名称匹配。"""
    xls = pd.ExcelFile(path, engine="openpyxl")
    pos_df = xls.parse("仓位")
    regime = []
    for _, r in pos_df.iterrows():
        s = pd.to_datetime(r.get("起始日期"), errors="coerce")
        e = pd.to_datetime(r.get("结束日期"), errors="coerce")
        p = pd.to_numeric(r.get("仓位"), errors="coerce")
        if pd.isna(s) or pd.isna(e) or pd.isna(p):
            continue
        regime.append((s.strftime("%Y-%m-%d"), e.strftime("%Y-%m-%d"), float(p)))

    def_df = xls.parse("防守")
    def_df = def_df.dropna(subset=["起始日期"]).copy()
    def_df["_date"] = pd.to_datetime(def_df["起始日期"], errors="coerce").dt.strftime("%Y-%m-%d")
    def_df = def_df[def_df["_date"].notna()]
    need_resolve = []
    for _, r in def_df.iterrows():
        code = r.get("股票代码")
        if code is None or pd.isna(code) or not str(code).strip():
            raw_name = r.get("股票名称")
            name = "" if raw_name is None or pd.isna(raw_name) else str(raw_name).strip()
            if name:
                need_resolve.append(name)
    resolved = fetcher.resolve_names(need_resolve) if need_resolve else {}
    rows = []
    for _, r in def_df.iterrows():
        code = r.get("股票代码")
        raw_name = r.get("股票名称")
        name = "" if raw_name is None or pd.isna(raw_name) else str(raw_name).strip()
        ts_code = None
        if code is not None and not pd.isna(code) and str(code).strip():
            ts_code = fetcher.get_ts_code(str(code).strip())
        else:
            hit = resolved.get(name)
            if hit is None:
                continue
            ts_code, name = hit[1], hit[3]
        rows.append((ts_code, name, r["_date"]))
    # 同代码去重:同一标的写多行会开成两笔仓、权重翻倍,只保留起始日期最新的一行
    by_code = {}
    for ts_code, name, d in rows:
        if ts_code not in by_code or d > by_code[ts_code][2]:
            by_code[ts_code] = (ts_code, name, d)
    defense = [(f"D{k}", *row) for k, row in enumerate(by_code.values())]
    return {"regime": regime, "defense": defense}


def _parse_regime_into_state(path):
    """按文件修改时间缓存仓位/防守解析结果。"""
    mkey = f"regime:{path.name}:{path.stat().st_mtime_ns}"
    if st.session_state.get("_regime_mkey") == mkey:
        return
    try:
        st.session_state.regime_data = parse_regime_file(path)
        st.session_state._regime_mkey = mkey
    except Exception as e:
        st.error(f"仓位/防守文件解析失败:{e}")


# ====================== 策略参数(每次页面重跑重读;保存 config.py 后 ~2 秒自动生效) ======================
def _strategy_params():
    """主动 reload config 读策略参数。

    不用模块顶部 from-import:Python 缓存模块,页面重跑只会拿到旧值。
    config.py 是纯数据文件,reload 无副作用。token/路径变更仍需重启。
    防御:长时间运行的 server 进程多次热重载后,命名空间里的 config 可能是
    __spec__ 丢失的旧模块对象(实测 reload 报 "module config not in
    sys.modules"),先按名重取;sys.modules 条目同样损坏时强制重导。
    """
    import config
    if getattr(config, "__spec__", None) is None:
        import sys
        sys.modules.pop("config", None)
        import config
    importlib.reload(config)
    return (config.X_THRESHOLD, config.Y_OFFENSE, config.Z_DEFENSE,
            config.FEE, config.OPEN_GAP_SKIP, config.PREV_DAY_GAIN_SKIP,
            config.MAX_PER_DAY, config.LIMIT_UP_SKIP)


_CONFIG_PATH = Path(config.__file__)


@st.fragment(run_every=2)
def _watch_config():
    """每 2 秒检查 config.py 修改时间,变化则整页重跑(重读参数→缓存失效→重算)。

    必须用 fragment 轮询:st.tabs 切 tab、展开收起等是纯前端操作,不触发脚本重跑,
    仅靠交互永远等不到参数生效。fragment 定时器独立于主脚本,页面开着就一直监视。
    """
    mtime = _CONFIG_PATH.stat().st_mtime_ns
    prev = st.session_state.get("_cfg_mtime")
    st.session_state._cfg_mtime = mtime
    if prev is not None and mtime != prev:
        st.rerun(scope="app")


_watch_config()
@st.cache_data(show_spinner=False)
def _load_market(db_key: str, version: int) -> pd.DataFrame:
    return fetcher.load_market_data(db_key)


@st.cache_data(show_spinner=False)
def _load_trade_dates(db_key: str, version: int) -> list:
    return fetcher.load_trade_dates(db_key)


@st.cache_data(show_spinner=False)
def _bars_by_date(db_key: str, version: int) -> dict:
    """{date: {ts_code: bar}} 形式的行情(交易计划页前收涨幅过滤用,带缓存)。"""
    return backtest._build_bars_by_date(_load_market(db_key, version))


@st.cache_data(show_spinner=False)
def _ensure_benchmarks(db_key: str, bench_ver: int, start: str, codes: tuple) -> dict:
    """基准数据缺口自动补拉(按 bench_version/区间起点缓存,缺什么补什么)。
    db_key 即目标库路径(主 tab=market.db,红利策略 tab=dividend.db)。"""
    return fetcher.ensure_benchmarks(list(codes), start, db_path=db_key)


@st.cache_data(show_spinner=False)
def _load_benchmarks(db_key: str, bench_ver: int, codes: tuple) -> pd.DataFrame:
    return fetcher.load_benchmark_data(list(codes), db_path=db_key)


# ====================== 红利策略(逐期名单回测,独立引擎/独立缓存) ======================
def _dv_files_stamp() -> tuple:
    """红利策略输入文件指纹(Excel + HTML 骨架):文件改动/替换后缓存自动失效。"""
    def _mt(p: Path) -> int:
        return int(p.stat().st_mtime) if p.exists() else -1
    return (config.DV_INPUT_FILE, _mt(INPUT_DIR / config.DV_INPUT_FILE),
            _mt(INPUT_DIR / config.DV_HTML_FILE))


@st.cache_data(show_spinner=False)
def _dv_periods(file_key: tuple) -> tuple:
    """(升序调仓日列表, {调仓日: [(ts_code, name)]})。"""
    return dv.load_periods(INPUT_DIR)


@st.cache_data(show_spinner=False)
def _dv_px(db_key: str, version: int) -> pd.DataFrame:
    """红利策略行情宽表(行=交易日,列=ts_code,值=日收益)。"""
    return fetcher.load_dv_px(db_key)


@st.cache_data(show_spinner=False)
def _run_dv_backtest(file_key: tuple, db_key: str, version: int, commission: float,
                     stamp: tuple, engine_ver: str, start: str = "",
                     end: str = "", top_n: int = 0) -> tuple:
    """红利策略全量回测(缓存键:输入文件指纹+数据版本+费率+引擎指纹+起止日+top_n)。
    start/end: 会计期口径('YYYY-MM-DD',生效规则见 dv.effective_periods——所选
    月份为首个/最后一个收益会计期,月中任意一天同效);空 = 该侧不限。
    top_n: 每期只取股息率排名前 N 只;0 = 全部名单股(原策略口径)。
    返回 (portfolio, trades, period_summary, members截断后, 生效期次列表)。"""
    period_dates, members, yields = _dv_periods(file_key)
    eff = dv.effective_periods(period_dates, start or None, end or None)
    members = dv.apply_top_n(members, yields, top_n or None)
    px = _dv_px(db_key, version)
    trade_dates = _load_trade_dates(db_key, version)
    portfolio, trades, per = dv.run_dv_backtest(period_dates, members, px, trade_dates,
                                                commission, list(stamp),
                                                start_date=start or None,
                                                end_date=end or None)
    return portfolio, trades, per, members, eff


def _dv_overlay_series(dv_pf: pd.DataFrame, start_str: str,
                       show_dates: list[str]) -> list | None:
    """红利策略净值对齐到主组合区间:按区间**前一交易日**收盘重定基(=1,与基准线同口径),
    reindex+前向填充(红利库与主库共用 SSE 日历,正常逐日对齐,填充只是防御)。
    红利策略终点(回测结束会计期截断)之后不前向填充——置 NaN 断线,避免画出平台线。
    策略起点晚于区间锚点(用户把起始日选到区间开始之后)时返回 None 不叠加——
    缺重定基锚点的对比线会让超额卡失真。"""
    if dv_pf is None or dv_pf.empty:
        return None
    s = dv_pf.set_index("date")["nav"]
    prior = s[s.index < start_str]
    if not len(prior):
        return None
    base = float(prior.iloc[-1])
    s_dt = pd.Series(s.values, index=pd.to_datetime(s.index))
    aligned = s_dt.reindex(pd.DatetimeIndex(pd.to_datetime(show_dates))).ffill()
    aligned[aligned.index > s_dt.index[-1]] = float("nan")   # 截断点后断线
    return (aligned / base).round(6).tolist()


def _nav_series_to_daily(base) -> list | None:
    """重定基净值序列 → 逐日收益序列(首日=0)。组合净值页与红利策略页共用。"""
    if not base:
        return None
    out, prev = [], 1.0
    for _v in base:
        _v = float(_v)
        out.append(_v / prev - 1 if prev else 0.0)
        prev = _v
    return out


def _engine_stamp() -> str:
    """引擎源码 mtime 指纹:backtest/rules/indicators/app 代码一改,缓存 key 随之变化,
    避免输入文件没变时页面继续用旧口径的回测结果(如改 bug 后买入日期仍旧值)。
    app.py 也计入:_build_rule_and_recs 在 app.py 里,规则构造口径变了同样要重算。
    dividend_strategy.py 同理(红利策略引擎口径变化要触发重算)。"""
    root = Path(__file__).parent
    return ";".join(f"{name}:{int((root / name).stat().st_mtime)}"
                    for name in ("backtest.py", "rules.py", "indicators.py",
                                 "app.py", "dividend_strategy.py"))


# 策略参数作为 _run_backtest 签名的一部分:参数值变化 → 缓存自动失效重算
def _build_rule_and_recs(recs_tuple: tuple, regime_key, x: float, y: int, z: int,
                         gap: float | None = None, prev_gain: float | None = None,
                         mpd: int | None = None, limit_fill: bool = False,
                         algo: str = ALGO_REGIME, hold_days: int = 5,
                         slot_w: float = 0.1, slot_d: int = 10):
    """推荐元组 + 仓位/防守状态 → (并入防守行的 recs_all, 规则实例)。每次调用新建规则。

    algo=ALGO_FIXED 时只用 Excel 推荐池(防守列表与攻防过滤参数不适用),
    规则为固定持有 N 日等权(见 rules.make_fixed_hold_rule)。
    algo=ALGO_SLOT 时同日同股合并(名称+推荐日期相同只占一个仓位)后,
    规则为限仓轮换(见 rules.make_slot_rule):每只 slot_w 成、FIFO 新老替换、
    持有 slot_d 个交易日后到期全卖;引擎按真实成数加权计净值,其余资金为现金。
    """
    recs = pd.DataFrame(list(recs_tuple),
                        columns=["ts_code", "name", "start_date"])
    if algo == ALGO_FIXED:
        return recs, make_fixed_hold_rule(int(hold_days))
    if algo == ALGO_SLOT:
        # 同日同股合并:名称+推荐日期相同的多行只占一个仓位(保留首行)
        recs = recs.drop_duplicates(subset=["ts_code", "start_date"],
                                    keep="first").reset_index(drop=True)
        # slot_w 已是小数成数(0.1 = 1 成,调用方从页面"成"换算),直接进规则/引擎
        return recs, make_slot_rule(float(slot_w), int(slot_d))
    if regime_key is None:
        return recs, make_hold_n_days(10)  # 仓位/防守文件缺失时的退回规则
    regime, defense = regime_key
    # 防守行并入 recs 交给引擎(pos 编号接在进攻之后),引擎才知道防守代码、能执行买入
    base = len(recs)
    defense_rows = [(base + i, ts_code, name, start_date)
                    for i, (_pid, ts_code, name, start_date) in enumerate(defense)]
    recs_all = pd.concat(
        [recs, pd.DataFrame([d[1:] for d in defense_rows],
                            columns=["ts_code", "name", "start_date"])],
        ignore_index=True)
    return recs_all, make_regime_rule(list(regime), defense_rows, x, y, z, gap,
                                      prev_gain, mpd, limit_fill)


def _run_engine(recs_all, rule, db_key: str, version: int, fee: dict):
    market = _load_market(db_key, version)
    trade_dates = _load_trade_dates(db_key, version)
    return backtest.run_backtest(recs_all, market, trade_dates, rule=rule, fee=fee)


@st.cache_data(show_spinner=False)
def _run_backtest(recs_tuple: tuple, regime_key, db_key: str, version: int,
                  x: float, y: int, z: int, gap: float | None,
                  prev_gain: float | None, mpd: int | None, limit_fill: bool,
                  fee: dict, algo: str = ALGO_REGIME, hold_days: int = 5,
                  slot_w: float = 0.1, slot_d: int = 10, engine_ver: str = ""):
    recs_all, rule = _build_rule_and_recs(recs_tuple, regime_key, x, y, z, gap,
                                          prev_gain, mpd, limit_fill,
                                          algo, hold_days, slot_w, slot_d)
    return _run_engine(recs_all, rule, db_key, version, fee)


@st.cache_data(show_spinner=False)
def _run_backtest_x0(recs_tuple: tuple, regime_key, db_key: str, version: int,
                     y: int, z: int, gap: float | None, prev_gain: float | None,
                     mpd: int | None, limit_fill: bool, fee: dict,
                     engine_ver: str = ""):
    """单押对比组合:X_THRESHOLD=0 的同规则回测(仓位表覆盖到的交易日永远进攻,
    持最近 y 条推荐;未覆盖日仍按防守兜底)。其余口径(开盘涨幅/前收涨幅过滤/
    单日上限/涨跌停可成交性/费率/停牌顺延/等权满仓)与主回测一致,仅用于净值
    对比展示。"""
    recs_all, rule = _build_rule_and_recs(recs_tuple, regime_key, 0.0, y, z, gap,
                                          prev_gain, mpd, limit_fill)
    _, portfolio, _ = _run_engine(recs_all, rule, db_key, version, fee)
    return portfolio


# ====================== 图表 ======================
def _base_layout(title: str, height: int, pct_y: bool) -> dict:
    return dict(
        title=dict(text=title, font=dict(size=14)),
        height=height, margin=dict(t=40, b=30, l=55, r=15),
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        xaxis=dict(gridcolor=GRID, tickfont=dict(size=11),
                   tickformat="%m-%d"),   # 坐标只显示 月-日(如 11-02),悬停仍看完整日期
        yaxis=dict(gridcolor=GRID, tickfont=dict(size=11),
                   tickformat=".0%" if pct_y else None),
        hovermode="x unified", showlegend=False,
    )


def fig_daily_returns(portfolio: pd.DataFrame, sel_dt) -> go.Figure:
    colors = [RED if v >= 0 else GREEN for v in portfolio["account_return"]]
    fig = go.Figure(go.Bar(
        x=portfolio["_dt"], y=portfolio["account_return"], marker_color=colors,
        customdata=[[n] for n in portfolio["n_stocks"]],
        hovertemplate="%{x|%Y-%m-%d}<br>账户收益 %{y:.2%}<br>持仓 %{customdata[0]} 只<extra></extra>",
    ))
    fig.update_layout(**_base_layout("每日账户收益(红涨绿跌,柱形方向亦表涨跌)", 280, pct_y=True))
    fig.add_vline(x=sel_dt, line=dict(color=MARKER, width=1, dash="dash"))
    return fig


def _base_nav_before(pf: pd.DataFrame, start_str: str) -> float:
    """区间重定基基准:开始日**前一交易日**的收盘净值,区间首日自身的当日收益计入曲线;
    开始日已是全历史首日(无前一日)时为 1.0(引擎初始净值,首日收益从绝对起点起算)。"""
    prev = pf[pf["date"] < start_str]
    base = float(prev["nav"].iloc[-1]) if len(prev) else 1.0
    return base or 1.0


def fig_nav(portfolio: pd.DataFrame, sel_dt, bench: dict | None = None,
            dan: list | None = None) -> go.Figure:
    """组合净值曲线(粗线)+ 单押对照(虚线)+ 基准同期对比曲线(细线)。

    bench: {名称: 净值序列},与组合同区间、按前一交易日收盘重定基(=1)。
    dan:   单押(X_THRESHOLD=0)净值序列,与组合同区间、同口径重定基。
    单击图例项可隐藏/恢复该曲线(Plotly 原生交互),双击只看单条。
    """
    fig = go.Figure()
    fig.add_trace(go.Scatter(
        x=portfolio["_dt"], y=portfolio["nav"], mode="lines", name="组合",
        line=dict(color=NEUTRAL, width=3),
        hovertemplate="%{x|%Y-%m-%d}<br>组合 %{y:.4f}<extra></extra>",
    ))
    if dan is not None:
        fig.add_trace(go.Scatter(
            x=portfolio["_dt"], y=dan, mode="lines", name="单押",
            line=dict(color="#1565C0", width=1.8, dash="dash"),
            hovertemplate="%{x|%Y-%m-%d}<br>单押 %{y:.4f}<extra></extra>",
        ))
    for i, (name, ys) in enumerate((bench or {}).items()):
        fig.add_trace(go.Scatter(
            x=portfolio["_dt"], y=ys, mode="lines", name=name,
            line=dict(color=BENCH_COLORS[i % len(BENCH_COLORS)], width=1.4),
            hovertemplate=f"%{{x|%Y-%m-%d}}<br>{name} %{{y:.4f}}<extra></extra>",
        ))
    fig.update_layout(**_base_layout("组合累计净值(区间前一交易日=1,点击图例显隐)", 320, pct_y=False))
    fig.update_layout(showlegend=bool(bench) or dan is not None,
                      legend=dict(orientation="h", yanchor="bottom", y=1.02,
                                  xanchor="right", x=1, font=dict(size=11)))
    fig.add_hline(y=1, line=dict(color="#999999", width=1, dash="dot"))
    fig.add_vline(x=sel_dt, line=dict(color=MARKER, width=1, dash="dash"))
    return fig


# ====================== 图例显隐记忆(隐形桥接组件) ======================
# 1.67 的 st.plotly_chart 直接把 Plotly 画在主文档(.js-plotly-plot,无 iframe)。
# 本组件不渲染任何可见内容、不碰图表本身,只在浏览器里定位净值图 div:
# 加载后按 ui_prefs 应用上次显隐,并监听 plotly_restyle(图例单击/双击都触发)
# 回传可见曲线名,由 Python 写 ui_prefs.json。图例点击从此有记忆。
# 失败模式:若未来 Streamlit 改了内部 DOM 结构,选择器找不到图 → 仅记忆功能
# 失效,页面渲染完全不受影响(图本体仍是原生 st.plotly_chart)。
_LEGEND_SYNC_JS = """\
export default function (component) {
  const { data, parentElement, setStateValue } = component

  // 重渲染时 export 会重跑,而 gd 上的事件处理器随每次 plotly newPlot 被清空——
  // 用挂在容器上的可变 store 让处理器始终读到最新 data,并用定时巡检重挂
  const store = (parentElement._legendStore = parentElement._legendStore || { lastSig: null })
  store.saved = data.saved

  function visibleNames(gd) {
    const out = []
    for (const t of gd.data || []) {
      if (t.name) out.push([t.name, t.visible !== false && t.visible !== "legendonly"])
    }
    return out.filter((p) => p[1]).map((p) => p[0])
  }

  function sig(gd) { return visibleNames(gd).join("|") }

  function isNavChart(gd) {
    try {
      const t = gd._fullLayout && gd._fullLayout.title && gd._fullLayout.title.text
      return (typeof t === "string" && t.indexOf("组合累计净值") !== -1) ||
             (gd.data || []).some((tr) => tr.name === "组合")
    } catch (e) { return false }
  }

  function applySaved(gd) {
    if (!Array.isArray(store.saved)) return
    const want = new Set(store.saved)
    const idx = [], vals = []
    ;(gd.data || []).forEach((tr, i) => {
      const v = tr.name && !want.has(tr.name) ? "legendonly" : true
      if (tr.visible !== v) { idx.push(i); vals.push(v) }
    })
    if (!idx.length) return
    // plotly 新版已移除 gd.restyle 等 div 方法;用全局 Plotly(Streamlit 已暴露)
    const P = window.Plotly
    if (P && typeof P.restyle === "function") P.restyle(gd, { visible: vals }, idx)
    store.lastSig = sig(gd)
  }

  function onRestyle(gd) {
    const s = sig(gd)
    if (gd._legendSig !== s) {           // 去重:applySaved 触发的 restyle 不回传
      gd._legendSig = s
      store.lastSig = s
      setStateValue("visible", visibleNames(gd))   // → Python 落盘
    }
  }

  // newPlot 会清掉 gd 的全部事件监听并重置 visible;监听器在 = 图没被重画。
  // 监听器丢了 → 重挂 + 重放存档;监听器还在但显隐变了 → 用户点了图例 → 回传。
  // 另:图在隐藏 tab 里时 restyle 不生效,所以「首次变为可见」也要重放一次存档
  // (对隐藏图重放无害,可见时对齐才是关键)。
  function tick() {
    document.querySelectorAll(".js-plotly-plot").forEach((gd) => {
      if (!isNavChart(gd)) return
      // 监听器登记在 gd._ev._events(EventEmitter 实例);newPlot 清空它
      const evReg = gd._ev && gd._ev._events
      const hasListener = evReg ? !!evReg.plotly_restyle : gd._legendHooked
      if (!hasListener) {
        if (gd.removeAllListeners) {
          gd.removeAllListeners("plotly_restyle")
          gd.removeAllListeners("plotly_react")
        }
        if (typeof gd.on !== "function") return
        gd.on("plotly_restyle", () => onRestyle(gd))
        gd.on("plotly_react", () => applySaved(gd))
        gd._legendHooked = true
        gd._legendAppliedVis = false
        applySaved(gd)
        store.lastSig = sig(gd)
        return
      }
      const visNow = gd.getBoundingClientRect().width > 50
      if (visNow && !gd._legendAppliedVis) {
        gd._legendAppliedVis = true
        applySaved(gd)
        return
      }
      const s = sig(gd)
      if (s !== store.lastSig) {
        store.lastSig = s
        gd._legendSig = s
        setStateValue("visible", visibleNames(gd))
      }
    })
  }

  if (!parentElement._scanTimer) parentElement._scanTimer = setInterval(tick, 400)
  tick()

  return () => {
    if (parentElement._scanTimer) { clearInterval(parentElement._scanTimer); parentElement._scanTimer = null }
  }
}
"""

_LEGEND_SYNC = st.components.v2.component(
    "legend_sync", html="<div style='display:none'></div>", js=_LEGEND_SYNC_JS)
LEGEND_SYNC_KEY = "legend_sync"


def legend_sync() -> None:
    """挂载图例显隐记忆组件:组件回传状态优先,否则读 ui_prefs.json。"""
    comp_state = st.session_state.get(LEGEND_SYNC_KEY, {})
    saved = (comp_state["visible"] if "visible" in comp_state
             else _load_ui_prefs().get("nav_shown"))

    def _on_visible_change():
        val = st.session_state.get(LEGEND_SYNC_KEY, {}).get("visible")
        if val is not None:
            _save_ui_pref("nav_shown", list(val))

    _LEGEND_SYNC(key=LEGEND_SYNC_KEY, data={"saved": saved},
                 on_visible_change=_on_visible_change)


def fig_drawdown(portfolio: pd.DataFrame, sel_dt) -> go.Figure:
    fig = go.Figure(go.Scatter(
        x=portfolio["_dt"], y=portfolio["drawdown"], mode="lines",
        line=dict(color=GREEN, width=2), fill="tozeroy", fillcolor=GREEN_FILL,
        hovertemplate="%{x|%Y-%m-%d}<br>回撤 %{y:.2%}<extra></extra>",
    ))
    fig.update_layout(**_base_layout("组合最大回撤", 280, pct_y=True))
    fig.add_vline(x=sel_dt, line=dict(color=MARKER, width=1, dash="dash"))
    return fig


def fig_dv_nav(p: pd.DataFrame, bench: dict | None = None,
               log_y: bool = True) -> go.Figure:
    """红利策略累计净值(2006 年起点绝对净值)+ 基准对比曲线。

    20 年 80+ 倍净值线性坐标早期会压成直线,默认对数坐标(可关)。
    bench: {名称: 与 p 等长净值序列}(benchmark_navs 产出,基准早于上市日段为持平线)。
    """
    fig = go.Figure(go.Scatter(
        x=p["_dt"], y=p["nav"], mode="lines", name="红利策略",
        line=dict(color=NEUTRAL, width=3),
        hovertemplate="%{x|%Y-%m-%d}<br>红利策略 %{y:.4f}<extra></extra>",
    ))
    for i, (name, ys) in enumerate((bench or {}).items()):
        fig.add_trace(go.Scatter(
            x=p["_dt"], y=ys, mode="lines", name=name,
            line=dict(color=BENCH_COLORS[i % len(BENCH_COLORS)], width=1.4),
            hovertemplate=f"%{{x|%Y-%m-%d}}<br>{name} %{{y:.4f}}<extra></extra>",
        ))
    fig.update_layout(**_base_layout(
        "红利策略累计净值(2006 年起点=1,点击图例显隐)", 320, pct_y=False))
    if log_y:
        fig.update_layout(yaxis=dict(type="log"))
    fig.update_layout(showlegend=True,
                      legend=dict(orientation="h", yanchor="bottom", y=1.02,
                                  xanchor="right", x=1, font=dict(size=11)))
    fig.add_hline(y=1, line=dict(color="#999999", width=1, dash="dot"))
    return fig


# ====================== 表格着色 ======================
def _pct_cell(v):
    if v is None or pd.isna(v):
        return ""
    if v > 0.01:
        return "background-color: #FFE6E6; color: #B71C1C"
    if v < -0.01:
        return "background-color: #E6FFE6; color: #1B5E20"
    return "background-color: #F5F5F5"


def style_holdings(df: pd.DataFrame):
    """对已重命名为中文列名的表着色:红涨绿跌,百分比格式。"""
    pct_cols = [c for c in df.columns
                if c in ("开盘涨幅", "实体涨幅", "收盘涨幅", "当日收益率", "累计收益")]
    fmt = {c: "{:.2%}" for c in pct_cols}
    if "仓位占比" in df.columns:
        fmt["仓位占比"] = "{:.1%}"
    return df.style.map(_pct_cell, subset=pct_cols).format(fmt)


# ====================== 日期导航(每日持仓/组合净值共用) ======================
def _nearest_trade_date(dates: list[str], d: str) -> str:
    """把任意日历日期就近对齐到交易日(两侧距离相等取较早的一天),超范围夹到边界。"""
    if d <= dates[0]:
        return dates[0]
    if d >= dates[-1]:
        return dates[-1]
    idx = next((i for i, x in enumerate(dates) if x >= d), len(dates) - 1)
    if dates[idx] == d:
        return d
    if idx == 0:
        return dates[0]
    before, after = dates[idx - 1], dates[idx]
    t = pd.Timestamp(d)
    return before if (t - pd.Timestamp(before)) <= (pd.Timestamp(after) - t) else after


def _load_ui_prefs() -> dict:
    """UI 偏好(跨 session 记忆),存 cache/ui_prefs.json(不入 git)。"""
    try:
        return json.loads((DB_PATH.parent / "ui_prefs.json").read_text(encoding="utf-8"))
    except Exception:
        return {}


def _save_ui_pref(key: str, value) -> None:
    prefs = _load_ui_prefs()
    prefs[key] = value
    try:
        (DB_PATH.parent / "ui_prefs.json").write_text(
            json.dumps(prefs, ensure_ascii=False), encoding="utf-8")
    except Exception:
        pass  # 偏好写失败不影响功能,退回默认行为


def _clamp_pref_date(raw, first: str, last: str):
    """偏好里存的日期夹回当前数据范围内(输入文件/行情变了也不报错)。"""
    if not raw:
        return None
    try:
        d = pd.Timestamp(raw).date()
    except Exception:
        return None
    lo, hi = pd.Timestamp(first).date(), pd.Timestamp(last).date()
    return min(max(d, lo), hi)


def _dv_pref_range(pds_raw: list[str]) -> tuple:
    """红利策略起止控件(会计期口径)的可选范围:
    (首期会计期月初, 末期会计期月末)——首期调仓日的次月 ~ 末期调仓日的次月。"""
    lo = (pd.Timestamp(pds_raw[0]).to_period("M") + 1).start_time.date()
    hi = (pd.Timestamp(pds_raw[-1]).to_period("M") + 1).end_time.date()
    return lo, hi


def _date_nav(prefix: str, dates: list[str], label: str,
              with_end: bool = True, quick: bool = False) -> tuple[str, str, str]:
    """日期选择控件 + 滑块。

    with_end=False(每日持仓):单个「日期」卡片即所选日期,与滑块双向同步——
      改卡片 → 滑块/持仓跟随(非交易日就近对齐到交易日);拖滑块 → 卡片跟随。
    with_end=True(组合净值):开始/结束日期定义展示区间,滑块在区间内选日,
      图表随区间截取,净值按区间重定基。
    quick=True(需 with_end=True):区间上方加快捷按钮 本周/本月/近三月/今年/全部,
      点击即写入开始/结束日期并持久化(与手动改日期框同一偏好存储)。
    prefix 区分两个 tab 的控件 key;只影响展示,不影响回测。
    返回 (选中日期, 开始日期, 结束日期),均为 'YYYY-MM-DD' 字符串。
    """
    ss = st.session_state
    dset = set(dates)
    first, last = dates[0], dates[-1]
    sel_key = f"{prefix}_sel"

    if sel_key not in ss or ss[sel_key] not in dset:
        ss[sel_key] = last            # 首次/数据刷新后默认最后交易日

    if not with_end:
        # 每日持仓:卡片与滑块选同一天,on_change 回调在下一次运行前触发,实现双向同步
        date_key = f"{prefix}_date"
        if date_key not in ss:
            ss[date_key] = pd.Timestamp(last).date()

        def _on_card():
            ss[sel_key] = _nearest_trade_date(dates, ss[date_key].isoformat())

        def _on_slider():
            ss[date_key] = pd.Timestamp(ss[sel_key]).date()

        date_val = st.date_input("日期", min_value=pd.Timestamp(first).date(),
                                 max_value=pd.Timestamp(last).date(),
                                 format="YYYY-MM-DD", key=date_key, on_change=_on_card)
        sel = st.select_slider(label, options=dates, key=sel_key, on_change=_on_slider)
        return sel, str(date_val), last

    start_key = f"{prefix}_start"
    end_key = f"{prefix}_end"
    if start_key not in ss:
        prefs = _load_ui_prefs()
        ss[start_key] = (_clamp_pref_date(prefs.get(start_key), first, last)
                         or pd.Timestamp(first).date())
    if end_key not in ss:
        prefs = _load_ui_prefs()
        ss[end_key] = (_clamp_pref_date(prefs.get(end_key), first, last)
                       or pd.Timestamp(last).date())

    if quick:
        # 快捷区间(同花顺式)。按钮必须在日期框之前渲染:点击后先写 session_state,
        # 日期框随后实例化即取到新值(widget 实例化后再改状态会抛异常)。
        base = pd.Timestamp(dates[-1])
        lo, hi = pd.Timestamp(first).date(), pd.Timestamp(last).date()
        presets = {
            "本周": base - pd.Timedelta(days=base.day_of_week),   # 所选日所在周的周一
            "本月": base.replace(day=1),
            "近三月": (base - pd.DateOffset(months=2)).replace(day=1),   # 上上个月 1 号起(含本月共 3 个自然月)
            "今年": base.replace(month=1, day=1),
            "全部": pd.Timestamp("2025-09-01"),   # 池子/净值的有效起点
        }
        picked = None
        for name, col in zip(presets, st.columns(5)):
            if col.button(name, key=f"{prefix}_qr_{name}", width="stretch"):
                picked = (min(max(presets[name].date(), lo), hi), hi)
        if picked:
            ss[start_key], ss[end_key] = picked
            _save_ui_pref(start_key, str(picked[0]))
            _save_ui_pref(end_key, str(picked[1]))

    def _save_range():
        # 任一日期框改动都把当前区间整体持久化,刷新页面后仍还原
        _save_ui_pref(start_key, str(ss[start_key]))
        _save_ui_pref(end_key, str(ss[end_key]))

    c0, c1 = st.columns(2)
    with c0:
        start_val = st.date_input("开始日期", min_value=pd.Timestamp(first).date(),
                                  max_value=pd.Timestamp(last).date(),
                                  format="YYYY-MM-DD", key=start_key,
                                  on_change=_save_range)
    with c1:
        end_val = st.date_input("结束日期", min_value=pd.Timestamp(first).date(),
                                max_value=pd.Timestamp(last).date(),
                                format="YYYY-MM-DD", key=end_key,
                                on_change=_save_range)

    start_str, end_str = str(start_val), str(end_val)
    start_idx = next((i for i, d in enumerate(dates) if d >= start_str), len(dates) - 1)
    end_idx = next((i for i, d in enumerate(dates) if d > end_str),
                   len(dates)) - 1      # <= 结束日期的最后一个交易日
    if end_idx < start_idx:
        end_idx = start_idx             # 开始 > 结束:夹成同一天,避免滑块范围为空

    # 范围变化后,选中日期被挤出则夹回边界
    if ss[sel_key] > dates[end_idx]:
        ss[sel_key] = dates[end_idx]
    elif ss[sel_key] < dates[start_idx]:
        ss[sel_key] = dates[start_idx]

    sel = st.select_slider(label, options=dates[start_idx:end_idx + 1], key=sel_key)
    return sel, start_str, end_str


# ====================== 攻防贡献视图(只看进攻/只看防守,收益率归因) ======================
REGIME_VIEWS = ["攻防都看", "只看进攻", "只看防守"]


def _regime_labels(regime: list, dates: list[str], x: float) -> dict:
    """逐日攻防标签:仓位表覆盖且当日仓位 >= x → 进攻;否则防守(未覆盖=防守,
    保守口径;区间重叠行序靠后覆盖靠前——与 rules.regime_position 同口径)。"""
    labels = {}
    for d in dates:
        pos = None
        for s, e, p in regime:
            if s <= d <= e:
                pos = p
        labels[d] = pos is not None and pos >= x
    return labels


def _regime_view_portfolio(portfolio: pd.DataFrame, regime: list, x: float,
                           view: str) -> pd.DataFrame:
    """攻防贡献视图:只看进攻 → 防守日 account_return/fee 置 0 并重算净值/回撤;
    只看防守对称。持仓与交易明细不变,仅当日收益归因;净值从 1.0 起按
    (1+account_return−fee) 逐日连乘(与引擎同口径、同舍入)。"""
    labels = _regime_labels(regime, portfolio["date"].tolist(), x)
    pf = portfolio.copy()
    off = pd.Series([labels[d] for d in pf["date"]], index=pf.index)
    zero = ~off if view == "只看进攻" else off
    pf.loc[zero, "account_return"] = 0.0
    pf.loc[zero, "fee"] = 0.0
    nav, peak = 1.0, 1.0
    navs, dds = [], []
    for net in pf["account_return"] - pf["fee"]:
        nav = round(nav * (1 + net), 6)
        peak = max(peak, nav)
        navs.append(nav)
        dds.append(round(nav / peak - 1, 6) if peak > 0 else 0.0)
    pf["nav"] = navs
    pf["drawdown"] = dds
    return pf


# ====================== 买入持有收益阶梯(导出用,与算法无关) ======================
def _hold_ladder_rows(merged: pd.DataFrame, market: pd.DataFrame):
    """逐条推荐产出 (ts_code, name, start_date, seq),seq = [(trade_date, 当日涨幅, 累计涨幅), ...]。

    口径:首日 = 起始日期(停牌顺延到首个有行情交易日,即实际买入日)的**实体涨幅**
    (收盘/开盘-1);其后每个**有行情交易日** = **收盘涨幅**(pct_chg/100,停牌日跳过);
    累计 = 自买入日开盘持有到当日收盘的复利涨幅 = (1+首日)×(1+次日)×...-1。
    一直持有不卖,与任何算法无关。缺数据日跳过、不计入持有天数。
    """
    m = market[market["ts_code"].isin(set(merged["ts_code"]))].sort_values("trade_date")
    by_code = {c: g for c, g in m.groupby("ts_code")}
    for _, r in merged.iterrows():
        bars = by_code.get(r["ts_code"])
        bars = bars[bars["trade_date"] >= r["start_date"]] if bars is not None else None
        seq, cum, started = [], None, False
        if bars is not None and not bars.empty:
            for _, b in bars.iterrows():
                d = (body_return(b["open"], b["close"]) if not started
                     else daily_return(b["pct_chg"]))
                if d is None:
                    continue            # 缺数据日跳过,不计入持有天数
                started = True
                cum = round((1 + (cum or 0)) * (1 + d) - 1, 6)
                seq.append((b["trade_date"], d, cum))
        yield (r["ts_code"], r["name"], r["start_date"], seq)


def _build_hold_ladder(recs: pd.DataFrame, market: pd.DataFrame) -> pd.DataFrame:
    """sheet「收益阶梯」:每条(股票, 起始日期)一行,股票代码/股票名称/起始日期 +
    day1/累计day1/day2/累计day2/... 直至最新行情(列数 = 最长阶梯,不足留空)。
    同日同股合并为一行(与限仓轮换算法同口径,保留首行名称)。"""
    merged = recs.drop_duplicates(subset=["ts_code", "start_date"],
                                  keep="first").reset_index(drop=True)
    rows, max_days = [], 0
    for code, name, sd, seq in _hold_ladder_rows(merged, market):
        row = {"股票代码": code, "股票名称": name, "起始日期": sd}
        for n, (_d, ret, cum) in enumerate(seq, 1):
            row[f"day{n}"] = ret
            row[f"累计day{n}"] = cum
        max_days = max(max_days, len(seq))
        rows.append(row)
    cols = (["股票代码", "股票名称", "起始日期"]
            + [c for n in range(1, max_days + 1)
               for c in (f"day{n}", f"累计day{n}")])
    return pd.DataFrame(rows, columns=cols)


def _build_hold_date_matrix(recs: pd.DataFrame, market: pd.DataFrame) -> pd.DataFrame:
    """sheet「按日期对齐」:每行一只股票(行序与「收益阶梯」sheet 一致),
    前 3 列 = 股票代码/股票名称/起始日期,其后列 = 池内最早起始日期起的每个交易日,
    成对 (YYYYMMDD, YYYYMMDD累计):当日该股在自身阶梯上的涨幅(买入日=实体涨幅,
    其后=收盘涨幅)与截至当日收盘的累计涨幅;未到买入日/停牌/已无行情的格子留空。"""
    merged = recs.drop_duplicates(subset=["ts_code", "start_date"],
                                  keep="first").reset_index(drop=True)
    seqs = [(code, name, sd, dict((d, (ret, cum)) for d, ret, cum in seq))
            for code, name, sd, seq in _hold_ladder_rows(merged, market)]
    min_sd = merged["start_date"].min()
    dates = sorted(market[market["trade_date"] >= min_sd]["trade_date"].unique())
    cols = (["股票代码", "股票名称", "起始日期"]
            + [c for d in dates
               for c in (d.replace("-", ""), d.replace("-", "") + "累计")])
    if len(cols) == 3:
        return pd.DataFrame([{"提示": "池内最早起始日期晚于最新行情,无数据"}])
    rows = []
    for code, name, sd, m in seqs:
        row = {"股票代码": code, "股票名称": name, "起始日期": sd}
        for d, (ret, cum) in m.items():
            key = d.replace("-", "")
            row[key] = ret
            row[key + "累计"] = cum
        rows.append(row)
    return pd.DataFrame(rows, columns=cols)


def _style_ret_sheet(ws, start_col: int, freeze: str, bold_last_row: bool):
    """收益 sheet 通用样式:收益率列百分比格式;>1% 浅红底、<-1% 浅绿底、
    −1%~1% 灰底,一律黑字(浅底配黑字反差,红涨绿跌);可选末行(平均收益率行)加粗;冻结窗格。"""
    from openpyxl.styles import Font, PatternFill
    fill_red = PatternFill("solid", fgColor="FFE6E6")    # 浅红(与页面表格同色)
    fill_green = PatternFill("solid", fgColor="E6FFE6")  # 浅绿(与页面表格同色)
    fill_gray = PatternFill("solid", fgColor="808080")
    last_row = ws.max_row
    for col in ws.iter_cols(min_col=start_col):
        for cell in col:
            if not isinstance(cell.value, (int, float)):
                continue
            cell.number_format = "0.00%"
            if cell.value > 0.01:
                cell.fill = fill_red
            elif cell.value < -0.01:
                cell.fill = fill_green
            else:
                cell.fill = fill_gray
            cell.font = Font(color="000000",
                             bold=bold_last_row and cell.row == last_row)
    if bold_last_row:
        ws.cell(row=last_row, column=1).font = Font(bold=True)
    ws.freeze_panes = freeze


# ====================== 主流程 ======================
_ensure_dirs()
fetcher.init_db()

st.title("📊 股票交易系统")

# ---------- 侧边栏 ----------
def _next_plan_date(recs: pd.DataFrame) -> tuple[str | None, str | None]:
    """(last_closed, plan_date):最后一个已收盘交易日(15:00 后含今日)的下一交易日。

    日历自动补拉未来两周(失败则用库里已有日历,缺未来日期由调用方提示);
    plan_date 为 None 表示日历未覆盖下一交易日。
    """
    now = datetime.now()
    today = now.strftime("%Y-%m-%d")
    try:
        fetcher.ensure_trade_calendar(
            recs["start_date"].min(),
            (now + timedelta(days=14)).strftime("%Y-%m-%d"))
    except Exception:
        pass  # 日历补拉失败时先用库里已有的日历,缺未来日期则下方提示
    tds_all = fetcher.load_trade_dates()   # 直查 DB(含未来日期),不走缓存
    closed = [d for d in tds_all if d < today]
    if today in tds_all and now.hour >= 15:
        closed.append(today)               # 今天已过 15:00 收盘
    last_closed = max(closed) if closed else None
    after = [d for d in tds_all if last_closed and d > last_closed]
    return last_closed, (after[0] if after else None)


def _regime_pos_of(regime: list, date: str) -> float | None:
    """仓位表在 date 的仓位(区间重叠时行序靠后者覆盖,与 rules.regime_position 同口径)。"""
    hit = None
    for s, e, p in regime:
        if s <= date <= e:
            hit = p
    return hit


def _trade_plan(plan_date: str, last_closed: str, recs: pd.DataFrame,
                regime_data: dict, daily_holdings: pd.DataFrame,
                x: float, y: int, z: int, bars_by_date: dict,
                prev_gain: float | None, max_per_day: int | None = None) -> dict:
    """下一交易日计划:攻防规则在计划日的目标持仓 vs 最新收盘持仓的差分。

    与回测完全同源:仓位判定/最近 y/z 条窗口(rules.target_keys)/同股卖旧买新
    合并保留最早进场仓/前收涨幅剔除(rules.prev_gain_discard 共用),口径见
    RULES.md。返回 dict:
    pos/inherited/offense/target/cur_date/sell/buy/hold/notes
    (sell/buy/hold 为 pos 集合;lookup 元组 (pos, ts_code, name, start_date))
    """
    def _pos_of(d):
        # 区间重叠时行序靠后者覆盖靠前者(与 rules.regime_position 同口径)
        hit = None
        for s, e, p in regime_data["regime"]:
            if s <= d <= e:
                hit = p
        return hit
    pos_plan = _pos_of(plan_date)
    inherited = pos_plan is None
    if inherited:
        pos_plan = _pos_of(last_closed)
    offense = pos_plan is not None and pos_plan >= x

    base = len(recs)
    offense_recs = [(int(i), r.ts_code, r.name, r.start_date)
                    for i, r in enumerate(recs.itertuples())
                    if r.start_date <= plan_date]
    defense_recs_p = [(base + i, ts, n, sd)
                      for i, (_pid, ts, n, sd) in enumerate(regime_data["defense"])]
    defense_pos_p = {p for p, *_ in defense_recs_p}
    # 前收涨幅过滤与回测同口径:开始日期前一交易日收盘涨幅超阈值的推荐已永久舍弃
    dropped = prev_gain_discard(offense_recs + defense_recs_p, bars_by_date, prev_gain)
    if offense:
        target_pool = [r for r in offense_recs if r[0] not in defense_pos_p
                       and r[0] not in dropped]
        target = target_keys(target_pool, y, max_per_day)
    else:
        target = target_keys([r for r in defense_recs_p if r[0] not in dropped],
                             z, max_per_day)
    lookup = {r[0]: r for r in offense_recs + defense_recs_p}

    # 当前持仓:最近一个回测日的收盘持仓(卖出行除外)
    cur_date = daily_holdings["date"].max()
    cur_rows = daily_holdings[daily_holdings["date"] == cur_date]
    cur = {int(r["pos"]): {"ts_code": r["code"], "name": r["name"],
                           "entry_date": r["entry_date"],
                           "rec_date": r["rec_date"]}
           for _, r in cur_rows[cur_rows["action"] != "sell"].iterrows()}
    cur = {p: info for p, info in cur.items() if p in lookup}

    sell_pos = {p for p in cur if p not in target}
    buy_pos = {p for p in target if p not in cur}
    hold_pos = {p for p in target if p in cur}
    # 同股"卖旧+买新"合并:保留最早进场旧仓(与规则口径一致)
    buy_codes = {p: lookup[p][1] for p in buy_pos}
    merged_codes = {cur[p]["ts_code"] for p in sell_pos} \
        & set(c for c in buy_codes.values() if c)
    merged = []   # 合并明细,计划表展示"合并(保留旧仓)"行
    for c in merged_codes:
        olds = sorted((p for p in sell_pos if cur[p]["ts_code"] == c),
                      key=lambda p: (cur[p]["entry_date"] or "", p))
        keep = olds[0]
        suppressed = sorted({lookup[p][3] for p in buy_pos if buy_codes[p] == c})
        merged.append({"name": cur[keep]["name"], "code": c,
                       "keep_pos": keep, "keep_rec": cur[keep]["rec_date"],
                       "entry_date": cur[keep]["entry_date"],
                       "new_recs": suppressed})
        sell_pos.discard(keep)
        hold_pos.add(keep)
        buy_pos = {p for p in buy_pos if buy_codes[p] != c}

    notes = []
    if inherited and pos_plan is not None:
        notes.append(f"计划日仓位表未覆盖,继承 {last_closed} 的仓位 {pos_plan:.1f} 成")
    if inherited and pos_plan is None:
        notes.append(f"计划日与上一交易日({last_closed})仓位表均未覆盖,"
                     f"按防守处理(与回测引擎的保守口径一致);请在仓位 sheet 补充区间")
    if cur_date < last_closed:
        notes.append(f"最新行情只到 {cur_date},当前持仓按该日收盘计算"
                     f"(点「初始化/更新行情数据」刷新)")
    if offense and not target_pool:
        notes.append("进攻但尚无起始日期 ≤ 计划日的推荐,空仓等待")
    return {"pos": pos_plan, "inherited": inherited, "offense": offense,
            "target": target, "cur_date": cur_date, "lookup": lookup,
            "cur": cur, "sell": sell_pos, "buy": buy_pos, "hold": hold_pos,
            "merged": merged, "notes": notes}


def _trade_plan_fixed(plan_date: str, last_closed: str, recs: pd.DataFrame,
                      daily_holdings: pd.DataFrame, hold_days: int) -> dict:
    """固定持有N日等权规则的计划:计划日开盘买新推荐、卖满 N+1 个交易日的持仓。

    与回测完全同源(rules.make_fixed_hold_rule):持仓与已卖集合直接取回测
    daily_holdings 的最后交易日状态;买入 = 起始日期 <= 计划日且未持有未卖出
    的推荐(停牌未买成的规则自然重发);卖出 = 已持有交易日数(trade_days,
    含买入日、停牌日不计)>= N 的持仓(计划日即第 N+1 个交易日开盘卖;
    计划日停牌则实盘顺延,与引擎口径一致)。等权,权重由引擎归一化。
    """
    if daily_holdings.empty:
        return {"cur_date": None, "cur": {}, "buys": [], "sells": [],
                "holds": [], "notes": ["暂无回测数据,点侧边栏「初始化/更新行情数据」"]}
    cur_date = daily_holdings["date"].max()
    cur_rows = daily_holdings[daily_holdings["date"] == cur_date]
    cur = {int(r["pos"]): {"ts_code": r["code"], "name": r["name"],
                           "entry_date": r["entry_date"], "rec_date": r["rec_date"],
                           "trade_days": int(r["trade_days"] or 0)}
           for _, r in cur_rows[cur_rows["action"] != "sell"].iterrows()}
    sold = {int(p) for p in daily_holdings.loc[
        daily_holdings["action"] == "sell", "pos"].dropna()}
    buys = [(i, r.ts_code, r.name, r.start_date)
            for i, r in enumerate(recs.itertuples())
            if r.start_date <= plan_date and i not in cur and i not in sold]
    sells = [p for p in cur if cur[p]["trade_days"] >= hold_days]
    holds = [p for p in cur if p not in sells]
    notes = []
    if cur_date < last_closed:
        notes.append(f"最新行情只到 {cur_date},当前持仓按该日收盘计算"
                     f"(点「初始化/更新行情数据」刷新)")
    if not buys and not sells and cur:
        notes.append(f"{plan_date} 无新增推荐、无到期持仓,维持当前 {len(cur)} 只持仓不动")
    return {"cur_date": cur_date, "cur": cur, "sold": sold, "buys": buys,
            "sells": sells, "holds": holds, "notes": notes}


def _trade_plan_slot(plan_date: str, last_closed: str, recs: pd.DataFrame,
                     daily_holdings: pd.DataFrame, weight_cheng: float,
                     hold_days: int) -> dict:
    """限仓轮换规则的计划:计划日开盘买目标集内新推荐、卖被挤出的最老仓与到期仓。

    与回测完全同源(rules.make_slot_rule):同日同股先合并(与 _build_rule_and_recs
    一致);目标 = 未卖出推荐中最新 floor(满仓/每只成数) 只;持仓与已卖集合取回测
    daily_holdings 最后交易日状态。卖出两类:不在目标集(被新推荐 FIFO 挤出)或
    已持有交易日数(trade_days,含买入日,停牌日不计)>= D(计划日即第 D+1 个交易日
    到期)。weight_cheng 为"成"(1.0 = 10%),与规则/引擎的小数口径 ÷10 换算。
    等计划日停牌则实盘顺延,与引擎口径一致。
    """
    merged = recs.drop_duplicates(subset=["ts_code", "start_date"],
                                  keep="first").reset_index(drop=True)
    if daily_holdings.empty:
        return {"cur_date": None, "cur": {}, "buys": [], "sells": [],
                "holds": [], "notes": ["暂无回测数据,点侧边栏「初始化/更新行情数据」"]}
    cur_date = daily_holdings["date"].max()
    cur_rows = daily_holdings[daily_holdings["date"] == cur_date]
    cur = {int(r["pos"]): {"ts_code": r["code"], "name": r["name"],
                           "entry_date": r["entry_date"], "rec_date": r["rec_date"],
                           "trade_days": int(r["trade_days"] or 0)}
           for _, r in cur_rows[cur_rows["action"] != "sell"].iterrows()}
    sold = {int(p) for p in daily_holdings.loc[
        daily_holdings["action"] == "sell", "pos"].dropna()}
    alive = [(i, r.ts_code, r.name, r.start_date)
             for i, r in enumerate(merged.itertuples())
             if r.start_date <= plan_date and i not in sold]
    capacity = slot_capacity(weight_cheng / 10.0)
    newest_first = sorted(alive, key=lambda r: (r[3], -r[0]), reverse=True)
    target = {r[0] for r in newest_first[:capacity]}
    buys = [(p, ts, name, sd) for p, ts, name, sd in alive
            if p in target and p not in cur]
    sells = [p for p in cur if p not in target
             or cur[p]["trade_days"] >= hold_days]
    holds = [p for p in cur if p not in sells]
    notes = []
    if cur_date < last_closed:
        notes.append(f"最新行情只到 {cur_date},当前持仓按该日收盘计算"
                     f"(点「初始化/更新行情数据」刷新)")
    if not buys and not sells and cur:
        notes.append(f"{plan_date} 无新增推荐、无到期/被替换持仓,"
                     f"维持当前 {len(cur)} 只持仓不动")
    return {"cur_date": cur_date, "cur": cur, "sold": sold, "buys": buys,
            "sells": sells, "holds": holds, "capacity": capacity,
            "notes": notes}


def parse_into_state(path):
    """按文件修改时间缓存解析结果,避免每次交互都重读 Excel。"""
    mkey = f"{path.name}:{path.stat().st_mtime_ns}"
    if st.session_state.get("_parsed_mkey") == mkey:
        return
    try:
        result = parse_excel(path)
    except PermissionError:
        st.error("文件被 Excel 占用,请关闭后重试")
        return
    except Exception as e:
        st.error(f"解析失败:{e}")
        return
    st.session_state.recs = result["recs"]
    st.session_state.unmatched = result["unmatched"]
    st.session_state.dropped = result["dropped_dates"]
    st.session_state._parsed_mkey = mkey
    st.session_state._parse_msg = (f"已解析 {result['total']} 行 → {len(result['recs'])} 只有效股票"
                                   f"({len(result['unmatched'])} 只未匹配)")


with st.sidebar:
    st.markdown("### ① 输入 Excel")
    uploaded = st.file_uploader("上传 Excel(xlsx)", type=["xlsx"])
    existing_files = sorted(f for f in INPUT_DIR.glob("*.xlsx")
                            if not f.name.startswith("~$"))  # 排除 Excel 锁文件
    existing_names = ["— 不选择 —"] + [f.name for f in existing_files]
    # 默认选中 config.py DEFAULT_INPUT_FILE(浏览器刷新后 session 清空,index 重新生效)
    default_idx = (existing_names.index(DEFAULT_INPUT_FILE)
                   if DEFAULT_INPUT_FILE in existing_names else 0)
    existing = st.selectbox("或选择 input/ 目录已有文件", existing_names,
                            index=default_idx, key="sel_existing")

    if uploaded is not None:
        _ensure_dirs()
        saved = INPUT_DIR / uploaded.name
        saved.write_bytes(uploaded.getbuffer())
        parse_into_state(saved)
    elif existing != "— 不选择 —":
        parse_into_state(INPUT_DIR / existing)
    if msg := st.session_state.get("_parse_msg"):
        st.success(msg)

    recs = st.session_state.get("recs")

    # 回测算法(选择持久化到 ui_prefs,刷新页面后保留)
    st.markdown("### ② 回测算法")
    if "algo" not in st.session_state:
        st.session_state.algo = _load_ui_prefs().get("algo", ALGO_REGIME)

    def _save_algo():
        _save_ui_pref("algo", st.session_state.algo)

    st.selectbox("收益率算法", [ALGO_REGIME, ALGO_FIXED, ALGO_SLOT], key="algo",
                 on_change=_save_algo,
                 help=f"{ALGO_REGIME}:按仓位表攻防切换,持最近 y/z 条推荐(参数在 config.py);"
                      f"{ALGO_FIXED}:推荐起始日开盘买入、持有 N 个交易日、"
                      f"第 N+1 个交易日开盘卖出,每日等权(1/当日持仓数);"
                      f"{ALGO_SLOT}:每只推荐固定成数(其余现金),新推荐挤掉最早买入的,"
                      f"持有满 D 个交易日后到期全卖")
    if "hold_days" not in st.session_state:
        st.session_state.hold_days = int(_load_ui_prefs().get("hold_days", 5) or 5)

    def _save_hold_days():
        _save_ui_pref("hold_days", st.session_state.hold_days)

    if st.session_state.algo == ALGO_FIXED:
        st.number_input("持有交易日数 N(第 N+1 个交易日开盘卖出)",
                        min_value=1, max_value=60, step=1, key="hold_days",
                        on_change=_save_hold_days)

    if "slot_w" not in st.session_state:
        st.session_state.slot_w = float(_load_ui_prefs().get("slot_w", 1.0) or 1.0)

    def _save_slot_w():
        _save_ui_pref("slot_w", st.session_state.slot_w)

    if "slot_d" not in st.session_state:
        st.session_state.slot_d = int(_load_ui_prefs().get("slot_d", 10) or 10)

    def _save_slot_d():
        _save_ui_pref("slot_d", st.session_state.slot_d)

    if st.session_state.algo == ALGO_SLOT:
        st.number_input("每只仓位(成)", min_value=0.05, max_value=10.0, step=0.05,
                        format="%.2f", key="slot_w", on_change=_save_slot_w,
                        help="每只推荐固定占的仓位(1 成 = 10%);满仓 100% ÷ 每只成数 = "
                             "每天最多持仓只数;其余资金为空仓现金")
        st.number_input("持仓天数 D(第 D+1 个交易日开盘卖出)",
                        min_value=1, max_value=120, step=1, key="slot_d",
                        on_change=_save_slot_d,
                        help="持有满 D 个交易日(买入日=第 1 天,停牌日不计)后到期全卖;"
                             "期间新推荐挤掉最早买入的(FIFO 新老替换)")
        st.caption(f"每天最多 {slot_capacity(st.session_state.slot_w / 10.0)} 只"
                   f"(满仓 10 成 ÷ 每只 {st.session_state.slot_w:.2f} 成)")

    # 仓位/防守文件(RULES.md):攻防转换用,固定读 input/ 下配置名,改文件后自动重解析
    regime_path = INPUT_DIR / REGIME_FILE_NAME
    if regime_path.exists():
        _parse_regime_into_state(regime_path)
    elif st.session_state.algo == ALGO_REGIME:
        st.warning(f"未找到 {REGIME_FILE_NAME},将退回「持有10个交易日」规则")
    regime_data = st.session_state.get("regime_data")

    # 攻防贡献视图:归因进攻/防守各自贡献(仅攻防转换 + 仓位文件存在时)
    if st.session_state.algo == ALGO_REGIME and regime_data:
        if "regime_view" not in st.session_state:
            st.session_state.regime_view = _load_ui_prefs().get("regime_view", "攻防都看")

        def _save_regime_view():
            _save_ui_pref("regime_view", st.session_state.regime_view)

        st.selectbox("攻防贡献视图", REGIME_VIEWS, key="regime_view",
                     on_change=_save_regime_view,
                     help="只看进攻:防守日收益率按 0 计(持仓与交易不变,净值只剩进攻日贡献);"
                          "只看防守对称;用于对比收益是进攻还是防守贡献的多")

    st.markdown("### ③ 行情数据")
    if not TS_TOKEN:
        st.error("config.py 中 TS_TOKEN 为空。请把旧脚本第 55 行的 token 粘贴到 config.py 后重启。")
    else:
        if st.button("初始化/更新行情数据", width="stretch"):
            if recs is None or recs.empty:
                st.warning("请先上传/选择 Excel")
            else:
                with st.status("更新行情数据中...", expanded=True) as status:
                    try:
                        fetch_all = recs
                        if regime_data:
                            defense_recs = pd.DataFrame(
                                regime_data["defense"],
                                columns=["pos", "ts_code", "name", "start_date"])
                            fetch_all = pd.concat([recs, defense_recs], ignore_index=True)
                        min_date = fetch_all["start_date"].min()
                        fetcher.ensure_trade_calendar(min_date,
                                                      datetime.now().strftime("%Y-%m-%d"))
                        bar = st.progress(0.0)
                        txt = st.empty()

                        def cb(i, n, name):
                            bar.progress((i + 1) / n)
                            txt.text(f"拉取 {name} ({i + 1}/{n})")

                        stats = fetcher.update_market_data(fetch_all, progress_cb=cb)
                        bar.progress(1.0)
                        txt.text("完成")
                        st.write(f"更新 {stats['updated']} 只股票,新增 {stats['new_rows']} 行,"
                                 f"耗时 {stats['elapsed']} 秒")
                        if stats["skipped"]:
                            st.warning(f"本次跳过 {len(stats['skipped'])} 只,下次点更新自动补拉:"
                                       f"{[s['name'] for s in stats['skipped']][:20]}")
                        status.update(label="更新完成", state="complete")
                    except Exception as e:
                        status.update(label="更新失败", state="error")
                        st.error(f"tushare 连接失败,请检查 config.py 的 TS_TOKEN 和积分:{str(e)[:200]}")

    st.markdown("### ④ 缓存状态")
    db_stats = fetcher.get_db_stats()
    st.caption(f"日线行数:{db_stats['bars']}  |  股票数:{db_stats['codes']}  |  "
               f"最新行情:{db_stats['latest']}")
    st.caption(f"名称表:{db_stats['names']} 只(更新于 {db_stats['name_map_update']})")
    st.caption(f"上次行情更新:{db_stats['last_update']}")
    if TS_TOKEN and st.button("刷新股票名称表(改过名字/新股票匹配不上时点)", width="stretch"):
        try:
            fetcher.ensure_name_map(force=True)
            st.rerun()
        except Exception as e:
            st.error(f"刷新失败:{str(e)[:200]}")

# ---------- 主区域 ----------
if not TS_TOKEN:
    st.warning("⚠️ 请先在 config.py 填好 tushare token,然后重启应用。")
elif recs is None:
    st.info("👈 请先在侧边栏上传/选择输入 Excel。")
else:
    version = fetcher.get_data_version()
    db_key = str(DB_PATH)
    recs_tuple = tuple(recs[["ts_code", "name", "start_date"]]
                       .itertuples(index=False, name=None))
    regime_key = None
    if regime_data:
        regime_key = (tuple(regime_data["regime"]), tuple(regime_data["defense"]))
    x_th, y_off, z_def, fee, gap_skip, prev_skip, mpd, limit_fill = _strategy_params()
    algo = st.session_state.algo
    hold_days = st.session_state.get("hold_days", 5)
    slot_w = st.session_state.get("slot_w", 1.0)
    slot_d = st.session_state.get("slot_d", 10)
    daily_holdings, portfolio, summary = _run_backtest(
        recs_tuple, regime_key, db_key, version, x_th, y_off, z_def, gap_skip,
        prev_skip, mpd, limit_fill, fee, algo, hold_days,
        slot_w / 10.0,   # 页面"成" → 规则/引擎小数口径;换算放在缓存 key 一侧,
                         # 换算口径变化(如这次的 ÷10)会自然改变 key、使旧缓存失效
        slot_d,
        engine_ver=_engine_stamp())

    # 攻防贡献视图:全量 portfolio 留给导出,展示用的 portfolio 按视图过滤
    # (持仓/交易不变,被过滤日的当日收益与费用置 0,净值/回撤重算)
    portfolio_full = portfolio
    regime_view = st.session_state.get("regime_view", "攻防都看")
    if (algo == ALGO_REGIME and regime_key is not None
            and regime_view != "攻防都看" and not portfolio.empty):
        portfolio = _regime_view_portfolio(portfolio, regime_data["regime"],
                                           x_th, regime_view)

    if portfolio.empty:
        st.info("数据库中还没有行情数据。点击侧边栏「初始化/更新行情数据」按钮。")

    # ---------- 红利策略回测(独立引擎/独立数据;失败不影响主流程) ----------
    # 在 tabs 之前算好:「组合净值」tab 的红利策略对比线与「红利策略」tab 共用同一份结果
    # 回测起止日期(会计期口径):页面 date_input 的值(改选触发的重跑开始时
    # session_state 已是新值)优先,否则读持久化偏好;起始兜底首期会计期,
    # 结束兜底末期会计期(=不截断);一律夹回 [首期会计期月初, 末期会计期月末] 防越界
    # top_n(每期取前 N 名):同样 session_state 优先 → ui_prefs → config.DV_TOP_N 默认
    dv_res, dv_err = None, None
    if (INPUT_DIR / config.DV_INPUT_FILE).exists():
        try:
            _pds_raw, _, _ = _dv_periods(_dv_files_stamp())
            _dv_lo, _dv_hi = _dv_pref_range(_pds_raw)
            _v = st.session_state.get("dv_start")
            _raw = (_v.isoformat() if isinstance(_v, date) else None) \
                or _load_ui_prefs().get("dv_start")
            _sd = _clamp_pref_date(_raw, _dv_lo, _dv_hi) or _dv_lo
            _ve = st.session_state.get("dv_end")
            _raw_e = (_ve.isoformat() if isinstance(_ve, date) else None) \
                or _load_ui_prefs().get("dv_end")
            _ed = _clamp_pref_date(_raw_e, _dv_lo, _dv_hi) or _dv_hi
            _tn = st.session_state.get("dv_top_n")
            if _tn is None:
                _tn = int(_load_ui_prefs().get("dv_top_n", config.DV_TOP_N) or 0)
            dv_res = _run_dv_backtest(
                _dv_files_stamp(), str(config.DV_DB_PATH),
                fetcher.get_data_version(config.DV_DB_PATH),
                config.DV_COMMISSION, tuple(config.DV_STAMP_TAX),
                engine_ver=_engine_stamp(), start=_sd.isoformat(),
                end=_ed.isoformat(),
                top_n=int(_tn))
        except Exception as e:
            dv_err = f"红利策略回测失败:{str(e)[:200]}"
    else:
        dv_err = f"input/ 下未找到 {config.DV_INPUT_FILE}"
    if dv_res is not None and dv_res[0].empty:
        dv_res = None   # 行情库为空:tab 内提示点更新按钮

    # tab 顺序(从左到右):组合净值(默认选中)、每日持仓、交易计划、回测明细、红利策略、导出
    tab_nav, tab_hold, tab_plan, tab_detail, tab_dv, tab_export = st.tabs(
        ["组合净值", "每日持仓", "交易计划", "回测明细", "红利策略", "导出"])

    dates = portfolio["date"].tolist() if not portfolio.empty else []
    portfolio["_dt"] = pd.to_datetime(portfolio["date"])

    # ---------- Tab1 每日持仓 ----------
    with tab_hold:
        if not dates:
            st.info("暂无数据")
        else:
            sel_date, _, _ = _date_nav("d1", dates, "选择日期(展示当日交易与持仓)",
                                       with_end=False)
            day_df = daily_holdings[daily_holdings["date"] == sel_date]
            st.session_state.sel_date = sel_date
            st.session_state.sel_day_df = day_df
            prow = portfolio[portfolio["date"] == sel_date].iloc[0]
            m1, m2, m3 = st.columns(3)
            m1.metric("当日账户收益率", f"{prow['account_return']:.2%}")
            m2.metric("收盘持仓", f"{int(prow['n_stocks'])} 只")
            m3.metric("当日费用", f"{prow['fee']:.4%}")
            if day_df.empty:
                st.info(f"{sel_date} 当日无交易、无持仓")
            else:
                show = day_df[["name", "code", "action", "weight", "open_ret",
                               "body_ret", "close_ret", "day_return",
                               "cum_return", "rec_date", "entry_date", "trade_days"]].copy()
                show["操作"] = show["action"].map({"buy": "买入", "sell": "卖出", "hold": "持有"})
                show = show[["name", "code", "操作", "weight", "open_ret", "body_ret",
                             "close_ret", "day_return", "cum_return",
                             "rec_date", "entry_date", "trade_days"]]
                show.columns = ["股票名称", "代码", "操作", "仓位占比", "开盘涨幅",
                                "实体涨幅", "收盘涨幅", "当日收益率",
                                "累计收益", "推荐日期", "买入日期", "交易天数"]
                order = {"卖出": 0, "买入": 1, "持有": 2}
                show = show.sort_values(
                    ["操作", "累计收益"], ascending=[True, False], na_position="last",
                    key=lambda s: s.map(order) if s.name == "操作" else s)
                st.dataframe(style_holdings(show), width="stretch",
                             hide_index=True)
                if algo == ALGO_SLOT:
                    st.caption(f"仓位占比 = 每只固定 {slot_w} 成(其余为空仓现金,"
                               f"净值按真实仓位计),卖出的股票计 0%;"
                               f"当日收益率:卖出=开盘涨跌幅,当日新买=实体涨幅,持有=全天涨跌幅(收盘/昨收-1);"
                               f"账户收益率 = (1+Σ昨日持仓成数×今日开盘涨跌幅)×(1+Σ今日持仓成数×实体涨幅)-1;"
                               f"累计收益自买入日起复利(买入日实体涨幅、之后全日涨跌幅)")
                else:
                    st.caption(f"仓位占比 = 等权 1/收盘持仓数,卖出的股票计 0%;"
                               f"当日收益率:卖出=开盘涨跌幅,当日新买=实体涨幅,持有=全天涨跌幅(收盘/昨收-1);"
                               f"账户收益率 = (1+昨日持仓今日平均开盘涨跌幅)×(1+今日持仓平均实体涨幅)-1;"
                               f"累计收益自买入日起复利(买入日实体涨幅、之后全日涨跌幅)")
                if algo == ALGO_REGIME and regime_view != "攻防都看":
                    st.caption(f"攻防贡献视图:当日为"
                               f"{'防守' if regime_view == '只看进攻' else '进攻'}日,"
                               f"收益率与费用按 0 计")

    # ---------- Tab2 组合净值 ----------
    with tab_nav:
        if not dates:
            st.info("暂无数据")
        else:
            sel_dt, start_str, end_str = _date_nav("d2", dates, "推进日期", quick=True)
            sel_dt_v = pd.to_datetime(sel_dt)
            # 图表跟随起止日期;净值按区间重定基:区间**前一交易日**收盘 = 1,
            # 区间首日自身的当日收益计入曲线(否则选两天会丢首日收益);回撤按区间内峰值重算
            p_show = portfolio[(portfolio["date"] >= start_str)
                               & (portfolio["date"] <= end_str)].copy()
            base_nav = _base_nav_before(portfolio, start_str)
            if not p_show.empty and base_nav:
                nav_rel = p_show["nav"] / base_nav
                p_show["nav"] = nav_rel
                p_show["drawdown"] = nav_rel / nav_rel.cummax() - 1
            row = p_show[p_show["date"] == sel_dt].iloc[0]
            # 单押对照(X_THRESHOLD=0):与组合同区间、同口径重定基(首日=1)
            # 仅攻防转换有意义(固定持有没有仓位阈值概念),固定持有下不展示;
            # 攻防贡献视图(只看进攻/防守)下净值被过滤,对照失真,同样隐藏
            dan_nav = None
            if regime_key is not None and algo == ALGO_REGIME \
                    and regime_view == "攻防都看":
                try:
                    dan_pf = _run_backtest_x0(recs_tuple, regime_key, db_key, version,
                                              y_off, z_def, gap_skip, prev_skip, mpd,
                                              limit_fill, fee,
                                              engine_ver=_engine_stamp())
                    dan_show = dan_pf[(dan_pf["date"] >= start_str)
                                      & (dan_pf["date"] <= end_str)]
                    dan_base = _base_nav_before(dan_pf, start_str)
                    if not dan_show.empty and dan_base:
                        dan_nav = dan_show["nav"] / dan_base
                except Exception as e:
                    st.warning(f"单押对照计算失败(不影响回测):{str(e)[:150]}")
            # 基准对比:数据缺口自动补拉(失败只警告,不影响回测)
            # 曲线与组合同口径:前一交易日收盘 = 1 —— 把前一日并入序列交给 benchmark_navs
            # (其「首日=1、首日涨跌不进曲线」的口径正好落在前一日上),再截掉首日
            codes_all = tuple(BENCHMARKS) + tuple(c for cs in BENCHMARK_COMBO.values()
                                                  for c in cs)
            bench = {}
            try:
                _ensure_benchmarks(db_key, fetcher.get_bench_version(), dates[0], codes_all)
                bench_df = _load_benchmarks(db_key, fetcher.get_bench_version(), codes_all)
                prior = [d for d in dates if d < start_str]
                bench_dates = ([prior[-1]] if prior else []) + p_show["date"].tolist()
                bench_raw = benchmark_navs(bench_df, bench_dates,
                                           BENCHMARKS, BENCHMARK_COMBO)
                bench = {k: v[1:] for k, v in bench_raw.items()} if prior else bench_raw
            except Exception as e:
                st.warning(f"基准数据加载失败(不影响回测):{str(e)[:150]}")

            # 红利策略对比线:与基准同口径(区间前一交易日收盘重定基=1)叠加进净值图,
            # 也自动进 对比基准 下拉(月/年收益表随之可选红利策略作基准列)
            if dv_res is not None:
                try:
                    _ov = _dv_overlay_series(dv_res[0], start_str,
                                             p_show["date"].tolist())
                    if _ov:
                        bench["红利策略"] = _ov
                except Exception as e:
                    st.warning(f"红利策略对比线计算失败(不影响回测):{str(e)[:150]}")

            # 对比基准选择器:日/月/年三个视图共用(默认双创)
            _bench_opts = (["双创"] + [k for k in bench if k != "双创"]
                           + (["单押"] if dan_nav is not None else []))
            if "bench_choice" in st.session_state and \
                    st.session_state.bench_choice not in _bench_opts:
                del st.session_state.bench_choice
            if _bench_opts:
                _bc = st.columns([1, 3])
                with _bc[0]:
                    bench_sel = st.selectbox("对比基准", _bench_opts,
                                             key="bench_choice")
            else:
                bench_sel = None

            def _bench_daily_series(sel):
                """基准逐日收益(与 p_show 逐行对齐):由重定基净值序列还原;无则 None。"""
                if sel == "单押":
                    base = dan_nav.tolist() if dan_nav is not None else None
                elif sel is not None:
                    base = bench.get(sel)
                else:
                    base = None
                return _nav_series_to_daily(base)

            def _period_frame(fmt: str, label: str) -> pd.DataFrame:
                """区间内按 fmt 分组:组合(及选中基准)的费后复利收益与超额。"""
                _b = _bench_daily_series(bench_sel)
                _d = p_show.assign(_net=lambda d: d["account_return"] - d["fee"],
                                   _p=lambda d: pd.to_datetime(d["date"]).dt.strftime(fmt))
                if _b is not None:
                    _d = _d.assign(_b=_b)
                agg = {"收益率": ("_net", lambda s: (1 + s).prod() - 1),
                       "起始日期": ("date", "min"),
                       "结束日期": ("date", "max")}
                if _b is not None:
                    agg["基准"] = ("_b", lambda s: (1 + s).prod() - 1)
                out = _d.groupby("_p", sort=True).agg(**agg)
                out = out.reset_index().rename(columns={"_p": label})
                if _b is not None:
                    out["超额"] = out["收益率"] - out["基准"]
                return out

            if regime_view != "攻防都看":
                st.caption(f"攻防贡献视图:{'防守' if regime_view == '只看进攻' else '进攻'}"
                           "日收益率按 0 计(持仓与交易明细不变,净值/回撤按过滤后重算);"
                           "单押对照已隐藏")
            sub_day, sub_week, sub_month, sub_year = st.tabs(
                ["日收益", "周收益", "月收益", "年收益"])
            with sub_day:
                _has_bench_card = (bench_sel == "单押" and dan_nav is not None) \
                    or (bench_sel is not None and bench_sel in bench)
                cols = st.columns(5 + (1 if dan_nav is not None else 0)
                                  + (1 if _has_bench_card else 0))
                cols[0].metric("净值", f"{row['nav']:.4f}")
                cols[1].metric("当日收益", f"{row['account_return']:.2%}")
                cols[2].metric("回撤", f"{row['drawdown']:.2%}")
                cols[3].metric("持仓数", f"{int(row['n_stocks'])} 只")
                cols[4].metric("当日费用", f"{row['fee']:.4%}")
                _pos = 5
                if dan_nav is not None:
                    excess = row["nav"] - float(dan_nav.loc[row.name])
                    cols[_pos].metric("单押超额(净值差)", f"{excess:+.2%}",
                                      help="所选日期 组合净值 − 单押净值(均按区间前一交易日收盘重定基为 1),"
                                           "即攻防转换相对“一直满仓押推荐”的超额;负值代表跑输单押")
                    _pos += 1
                if _has_bench_card:
                    _bv = (float(dan_nav.loc[row.name]) if bench_sel == "单押"
                           else float(bench[bench_sel][p_show.index.get_loc(row.name)]))
                    sc_excess = row["nav"] - _bv
                    cols[_pos].metric(f"{bench_sel}超额(净值差)", f"{sc_excess:+.2%}",
                                      help=f"所选日期 组合净值 − {bench_sel}同期净值"
                                           "(与组合同区间、按区间前一交易日收盘重定基为 1);"
                                           "负值代表跑输该基准;对比基准可在上方下拉切换")
                # 每日账户收益柱图开关(记忆到 ui_prefs):关掉后净值曲线上移
                _daily_key = "show_daily_bars"
                if _daily_key not in st.session_state:
                    st.session_state[_daily_key] = _load_ui_prefs().get(_daily_key, True)

                def _save_show_daily():
                    _save_ui_pref(_daily_key, bool(st.session_state[_daily_key]))

                st.toggle("显示每日账户收益图", key=_daily_key, on_change=_save_show_daily)
                if st.session_state[_daily_key]:
                    st.plotly_chart(fig_daily_returns(p_show, sel_dt_v),
                                    width="stretch")
                st.plotly_chart(fig_nav(p_show, sel_dt_v, bench,
                                        dan=dan_nav.tolist() if dan_nav is not None else None),
                                width="stretch")
                legend_sync()   # 图例显隐记忆(隐形组件,不渲染内容)
                st.plotly_chart(fig_drawdown(p_show, sel_dt_v), width="stretch")
            with sub_week:
                st.caption(f"每周一个收益率:区间内该周各交易日费后收益(account_return−fee)复利;"
                           f"起止日期为该周在区间内的首个/末个交易日;"
                           f"建议仓位取自仓位表:周内不变显示该值,有变化显示 起→止,"
                           f"未覆盖显示 —;"
                           f"超额 = 组合周收益 − {bench_sel or '基准'}周收益;随上方日期联动")
                _pfw = _period_frame("%G-W%V", "周")
                _pct = [c for c in ("收益率", "基准", "超额") if c in _pfw.columns]
                _show = ["周", "起始日期", "结束日期"]
                if regime_data is not None:
                    def _pos_fmt(p):
                        return "—" if p is None else f"{p:.1f} 成"
                    _pos_col = []
                    for _, _r in _pfw.iterrows():
                        _ps = _regime_pos_of(regime_data["regime"], _r["起始日期"])
                        _pe = _regime_pos_of(regime_data["regime"], _r["结束日期"])
                        _pos_col.append(_pos_fmt(_ps) if _ps == _pe
                                        else f"{_pos_fmt(_ps)}→{_pos_fmt(_pe)}")
                    _pfw["建议仓位"] = _pos_col
                    _show.append("建议仓位")
                _show += _pct
                st.dataframe(_pfw[_show].style
                             .format(formatter={c: "{:.2%}" for c in _pct}, na_rep="")
                             .map(_pct_cell, subset=_pct),
                             hide_index=True, width="content")
            with sub_month:
                st.caption(f"每月一个收益率:区间内该月各交易日费后收益(account_return−fee)复利;"
                           f"右下角为组合相对 {bench_sel or '基准'} 同期收益的超额;随上方日期联动")
                # 月历色块:真 3 行 × 4 列,每格 = 月份 + 当月收益率 + 对比基准超额(右下角)
                _pfm = _period_frame("%Y-%m", "月份")
                _ret_map, _exc_map = {}, {}
                for _, _r in _pfm.iterrows():
                    _yy, _mm = _r["月份"].split("-")
                    _ret_map[(int(_yy), int(_mm))] = _r["收益率"]
                    _exc_map[(int(_yy), int(_mm))] = _r.get("超额", float("nan"))

                def _chip(label: str, v, excess=None) -> str:
                    """单个月份色块(背景/字色规则同 _pct_cell)。"""
                    if pd.isna(v):
                        return ("<div style='background:#F5F5F5;color:#BDBDBD;"
                                "border-radius:6px;padding:6px 8px;text-align:center;'>"
                                f"<div style='font-size:0.8em;'>{label}</div>"
                                "<div style='font-size:1.15em;font-weight:600;'>—</div></div>")
                    if v > 0.01:
                        bg, fg, sign = "#FFE6E6", "#B71C1C", "+"
                    elif v < -0.01:
                        bg, fg, sign = "#E6FFE6", "#1B5E20", ""
                    else:
                        bg, fg, sign = "#F5F5F5", "#616161", ""
                    _extra = ""
                    if excess is not None and not pd.isna(excess):
                        _ec = "#B71C1C" if excess > 0.005 else \
                            ("#1B5E20" if excess < -0.005 else "#757575")
                        _es = "+" if excess > 0 else ""
                        _extra = (f"<div style='text-align:right;font-size:0.72em;"
                                  f"color:{_ec};margin-top:3px;'>vs {bench_sel} "
                                  f"{_es}{excess:.2%}</div>")
                    return (f"<div style='background:{bg};color:{fg};"
                            "border-radius:6px;padding:6px 8px;text-align:center;'>"
                            f"<div style='font-size:0.8em;opacity:0.8;'>{label}</div>"
                            f"<div style='font-size:1.15em;font-weight:600;'>"
                            f"{sign}{v:.2%}</div>{_extra}</div>")

                for _year in sorted(set(y for y, _ in _ret_map)):
                    st.markdown(f"**{_year} 年**")
                    for _row in range(3):
                        cols = st.columns(4, gap="small")
                        for _ci in range(4):
                            _mno = _row * 4 + _ci + 1
                            _v = _ret_map.get((_year, _mno), float("nan"))
                            _e = _exc_map.get((_year, _mno), float("nan"))
                            with cols[_ci]:
                                st.markdown(_chip(f"{_mno}月", _v, _e),
                                            unsafe_allow_html=True)
                    st.write("")
            with sub_year:
                st.caption(f"每年一个收益率:口径同上,按年复利;"
                           f"超额 = 组合年收益 − {bench_sel or '基准'}年收益")
                _pfy = _period_frame("%Y", "年份")
                _sub = ["收益率"] + ([c for c in ("基准", "超额") if c in _pfy.columns])
                st.dataframe(_pfy.style
                             .format(formatter={c: "{:.2%}" for c in _sub}, na_rep="")
                             .map(_pct_cell, subset=_sub),
                             hide_index=True, width="content")

    # ---------- Tab3 回测明细 ----------
    with tab_detail:
        if summary.empty:
            st.info("暂无数据")
        else:
            show = summary.sort_values("cum_return", ascending=False,
                                       na_position="last").rename(columns={
                "name": "股票名称", "code": "代码", "rec_date": "推荐日期",
                "entry_date": "买入日期", "last_date": "最后交易日",
                "n_trade_days": "交易天数", "cum_return": "累计收益",
                "status": "状态"})
            st.dataframe(style_holdings(show), width="stretch", hide_index=True)
            issues = []
            if st.session_state.get("unmatched"):
                issues.append(f"未匹配代码(已排除):{'、'.join(dict.fromkeys(st.session_state.unmatched))}")
            if st.session_state.get("dropped"):
                issues.append(f"起始日期无效(已丢弃 {st.session_state.dropped} 行)")
            no_data = summary[summary["status"] == "无行情数据"]
            if not no_data.empty:
                issues.append(f"无行情数据:{'、'.join(dict.fromkeys(no_data['name']))}")
            not_entered = summary[summary["status"] == "未进场"]
            if not not_entered.empty:
                _ne_reason = ("有行情但未进入最近 y 条目标窗口,多为防守期发布的推荐,策略上不买入"
                              if algo == ALGO_REGIME
                              else "推荐日之后有行情但从未买入(被更新推荐挤出窗口或数据异常,"
                                   "请检查行情数据)")
                issues.append(f"未进场 {len(not_entered)} 条({_ne_reason}):"
                              f"{'、'.join(dict.fromkeys(not_entered['name']))[:120]}…")
            pending = summary[summary["status"] == "未到买入日"]
            if not pending.empty:
                issues.append(f"未到买入日(推荐日晚于最新行情):{'、'.join(dict.fromkeys(pending['name']))}")
            if issues:
                with st.expander(f"问题清单({len(issues)})"):
                    for s in issues:
                        st.write(s)

    # ---------- Tab 红利策略(逐期名单回测,独立引擎/独立缓存 cache/dividend.db) ----------
    with tab_dv:
        st.caption(
            "口径:月末调仓日**收盘**成交;连续两期都在名单的留存股不重复买卖,只按等权目标市值"
            "(总权益÷持股数)加减仓再平衡;退出股收盘卖出;佣金单边万 0.641(免五);"
            "卖出印花税按历史税率(0.3%→0.1%→0.05%);收益含分红送转(pct_chg=后复权口径);"
            "未计涨跌停/停牌与冲击成本(与原策略明细一致)。完整口径见 RULES.md「红利策略」")
        dv_db_key = str(config.DV_DB_PATH)
        if dv_err:
            st.warning(dv_err)
        if not (INPUT_DIR / config.DV_INPUT_FILE).exists():
            st.info(f"把 {config.DV_INPUT_FILE} 放到 input/ 目录后刷新页面")
        else:
            # 数据状态 + 更新按钮(独立库,不影响主行情)
            _dv_stats = fetcher.get_db_stats(dv_db_key)
            _c1, _c2 = st.columns([1, 2])
            with _c1:
                if st.button("初始化/更新红利策略行情", width="stretch",
                             help="拉取名单股 20 年日线到独立缓存 cache/dividend.db"
                                  "(首次约 5 分钟,此后增量秒级;失败个股记跳过,下次点自动补)"):
                    with st.status("更新红利策略行情中...", expanded=True) as _status:
                        try:
                            period_dates, members, _ = _dv_periods(_dv_files_stamp())
                            codes = dv.all_codes(members)
                            fetcher.ensure_trade_calendar(
                                period_dates[0], datetime.now().strftime("%Y-%m-%d"),
                                db_path=config.DV_DB_PATH)
                            _bar = st.progress(0.0)
                            _txt = st.empty()

                            def _cb(i, n, name):
                                _bar.progress((i + 1) / n)
                                _txt.text(f"拉取 {name} ({i + 1}/{n})")

                            _st = fetcher.update_dv_bars(codes, progress_cb=_cb,
                                                         db_path=config.DV_DB_PATH)
                            _bar.progress(1.0)
                            _txt.text("完成")
                            st.write(f"更新 {_st['updated']} 只,新增 {_st['new_rows']} 行,"
                                     f"耗时 {_st['elapsed']} 秒")
                            if _st["skipped"]:
                                st.warning(f"本次跳过 {len(_st['skipped'])} 只,下次点更新自动补拉:"
                                           f"{[s['name'] for s in _st['skipped']][:15]}")
                            _status.update(label="更新完成", state="complete")
                            st.rerun()   # 本轮 dv_res 已按旧数据算好,重跑取新版本
                        except Exception as e:
                            _status.update(label="更新失败", state="error")
                            st.error(f"tushare 连接失败:{str(e)[:200]}")
            with _c2:
                st.markdown(
                    f"红利策略缓存(独立于主行情):{_dv_stats['codes']} 只 | "
                    f"{_dv_stats['bars']} 行日线 | 最新 {_dv_stats['latest'] or '—'} | "
                    f"上次更新 {_dv_stats['last_update']}")
            if dv_res is None:
                st.info("行情库为空:点上方「初始化」按钮拉取名单股历史日线后自动回测")
            else:
                _pf, _tr, _per, _mem, _pds = dv_res

                # 回测起止日期(会计期口径,持久化到 ui_prefs):改选后整页重跑,
                # 回测区间/指标/图表/期次下拉/导出全部联动。
                # 会计期 = 调仓日的下一个月:2024-12-31 调仓建仓,其收益归属 2025-01 期。
                # min/max 与初始化 clamp 都用**全量期次**(_pds_raw)的会计期范围——
                # 不能用截断后的生效期次(_pds),否则所选日期会被"吸附"到生效调仓日。
                # 结束日 < 起始日时自动拉平(两个控件的 on_change 都做校验)。
                _dv_lo, _dv_hi = _dv_pref_range(_pds_raw)
                if "dv_start" not in st.session_state:
                    _sv = _load_ui_prefs().get("dv_start")
                    st.session_state.dv_start = _clamp_pref_date(_sv, _dv_lo, _dv_hi) \
                        or _dv_lo

                if "dv_end" not in st.session_state:
                    _ev = _load_ui_prefs().get("dv_end")
                    st.session_state.dv_end = _clamp_pref_date(_ev, _dv_lo, _dv_hi) \
                        or _dv_hi       # 默认末期会计期月末 = 不截断

                def _save_dv_start():
                    _save_ui_pref("dv_start", st.session_state.dv_start.isoformat())
                    if st.session_state.dv_end < st.session_state.dv_start:
                        st.session_state.dv_end = st.session_state.dv_start
                        _save_ui_pref("dv_end", st.session_state.dv_end.isoformat())

                def _save_dv_end():
                    if st.session_state.dv_end < st.session_state.dv_start:
                        st.session_state.dv_end = st.session_state.dv_start
                    _save_ui_pref("dv_end", st.session_state.dv_end.isoformat())

                _dc1, _dc2 = st.columns([1, 2])
                with _dc1:
                    st.date_input("回测起始(会计期)", key="dv_start",
                                  on_change=_save_dv_start,
                                  min_value=_dv_lo, max_value=_dv_hi,
                                  format="YYYY-MM-DD",
                                  help="**会计期口径**:所选月份为首个收益月(选月中任意一天同效)——"
                                       "首个生效调仓日 = 所选月上一个月的月末交易日,当日收盘建仓,"
                                       "所选月收益完整计入。例:选 2025-01 → 2024-12-31 建仓,"
                                       "吃到 2025 年 1 月全部收益,年收益表不会冒出 2024 行;"
                                       "净值从建仓前 1.0 重新开始。持久化到 ui_prefs")
                    st.date_input("回测结束(会计期)", key="dv_end",
                                  on_change=_save_dv_end,
                                  min_value=_dv_lo, max_value=_dv_hi,
                                  format="YYYY-MM-DD",
                                  help="**会计期口径**:所选月份为最后一个收益月——"
                                       "最后生效期持有到该月月末(下一调仓日)收盘截断,"
                                       "当天计当日收益但不再调仓建仓;"
                                       "默认 = 末期(不截断,跑到行情最新日)。"
                                       "结束早于起始时自动拉平")

                    if "dv_top_n" not in st.session_state:
                        st.session_state.dv_top_n = int(
                            _load_ui_prefs().get("dv_top_n", config.DV_TOP_N) or 0)

                    def _save_dv_top_n():
                        _save_ui_pref("dv_top_n", int(st.session_state.dv_top_n))

                    _tn_opts = [0, 5, 8, 10, 12]
                    st.selectbox(
                        "每期取前 N 名(按股息率降序)",
                        _tn_opts, format_func=lambda v: "全部名单股(原策略口径)" if v == 0
                        else f"前 {v} 名",
                        key="dv_top_n", on_change=_save_dv_top_n,
                        help="每期只买股息率排名最靠前的 N 只,等权(每只 1/N);"
                             "名单不足 N 只时全部等权;股息率并列按名单行序;缺失(如末期 '-') 排最后;"
                             "0 = 买全部名单股(原策略口径)。"
                             "2010-01 起实测:前 10 名年化 20.56% vs 全部名单股 18.52%"
                             "(月胜率/回撤相当);持仓更集中,单股暴雷伤害更大。"
                             "选择持久化到 ui_prefs,刷新页面保留")
                with _dc2:
                    _end_capped = (st.session_state.dv_end < _dv_hi)
                    st.caption(
                        f"实际回测:建仓日 **{_pf['date'].iloc[0]}** 收盘"
                        f"(首个生效调仓日,首期收益 = 次月会计期)"
                        f" ~ **{_pf['date'].iloc[-1]}**"
                        + ("(结束会计期末 = 下一调仓日收盘)" if _end_capped
                           else "(行情库最新交易日,结束未截断)")
                        + (f" | 每期取前 **{int(st.session_state.dv_top_n)}** 名"
                           if st.session_state.get("dv_top_n") else ""))

                _m = dv.metrics(_pf, _per)
                _cols = st.columns(6)
                _cols[0].metric("年化收益(费后)", f"{_m['年化收益']:.2%}")
                _cols[1].metric("累计净值", f"{_m['累计净值']:.2f}")
                _cols[2].metric("最大回撤", f"{_m['最大回撤']:.2%}")
                _cols[3].metric("月胜率",
                                f"{_m['月胜率']:.1%}" if _m["月胜率"] is not None else "—",
                                help=f"{_m['期数']} 期;期收益 = 期初建仓/调仓日收盘(费后)"
                                     f"→ 期末调仓日收盘复利,首期含建仓费;"
                                     f"会计期 = 调仓日次月")
                _cols[4].metric("均持仓", f"{_m['均持仓']:.1f} 只")
                _cols[5].metric("区间", _m["区间"].replace(" ~ ", "~"),
                                help="回测终点 = 结束会计期末(未选结束时为行情库最新交易日)")
                _show = _pf.copy()
                _show["_dt"] = pd.to_datetime(_show["date"])

                # 基准对比(dv 库拉取基准,不足整区间的段为持平线:早于上市日无数据)
                _bench_sel = st.multiselect(
                    "对比基准", list(config.DV_BENCHMARKS.values()),
                    default=["沪深300"], help="指数/ETF 行情拉入红利策略独立缓存;"
                    "中证红利 ETF 2019 年上市,之前的区间为持平线")
                _bench = {}
                try:
                    _codes_all = tuple(config.DV_BENCHMARKS)
                    _dv_bv = fetcher.get_bench_version(dv_db_key)
                    _ensure_benchmarks(dv_db_key, _dv_bv, _pds[0], _codes_all)
                    _bdf = _load_benchmarks(dv_db_key, _dv_bv, _codes_all)
                    _b_all = benchmark_navs(_bdf, _show["date"].tolist(),
                                           config.DV_BENCHMARKS, {})
                    _bench = {k: v for k, v in _b_all.items() if k in _bench_sel}
                except Exception as e:
                    st.warning(f"基准数据加载失败(不影响回测):{str(e)[:150]}")
                _log_key = "dv_log_y"
                if _log_key not in st.session_state:
                    st.session_state[_log_key] = True
                st.toggle("对数坐标(20 年长区间建议开)", key=_log_key)
                st.plotly_chart(fig_dv_nav(_show, _bench,
                                           st.session_state[_log_key]),
                                width="stretch")
                st.plotly_chart(fig_drawdown(_show, _show["_dt"].iloc[-1]),
                                width="stretch")

                # ---------- 收益统计(日/周按交易日历,月/年按会计期) ----------
                st.markdown("#### 收益统计")
                st.caption("日/周按交易日历聚合;月/年按**会计期**(= 调仓日次月)的期收益复利,"
                           "首期含建仓费——起始选 2025-01 时 2025 年收益完整、不冒出 2024 行;"
                           "日/周/年表附所选对比基准同期收益与超额(超额 = 红利策略 − 基准,"
                           "基准自建仓日收盘起算);月视图为 年×月 色块矩阵(红涨绿跌),空白 = 区间外")

                def _dv_period_frame(fmt: str, label: str) -> pd.DataFrame:
                    """按 fmt 分组的周期费后收益 + 所选基准同期收益与超额。"""
                    _d = _pf.assign(_net=lambda d: d["account_return"] - d["fee"],
                                    _p=lambda d: pd.to_datetime(d["date"]).dt.strftime(fmt))
                    agg = {"收益率": ("_net", lambda s: (1 + s).prod() - 1),
                           "起始日期": ("date", "min"), "结束日期": ("date", "max")}
                    for _nm in _bench:
                        _d = _d.assign(**{f"_b_{_nm}": _nav_series_to_daily(_bench[_nm])})
                        agg[_nm] = (f"_b_{_nm}", lambda s: (1 + s).prod() - 1)
                    out = _d.groupby("_p", sort=True).agg(**agg)
                    out = out.reset_index().rename(columns={"_p": label})
                    for _nm in list(_bench):
                        out[f"{_nm}超额"] = out["收益率"] - out[_nm]
                    return out

                _dvsub_day, _dvsub_week, _dvsub_month, _dvsub_year = st.tabs(
                    ["日收益", "周收益", "月收益", "年收益"])
                with _dvsub_day:
                    _dv_rng = st.segmented_control(
                        "显示范围", ["近 60 交易日", "近 250 交易日", "全部"],
                        default="近 60 交易日")
                    _dv_day = _pf.rename(columns={"date": "日期", "nav": "净值"})
                    _dv_day["收益率"] = _dv_day["account_return"] - _dv_day["fee"]
                    for _nm in _bench:
                        _dv_day[_nm] = _nav_series_to_daily(_bench[_nm])
                        _dv_day[f"{_nm}超额"] = _dv_day["收益率"] - _dv_day[_nm]
                    _dv_cols = ["日期", "净值", "收益率"]
                    _dv_cols += [c for _nm in _bench for c in (_nm, f"{_nm}超额")]
                    _dv_pct = _dv_cols[2:]
                    if _dv_rng == "近 60 交易日":
                        _dv_day = _dv_day.tail(60)
                    elif _dv_rng == "近 250 交易日":
                        _dv_day = _dv_day.tail(250)
                    st.dataframe(_dv_day[_dv_cols].style
                                 .format({"净值": "{:.4f}",
                                          **{c: "{:.2%}" for c in _dv_pct}}, na_rep="")
                                 .map(_pct_cell, subset=_dv_pct),
                                 hide_index=True, width="stretch")
                with _dvsub_week:
                    _dv_pw = _dv_period_frame("%G-W%V", "周")
                    _dv_cols = ["周", "起始日期", "结束日期", "收益率"]
                    _dv_cols += [c for _nm in _bench for c in (_nm, f"{_nm}超额")]
                    _dv_pct = _dv_cols[3:]
                    st.dataframe(_dv_pw[_dv_cols].style
                                 .format({c: "{:.2%}" for c in _dv_pct}, na_rep="")
                                 .map(_pct_cell, subset=_dv_pct),
                                 hide_index=True, width="stretch")
                with _dvsub_month:
                    # 会计期 年×月 色块矩阵:行=会计期年,列=1月..12月+全年,
                    # 值 = 该会计期期收益(建仓日收盘费后 → 期末调仓日收盘复利,首期含建仓费)
                    if not _per.empty:
                        _pk = pd.PeriodIndex(pd.to_datetime(_per["调仓日"]), freq="M") + 1
                        _dv_mx = _per.assign(_y=_pk.year, _m=_pk.month)
                        _dv_piv = _dv_mx.pivot_table(
                            index="_y", columns="_m", values="期收益",
                            aggfunc=lambda s: (1 + s).prod() - 1)
                        _dv_piv = _dv_piv.rename(columns=lambda c: f"{int(c)}月")
                        _dv_piv["全年"] = _dv_mx.groupby("_y")["期收益"].apply(
                            lambda s: (1 + s).prod() - 1)
                        _dv_piv = _dv_piv.rename_axis("年份").reset_index()
                        _dv_pct = [c for c in _dv_piv.columns if c != "年份"]
                        st.dataframe(_dv_piv.style
                                     .format({c: "{:.2%}" for c in _dv_pct}, na_rep="")
                                     .map(_pct_cell, subset=_dv_pct),
                                     hide_index=True, width="stretch")
                with _dvsub_year:
                    # 会计期口径:红利列 = 年内各会计期期收益复利;起始/结束日期列 =
                    # 该年首期建仓日 / 末会计期期末。基准列 = 自建仓日收盘起的
                    # 日历年复利(daily 切掉首日——建仓日收盘建仓,当日涨幅归上一期)
                    if not _per.empty:
                        _pk = pd.PeriodIndex(pd.to_datetime(_per["调仓日"]), freq="M") + 1
                        _end_of = [_pds[i + 1] if i + 1 < len(_pds)
                                   else _pf["date"].iloc[-1] for i in range(len(_pds))]
                        _yr = pd.DataFrame({"_y": _pk.year, "期收益": _per["期收益"].values,
                                            "起始日期": _per["调仓日"].values,
                                            "结束日期": _end_of})
                        _dv_py = _yr.groupby("_y").agg(
                            收益率=("期收益", lambda s: (1 + s).prod() - 1),
                            起始日期=("起始日期", "min"),
                            结束日期=("结束日期", "max"),
                        ).reset_index().rename(columns={"_y": "年份"})
                        _dv_py["年份"] = _dv_py["年份"].astype(int)
                        for _nm in _bench:
                            _bd = _nav_series_to_daily(_bench[_nm]) or []
                            if _bd:
                                _bs = pd.Series(_bd[1:],
                                                index=pd.to_datetime(
                                                    _pf["date"].tolist()[1:]))
                                _by = _bs.groupby(_bs.index.year).apply(
                                    lambda s: (1 + s).prod() - 1)
                                _dv_py[_nm] = _dv_py["年份"].map(_by)
                            else:
                                _dv_py[_nm] = float("nan")
                            _dv_py[f"{_nm}超额"] = _dv_py["收益率"] - _dv_py[_nm]
                        _dv_fig = go.Figure(go.Bar(
                            x=_dv_py["年份"].astype(str), y=_dv_py["收益率"],
                            marker_color=[RED if v > 0 else GREEN
                                          for v in _dv_py["收益率"]],
                            hovertemplate="%{x}<br>%{y:.2%}<extra></extra>"))
                        _dv_fig.update_layout(**_base_layout(
                            "红利策略年度收益(会计期口径,红涨绿跌)", 280, pct_y=True))
                        # x 强制分类轴:年份字符串在单根柱时会被 plotly 当数值轴
                        # 渲染出 2,024.6 这类插值刻度
                        _dv_fig.update_layout(xaxis=dict(type="category",
                                                         tickformat=None))
                        st.plotly_chart(_dv_fig, width="stretch")
                        _dv_cols = ["年份", "起始日期", "结束日期", "收益率"]
                        _dv_cols += [c for _nm in _bench for c in (_nm, f"{_nm}超额")]
                        _dv_pct = _dv_cols[3:]
                        st.dataframe(_dv_py[_dv_cols].style
                                     .format({c: "{:.2%}" for c in _dv_pct}, na_rep="")
                                     .map(_pct_cell, subset=_dv_pct),
                                     hide_index=True, width="stretch")

                # 每期调仓明细:期次选择 + 持仓/成交 + 全期收益表
                if _per.empty:
                    st.info("区间内无调仓日(行情数据晚于首期名单?)")
                else:
                    st.markdown("#### 每期调仓明细")
                    _acc_lbl = dict(zip(_per["调仓日"], _per["会计期"]))
                    _sel_pd = st.selectbox(
                        "期次(建仓日 → 收益期)", list(reversed(_pds)),
                        format_func=lambda d: f"{d} → 收益期 {_acc_lbl.get(d, '—')}",
                        help="月末收盘调仓建仓,该期收益归属**次月会计期**;"
                             "留存=与上期重合,新进=本期新上榜")
                    _i = _pds.index(_sel_pd)
                    _prev_set = {c for c, _ in _mem.get(_pds[_i - 1], [])} if _i > 0 else set()
                    _lst = _mem.get(_sel_pd, [])
                    _hold_rows = [{"股票代码": c.split(".")[0], "股票名称": nm,
                                   "类型": "留存" if c in _prev_set else "新进",
                                   "等权目标": round(1.0 / len(_lst), 6) if _lst else None}
                                  for c, nm in _lst]
                    _prow = _per[_per["调仓日"] == _sel_pd]
                    _tshow = _tr[_tr["date"] == _sel_pd].rename(columns={
                        "code": "股票代码", "name": "股票名称", "action": "操作",
                        "amount": "成交金额(占组合)", "fee": "费用(占组合)"})
                    if not _tshow.empty:
                        _tshow["股票代码"] = _tshow["股票代码"].str.split(".").str[0]
                    _mc1, _mc2, _mc3, _mc4, _mc5, _mc6 = st.columns(6)
                    if not _prow.empty:
                        _r = _prow.iloc[0]
                        _mc1.metric("持仓数", f"{int(_r['持仓数'])} 只")
                        _mc2.metric("留存/新进/退出",
                                    f"{int(_r['留存'])}/{int(_r['新进'])}/{int(_r['退出'])}")
                        _mc3.metric("换手率", f"{_r['换手率']:.1%}",
                                    help="(卖出额+买入额)÷(2×调仓前权益),含等权再平衡的加减仓")
                        _mc4.metric("买入额", f"{_r['买入额']:.1%}")
                        _mc5.metric("卖出额", f"{_r['卖出额']:.1%}")
                        _mc6.metric("期收益", f"{_r['期收益']:+.2%}" if pd.notna(_r['期收益']) else "—")
                    _tc1, _tc2 = st.columns(2)
                    with _tc1:
                        st.markdown(f"**当期名单({len(_lst)} 只)**")
                        if _hold_rows:
                            st.dataframe(pd.DataFrame(_hold_rows), hide_index=True,
                                         width="stretch", column_config={
                                             "等权目标": st.column_config.NumberColumn(
                                                 format="percent")})
                        else:
                            st.caption("本期空名单(全部平仓持币)")
                    with _tc2:
                        st.markdown("**当期成交(收盘价)**")
                        if not _tshow.empty:
                            st.dataframe(_tshow.style.format(
                                {"成交金额(占组合)": "{:.2%}", "费用(占组合)": "{:.4%}"}),
                                hide_index=True, width="stretch")
                        else:
                            st.caption("本期无成交(留存股恰好等权,无需再平衡)")
                    with st.expander(f"全部期次收益({_per.shape[0]} 期)"):
                        _pp = _per.sort_values("调仓日", ascending=False)
                        st.dataframe(_pp.style.format({
                            "换手率": "{:.1%}", "买入额": "{:.1%}", "卖出额": "{:.1%}",
                            "费用": "{:.4%}", "期收益": "{:.2%}"}).map(
                            _pct_cell, subset=["期收益"]),
                            hide_index=True, width="stretch")

                # ---------- 前瞻估计(蒙特卡洛,纯参数化,与回测独立) ----------
                # σ月 取当前回测区间期收益的实际波动(随起始日/N 联动);μ 由用户假设
                # on_change="rerun" + .open 守卫:折叠时不计算不渲染
                with st.expander("未来 N 年收益估计(蒙特卡洛)",
                                 key="dv_mc", on_change="rerun") as _mc:
                    if not _mc.open:
                        st.caption("展开后计算 2 万条模拟路径(约 1 秒);方法与口径见展开后说明")
                    else:
                        st.caption(
                            "方法:月对数收益 ~ N(ln(1+μ)/12, σ月),2 万条路径。**μ 是你输入的前瞻真实年化均值**"
                            "(不是历史回测值)——建议用 股息(税后)+盈利增长+估值变动+轮动α 分解来定,"
                            "而非直接套用历史年化(历史含 2022-24 红利重估的一次性贡献)。"
                            "σ月 自动取当前回测区间(起始日/每期前 N 名联动后)的期收益波动;"
                            "月度正态近似(真实月收益有肥尾,尾部概率略偏保守);"
                            "**输出是参数化情景推演,不是预测**")

                        if "dv_mu" not in st.session_state:
                            try:
                                st.session_state.dv_mu = float(
                                    _load_ui_prefs().get("dv_mu", 0.12))
                            except (TypeError, ValueError):
                                st.session_state.dv_mu = 0.12

                        def _save_dv_mu():
                            _save_ui_pref("dv_mu", float(st.session_state.dv_mu))

                        _yr_opts = [3, 5, 10]
                        if "dv_yrs" not in st.session_state:
                            _v = _load_ui_prefs().get("dv_yrs", 5)
                            st.session_state.dv_yrs = _v if _v in _yr_opts else 5

                        def _save_dv_yrs():
                            _save_ui_pref("dv_yrs", int(st.session_state.dv_yrs))

                        _sd_opts = ["当前回测区间", "2010后全区间"]
                        if "dv_sd" not in st.session_state:
                            _v = _load_ui_prefs().get("dv_sd", _sd_opts[0])
                            st.session_state.dv_sd = _v if _v in _sd_opts else _sd_opts[0]

                        def _save_dv_sd():
                            _save_ui_pref("dv_sd", st.session_state.dv_sd)

                        if "dv_cap" not in st.session_state:
                            try:
                                st.session_state.dv_cap = float(
                                    _load_ui_prefs().get("dv_cap", 100.0))
                            except (TypeError, ValueError):
                                st.session_state.dv_cap = 100.0

                        def _save_dv_cap():
                            _save_ui_pref("dv_cap", float(st.session_state.dv_cap))

                        _fc1, _fc2, _fc3 = st.columns([2, 1, 1])
                        with _fc1:
                            _mu = st.slider(
                                "前瞻真实年化均值 μ", min_value=0.0, max_value=0.30,
                                step=0.005, key="dv_mu", on_change=_save_dv_mu,
                                help="中心估计建议 10%~13%:税后股息 ~6.5% + 盈利增长 2~4% "
                                     "+ 估值变动 -1%~1% + 轮动 α 1~2%;18.5% 为 2010 后历史均值,"
                                     "含已兑现的重估红利,不建议直接采用。数值为小数(0.12=12%)")
                        with _fc2:
                            _yrs = st.selectbox("年数", _yr_opts, key="dv_yrs",
                                                on_change=_save_dv_yrs)
                        with _fc3:
                            _sd_opt = st.selectbox(
                                "波动率 σ月", _sd_opts, key="dv_sd",
                                on_change=_save_dv_sd,
                                help="当前回测区间=随上方起始日/N 联动的期收益波动;"
                                     "2010后全区间=5.74%(固定)")
                        _fc4, _fc5 = st.columns(2)
                        with _fc4:
                            _cap = st.number_input(
                                "本金(万元,0=只看倍数)", min_value=0.0,
                                max_value=100000.0, step=10.0, format="%.0f",
                                key="dv_cap", on_change=_save_dv_cap,
                                help="填金额后指标卡/悬停显示对应金额(倍数不变);"
                                     "0 = 只看倍数")
                        with _fc5:
                            if "dv_mc_log" not in st.session_state:
                                st.session_state.dv_mc_log = bool(
                                    _load_ui_prefs().get("dv_mc_log", True))

                            def _save_dv_mc_log():
                                _save_ui_pref("dv_mc_log",
                                              bool(st.session_state.dv_mc_log))

                            st.toggle("对数坐标(倍数跨数量级时建议开)",
                                      key="dv_mc_log", on_change=_save_dv_mc_log)

                        _rets_all = _per["期收益"].dropna()
                        _sd_month = (float(_rets_all.std()) if len(_rets_all) > 12
                                     and _sd_opt == "当前回测区间" else 0.057)
                        _months = int(_yrs) * 12
                        _est = dv.forward_estimate(float(_mu), _sd_month, _months)
                        _med, _p10, _p90 = (_est["累计倍数_中位"],
                                            _est["累计倍数_P10"],
                                            _est["累计倍数_P90"])
                        _capn = float(_cap or 0.0)
                        _e1, _e2, _e3, _e4, _e5 = st.columns(5)
                        _e1.metric(
                            f"{_yrs}年后资金(中位)",
                            f"{_med * _capn:,.0f} 万元" if _capn > 0 else f"{_med:.2f} 倍",
                            help=(f"中位 {_med:.2f} 倍;P10 {_p10:.2f} 倍 / P90 {_p90:.2f} 倍"
                                  + ((f"(P10 {_p10 * _capn:,.0f} 万 / "
                                      f"P90 {_p90 * _capn:,.0f} 万)") if _capn > 0 else "")))
                        _e2.metric("年化 P10~P90",
                                   f"{_est['年化_P10']:.0%} ~ {_est['年化_P90']:.0%}",
                                   help=f"中位年化 {(_est['年化_中位']):.1%}")
                        _e3.metric("期末翻倍概率(≥2倍)", f"{_est['翻倍概率']:.0%}",
                                   help=f"期末资金≥期初 2 倍的路径占比;"
                                        f"年化≥15% 概率 {_est['年化≥15%概率']:.0%}"
                                        f"(年化 15% 在 {_yrs} 年 = {1.15 ** int(_yrs):.1f} 倍)")
                        _e4.metric("年化≥10% 概率", f"{_est['年化≥10%概率']:.0%}")
                        _e5.metric("亏损概率", f"{_est['亏损概率']:.0%}",
                                   help="期末资金 < 期初 1.0 倍的比例")

                        # 资金路径扇形图:逐月 P10~P90 / P25~P75 分位带 + 中位线
                        st.markdown("**资金路径分布**")
                        _band = _est["逐月分位"]
                        _yrs_x = [i / 12.0 for i in range(_months + 1)]
                        _band90 = [1.0] + _band["P90"]
                        _band10 = [1.0] + _band["P10"]
                        _band75 = [1.0] + _band["P75"]
                        _band25 = [1.0] + _band["P25"]
                        _band50 = [1.0] + _band["P50"]
                        _mcf = go.Figure()
                        _mcf.add_trace(go.Scatter(  # P90 基线(与 P10 围成外带)
                            x=_yrs_x, y=_band90, mode="lines", line=dict(width=0),
                            hoverinfo="skip", showlegend=False, legendgroup="b90"))
                        _mcf.add_trace(go.Scatter(
                            x=_yrs_x, y=_band10, mode="lines", fill="tonexty",
                            fillcolor="rgba(31,78,121,0.10)", line=dict(width=0),
                            hoverinfo="skip", name="P10~P90", legendgroup="b90"))
                        _mcf.add_trace(go.Scatter(  # P75 基线(与 P25 围成内带)
                            x=_yrs_x, y=_band75, mode="lines", line=dict(width=0),
                            hoverinfo="skip", showlegend=False, legendgroup="b75"))
                        _mcf.add_trace(go.Scatter(
                            x=_yrs_x, y=_band25, mode="lines", fill="tonexty",
                            fillcolor="rgba(31,78,121,0.25)", line=dict(width=0),
                            hoverinfo="skip", name="P25~P75", legendgroup="b75"))
                        _med_ht = "第 %{x:.1f} 年<br>中位 %{y:.2f} 倍"
                        if _capn > 0:
                            _med_ht += "(%{customdata:,.0f} 万元)"
                        _med_ht += "<extra></extra>"
                        _mcf.add_trace(go.Scatter(
                            x=_yrs_x, y=_band50, mode="lines", name="中位",
                            line=dict(color=NEUTRAL, width=2.5), legendgroup="med",
                            customdata=[v * _capn for v in _band50] if _capn > 0 else None,
                            hovertemplate=_med_ht))
                        _mcf.update_layout(**_base_layout(
                            "未来资金倍数路径(逐月分位带 + 中位线)",
                            300, pct_y=False))
                        _mcf.update_layout(
                            xaxis=dict(title="年", dtick=1, tickformat=None),
                            yaxis=dict(type="log") if st.session_state.dv_mc_log else {},
                            margin=dict(b=48),
                            showlegend=True,
                            legend=dict(orientation="h", yanchor="bottom", y=1.02,
                                        xanchor="right", x=1, font=dict(size=11)))
                        _mcf.add_hline(y=1, line=dict(color="#999999", width=1, dash="dot"))
                        st.plotly_chart(_mcf, width="stretch")

                        # 期末倍数分布:对数分箱密度 + 分位/亏损线
                        # 注:log 轴上 add_vline 的 annotation 位置会被当 log 坐标解释
                        # (标注漂到 10^x 处并撑爆坐标范围),故分位线信息走图例
                        st.markdown("**期末倍数分布**")
                        _hist = _est["直方图"]
                        _mch = go.Figure(go.Scatter(
                            x=_hist["中心"], y=_hist["占比"], mode="lines",
                            name="路径占比",
                            line=dict(color=NEUTRAL, width=1.8), fill="tozeroy",
                            fillcolor="rgba(31,78,121,0.25)",
                            hovertemplate="%{x:.2f} 倍<br>占比 %{y:.2%}<extra></extra>"))
                        for _v, _lab, _col, _dash in (
                                (1.0, "1.0× 亏损线", "#999999", "dot"),
                                (_p10, f"P10 {_p10:.2f}×", NEUTRAL, "dash"),
                                (_med, f"中位 {_med:.2f}×", NEUTRAL, "dash"),
                                (_p90, f"P90 {_p90:.2f}×", NEUTRAL, "dash")):
                            _mch.add_vline(x=_v,
                                           line=dict(color=_col, width=1, dash=_dash))
                            _mch.add_trace(go.Scatter(  # 空数据:仅作图例条目
                                x=[_v, _v], y=[None, None], mode="lines",
                                name=_lab, legendgroup="ref",
                                line=dict(color=_col, width=1, dash=_dash),
                                hoverinfo="skip", showlegend=True))
                        _mch.update_layout(**_base_layout(
                            "期末资金倍数分布(对数横轴)", 280, pct_y=False))
                        _mch.update_layout(
                            xaxis=dict(type="log", tickformat=None, title="期末倍数"),
                            yaxis=dict(tickformat=".0%", title="路径占比(每箱)"),
                            margin=dict(b=48, l=70),
                            showlegend=True,
                            legend=dict(orientation="h", yanchor="bottom", y=1.02,
                                        xanchor="right", x=1, font=dict(size=11)))
                        st.plotly_chart(_mch, width="stretch")

                        # 逐年年末倍数表
                        st.markdown("**逐年年末倍数**")
                        _ydf = pd.DataFrame(_est["逐年"])
                        st.dataframe(_ydf.style.format(
                            {"P10": "{:.2f}", "中位": "{:.2f}", "P90": "{:.2f}",
                             "回本概率": "{:.0%}", "翻倍概率": "{:.0%}"}),
                            hide_index=True, width="stretch")
                        st.caption("回本概率 = 该年末资金 ≥ 1 倍的路径占比;"
                                   "翻倍概率 = ≥ 2 倍;倍数×本金 即对应金额")

                        st.caption(f"当前参数:μ={_mu:.1%}  σ月={_sd_month:.2%}  "
                                   f"{_yrs}年={_months}个月"
                                   + (f"  本金={_capn:,.0f}万" if _capn > 0 else "")
                                   + f"  模拟 {(_est['模拟次数']):,} 条路径"
                                     "(固定种子,可复现;改任一参数重算)")

                # 导出
                if st.button("导出红利策略回测 Excel", width="stretch"):
                    _ensure_dirs()
                    _ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                    _path = OUTPUT_DIR / f"红利策略回测_{_ts}.xlsx"
                    with pd.ExcelWriter(_path, engine="openpyxl") as _w:
                        _pf.to_excel(_w, sheet_name="净值", index=False)
                        _per.sort_values("调仓日", ascending=False).to_excel(
                            _w, sheet_name="期次", index=False)
                        _tr.to_excel(_w, sheet_name="成交", index=False)
                    st.success(f"已导出:{_path}")
                    st.download_button("下载", _path.read_bytes(),
                                       file_name=_path.name)

    # ---------- Tab4 导出 ----------
    with tab_export:
        st.markdown("导出文件写入 output/ 目录")

        def _write_export(df: pd.DataFrame, prefix: str):
            _ensure_dirs()
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            path = OUTPUT_DIR / f"{prefix}_{ts}.xlsx"
            df.to_excel(path, index=False, engine="openpyxl")
            return path

        c1, c2, c3 = st.columns(3)
        with c1:
            if st.button("导出当日持仓表", width="stretch"):
                sel = st.session_state.get("sel_date")
                day_df = st.session_state.get("sel_day_df")
                if sel is not None and day_df is not None and not day_df.empty:
                    path = _write_export(day_df, f"持仓_{sel}")
                    st.success(f"已导出:{path}")
                    st.download_button("下载", path.read_bytes(),
                                       file_name=path.name)
                else:
                    st.info("请先在「每日持仓」页选择有持仓的日期")
        with c2:
            if st.button("导出回测报表(3 个 sheet)", width="stretch"):
                if not summary.empty:
                    path = _write_export(pd.DataFrame(), "回测报表")
                    with pd.ExcelWriter(path, engine="openpyxl") as writer:
                        summary.to_excel(writer, sheet_name="个股汇总", index=False)
                        # 导出始终用全量回测(不受攻防贡献视图过滤影响)
                        portfolio_full.drop(columns=["_dt"], errors="ignore").to_excel(
                            writer, sheet_name="每日组合", index=False)
                        daily_holdings.to_excel(writer, sheet_name="每日持仓明细", index=False)
                    st.success(f"已导出:{path}")
                    st.download_button("下载", path.read_bytes(),
                                       file_name=path.name)
                else:
                    st.info("暂无数据可导出")
        with c3:
            if st.button("导出买入持有收益阶梯", width="stretch"):
                if recs is not None and not recs.empty:
                    market = _load_market(db_key, version)
                    ladder = _build_hold_ladder(recs, market)
                    # 末尾追加平均收益率行:每个收益率列对非空值求平均
                    avg = {"股票代码": "平均收益率"}
                    for col in ladder.columns[3:]:
                        s = ladder[col].dropna()
                        avg[col] = round(float(s.mean()), 6) if len(s) else None
                    ladder = pd.concat([ladder, pd.DataFrame([avg])],
                                       ignore_index=True)
                    date_mat = _build_hold_date_matrix(recs, market)
                    _ensure_dirs()
                    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                    path = OUTPUT_DIR / f"收益阶梯_{ts}.xlsx"
                    with pd.ExcelWriter(path, engine="openpyxl") as writer:
                        ladder.to_excel(writer, sheet_name="收益阶梯", index=False)
                        date_mat.to_excel(writer, sheet_name="按日期对齐", index=False)
                    from openpyxl import load_workbook
                    wb = load_workbook(path)
                    _style_ret_sheet(wb["收益阶梯"], start_col=4, freeze="D2",
                                     bold_last_row=True)
                    _style_ret_sheet(wb["按日期对齐"], start_col=4, freeze="D2",
                                     bold_last_row=False)
                    wb.save(path)
                    st.success(f"已导出:{path}(收益阶梯 {len(ladder)} 行 × "
                               f"{len(ladder.columns)} 列含平均行;"
                               f"按日期对齐 {len(date_mat)} 行 × {len(date_mat.columns)} 列)")
                    st.download_button("下载", path.read_bytes(),
                                       file_name=path.name)
                else:
                    st.info("请先在侧边栏选择输入 Excel")

    # ---------- Tab5 交易计划 ----------
    with tab_plan:
        if recs is None or recs.empty:
            st.info("需要推荐数据,先在侧边栏选择输入 Excel")
        elif algo == ALGO_FIXED:
            last_closed, plan_date = _next_plan_date(recs)
            if plan_date is None:
                st.info("交易日历未覆盖下一交易日,点侧边栏「初始化/更新行情数据」补拉日历后重试")
            else:
                plan = _trade_plan_fixed(plan_date, last_closed, recs,
                                         daily_holdings, hold_days)
                m1, m2, m3, m4 = st.columns(4)
                m1.metric("计划日期", plan_date)
                m2.metric("算法", f"固定持有{hold_days}日等权")
                m3.metric("计划买入", f"{len(plan['buys'])} 只")
                m4.metric("计划卖出", f"{len(plan['sells'])} 只")
                for s in plan["notes"]:
                    st.warning(s)

                rows = []
                for p in plan["sells"]:
                    src = plan["cur"][p]
                    rows.append({"操作": "卖出(到期)", "名称": src["name"],
                                 "代码": src["ts_code"], "推荐日期": src["rec_date"],
                                 "买入日期": src["entry_date"],
                                 "已持有": f"{src['trade_days']} 个交易日"})
                for _pos, ts, name, sd in plan["buys"]:
                    rows.append({"操作": "买入(新增)", "名称": name, "代码": ts,
                                 "推荐日期": sd, "买入日期": plan_date + "(计划)",
                                 "已持有": "—"})
                for p in plan["holds"]:
                    src = plan["cur"][p]
                    rows.append({"操作": "持有", "名称": src["name"],
                                 "代码": src["ts_code"], "推荐日期": src["rec_date"],
                                 "买入日期": src["entry_date"],
                                 "已持有": f"{src['trade_days']} 个交易日"})
                plan_df = pd.DataFrame(rows)
                if plan_df.empty:
                    st.info(f"{plan_date} 无持仓计划(空仓)")
                else:
                    order = {"卖出(到期)": 0, "买入(新增)": 1, "持有": 2}
                    plan_df = plan_df.sort_values(
                        "操作", key=lambda s: s.map(order)).reset_index(drop=True)
                    st.dataframe(plan_df, width="stretch", hide_index=True)
                # 快照存档:留痕"当天计划是什么"(行情/参数变了计划会变),供月度对照核对
                if st.button("存档今日计划", key="btn_plan_snapshot"):
                    snap = {
                        "plan_date": plan_date,
                        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "algo": ALGO_FIXED,
                        "params": {"hold_days": hold_days},
                        "cur_bars_date": plan["cur_date"],
                        "actions": rows,
                        "notes": plan["notes"],
                    }
                    snap_dir = OUTPUT_DIR / "plan_snapshots"
                    snap_dir.mkdir(parents=True, exist_ok=True)
                    snap_path = snap_dir / f"{plan_date}.json"
                    snap_path.write_text(json.dumps(snap, ensure_ascii=False, indent=1),
                                         encoding="utf-8")
                    st.success(f"已存档 {plan_date} 计划 → {snap_path}")
                st.caption(f"计划 = 固定持有{hold_days}日等权规则在计划日的交易:"
                           "起始日期 ≤ 计划日且未持有未卖出的推荐开盘买入;"
                           f"已持有满 {hold_days} 个交易日(含买入日,停牌日不计)的持仓计划日开盘卖出"
                           "(即第 N+1 个交易日);其余持有,全部等权 1/持仓数。"
                           "买入当日收益=实体涨幅,卖出当日收益=开盘涨跌幅;"
                           "计划日停牌则实际顺延到下一个有行情交易日。"
                           "决策依据与回测完全同源(rules.make_fixed_hold_rule)。")
        elif algo == ALGO_SLOT:
            last_closed, plan_date = _next_plan_date(recs)
            if plan_date is None:
                st.info("交易日历未覆盖下一交易日,点侧边栏「初始化/更新行情数据」补拉日历后重试")
            else:
                plan = _trade_plan_slot(plan_date, last_closed, recs,
                                        daily_holdings, slot_w, slot_d)
                m1, m2, m3, m4 = st.columns(4)
                m1.metric("计划日期", plan_date)
                m2.metric("算法", f"限仓轮换 每只{slot_w}成×{slot_d}日")
                m3.metric("计划买入", f"{len(plan['buys'])} 只")
                m4.metric("计划卖出", f"{len(plan['sells'])} 只")
                for s in plan["notes"]:
                    st.warning(s)

                rows = []
                for p in plan["sells"]:
                    src = plan["cur"][p]
                    if src["trade_days"] >= slot_d:
                        op, why = "卖出(到期)", f"持有满 {slot_d} 个交易日"
                    else:
                        op, why = "卖出(被替换)", "被更新推荐挤出(FIFO)"
                    rows.append({"操作": op, "名称": src["name"], "代码": src["ts_code"],
                                 "推荐日期": src["rec_date"], "买入日期": src["entry_date"],
                                 "已持有": f"{src['trade_days']} 个交易日", "说明": why})
                for _p, ts, name, sd in plan["buys"]:
                    rows.append({"操作": "买入(新增)", "名称": name, "代码": ts,
                                 "推荐日期": sd, "买入日期": plan_date + "(计划)",
                                 "已持有": "—", "说明": f"固定 {slot_w} 成,其余现金"})
                for p in plan["holds"]:
                    src = plan["cur"][p]
                    rows.append({"操作": "持有", "名称": src["name"],
                                 "代码": src["ts_code"], "推荐日期": src["rec_date"],
                                 "买入日期": src["entry_date"],
                                 "已持有": f"{src['trade_days']} 个交易日", "说明": ""})
                plan_df = pd.DataFrame(rows)
                if plan_df.empty:
                    st.info(f"{plan_date} 无持仓计划(空仓)")
                else:
                    order = {"卖出(到期)": 0, "卖出(被替换)": 1, "买入(新增)": 2, "持有": 3}
                    plan_df = plan_df.sort_values(
                        "操作", key=lambda s: s.map(order)).reset_index(drop=True)
                    st.dataframe(plan_df, width="stretch", hide_index=True)
                if st.button("存档今日计划", key="btn_plan_snapshot"):
                    snap = {
                        "plan_date": plan_date,
                        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "algo": ALGO_SLOT,
                        "params": {"weight": slot_w, "hold_days": slot_d},
                        "cur_bars_date": plan["cur_date"],
                        "actions": rows,
                        "notes": plan["notes"],
                    }
                    snap_dir = OUTPUT_DIR / "plan_snapshots"
                    snap_dir.mkdir(parents=True, exist_ok=True)
                    snap_path = snap_dir / f"{plan_date}.json"
                    snap_path.write_text(json.dumps(snap, ensure_ascii=False, indent=1),
                                         encoding="utf-8")
                    st.success(f"已存档 {plan_date} 计划 → {snap_path}")
                st.caption(f"计划 = 限仓轮换规则在计划日的交易:目标 = 未卖出推荐中最新 "
                           f"{plan['capacity']} 只(满仓 10 成 ÷ 每只 {slot_w} 成);"
                           "计划日开盘买入目标内未持有的新推荐(每只固定成数,其余现金),"
                           f"卖出不在目标的旧仓(被更新推荐 FIFO 挤出)与持有满 {slot_d} "
                           "个交易日(含买入日,停牌日不计)的到期仓;其余持有。"
                           "同日同股已合并为一个仓位。"
                           "买入当日收益=实体涨幅,卖出当日收益=开盘涨跌幅;"
                           "计划日停牌则实际顺延到下一个有行情交易日。"
                           "决策依据与回测完全同源(rules.make_slot_rule)。")
        elif regime_data is None:
            st.info("攻防转换需要仓位/防守文件,先在侧边栏选择输入 Excel")
        else:
            last_closed, plan_date = _next_plan_date(recs)
            if plan_date is None:
                st.info("交易日历未覆盖下一交易日,点侧边栏「初始化/更新行情数据」补拉日历后重试")
            else:
                plan = _trade_plan(plan_date, last_closed, recs, regime_data,
                                   daily_holdings, x_th, y_off, z_def,
                                   _bars_by_date(db_key, version), prev_skip, mpd)
                m1, m2, m3, m4 = st.columns(4)
                m1.metric("计划日期", plan_date)
                m2.metric("攻防状态", "进攻" if plan["offense"] else "防守")
                m3.metric("仓位", f"{plan['pos']:.1f} 成" if plan["pos"] is not None
                          else "仓位表未覆盖")
                m4.metric("目标持仓", f"{len(plan['target'])} 只")
                for s in plan["notes"]:
                    st.warning(s)

                rows = []
                for p in plan["sell"]:
                    src = plan["cur"][p]
                    rows.append({"操作": "卖出(被替换)", "名称": src["name"],
                                 "代码": src["ts_code"],
                                 "推荐日期": src["rec_date"],
                                 "买入日期": src["entry_date"], "说明": "跌出最近窗口"})
                for p in plan["buy"]:
                    r = plan["lookup"][p]
                    rows.append({"操作": "买入(新增)", "名称": r[2], "代码": r[1],
                                 "推荐日期": r[3], "买入日期": plan_date + "(计划)",
                                 "说明": "计划日开盘买入"})
                for m in plan["merged"]:
                    rows.append({"操作": "合并(保留旧仓)", "名称": m["name"],
                                 "代码": m["code"], "推荐日期": m["keep_rec"],
                                 "买入日期": m["entry_date"],
                                 "说明": f"同股新推荐({'、'.join(m['new_recs'])})"
                                        "不新开仓,保留旧仓省手续费"})
                for p in plan["hold"]:
                    if p in {m["keep_pos"] for m in plan["merged"]}:
                        continue   # 合并保留的旧仓已由"合并(保留旧仓)"行呈现,不再重复列持有
                    src = plan["cur"][p]
                    rows.append({"操作": "持有", "名称": src["name"],
                                 "代码": src["ts_code"], "推荐日期": src["rec_date"],
                                 "买入日期": src["entry_date"], "说明": ""})
                plan_df = pd.DataFrame(rows)
                if plan_df.empty:
                    st.info(f"{plan_date} 无持仓计划(空仓)")
                else:
                    order = {"卖出(被替换)": 0, "买入(新增)": 1,
                             "合并(保留旧仓)": 2, "持有": 3}
                    plan_df = plan_df.sort_values(
                        "操作", key=lambda s: s.map(order)).reset_index(drop=True)
                    st.dataframe(plan_df, width="stretch", hide_index=True)
                # 快照存档:留痕“当天计划是什么”(行情/参数变了计划会变),供月度对照做计划 vs 实际成交核对
                if st.button("存档今日计划", key="btn_plan_snapshot"):
                    snap = {
                        "plan_date": plan_date,
                        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "offense": bool(plan["offense"]),
                        "pos": plan["pos"],
                        "pos_inherited": bool(plan["inherited"]),
                        "cur_bars_date": plan["cur_date"],
                        "params": {"x": x_th, "y": y_off, "z": z_def, "max_per_day": mpd,
                                   "prev_gain_skip": prev_skip, "open_gap_skip": gap_skip,
                                   "limit_up_skip": limit_fill},
                        "target": [[int(p), *plan["lookup"][p][1:]]
                                   for p in sorted(plan["target"])],
                        "actions": rows,
                        "notes": plan["notes"],
                    }
                    snap_dir = OUTPUT_DIR / "plan_snapshots"
                    snap_dir.mkdir(parents=True, exist_ok=True)
                    snap_path = snap_dir / f"{plan_date}.json"
                    snap_path.write_text(json.dumps(snap, ensure_ascii=False, indent=1),
                                         encoding="utf-8")
                    st.success(f"已存档 {plan_date} 计划 → {snap_path}")
                _gap_note = (f"开盘涨幅过滤:新买入股票当日开盘涨幅(开盘/昨收-1)超 "
                             f"{gap_skip:.0%} 时实盘会直接舍弃该推荐(视同无此股票,"
                             "永不买入)、由后续推荐补位,计划表无法预知次日开盘价,"
                             "以实际成交为准"
                             if gap_skip is not None
                             else "开盘涨幅过滤:未启用(OPEN_GAP_SKIP = None)")
                _pgain_note = (f"前收涨幅过滤:推荐前一交易日收盘涨幅超 {prev_skip:.0%} "
                               "的已从目标池剔除(与回测口径一致)"
                               if prev_skip is not None
                               else "前收涨幅过滤:未启用(PREV_DAY_GAIN_SKIP = None)")
                _mpd_note = (f"单日上限:同一推荐日至多 {mpd} 条进窗口(MAX_PER_DAY)"
                             if mpd is not None
                             else "单日上限:未启用(MAX_PER_DAY = None,同日并列全保留)")
                _limit_note = ("涨跌停可成交性:开盘即涨停的新买推荐实盘挂单大概率不成,"
                               "回测按舍弃处理;开盘跌停的持仓当日卖不出、顺延"
                               "(LIMIT_UP_SKIP)" if limit_fill else
                               "涨跌停可成交性:未启用(LIMIT_UP_SKIP = False)")
                st.caption("计划 = 攻防规则在计划日的目标持仓与最新收盘持仓的差分:"
                           "新增推荐买入、跌出最近 y/z 条窗口的旧仓卖出(替换最旧的优先),"
                           "其余持有;同股卖旧买新合并保留最早进场仓。"
                           "实际成交按次日开盘价,停牌顺延;每日 15:00 收盘后计划自动切到下一交易日。"
                           "决策依据与回测完全同源(rules.target_keys 共用)。"
                           + _mpd_note + "。" + _limit_note + "。" + _pgain_note + "。"
                           + _gap_note)
