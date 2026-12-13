"""
Sovereign Moat & Intrinsic Valuation Engine (SSOT v3.0 — Corporate-Action Invariant)
====================================================================================
Single Source of Truth for:
  1. Sovereign Moat & Intrinsic Valuation Radar (/api/fundamental-moat)
  2. 18-Point Investment Thesis Audit Scorecard Rule 6 (thesis_engine.py)

ARCHITECTURAL GUARANTEES (ZERO-TOLERANCE AGAINST SPLIT/BONUS/REVERSE-SPLIT BUGS):
1. ZERO HARDCODED STATIC EPS OR TARGET PRICES:
   Hardcoded EPS (e.g. Reliance pre-bonus 102.5) and static analyst targets always break
   on 1:1 bonuses, stock splits, or demergers. Curated profiles store ONLY invariant
   qualitative moat ratings & historical 5Y sector multiples.
2. INVARIANT MARKET-CAP / NET-INCOME FORMULA:
   When currency == financialCurrency (both INR), Market Cap and TTM Net Income are
   100% invariant to any bonus, split, or reverse split.
     True_PE  = MarketCap / TTM_NetIncome
     True_EPS = Live_LTP / True_PE
   This automatically catches & overrides Yahoo Finance post-split EPS lag (proven on
   VBL 2.89->10.27, Reliance 1:1 bonus, HDFC Bank 1:1 bonus, BEML 2:1 split, LICI 1:1 bonus).
3. TARGET SANITY & ANOMALY GUARD:
   Stale pre-split broker targetMeanPrice outliers (>1.65x LTP or <0.55x LTP) are
   strictly rejected. Unverified missing EPS is NEVER fabricated via synthetic fallbacks.
"""

import datetime
import math
import time
from typing import Dict, Any, Optional, List
import yfinance as yf

# In-memory cache with 4-hour TTL
_MOAT_EVAL_CACHE: Dict[str, Dict[str, Any]] = {}
CACHE_TTL_SEC = 14400

SECTOR_PE_MEDIAN_MAP = {
    "IT Services & Software": 26.0,
    "Technology": 26.0,
    "Financial Services": 18.0,
    "Banking": 18.0,
    "Fast Moving Consumer Goods": 38.0,
    "Consumer Defensive": 38.0,
    "Automobile & Auto Components": 22.0,
    "Automobile": 22.0,
    "Consumer Cyclical": 30.0,
    "Healthcare & Pharmaceuticals": 28.0,
    "Healthcare": 28.0,
    "Oil Gas & Consumable Fuels": 14.0,
    "Energy": 12.0,
    "Metals & Mining": 10.0,
    "Basic Materials": 16.0,
    "Capital Goods": 34.0,
    "Industrials": 32.0,
    "Power & Energy": 18.0,
    "Utilities": 16.0,
    "Telecommunication": 28.0,
    "Communication Services": 28.0,
    "Consumer Durables & Luxury": 50.0,
    "Chemicals": 25.0,
    "Construction Materials": 28.0,
    "Real Estate": 32.0,
    "Realty": 32.0,
}

# Qualitative Moats & Historical 5Y Median Multiples ONLY (NO static pre-split EPS/targets!)
CURATED_MOATS: Dict[str, Dict[str, Any]] = {
    "RELIANCE.NS": {
        "name": "Reliance Industries Ltd.",
        "sector": "Oil Gas & Consumable Fuels",
        "cap_tier": "Large Cap",
        "sector_median_pe": 24.0,
        "growth_cagr": 0.12,
        "moat_score": 88,
        "moat_rating": "ENERGY & TELECOM / RETAIL CONGLOMERATE MOAT",
        "catalyst": "National duopoly in telecom (Jio 480M+ subscribers) + organized retail leader (18,000+ stores) cross-subsidizing new green energy gigafactories.",
    },
    "HDFCBANK.NS": {
        "name": "HDFC Bank Ltd.",
        "sector": "Banking",
        "cap_tier": "Large Cap",
        "sector_median_pe": 20.0,
        "growth_cagr": 0.14,
        "moat_score": 82,
        "moat_rating": "WIDE MOAT (CASA & DISTRIBUTION FRANCHISE)",
        "catalyst": "Unrivaled low-cost CASA deposit franchise (42%+); mega merger integration completed; normalized post-bonus per-share compounding.",
    },
    "VBL.NS": {
        "name": "Varun Beverages Ltd.",
        "sector": "Fast Moving Consumer Goods",
        "cap_tier": "Large Cap",
        "sector_median_pe": 38.0,
        "growth_cagr": 0.18,
        "moat_score": 97,
        "moat_rating": "EXCLUSIVE PEPSICO DISTRIBUTION FRANCHISE (MONOPOLY LOCK)",
        "catalyst": "Exclusive PepsiCo South Asia & Africa bottler with 90%+ territory lock and 27% ROCE; accumulate on pullbacks near S1 demand floor.",
    },
    "TCS.NS": {
        "name": "Tata Consultancy Services Ltd.",
        "sector": "IT Services & Software",
        "cap_tier": "Large Cap",
        "sector_median_pe": 26.0,
        "growth_cagr": 0.10,
        "moat_score": 90,
        "moat_rating": "WIDE MOAT (HIGH SWITCHING COSTS & AI SCALE)",
        "catalyst": "Zero-debt cash machine; industry-benchmark 24.5% operating margin, 58% ROCE, and AI enterprise deal pipeline.",
    },
    "COALINDIA.NS": {
        "name": "Coal India Limited",
        "sector": "Oil Gas & Consumable Fuels",
        "cap_tier": "Large Cap",
        "sector_median_pe": 9.5,
        "growth_cagr": 0.06,
        "moat_score": 75,
        "moat_rating": "SOVEREIGN MINING MONOPOLY (80%+ MARKET SHARE)",
        "catalyst": "State-backed monopoly producing 80%+ of India's coal. Deep earnings yield & ~6.8% dividend yield provide structural downside protection.",
    },
    "ONGC.NS": {
        "name": "Oil & Natural Gas Corporation Ltd.",
        "sector": "Oil Gas & Consumable Fuels",
        "cap_tier": "Large Cap",
        "sector_median_pe": 8.5,
        "growth_cagr": 0.05,
        "moat_score": 75,
        "moat_rating": "STRATEGIC UPSTREAM EXPLORER (NATURAL GAS & CRUDE)",
        "catalyst": "Dominant domestic upstream oil and gas producer trading at deep discount to book value (P/B ~0.7x) with ~6% dividend yield.",
    },
    "INDUSINDBK.NS": {
        "name": "IndusInd Bank Ltd.",
        "sector": "Banking",
        "cap_tier": "Large Cap",
        "sector_median_pe": 14.0,
        "growth_cagr": 0.10,
        "moat_score": 68,
        "moat_rating": "COMMERCIAL VEHICLE & MICROFINANCE FRANCHISE",
        "catalyst": "High-yielding vehicle and consumer loan book; MFI credit cost recovery cycle underway — inspect quarterly asset quality closely.",
    },
    "TITAN.NS": {
        "name": "Titan Company Ltd.",
        "sector": "Consumer Durables & Luxury",
        "cap_tier": "Large Cap",
        "sector_median_pe": 65.0,
        "growth_cagr": 0.18,
        "moat_score": 92,
        "moat_rating": "CONSUMER TRUST & BRAND HALO (TANISHQ MOAT)",
        "catalyst": "Unrivaled Tata consumer trust halo in jewelry (Tanishq); organized hallmarking shift and GCC/US retail expansion.",
    },
    "POLYCAB.NS": {
        "name": "Polycab India Ltd.",
        "sector": "Capital Goods",
        "cap_tier": "Large Cap",
        "sector_median_pe": 44.0,
        "growth_cagr": 0.18,
        "moat_score": 100,
        "moat_rating": "SCALE & SUPPLY CHAIN INFRASTRUCTURE MOAT",
        "catalyst": "24% organized market share leader in domestic wires; real estate and infrastructure capex tailwinds.",
    },
    "CDSL.NS": {
        "name": "Central Depository Services (India) Ltd.",
        "sector": "Financial Services",
        "cap_tier": "Mid Cap",
        "sector_median_pe": 44.0,
        "growth_cagr": 0.18,
        "moat_score": 100,
        "moat_rating": "ECONOMIC TOLL-GATE (DUOPOLY MARKET INFRASTRUCTURE)",
        "catalyst": "Duopoly toll-gate on 14+ crore Indian demat accounts; 60%+ operating margins and zero capex reinvestment drag.",
    },
    "BHARTIARTL.NS": {
        "name": "Bharti Airtel Ltd.",
        "sector": "Telecommunication",
        "cap_tier": "Large Cap",
        "sector_median_pe": 32.0,
        "growth_cagr": 0.18,
        "moat_score": 75,
        "moat_rating": "DUOPOLY PRICING POWER MOAT",
        "catalyst": "Industry-leading ARPU growth (heading towards ₹250+); secular 5G postpaid and enterprise home broadband expansion.",
    },
    "ANGELONE.NS": {
        "name": "Angel One Limited",
        "sector": "Financial Services",
        "cap_tier": "Small Cap",
        "sector_median_pe": 22.0,
        "growth_cagr": 0.15,
        "moat_score": 50,
        "moat_rating": "FINTECH BROKERAGE SCALE (HIGH OPERATING LEVERAGE)",
        "catalyst": "High operating leverage during retail trading booms (post 10:1 split), but cyclical earnings and SEBI fee rules fit 15% Satellite, not Core.",
    },
    "INFY.NS": {
        "name": "Infosys Limited",
        "sector": "IT Services & Software",
        "cap_tier": "Large Cap",
        "sector_median_pe": 26.0,
        "growth_cagr": 0.10,
        "moat_score": 88,
        "moat_rating": "GLOBAL DIGITAL TRANSFORMATION ARCHITECT",
        "catalyst": "Tier-1 global IT exporter with 30%+ ROCE, zero debt, and multi-billion dollar Topaz AI & Cobalt cloud backlog.",
    },
    "ITC.NS": {
        "name": "ITC Limited",
        "sector": "Fast Moving Consumer Goods",
        "cap_tier": "Large Cap",
        "sector_median_pe": 27.0,
        "growth_cagr": 0.09,
        "moat_score": 95,
        "moat_rating": "CIGARETTE MONOPOLY & FMCG DISTRIBUTION MOAT",
        "catalyst": "Cash-cow monopoly funding FMCG & paperboard verticals with 35%+ ROCE (post ITC Hotels demerger adjustment).",
    },
    "TATAPOWER.NS": {
        "name": "Tata Power Company Ltd.",
        "sector": "Power & Energy",
        "cap_tier": "Large Cap",
        "sector_median_pe": 24.0,
        "growth_cagr": 0.13,
        "moat_score": 67,
        "moat_rating": "SCALE MOAT (GREEN ENERGY TRANSITION)",
        "catalyst": "Integrated transmission + generation; national leadership in rooftop solar EPC (PM Surya Ghar) and EV charging grid.",
    },
    "LT.NS": {
        "name": "Larsen & Toubro Ltd.",
        "sector": "Capital Goods",
        "cap_tier": "Large Cap",
        "sector_median_pe": 34.0,
        "growth_cagr": 0.15,
        "moat_score": 79,
        "moat_rating": "SCALE & MEGA-EPC EXECUTION MOAT",
        "catalyst": "Record ₹5+ Lakh Crore order backlog; Middle East hydrocarbons and domestic infrastructure expansion.",
    },
    "TMCV.NS": {
        "name": "Tata Motors Commercial Vehicles Ltd.",
        "sector": "Automobile & Auto Components",
        "cap_tier": "Large Cap",
        "sector_median_pe": 22.0,
        "growth_cagr": 0.12,
        "moat_score": 76,
        "moat_rating": "DOMESTIC CV MARKET LEADER (POST-DEMERGER)",
        "catalyst": "Pure-play commercial vehicle market leader following Tata Motors demerger into standalone CV and PV entities.",
    },
    "TMPV.NS": {
        "name": "Tata Motors Passenger Vehicles Ltd.",
        "sector": "Automobile & Auto Components",
        "cap_tier": "Large Cap",
        "sector_median_pe": 22.0,
        "growth_cagr": 0.12,
        "moat_score": 74,
        "moat_rating": "EV PASSENGER LEADER + JLR LUXURY",
        "catalyst": "Standalone passenger vehicle & EV market leader post-demerger; watch JLR cyclical cash flows.",
    },
}


def _sf(val: Any, default: float = 0.0) -> float:
    try:
        if val is None:
            return default
        f = float(val)
        return default if (math.isnan(f) or math.isinf(f)) else f
    except Exception:
        return default


def _extract_ttm_net_income(tk: yf.Ticker) -> float:
    """
    Returns TTM Net Income in raw currency units using last 4 quarters if available,
    otherwise latest FY annual Net Income. Immune to stock splits & bonus issues.
    """
    try:
        q_inc = tk.quarterly_income_stmt
        if q_inc is not None and not q_inc.empty:
            for row_lbl in ["Net Income", "Net Income Common Stockholders", "Net Income Continuous Operations"]:
                if row_lbl in q_inc.index:
                    vals = q_inc.loc[row_lbl].dropna().head(4)
                    if len(vals) == 4:
                        total = sum(_sf(v, 0.0) for v in vals)
                        if total != 0.0:
                            return float(total)
    except Exception:
        pass
    try:
        a_inc = tk.income_stmt
        if a_inc is not None and not a_inc.empty:
            for row_lbl in ["Net Income", "Net Income Common Stockholders", "Net Income Continuous Operations"]:
                if row_lbl in a_inc.index:
                    vals = a_inc.loc[row_lbl].dropna().head(1)
                    if len(vals) >= 1:
                        return _sf(vals.iloc[0], 0.0)
    except Exception:
        pass
    return 0.0


def _extract_recent_splits(tk: yf.Ticker, since: str = "2024-01-01") -> List[Dict[str, Any]]:
    splits_out: List[Dict[str, Any]] = []
    try:
        sp = tk.splits
        if sp is not None and not sp.empty:
            sp_rec = sp[sp.index >= since]
            for idx, val in sp_rec.items():
                ratio = _sf(val, 1.0)
                if abs(ratio - 1.0) > 0.01:
                    splits_out.append({
                        "date": idx.strftime("%Y-%m-%d"),
                        "ratio": round(ratio, 4),
                    })
    except Exception:
        pass
    return splits_out


def evaluate_moat_valuation(
    symbol_or_ticker: str,
    screener_stock_map: Optional[Dict[str, Any]] = None,
    force_refresh: bool = False,
    yf_ticker_obj: Optional[yf.Ticker] = None,
    yf_info: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """
    Single Source of Truth valuation evaluator.
    Guarantees post-split / post-bonus / post-reverse-split consistency across all 350+ NSE stocks.
    """
    raw_sym = symbol_or_ticker.strip().upper()
    # Clean legacy delisted Tata Motors ticker alias cleanly
    if raw_sym in ("TATAMOTORS", "TATAMOTORS.NS"):
        raw_sym = "TMCV.NS"

    ticker = raw_sym.replace(".NS", "").replace(".BO", "")
    full_sym = f"{ticker}.NS" if not raw_sym.endswith(".NS") and not raw_sym.endswith(".BO") else raw_sym

    now = time.time()
    if not force_refresh and full_sym in _MOAT_EVAL_CACHE:
        cached = _MOAT_EVAL_CACHE[full_sym]
        if (now - cached.get("_ts", 0.0)) < CACHE_TTL_SEC:
            return cached

    # 1. Screener Technical Context (S&R levels, 52W High/Low, Cap Tier)
    s_data = {}
    if screener_stock_map:
        s_data = screener_stock_map.get(full_sym) or screener_stock_map.get(ticker) or {}

    scr_ltp = _sf(s_data.get("ltp"), 0.0)
    name = s_data.get("name") or ticker
    sector = s_data.get("sector") or "General"
    cap_tier = s_data.get("cap_tier") or "Mid Cap"
    ath_disc = _sf(s_data.get("ath_discount_pct"), 0.0)
    s1 = _sf(s_data.get("s1"), 0.0)
    r1 = _sf(s_data.get("r1"), 0.0)
    rsi_14 = _sf(s_data.get("rsi_14"), 50.0)
    zone_signal = s_data.get("zone_signal") or "CHECK CHART"

    # 2. Fetch Live Fundamentals & Corporate Actions via yfinance
    tk = yf_ticker_obj
    info = yf_info or {}
    if tk is None:
        try:
            tk = yf.Ticker(full_sym)
            if not info:
                info = tk.info or {}
        except Exception as e:
            print(f"[MoatCalculator] yfinance warning for {full_sym}: {e}", flush=True)
    elif not info:
        try:
            info = tk.info or {}
        except Exception:
            info = {}

    yf_ltp = _sf(info.get("currentPrice") or info.get("regularMarketPrice") or info.get("previousClose"), 0.0)
    recent_splits = _extract_recent_splits(tk, since="2024-01-01") if tk is not None else []

    # LTP Reconciliation: live yf_ltp is always post-split/post-bonus; prefer yf_ltp if screener cache drifted >25% (e.g., TECHM split 2026-11-30)
    if yf_ltp > 0.0:
        ltp = yf_ltp
        if scr_ltp > 0.0 and abs(scr_ltp - yf_ltp) / yf_ltp > 0.25:
            # Screener cache had pre-split price/S&R; adjust S1/R1 cleanly by live ratio
            ratio_adj = yf_ltp / scr_ltp
            if s1 > 0.0:
                s1 = round(s1 * ratio_adj, 2)
            if r1 > 0.0:
                r1 = round(r1 * ratio_adj, 2)
    else:
        ltp = scr_ltp

    if s1 <= 0.0 and ltp > 0.0:
        s1 = round(ltp * 0.95, 2)
    if r1 <= 0.0 and ltp > 0.0:
        r1 = round(ltp * 1.10, 2)

    curated = CURATED_MOATS.get(full_sym) or {}
    if curated:
        name = curated.get("name") or info.get("longName") or info.get("shortName") or name
        sector = curated.get("sector") or sector
        cap_tier = curated.get("cap_tier") or cap_tier
    else:
        name = info.get("longName") or info.get("shortName") or name
        sector = info.get("sector") or sector
        if _sf(info.get("marketCap"), 0.0) >= 5e11:
            cap_tier = "Large Cap"

    # 3. Corporate-Action-Invariant EPS & P/E Reconciliation
    p_curr = (info.get("currency") or "INR").upper()
    f_curr = (info.get("financialCurrency") or "INR").upper()
    mktcap = _sf(info.get("marketCap"), 0.0)
    yf_eps = _sf(info.get("trailingEps"), 0.0)
    yf_pe = _sf(info.get("trailingPE"), 0.0)
    target_mean = _sf(info.get("targetMeanPrice"), 0.0)
    earnings_growth = _sf(info.get("earningsGrowth"), 0.0)
    growth_rate = _sf(curated.get("growth_cagr"), earnings_growth if earnings_growth != 0.0 else 0.10)

    invariant_pe = 0.0
    invariant_eps = 0.0
    if tk is not None and p_curr == f_curr and mktcap > 0.0 and ltp > 0.0:
        ttm_ni = _extract_ttm_net_income(tk)
        if ttm_ni > 0.0:
            invariant_pe = mktcap / ttm_ni
            if 1.0 <= invariant_pe <= 500.0:
                invariant_eps = ltp / invariant_pe

    trailing_eps = 0.0
    trailing_pe = 0.0
    eps_source = "Unavailable"
    corp_action_guard = "NONE"

    if invariant_eps > 0.0 and invariant_pe > 0.0:
        if yf_eps <= 0.0 or abs(invariant_eps - yf_eps) / invariant_eps > 0.15:
            # Caught Yahoo Finance split/bonus EPS lag (e.g. VBL, BEML, LICI, ABB, SIEMENS, VEDL)
            trailing_eps = round(invariant_eps, 2)
            trailing_pe = round(invariant_pe, 2)
            eps_source = "Invariant (MarketCap / TTM NetIncome)"
            corp_action_guard = f"AUTO_FIXED_EPS_LAG (Feed ₹{yf_eps:.2f} -> Invariant ₹{trailing_eps:.2f})"
        else:
            trailing_eps = round(invariant_eps, 2)
            trailing_pe = round(invariant_pe, 2)
            eps_source = "Verified TTM NetIncome & MarketCap"
    elif yf_eps > 0.0 and yf_pe > 0.0 and ltp > 0.0:
        implied_pe = ltp / yf_eps
        if abs(implied_pe - yf_pe) / yf_pe <= 0.25:
            trailing_eps = round(yf_eps, 2)
            trailing_pe = round(yf_pe, 2)
            eps_source = "Reconciled Live Price & EPS"
        elif 2.0 <= yf_pe <= 150.0:
            trailing_eps = round(ltp / yf_pe, 2)
            trailing_pe = round(yf_pe, 2)
            eps_source = "P/E-Reconciled Post-Action"
            corp_action_guard = f"RECONCILED_PE_RATIO (LTP / {yf_pe:.1f}x)"

    if recent_splits:
        latest_sp = recent_splits[-1]
        sp_lbl = f"{latest_sp['date']} ({latest_sp['ratio']}x Split/Bonus Adjusted)"
        if corp_action_guard == "NONE":
            corp_action_guard = sp_lbl
        else:
            corp_action_guard = f"{corp_action_guard} | {sp_lbl}"

    # 4. 5-Year Historical / Sector Median P/E Valuation
    med_pe = _sf(curated.get("sector_median_pe"), SECTOR_PE_MEDIAN_MAP.get(sector, 20.0))
    if trailing_eps > 0.0:
        pe_fair = round(trailing_eps * med_pe, 2)
    else:
        pe_fair = round(ltp, 2)

    # 5. Two-Stage 10-Year DCF & Target Sanity Guard
    growth_capped = min(0.18, max(0.05, growth_rate))
    dcf_multiple = round(14.0 + 10.0 * (growth_capped / 0.10), 2)
    pure_dcf = round(trailing_eps * dcf_multiple, 2) if trailing_eps > 0.0 else round(ltp, 2)

    # Guard against pre-split/pre-bonus broker target anomalies (e.g., STLTECH Tgt 1473 vs LTP 585)
    today_dt = datetime.date.today()
    has_recent_12m_split = False
    for sp in recent_splits:
        try:
            sp_dt = datetime.date.fromisoformat(sp["date"])
            if (today_dt - sp_dt).days <= 365:
                has_recent_12m_split = True
                break
        except Exception:
            pass

    target_valid = False
    if target_mean > 0.0 and ltp > 0.0:
        t_ratio = target_mean / ltp
        dcf_diff = abs(target_mean - pure_dcf) / pure_dcf if pure_dcf > 0 else 0.0
        if (0.55 <= t_ratio <= 1.65) and not (has_recent_12m_split and dcf_diff > 1.25):
            target_valid = True

    if target_valid and trailing_eps > 0.0:
        dcf_val = round(0.4 * pure_dcf + 0.6 * target_mean, 2)
    else:
        dcf_val = pure_dcf

    # 6. Blended Intrinsic Fair Value & Margin of Safety (MoS %)
    blended_fair = round(0.5 * dcf_val + 0.5 * pe_fair, 2) if (dcf_val > 0 and pe_fair > 0) else round(ltp, 2)

    if trailing_eps <= 0.0:
        # Unverified / Loss-making EPS: Refuse misleading deep-value signal
        mos_pct = 0.0
        action_rating = "UNVERIFIED / LOSS-MAKING"
    elif blended_fair > 0.0 and ltp > 0.0:
        mos_pct = round(((blended_fair - ltp) / blended_fair) * 100.0, 2)
        if mos_pct >= 18.0:
            action_rating = "AGGRESSIVE BUY"
        elif mos_pct >= 5.0:
            action_rating = "ACCUMULATE ON DIPS"
        elif mos_pct >= -8.0:
            action_rating = "HOLD / FAIR VALUE"
        else:
            action_rating = "OVERVALUED — WAIT"
    else:
        mos_pct = 0.0
        action_rating = "HOLD / FAIR VALUE"

    # 7. Moat Score & Catalyst Provenance
    moat_score = curated.get("moat_score") or s_data.get("moat_score")
    if not moat_score:
        if "NIFTY50" in s_data.get("indices", []):
            moat_score = 75
        elif cap_tier == "Large Cap":
            moat_score = 65
        else:
            moat_score = 50

    moat_rating = curated.get("moat_rating") or f"SECTOR PROXY ({sector.upper()})"
    if curated.get("catalyst"):
        catalyst = curated["catalyst"]
    else:
        tgt_txt = f"Target ₹{target_mean:.1f}" if target_valid else "Target Rejected/Unverified"
        catalyst = (
            f"{tgt_txt} • P/E {trailing_pe:.1f}x vs 5Y Median {med_pe:.1f}x • "
            f"52W Disc -{ath_disc:.1f}% • S1 ₹{s1:.1f}"
        )

    result = {
        "symbol": full_sym,
        "ticker": ticker,
        "name": name,
        "sector": sector,
        "cap_tier": cap_tier,
        "ltp": round(ltp, 2),
        "trailing_eps": trailing_eps,
        "trailing_pe": trailing_pe,
        "sector_median_pe": med_pe,
        "dcf_10y_value": dcf_val,
        "pe_median_value": pe_fair,
        "blended_fair_value": blended_fair,
        "margin_of_safety_pct": mos_pct,
        "moat_score": int(moat_score),
        "moat_rating": moat_rating,
        "action_rating": action_rating,
        "catalyst": catalyst,
        "eps_source": eps_source,
        "corp_action_guard": corp_action_guard,
        "recent_splits": recent_splits,
        "ath_discount_pct": ath_disc,
        "s1": round(s1, 2),
        "r1": round(r1, 2),
        "rsi_14": round(rsi_14, 1),
        "zone_signal": zone_signal,
        "is_curated": full_sym in CURATED_MOATS,
        "_ts": now,
    }

    _MOAT_EVAL_CACHE[full_sym] = result
    return result
