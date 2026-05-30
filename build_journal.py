#!/usr/bin/env python3
"""
Futures Trading Journal Generator — with imported Google Sheet data
Run with: python build_journal.py
Requires: pip install openpyxl
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from datetime import datetime
import os

# ── Colors ───────────────────────────────────────────────────────────────────
C_HDR     = "1B2A3B"
C_SUBHDR  = "2E4057"
C_ACCENT  = "048A81"
C_RED_HDR = "7B241C"
C_WIN     = "D5F5E3"
C_LOSS    = "FADBD8"
C_BE      = "FEF9E7"
C_INPUT   = "EAF4FB"
C_CALC    = "FDFEFE"
C_LGRAY   = "F2F3F4"
C_WHITE   = "FFFFFF"
C_TEXT    = "000000"
C_WTEXT   = "FFFFFF"

# ── Trade Data (imported from Google Sheet) ───────────────────────────────────
# Columns: (date_str, direction, timeframes, planned_rr, reason, lq_notes,
#           result, followed_plan, mistakes, grade, expectancy)
# direction: "Buy" or "Sell" (None if unknown)
# result: "Win", "Loss", "Breakeven"
# followed_plan: "Yes", "No", or None
# grade: 1-10 numeric, or None
# expectancy: actual R achieved (positive=win, negative=loss, 0=BE)

TRADES = [
    # Oct 2025
    ("10/7",  "Sell", "1M, 15M, 1HR", 2.0,  "Price at ATH, price dumped before NY AM, looking for continuation shorts. SMTs at highs", "Pre-market swept PDH, plenty of sesh lows and imbalances for DOL", "Win", "Yes", "could've entered a buy, rejected a POI then inversed a 1M", 8, 2.0),
    ("10/7",  "Sell", "1M, 15M, 1HR", 2.4,  "Same as above, continuation shorts, Another SMT took place, inversed a 1M", "Targeted previous DOL, absolutely dumped", "Win", "Yes", "none", 9, 2.4),
    ("10/8",  "Sell", "1M, 15M, 1HR, 5M", 1.16, "NY am opened into unfilled 15, price inversed 1m at high of move", "Targeting unfilled 1m, ES was taking out lows while NQ was pushing up", "Loss", "No", "Trade didn't match bias", 7, -1.0),
    ("10/8",  "Sell", "1M", 1.1,  "Price continued to push higher, SMT at highs, reversed once, looking for a second", "SMT at highs, targeted OB", "Win", "Yes", "LEAVE SL ALONE", 9, 1.1),
    ("10/8",  "Buy",  "1M", 0.98, "Right after prev trade, immediately inversed a 1M, SMT as well", "targeted an unfilled 1M after draw on IRL", "Win", "Yes", "none", 10, 0.98),
    ("10/9",  "Buy",  "1M, 15M, 1HR", 1.05, "London swept Asia lows, NY open dumped. Entered 15m unfilled, inversed a 1m", "Targeted relative IRL, unfilled 1", "Win", "Yes", "none", 8, 1.05),
    ("10/10", "Buy",  "1M, 5M, 15M", 1.04, "Bullish bias, Asia & London trended lower, NY opened bullish, SMT at 1 min IRL, inversed a 1m", "Targeted 1 Min unfilled at high of NY", "Win", "Yes", "perfect TP", 9, 1.04),
    ("10/13", "Buy",  "1M, 15M, 5M, 1HR", 1.64, "Asia lows swept before open, NY open took out those lows, SMT as well, then inversed a 1M chop", "Targeted london highs", "Win", "Yes", "too big of a position, TP didn't hit until NY lunch", 10, 1.64),
    ("10/14", "Sell", "1M, 5M", 1.45, "Price was bearish, targeting new week gap", "targeting unfilled gap as DOL", "Win", "No", "Complete discretionary trade, no inverse or sweep", 5, 1.45),
    ("10/14", "Buy",  "1M, 15M", 1.23, "Price entered DOL, inversed a 1M", "targeted LRLQ", "Loss", "Yes", "Candle that inversed had strong rejection from above fvg, entered at too early of a leg", 8, -1.0),
    ("10/14", "Buy",  "1M, 15M", 1.26, "Price made another move down, taking out entire opening gap, inversed 1M chop", "Targeted same LRLQ and hit TP in 3 candles", "Win", "Yes", "none", 9, 1.26),
    ("10/15", "Buy",  "1M, 15M, 1HR", 1.41, "NY opened lower, falling into unfilled 15s, tapped in and immediately inversed a 1M among many SMTs", "Was targeting prev Asia highs, Price stopped me out, making one more low before completing the reversal", "Loss", "Yes", "Look at first presented/lowest unfilled 15m for draw", 10, -1.0),
    ("10/16", "Buy",  "1M, 15M, 1HR", 1.85, "Premarket bullish, NY opened high, SMT at lows, inversed tiny 1M", "didn't take out HL, so targeted PD NY highs", "Win", "Yes", "none", 10, 1.85),
    ("10/17", "Sell", "1M, 15M, 1HR", 1.95, "Same as above, NY opened high, clear displacement on inverse", "Targeted IRL, mainly 15min imbalance, too big RR but still cashed", "Win", "Yes", "too big RR", 9, 1.95),
    ("10/20", "Sell", "1M, 2M, 15M", 1.19, "NY opened high, filled 15 imbalance, inversed a 2 min, SMT at highs", "targeted IRL", "Loss", "No", "didn't follow bias", 8, -1.0),
    # Nov 2025
    ("11/17", "Sell", "1M, 3M, 5M", 1.24, "Rejection on premium fvg, inversed 3M", "Aiming for grab on sellside lq, made EQL highs", "Win", "Yes", "Moved break even too soon and too short", 8, 1.24),
    ("11/19", "Buy",  "1M, 3M, 5M", 1.34, "Broke Asia highs, rejected huge 1m FVG, then iSolo", "Aiming for previous NY pm highs", "Win", "Yes", "Moved break even too soon", 8, 1.34),
    ("11/20", "Buy",  "1M, 3M, 5M", 1.28, "1HR LQ swept, entered on 1m FVG, under some chop", "Was grabbed way better for my entry", "Loss", "Yes", "none, didn't give me confirmation after entry", 8, -1.0),
    ("11/20", "Buy",  "1M, 3M, 5M", 1.39, "Same as previous trade, set new highs", "looks like it grabbed buyside LQ when I was half in profit", "Loss", "No", "Revenge trade. Market came back into my bias to take highs, should've looked at why price rejected this as premium", 7, -1.0),
    ("11/24", "Sell", "1M, 3M, 5M", 1.69, "Overall bearish, looking for low 1hr FVG to be filled, swept Asia and NY highs, EU is lagging, entered off 1 & 3M SFVG", "", "Loss", "Yes", "price simply wanted to go higher, wicked out my SL, need to wait for the accumulation before distribution", 7, -1.0),
    ("11/25", "Buy",  "1M, 3M, 5M", 2.1,  "Bull HTF, just swept Asia lows, inversed and then respected a 1m FVG", "Lows just got swept, but highs got swept prior, so internal bearish that I didn't acknowledge", "Loss", "Yes", "price made EQH, should've taken profit when that happened", 8, -1.0),
    ("11/27", "Buy",  "1, 3, 5, 15", 1.2,  "Asia sesh swept daily lows, entered off retracement of 1m IFVG", "Lows were swept, trade finished on a sweep of IRL", "Win", "Yes", "didn't immediately enter, entered off a better position tho", 9, 1.2),
    # Dec 2025
    ("12/1",  "Buy",  "1M, 3M, 5M", 3.98, "Trading lower, looking for NY am sweep of lows", "lows swept, through time went and took out NY am highs, could've been 9.25 RR", "Win", "Yes", "went to bed, though trade hit", 10, 3.98),
    ("12/2",  "Buy",  "1, 5, 15, 1hr", 3.94, "Asia had been bullish, swept and filled a 1m FVG, then displaced through iFVG", "Price was looking to take out PDH, caught a lq sweep to ride the bulls", "Win", "Yes", "If I stayed up an hour longer I could have caught a huge trade", 10, 3.94),
    ("12/2",  "Sell", "1M, 3M, 5M", 1.03, "rejected off of london highs, displaced into iFVG", "Price ended up taking out Asia highs, after my trade took at asia lows", "Breakeven", "Yes", "should have never moved my SL to BE, trade doubled and never went to original SL", 9, 0.0),
    ("12/3",  "Buy",  "1M, 3M, 5M, 15M", 1.64, "Out of session sweeps unfilled 5m into accumulation, small manipulation lower and inversed 5m", "Entered on a 1m inverse, before the 5m, profit got swept taking IRL", "Win", "Yes", "only thing was it was right when London opened, could have waited and caught the same move but bigger", 10, 1.64),
    ("12/5",  "Buy",  "1M, 5M, 15M", 2.11, "Out of session, price swept Asia and PDL after NY am, inversed a few FVGs, entered on 2nd to last manipulation leg down", "PDL and Asia lows swept, plus rejection of 1hr FVG, inversed a 1M", "Win", "Yes", "perfect SL, only issue is that it is during NY lunch", 9, 2.11),
    ("12/11", "Buy",  "1M, 3M, 5M", 1.07, "London swept its own lows, with good displacement, asia swept all of NY, looking for buys even though HTF is bearish, created SMT", "targeted next IRL, TP got hit then price inversed", "Win", "Yes", "None", 8, 1.07),
    ("12/16", "Sell", "1m, 3M", 9.58, "NY am was manipulating bullish towards PDH, didn't sweep though huge rejection", "LQ almost swept, price came back to my entry, then took out IRL", "Win", "Yes", "none", 8, 9.58),
    ("12/22", "Buy",  "1m, 15m, 1hr", 1.2,  "Pre-london swept 5m fvg, then swept again, huge displacement candle. Target IRL and it hit", "Targeted most recent IRL, got swept completely", "Win", "Yes", "none, not a big move but still hit profit", 6, 1.2),
    ("12/29", "Buy",  "1M, 15M", 1.0,  "Pre-NY drew on 15 unfilled, engineered low resistance liquidity, swept prev. low and inversed 1M", "Draw on 15m, swept, and target london highs", "Win", "Yes", "none", 8, 1.0),
    ("12/29", "Buy",  "1M, 3M, 5M", 1.58, "Same as above, draw on ERL, inversed a 3m", "Drew on ERL, NY AM lows, displaced into IRL", "Win", "Yes", "entered one candle late", 8, 1.58),
    ("12/31", "Buy",  "1M, 3M, 5M", 1.21, "NY am swept Lon lows, inversed chop 1m and entered", "Sweep on london lows, targeted IRL", "Win", "Yes", "trade took place during NY lunch, missed main trade", 9, 1.21),
    # Jan 2026
    ("1/2",  "Buy",  "1M, 5M, 15M, 1HR", 1.36, "Bullish bias, SMT at london lows, inversed 1M", "ES took out lon lows, not NQ. Targeted high of range, should've targeted hourly draw", "Win", "Yes", "should've targeted hourly draw, was a 3RR", 10, 1.36),
    ("1/5",  "Sell", "1M, 15M", 1.54, "Bearish Bias, SMT at NY highs, pure discretion", "Targeted prev sesh lows", "Loss", "No", "I noticed SMT at open high but not the low, need to pay more attention to both assets and identify which one is lagging", 5, -1.0),
    ("1/28", "Buy",  "1M, 15M, 1HR", 1.0,  "NY opened low, put in an SMT, created strong V with displacement", "Targeted 1:1, ended up being pre session highs", "Win", "Yes", "thought there was an inverse but there wasn't", 6, 1.0),
    # Feb 2026
    ("2/3",  "Sell", "1M, 30s, 15M, 1HR", 1.82, "Market was dumping, price wasn't respecting 1hr draw, inversed a 30s and 1m", "Was aiming towards hourly draw from prev. london", "Win", "Yes", "horrible day, 9 trades though came up in profit, need to stick to rules. Bad PA in general, no draws were formed", 9, 1.82),
    ("2/6",  "Buy",  "30s, 1M, 15M, 1HR", 2.43, "price opened low, SMT at high, inversed 1m fvg", "went on to take NY highs, kept dragging my SL up", "Win", "Yes", "none", 9, 2.43),
    ("2/6",  "Buy",  "30s, 1M, 15M, 1HR", 1.38, "ES took NY highs, we inversed two 1m, though re-inversed a 1M bearish fvg", "targeting session highs", "Win", "Yes", "none", 8, 1.38),
    ("2/6",  "Sell", "30s, 1M, 15M, 1HR", 1.47, "took NY high, inversed a 1M and 30s, SMT at high, bearish bias", "targeted LRLQ", "Win", "Yes", "too tight trailing SL, good profit, though could've passed both accs", 10, 1.47),
    ("2/9",  "Buy",  "30s, 1M, 15M, 1HR", 1.83, "Price opened low, inversed a 30s", "targeting pre-session highs", "Breakeven", "Yes", "should've kept SL and never moved to BE", 9, 0.0),
    ("2/9",  "Sell", "30s, 1M, 15M, 1HR", 1.47, "took pre-session highs, SMT at highs, 30s inverse", "targeted IRLRLQ, an unfilled 5", "Win", "Yes", "none", 10, 1.47),
    ("2/9",  "Sell", "30s, 1M, 15M, 1HR", 1.14, "price was respecting a 1m, inversed a 30s for continuation shorts", "targeting OB of unfilled 5", "Loss", "Yes", "should've taken a smaller loss sooner", 8, -1.0),
    ("2/9",  "Buy",  "30s, 1M, 15M, 1HR", 2.49, "took loss, price inversed a 30s, continuation longs", "targeted ASIA highs", "Win", "Yes", "none", 8, 2.49),
    ("2/9",  "Sell", "30s, 1M, 15M, 1HR", 2.84, "huge ER SMT, price inversed two 30s, inversed a 1m, nice DOLs", "targeted IRL, just enough to pass account", "Win", "Yes", "trade turned out to be almost 6 RR", 10, 2.84),
    ("2/12", "Buy",  "30s, 1M, 15M, 1HR", 1.22, "price was dumping at open, inversed a 30s, SMT at lows, down 200 points from open", "targeted IRL", "Breakeven", "Yes", "bad PA", 10, 0.0),
    ("2/12", "Sell", "30s, 1M, 15M, 1HR", 2.14, "price inversed a 30s, second time doing so, then full close BOS", "was targeting prev lunch lows", "Loss", "No", "placed too much size for amt of drawdown, entered too late", 7, -1.0),
    ("2/18", "Buy",  "1M, 3M, 5M, 15M, 1hr, 4hr", 1.84, "In AMD, price was consolidating down, london lows swept, inversed a 3m", "targeted pre-session highs", "Loss", "Yes", "hit TP on trading view, edged my tradovate TP", 10, -1.0),
    ("2/18", "Buy",  "1M, 3M, 5M, 15M, 1hr, 4hr", 1.46, "Retrace on above trade, internal SMT, inversed a 1m", "targeted highs in last trade", "Win", "Yes", "price pumped 200 points higher", 10, 1.46),
    ("2/18", "Sell", "1M, 3M, 5M, 15M, 1hr, 4hr", 1.44, "Price filled a 1hr, still in huge hourly imbalance, inversed a 1m, plenty of DOLs below", "Targeted 5min imbalance", "Loss", "No", "Already took two trades, never switched my bias to bullish, kept looking for sells, ES never inversed imbalance, have to look at HTF", 8, -1.0),
    ("2/18", "Sell", "1M, 3M, 5M, 15M, 1hr", 3.51, "Price inversed a 1m with huge displacement, internal SMT, looking to fill below imbalances, seemed like CHoCH", "Targeted 5 min imbalance", "Loss", "No", "Already took three trades, never switched my bias to bullish, kept looking for sells, have to look at HTF", 9, -1.0),
    ("2/19", "Buy",  "1M, 3M, 5M, 15M, 1hr, 4hr", 2.75, "Session opened with manipulation into a 1hr, finally distributed, inversed a 3m", "Originally targeted the bottom of an unfilled 5 above, moved tp to top of the gap", "Breakeven", "Yes", "too big of a TP, it hit the target I logically selected, was being greedy and missed on a good win", 9, 0.0),
    ("2/19", "Buy",  "1M, 3M, 5M, 15M, 1hr, 4hr", 1.57, "price manipulated into a 5m, inversed a 1m, many imbalances above for DOLs", "targeted high of the 1 hr", "Win", "Yes", "set a smaller tp, enter earlier", 8, 1.57),
    ("2/19", "Sell", "1M, 3M, 5M, 15M, 1hr, 4hr", 1.53, "Candle was inversing a chop 1m, entered before candle closed", "looking for the low that the previous trade I took made before it played out", "Loss", "Yes", "should've waited for the 5 min to be inversed, we continued to respect that 5 min gap all throughout the session", 7, -1.0),
    ("2/19", "Buy",  "1M, 3M, 5M, 15M, 1hr, 4hr", 2.22, "Price swept lq, SMT at lows, pumped almost to session highs, was respecting a 1m and inversed a 1m up", "was looking for daily gap to get hit", "Loss", "No", "There was an SMT on the candle that inversed the 1m I entered at", 9, -1.0),
    ("2/20", "Sell", "1M, 5M, 15M, 1hr, 4hr", 1.09, "Inversed a 30s, had an internal and external SMT, price inversed the final 1m on the leg and I entered", "targeting IRL", "Breakeven", "Yes", "thankfully profited, entered way too late", 9, 0.0),
    ("2/20", "Buy",  "1M, 5M, 15M, 1hr, 4hr", 3.1,  "I was waiting for a 30s to be filled, we were ranging between two, opened above with internal SMT below", "targeted the 15m inside of the daily imbalance", "Win", "Yes", "tradovate wouldn't close position, took a 200 dollar loss for no reason", 9, 3.1),
    ("2/20", "Buy",  "1M, 5M, 15M, 1hr, 4hr", 1.05, "Price dumped to fair value range, didn't sweep lq or form SMT, but inversed a 1m with strong displacement", "looking for highs to be taken out, targeted 30s gap above", "Win", "Yes", "none", 9, 1.05),
    ("2/27", "Buy",  "1M, 2M, 5M, 15M, 1hr", 1.04, "price dumped couple hundred points pre-market, SMT at low, plenty of LQ above, inversed a 1m, then a 5m", "targeting trendline, low resistance lq", "Loss", "No", "didn't enter on anything but hopes and dreams", 6, -1.0),
    ("2/27", "Sell", "1M, 2M, 5M, 15M, 1hr", 1.76, "Price swept highs, rejected a 15m, inversed another 5 after the previous, and inversed a huge 1m", "target is NY low as most recent HTF draw", "Loss", "No", "entered way too late, didn't want to accept loss", 8, -1.0),
    ("2/27", "Buy",  "1M, 2M, 5M, 15M, 1hr", 1.12, "Price sweeps low, cancelling my previous order, inversed multiple 1m fvg, extreme displacement", "targeting trendline, low resistance lq", "Loss", "No", "entered at top of wick, it swept the high and immediately pulled back, still continued bullish after", 8, -1.0),
    # Mar 2026
    ("3/25", "Buy",  "1M, 3M, 5M, 15M, 1Hr", 1.41, "Premarket swept london high, price opened high, rejected a 1m fvg, inversed and closed a 5m fvg, entered to EQH, also rejecting out of a 3m and 15m fvg, internal SMT", "Targeted EQH as DOL", "Win", "Yes", "none", 9, 1.41),
    ("3/25", "Sell", "1M, 3M, 5M, 15M, 1Hr", 1.41, "Price rejected off EQH, inversed a 1m fvg, SMT at highs, 15m and 5m bearish gaps being respected", "Targeted 5m fvg which was before london lows", "Win", "Yes", "closed trade early, 600PnL, price ran to my original TP at the 5m fvg", 10, 1.41),
    ("3/27", "Buy",  None, 2.42, None, None, "Breakeven", None, None, None, 0.0),
    ("3/27", None,   None, 1.0,  None, None, "Breakeven", None, None, None, 0.0),
    ("3/27", None,   None, 1.76, None, None, "Loss",      None, None, None, -1.0),
    ("3/27", None,   None, 1.1,  None, None, "Win",       None, None, None, 1.1),
    ("3/27", None,   None, 1.09, None, None, "Loss",      None, None, None, -1.0),
    ("3/27", None,   None, 1.22, None, None, "Win",       None, None, None, 1.22),
    ("3/30", "Sell", "30s, 1m, 3m, 5m, 15m, 4hr", 0.88, "price in distribution leg, inversed a 3m, kept rejecting anything bullish, entered on a bullish engulfing candle, london draws were session target", "Liquidity swept at highs with SMT", "Win", "No", "closed way too early, should've caught at least a 50 point dump", None, 0.88),
    ("3/30", "Buy",  "30s, 1m, 3m, 5m, 15m, 4hr", 1.77, "good displacement bullish candle, approaching a 1m - 30s imbalance, was hoping with amount of volume we would inverse to IRL", "targeted IRL before the 3m that got inversed", "Loss", "No", "nothing closed, entered off hope that price would fill gap and distribute bullish", None, -1.0),
    ("3/30", "Buy",  "30s, 1m, 3m, 5m, 15m, 4hr", 0.87, "Price already swept london lows, inside of a 5m and a 15m imbalance, waiting for price to push higher, inversed a 30s with strong displacement and volume, SMT at lows", "targeted stacked, unprotected IRL", "Breakeven", "Yes", "none", None, 0.0),
    ("3/30", "Sell", "30s, 1m, 3m, 5m, 15m, 4hr", 0.95, "looking for continuation shorts since market didn't want to push up, huge 30s/1m candle, inversed a 1m and 30s imbalance", "targeted session lows, looking for another sweep to send us bullish", "Breakeven", "Yes", "none", None, 0.0),
    ("3/30", "Buy",  "30s, 1m, 3m, 5m, 15m, 4hr", 0.87, "SMT at low, huge displacement candle inversing a 30s and 1m imbalance — same reason as second trade above", "targeted stacked, unprotected IRL", "Win", "Yes", "was focused on profits more than draw on liquidity, trade played out and would've doubled profit for the day", None, 0.87),
    # Apr 2026
    ("4/1",  "Buy",  "30s, 1m, 2m, 3m, 5m, 15m, 4hr", 1.46, "AM opened bullish, disrespecting bearish imbalances, ERL and IRL SMTs, entered on continuation displacement candle", "Was targeting a 2m above, before Data highs", "Win", "Yes", "not a textbook model at all, just a small 18 point scalp", 7, 1.46),
    ("4/1",  "Buy",  "30s, 1m, 2m, 3m, 5m, 15m, 4hr", 9.0,  "Entered on a decent bullish engulfing candle, re-entry after last trade", "targeted small point win", "Loss", "No", "horrible setup, re-enter off last trade thinking price would continue higher", 2, -1.0),
    ("4/1",  "Sell", "30s, 1m, 2m, 3m, 5m, 15m, 4hr", 1.81, "Price just inversed bullish imbalances, HTF respected many bullish imbalances, SMT at lows, price attempted to reverse but respected bearish imbalances, dumped and inversed a 30s", "targeting AM lows, was protective over my positioning", "Win", "Yes", "Only about half TP, more than breakeven though", 8, 1.81),
    ("4/1",  "Buy",  "30s, 1m, 2m, 3m, 5m, 15m, 4hr", 2.17, "Huge bullish candle, SMT at lows, inversed two 30s imbalances", "Draw was previous high, targeting IRL at the huge bearish imbalance above, ES already swept lq at lows with many EQL", "Win", "Yes", "Could've held longer, beautiful scalp, only 5 seconds long", 9, 2.17),
    ("4/2",  "Sell", "30s, 1m, 2m, 3m, 5m, 15m, 4hr", 1.24, "Price rejecting out a 15m and 5m imbalance, opened bullish, kept displacing through imbalances, internal SMT at high, rejecting out of a 30s", "targeting lowest wick with stop above 30s gap", "Breakeven", "No", "FOMO trade, entered too late, no inverse and missed the entire manipulation leg down", 4, 0.0),
    ("4/2",  "Buy",  "30s, 1m, 2m, 3m, 5m, 15m, 4hr", 0.93, "huge external SMT, somewhat of an internal SMT, price rejecting out of a 3m, overall rejecting out of huge 4hr, rejecting out of a 15m, inversed a 30s", "targeting next imbalance above, liquidity already swept", "Loss", "Yes", "Stop too low, if I had put my stop at protected lows, trade would've hit", 10, -1.0),
    ("4/2",  "Sell", "30s, 1m, 2m, 3m, 5m, 15m, 4hr", 3.05, "right after previous trade, entered on a 30s inverse, displacement candle down, internal SMT, external SMT, pattern and continuation trade", "targeting lowest wick below", "Loss", "Yes", "Needed more displacement, anything above 30s timeframe would disprove this trade, have to be more patient", 6, -1.0),
    ("4/2",  "Buy",  "30s, 1m, 2m, 3m, 5m, 15m, 4hr", 0.74, "price had strong delivery, retraced through previous 30s, no inverse but entered on belief that 1-2m imbalance will be filled, external SMT below, this was the distribution leg of AMD", "no lq swept below, targeted no true lq", "Win", "No", "should've held longer, good scalp", 8, 0.74),
    ("4/2",  "Buy",  "30s, 1m, 2m, 3m, 5m, 15m, 4hr", 2.53, "price inversed 1m imbalance, 2-5m bullish gaps were being respected, entered off discretion not inversion, got stopped out at internal SMT creation, fully respecting 1hr bullish imbalance", "targeted session highs", "Loss", "No", "stop was way too high, trade played out 100 points more at least, risked too much to allow myself to place stop lower", 8, -1.0),
    ("4/2",  "Buy",  "30s, 1m, 2m, 3m, 5m, 15m, 4hr", 1.91, "price kept pushing higher, entered off strong displacement, finally inversed session high 1m bearish imbalance", "targeted london highs but exited too early, ES already took london highs so we had a huge SMT forming", "Win", "Yes", "should've held longer, waited for draw on liquidity to get hit", 10, 1.91),
    ("4/2",  "Buy",  "30s, 1m, 2m, 3m, 5m, 15m, 4hr", 1.33, "continuation of previous, price kept displacing higher, took a small scalp to london highs", "aiming for original target of london highs", "Win", "Yes", "none, good scalp, just took london highs", 8, 1.33),
    ("4/2",  "Buy",  "30s, 1m, 2m, 3m, 5m, 15m, 4hr", 0.95, "Price rejecting out of a 30s-5m imbalance, internal SMT, still external SMT at low, continuation trade, entered at 30s inverse, tiny AMD model", "targeted previous wick above from taking london highs", "Win", "Yes", "price continued pushing after exit", 10, 0.95),
    ("4/9",  "Buy",  "15s, 30s, 1m, 2m, 3m, 5m, 15m, 4hr", 2.89, "Price had recently short squeezed, had an external SMT, session SMT, internal SMT, price opened up high taking out my target, came down sweeping some LRLR, tapped into a 15m, inversed a 15s, added more sizing because of confidence", "targeted unprotected highs inside a 15", "Win", "Yes", "added sizing a little too early, experienced no drawdown though", 10, 2.89),
    ("4/15", "Buy",  "15s, 30s, 1m, 2m, 3m, 5m, 15m, 1hr, 4hr", 1.54, "pre-market rejecting out of a 1-3m fvg, internal SMT, external SMT, clear draws above, very tiny 30s inverse", "targeted 20 point take profit, market always opens bullish", "Win", "Yes", "none", 9, 1.54),
    ("4/15", "Buy",  "15s, 30s, 1m, 2m, 3m, 5m, 15m, 1hr, 4hr", 1.56, "price was rejecting out of fresh 1m, huge wicks on both ends of the candle so impulsively entered, internal SMT", "targeted previously created wick", "Breakeven", "No", "no valid entry points, impulsive entry", 6, 0.0),
    ("4/15", "Buy",  "15s, 30s, 1m, 2m, 3m, 5m, 15m, 1hr, 4hr", 1.13, "price finally dumped, External SMT, Internal SMT, rejecting out of a 3-5m fvg, manipulation of AMD, entered before 15s fully inversed the gap", "targeted unmitigated 2m above", "Win", "Yes", "entered off conviction instead of waiting for the inverse but that would've given me a bad fill", 10, 1.13),
]

# ── Actual Confluences (from Google Sheet Checklist) ──────────────────────────
CONFLUENCES = [
    ("Trade matches HTF bias",            "Price must align with the higher timeframe directional bias before any entry is considered", "Mandatory", "HTF"),
    ("AMD model",                         "Accumulation / Manipulation / Distribution model must be identifiable on the chart", "Optional",  "HTF / LTF"),
    ("Liquidity target identified (IRL or ERL)", "A clear draw on liquidity (Internal Range Liquidity or External Range Liquidity) must be identified as the trade target before entry", "Mandatory", "HTF"),
    ("Liquidity swept",                   "Price must have swept a liquidity level (stop hunt / engineered liquidity grab) before entry", "Mandatory", "LTF"),
    ("Manipulation into 5m-4hr FVG",      "Price must manipulate into a Fair Value Gap on the 5m through 4hr timeframe — this is the POI for the entry", "Mandatory", "5m-4hr"),
    ("External SMT",                      "A Smart Money Trap divergence between correlated instruments (e.g., ES vs NQ) at an external range level", "Mandatory", "Any"),
    ("Internal SMT",                      "A Smart Money Trap divergence between correlated instruments at an internal range level", "Mandatory", "Any"),
    ("Valid FVG",                         "A Fair Value Gap must be present, unfilled, and not yet mitigated at the point of entry", "Mandatory", "LTF"),
    ("1-15m FVGs respected for bias",     "Short-term Fair Value Gaps on the 1m through 15m timeframes must be respecting and confirming the directional bias", "Mandatory", "1m-15m"),
    ("Entry at iFVG (1-5m)",              "Entry is taken at an Inverse Fair Value Gap (a previously-filled FVG that now acts as support/resistance) on the 1m through 5m timeframe", "Mandatory", "1m-5m"),
]

# ── Helper functions ───────────────────────────────────────────────────────────
def parse_date(date_str):
    """Parse 'M/D' strings, assigning year based on month (Oct-Dec=2025, Jan+=2026)."""
    if not date_str:
        return None
    parts = date_str.strip().split('/')
    if len(parts) < 2:
        return None
    month, day = int(parts[0]), int(parts[1])
    year = 2025 if month >= 10 else 2026
    return datetime(year, month, day)

def grade_convert(g):
    """Convert numeric grade (1-10) to letter grade (A+/A/B/C)."""
    if g is None:
        return ""
    g = int(g)
    if g >= 9: return "A+"
    if g >= 7: return "A"
    if g >= 5: return "B"
    return "C"

def infer_emotion(mistakes_text):
    """Infer emotional state from mistakes text."""
    if not mistakes_text:
        return ""
    t = mistakes_text.lower()
    if "revenge" in t:
        return "Revenge"
    if "fomo" in t:
        return "FOMO"
    if "frustrated" in t or "horrible" in t:
        return "Frustrated"
    if "overconfident" in t:
        return "Overconfident"
    return ""

def thin_border():
    s = Side(style='thin', color='D5D8DC')
    return Border(left=s, right=s, top=s, bottom=s)

def cs(cell, bg=C_WHITE, bold=False, color=C_TEXT, size=10, h_align='center', wrap=False):
    cell.font = Font(name='Arial', bold=bold, color=color, size=size)
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal=h_align, vertical='center', wrap_text=wrap)
    cell.border = thin_border()

def add_dv(ws, sqref, formula1):
    dv = DataValidation(type="list", formula1=formula1, allow_blank=True)
    ws.add_data_validation(dv)
    dv.sqref = sqref

wb = Workbook()

ws   = wb.active;  ws.title   = "Trade Log"
ws_p = wb.create_sheet("Performance")
ws_d = wb.create_sheet("Daily Tracker")
ws_r = wb.create_sheet("My Rules")
ws_ref = wb.create_sheet("REF")

for sheet in [ws, ws_p, ws_d, ws_r]:
    sheet.sheet_view.showGridLines = False

# ── REF SHEET ────────────────────────────────────────────────────────────────
instruments = [
    ("Instrument", "$ Per Point"),
    ("ES", 50), ("MES", 5), ("NQ", 20), ("MNQ", 2),
    ("YM", 5), ("MYM", 0.5), ("RTY", 50), ("M2K", 5),
    ("CL", 1000), ("GC", 100), ("SI", 5000), ("Other", 1),
]
for i, row_data in enumerate(instruments, start=1):
    ws_ref[f'A{i}'] = row_data[0]
    ws_ref[f'B{i}'] = row_data[1]
ws_ref.sheet_state = 'hidden'

# ── TRADE LOG ─────────────────────────────────────────────────────────────────
ws.merge_cells('A1:U1')
c = ws['A1']
c.value = "FUTURES TRADING JOURNAL  |  Trade Log"
cs(c, bg=C_HDR, bold=True, color=C_WTEXT, size=14)
ws.row_dimensions[1].height = 36

sections = [
    ('A2', 'E2', 'TRADE DETAILS'),
    ('F2', 'H2', 'PRICE LEVELS'),
    ('I2', 'K2', 'PLANNED RISK / REWARD'),
    ('L2', 'N2', 'DISCIPLINE'),
    ('O2', 'T2', 'RESULTS'),
]
for start, end, label in sections:
    ws.merge_cells(f'{start}:{end}')
    c = ws[start]
    c.value = label
    cs(c, bg=C_SUBHDR, bold=True, color=C_WTEXT, size=9)
ws['U2'].value = "NOTES"
cs(ws['U2'], bg=C_SUBHDR, bold=True, color=C_WTEXT, size=9)
ws.row_dimensions[2].height = 18

COL_DEFS = [
    ('A', 'Date',           11, True),
    ('B', 'Session',        13, True),
    ('C', 'Instrument',     12, True),
    ('D', '# Contracts',    11, True),
    ('E', 'Direction',      10, True),
    ('F', 'Entry\nPrice',   11, True),
    ('G', 'Stop\nPrice',    10, True),
    ('H', 'Target\nPrice',  11, True),
    ('I', 'Risk\n(pts)',     9, False),
    ('J', 'Reward\n(pts)',  10, False),
    ('K', 'Planned\nR:R',   10, False),
    ('L', 'Rules\nFollowed?',12, True),
    ('M', 'Emotional\nState',14, True),
    ('N', 'Grade',           9, True),
    ('O', 'Exit\nPrice',    10, True),
    ('P', 'Result\n(pts)',  10, False),
    ('Q', '$/Point',         9, False),
    ('R', 'Result ($)',     12, False),
    ('S', 'R Multiple',     11, False),
    ('T', 'Outcome',        10, False),
    ('U', 'Notes',          32, True),
]

ws.row_dimensions[3].height = 38
for col_l, hdr_text, width, _ in COL_DEFS:
    c = ws[f'{col_l}3']
    c.value = hdr_text
    cs(c, bg=C_ACCENT, bold=True, color=C_WTEXT, size=10, wrap=True)
    ws.column_dimensions[col_l].width = width

D_START, D_END = 4, 203
for row in range(D_START, D_END + 1):
    r = str(row)
    ws[f'I{r}'] = f'=IFERROR(IF(AND(F{r}<>"",G{r}<>""),ABS(F{r}-G{r}),""),"")'
    ws[f'J{r}'] = f'=IFERROR(IF(AND(F{r}<>"",H{r}<>""),ABS(H{r}-F{r}),""),"")'
    ws[f'K{r}'] = f'=IFERROR(IF(AND(I{r}<>"",I{r}<>0),J{r}/I{r},""),"")'
    ws[f'P{r}'] = f'=IFERROR(IF(AND(E{r}<>"",O{r}<>""),IF(E{r}="Long",O{r}-F{r},F{r}-O{r}),""),"")'
    ws[f'Q{r}'] = f'=IFERROR(VLOOKUP(C{r},REF!$A$2:$B$13,2,FALSE),"")'
    ws[f'R{r}'] = f'=IFERROR(IF(AND(P{r}<>"",Q{r}<>"",D{r}<>""),P{r}*Q{r}*D{r},""),"")'
    ws[f'S{r}'] = f'=IFERROR(IF(AND(P{r}<>"",I{r}<>"",I{r}<>0),P{r}/I{r},""),"")'
    ws[f'T{r}'] = f'=IFERROR(IF(P{r}<>"",IF(P{r}>0,"WIN",IF(P{r}<0,"LOSS","BE")),""),"")'
    for col_l, _, _, is_input in COL_DEFS:
        cs(ws[f'{col_l}{r}'], bg=C_INPUT if is_input else C_CALC)
    ws[f'A{r}'].number_format = 'M/D/YYYY'
    ws[f'I{r}'].number_format = '0.00'
    ws[f'J{r}'].number_format = '0.00'
    ws[f'K{r}'].number_format = '0.00"x"'
    ws[f'P{r}'].number_format = '+0.00;-0.00;"-"'
    ws[f'R{r}'].number_format = '$#,##0.00;($#,##0.00);"-"'
    ws[f'S{r}'].number_format = '+0.00"R";-0.00"R";"0R"'
    ws.row_dimensions[row].height = 20

add_dv(ws, f'B{D_START}:B{D_END}', '"London Pre,London,NY Pre,NY Open,NY Mid,NY Close,Asia"')
add_dv(ws, f'C{D_START}:C{D_END}', '"ES,MES,NQ,MNQ,YM,MYM,RTY,M2K,CL,GC,SI,Other"')
add_dv(ws, f'E{D_START}:E{D_END}', '"Long,Short"')
add_dv(ws, f'L{D_START}:L{D_END}', '"Yes,No,Partial"')
add_dv(ws, f'M{D_START}:M{D_END}', '"Calm,Neutral,Anxious,FOMO,Revenge,Frustrated,Overconfident"')
add_dv(ws, f'N{D_START}:N{D_END}', '"A+,A,B,C"')

data_range = f'A{D_START}:U{D_END}'
ws.conditional_formatting.add(data_range, FormulaRule(formula=[f'$T{D_START}="WIN"'],  fill=PatternFill("solid", fgColor=C_WIN)))
ws.conditional_formatting.add(data_range, FormulaRule(formula=[f'$T{D_START}="LOSS"'], fill=PatternFill("solid", fgColor=C_LOSS)))
ws.conditional_formatting.add(data_range, FormulaRule(formula=[f'$T{D_START}="BE"'],   fill=PatternFill("solid", fgColor=C_BE)))

ws.freeze_panes = 'A4'
ws.sheet_properties.tabColor = "048A81"

# ── POPULATE TRADE LOG WITH GOOGLE SHEET DATA ─────────────────────────────────
for i, trade in enumerate(TRADES):
    row = D_START + i
    if row > D_END:
        break
    r = str(row)
    date_str, direction, timeframes, planned_rr, reason, lq_notes, result, followed, mistakes, grade, expectancy = trade

    # Date
    dt = parse_date(date_str)
    if dt:
        ws[f'A{r}'] = dt
        ws[f'A{r}'].number_format = 'M/D/YYYY'

    # Direction (Buy→Long, Sell→Short)
    if direction == "Buy":
        ws[f'E{r}'] = "Long"
    elif direction == "Sell":
        ws[f'E{r}'] = "Short"

    # Normalized prices so formulas calculate correct R Multiple and Outcome
    # Entry = 100, Risk = 1 pt, Target = Entry ± planned_rr, Exit = Entry ± expectancy
    if direction and expectancy is not None:
        entry = 100.0
        ws[f'F{r}'] = entry
        if direction == "Buy":
            ws[f'G{r}'] = entry - 1.0          # stop
            ws[f'H{r}'] = entry + planned_rr    # target
            ws[f'O{r}'] = entry + expectancy    # exit
        else:  # Sell / Short
            ws[f'G{r}'] = entry + 1.0
            ws[f'H{r}'] = entry - planned_rr
            ws[f'O{r}'] = entry - expectancy

    # Rules Followed
    if followed in ("Yes", "No"):
        ws[f'L{r}'] = followed

    # Emotional State (inferred)
    emo = infer_emotion(mistakes)
    if emo:
        ws[f'M{r}'] = emo

    # Grade
    ws[f'N{r}'] = grade_convert(grade)

    # Notes — combine all narrative fields
    notes_parts = []
    if timeframes:
        notes_parts.append(f"TFs: {timeframes}")
    if reason:
        notes_parts.append(f"Entry: {reason}")
    if lq_notes:
        notes_parts.append(f"LQ: {lq_notes}")
    if mistakes:
        notes_parts.append(f"Mistakes: {mistakes}")
    ws[f'U{r}'] = " | ".join(notes_parts)
    ws[f'U{r}'].alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

print(f"  → Populated {len(TRADES)} trades into Trade Log")

# ── PERFORMANCE SHEET ─────────────────────────────────────────────────────────
ws_p.merge_cells('A1:F1')
c = ws_p['A1']
c.value = "PERFORMANCE DASHBOARD"
cs(c, bg=C_HDR, bold=True, color=C_WTEXT, size=14)
ws_p.row_dimensions[1].height = 36

TL   = "'Trade Log'"
TL_T = f"{TL}!T4:T203"
TL_R = f"{TL}!R4:R203"
TL_S = f"{TL}!S4:S203"
TL_K = f"{TL}!K4:K203"
TL_L = f"{TL}!L4:L203"
TL_B = f"{TL}!B4:B203"
TL_M = f"{TL}!M4:M203"
TL_A = f"{TL}!A4:A203"

def section_hdr(ws, row, text, bg=C_SUBHDR, end_col='F'):
    ws.merge_cells(f'A{row}:{end_col}{row}')
    c = ws[f'A{row}']
    c.value = text
    cs(c, bg=bg, bold=True, color=C_WTEXT, size=11)
    ws.row_dimensions[row].height = 26

def stat_row(ws, row, label, formula, fmt=None):
    lc = ws[f'A{row}']
    lc.value = label
    cs(lc, bg=C_LGRAY, bold=True, h_align='left')
    vc = ws[f'B{row}']
    vc.value = formula
    cs(vc, bg=C_WHITE)
    if fmt:
        vc.number_format = fmt
    ws.row_dimensions[row].height = 21

p_row = 3
section_hdr(ws_p, p_row, "OVERALL PERFORMANCE")
p_row += 1

overall = [
    ("Total Trades Taken",   f'=COUNTA({TL_A})',                                                             None),
    ("Winning Trades",       f'=COUNTIF({TL_T},"WIN")',                                                      None),
    ("Losing Trades",        f'=COUNTIF({TL_T},"LOSS")',                                                     None),
    ("Breakeven Trades",     f'=COUNTIF({TL_T},"BE")',                                                       None),
    ("Win Rate",             f'=IFERROR(COUNTIF({TL_T},"WIN")/COUNTA({TL_T}),"-")',                          '0.0%'),
    ("Total Net P&L",        f'=IFERROR(SUM({TL_R}),0)',                                                     '$#,##0.00;($#,##0.00)'),
    ("Gross Profit",         f'=IFERROR(SUMIF({TL_T},"WIN",{TL_R}),0)',                                      '$#,##0.00'),
    ("Gross Loss",           f'=IFERROR(SUMIF({TL_T},"LOSS",{TL_R}),0)',                                     '$#,##0.00;($#,##0.00)'),
    ("Profit Factor",        f'=IFERROR(SUMIF({TL_T},"WIN",{TL_R})/ABS(SUMIF({TL_T},"LOSS",{TL_R})),"-")',  '0.00"x"'),
    ("Average Win ($)",      f'=IFERROR(AVERAGEIF({TL_T},"WIN",{TL_R}),"-")',                                '$#,##0.00'),
    ("Average Loss ($)",     f'=IFERROR(AVERAGEIF({TL_T},"LOSS",{TL_R}),"-")',                               '$#,##0.00;($#,##0.00)'),
    ("Average R Multiple",   f'=IFERROR(AVERAGEIF({TL_S},"<>"&"",{TL_S}),"-")',                              '+0.00"R";-0.00"R"'),
    ("Avg Planned R:R",      f'=IFERROR(AVERAGEIF({TL_K},"<>"&"",{TL_K}),"-")',                              '0.00"x"'),
    ("Best Trade ($)",       f'=IFERROR(MAX({TL_R}),"-")',                                                   '$#,##0.00'),
    ("Worst Trade ($)",      f'=IFERROR(MIN({TL_R}),"-")',                                                   '$#,##0.00;($#,##0.00)'),
]
for label, formula, fmt in overall:
    stat_row(ws_p, p_row, label, formula, fmt)
    p_row += 1

p_row += 1
section_hdr(ws_p, p_row, "RULES ADHERENCE — DID FOLLOWING YOUR RULES MATTER?", bg=C_RED_HDR)
p_row += 1

for col, text, bg in [('A','Metric',C_SUBHDR),('B','Rules: YES',C_SUBHDR),('C','Rules: NO',C_SUBHDR),('D','Rules: PARTIAL',C_SUBHDR)]:
    c = ws_p[f'{col}{p_row}']
    c.value = text
    cs(c, bg=bg, bold=True, color=C_WTEXT, size=10)
ws_p.row_dimensions[p_row].height = 22
p_row += 1

def rules_row(ws, row, label, yes_f, no_f, part_f, fmt=None):
    lc = ws[f'A{row}']
    lc.value = label
    cs(lc, bg=C_LGRAY, bold=True, h_align='left')
    for col, formula in [('B', yes_f), ('C', no_f), ('D', part_f)]:
        c = ws[f'{col}{row}']
        c.value = formula
        cs(c, bg=C_WHITE)
        if fmt:
            c.number_format = fmt
    ws.row_dimensions[row].height = 21

rules_data = [
    ("# of Trades",
     f'=COUNTIF({TL_L},"Yes")',
     f'=COUNTIF({TL_L},"No")',
     f'=COUNTIF({TL_L},"Partial")',
     None),
    ("Win Rate",
     f'=IFERROR(COUNTIFS({TL_L},"Yes",{TL_T},"WIN")/COUNTIF({TL_L},"Yes"),"-")',
     f'=IFERROR(COUNTIFS({TL_L},"No",{TL_T},"WIN")/COUNTIF({TL_L},"No"),"-")',
     f'=IFERROR(COUNTIFS({TL_L},"Partial",{TL_T},"WIN")/COUNTIF({TL_L},"Partial"),"-")',
     '0.0%'),
    ("Avg R Multiple",
     f'=IFERROR(AVERAGEIFS({TL_S},{TL_L},"Yes"),"-")',
     f'=IFERROR(AVERAGEIFS({TL_S},{TL_L},"No"),"-")',
     f'=IFERROR(AVERAGEIFS({TL_S},{TL_L},"Partial"),"-")',
     '+0.00"R";-0.00"R"'),
    ("Total P&L ($)",
     f'=IFERROR(SUMIF({TL_L},"Yes",{TL_R}),0)',
     f'=IFERROR(SUMIF({TL_L},"No",{TL_R}),0)',
     f'=IFERROR(SUMIF({TL_L},"Partial",{TL_R}),0)',
     '$#,##0.00;($#,##0.00)'),
    ("Avg Win ($)",
     f'=IFERROR(AVERAGEIFS({TL_R},{TL_L},"Yes",{TL_T},"WIN"),"-")',
     f'=IFERROR(AVERAGEIFS({TL_R},{TL_L},"No",{TL_T},"WIN"),"-")',
     f'=IFERROR(AVERAGEIFS({TL_R},{TL_L},"Partial",{TL_T},"WIN"),"-")',
     '$#,##0.00'),
    ("Avg Loss ($)",
     f'=IFERROR(AVERAGEIFS({TL_R},{TL_L},"Yes",{TL_T},"LOSS"),"-")',
     f'=IFERROR(AVERAGEIFS({TL_R},{TL_L},"No",{TL_T},"LOSS"),"-")',
     f'=IFERROR(AVERAGEIFS({TL_R},{TL_L},"Partial",{TL_T},"LOSS"),"-")',
     '$#,##0.00;($#,##0.00)'),
]
for args in rules_data:
    rules_row(ws_p, p_row, *args)
    p_row += 1

p_row += 1
section_hdr(ws_p, p_row, "PERFORMANCE BY SESSION", end_col='E')
p_row += 1
for col, text in [('A','Session'),('B','Trades'),('C','Win Rate'),('D','Net P&L ($)'),('E','Avg R')]:
    c = ws_p[f'{col}{p_row}']
    c.value = text
    cs(c, bg=C_ACCENT, bold=True, color=C_WTEXT, size=10)
ws_p.row_dimensions[p_row].height = 21
p_row += 1

for sess in ["London Pre","London","NY Pre","NY Open","NY Mid","NY Close","Asia"]:
    ws_p[f'A{p_row}'].value = sess
    cs(ws_p[f'A{p_row}'], bg=C_LGRAY, bold=True, h_align='left')
    ws_p[f'B{p_row}'].value = f'=COUNTIF({TL_B},"{sess}")'
    cs(ws_p[f'B{p_row}'], bg=C_WHITE)
    ws_p[f'C{p_row}'].value = f'=IFERROR(COUNTIFS({TL_B},"{sess}",{TL_T},"WIN")/COUNTIF({TL_B},"{sess}"),"-")'
    cs(ws_p[f'C{p_row}'], bg=C_WHITE); ws_p[f'C{p_row}'].number_format = '0.0%'
    ws_p[f'D{p_row}'].value = f'=IFERROR(SUMIF({TL_B},"{sess}",{TL_R}),0)'
    cs(ws_p[f'D{p_row}'], bg=C_WHITE); ws_p[f'D{p_row}'].number_format = '$#,##0.00;($#,##0.00)'
    ws_p[f'E{p_row}'].value = f'=IFERROR(AVERAGEIFS({TL_S},{TL_B},"{sess}"),"-")'
    cs(ws_p[f'E{p_row}'], bg=C_WHITE); ws_p[f'E{p_row}'].number_format = '+0.00"R";-0.00"R"'
    ws_p.row_dimensions[p_row].height = 21
    p_row += 1

p_row += 1
section_hdr(ws_p, p_row, "PERFORMANCE BY EMOTIONAL STATE", end_col='E')
p_row += 1
for col, text in [('A','State'),('B','Trades'),('C','Win Rate'),('D','Net P&L ($)'),('E','Avg R')]:
    c = ws_p[f'{col}{p_row}']
    c.value = text
    cs(c, bg=C_ACCENT, bold=True, color=C_WTEXT, size=10)
ws_p.row_dimensions[p_row].height = 21
p_row += 1

for emo in ["Calm","Neutral","Anxious","FOMO","Revenge","Frustrated","Overconfident"]:
    ws_p[f'A{p_row}'].value = emo
    cs(ws_p[f'A{p_row}'], bg=C_LGRAY, bold=True, h_align='left')
    ws_p[f'B{p_row}'].value = f'=COUNTIF({TL_M},"{emo}")'
    cs(ws_p[f'B{p_row}'], bg=C_WHITE)
    ws_p[f'C{p_row}'].value = f'=IFERROR(COUNTIFS({TL_M},"{emo}",{TL_T},"WIN")/COUNTIF({TL_M},"{emo}"),"-")'
    cs(ws_p[f'C{p_row}'], bg=C_WHITE); ws_p[f'C{p_row}'].number_format = '0.0%'
    ws_p[f'D{p_row}'].value = f'=IFERROR(SUMIF({TL_M},"{emo}",{TL_R}),0)'
    cs(ws_p[f'D{p_row}'], bg=C_WHITE); ws_p[f'D{p_row}'].number_format = '$#,##0.00;($#,##0.00)'
    ws_p[f'E{p_row}'].value = f'=IFERROR(AVERAGEIFS({TL_S},{TL_M},"{emo}"),"-")'
    cs(ws_p[f'E{p_row}'], bg=C_WHITE); ws_p[f'E{p_row}'].number_format = '+0.00"R";-0.00"R"'
    ws_p.row_dimensions[p_row].height = 21
    p_row += 1

for col, w in [('A',30),('B',13),('C',13),('D',15),('E',13),('F',12)]:
    ws_p.column_dimensions[col].width = w
ws_p.freeze_panes = 'A3'
ws_p.sheet_properties.tabColor = "1B4F72"

# ── DAILY TRACKER ─────────────────────────────────────────────────────────────
ws_d.merge_cells('A1:J1')
c = ws_d['A1']
c.value = "DAILY TRADING TRACKER"
cs(c, bg=C_HDR, bold=True, color=C_WTEXT, size=14)
ws_d.row_dimensions[1].height = 36

daily_cols = [
    ('A','Date',11),('B','# Trades',10),('C','Wins',8),('D','Losses',8),
    ('E','Win Rate',10),('F','Net P&L ($)',14),('G','Rules\nAdherence %',13),
    ('H','Mood',10),('I','Key Moment / Best Trade',26),('J','Lesson Learned',28),
]
ws_d.row_dimensions[2].height = 38
for col_l, text, width in daily_cols:
    c = ws_d[f'{col_l}2']
    c.value = text
    cs(c, bg=C_ACCENT, bold=True, color=C_WTEXT, size=10, wrap=True)
    ws_d.column_dimensions[col_l].width = width

for row in range(3, 103):
    r = str(row)
    ws_d[f'B{r}'] = f"=IFERROR(IF(A{r}<>\"\",COUNTIF('Trade Log'!A4:A203,A{r}),\"\"),\"\")"
    ws_d[f'C{r}'] = f"=IFERROR(IF(A{r}<>\"\",COUNTIFS('Trade Log'!A4:A203,A{r},'Trade Log'!T4:T203,\"WIN\"),\"\"),\"\")"
    ws_d[f'D{r}'] = f"=IFERROR(IF(A{r}<>\"\",COUNTIFS('Trade Log'!A4:A203,A{r},'Trade Log'!T4:T203,\"LOSS\"),\"\"),\"\")"
    ws_d[f'E{r}'] = f"=IFERROR(IF(AND(A{r}<>\"\",B{r}>0),C{r}/B{r},\"\"),\"\")"
    ws_d[f'F{r}'] = f"=IFERROR(IF(A{r}<>\"\",SUMIF('Trade Log'!A4:A203,A{r},'Trade Log'!R4:R203),\"\"),\"\")"
    ws_d[f'G{r}'] = f"=IFERROR(IF(AND(A{r}<>\"\",B{r}>0),COUNTIFS('Trade Log'!A4:A203,A{r},'Trade Log'!L4:L203,\"Yes\")/B{r},\"\"),\"\")"
    cs(ws_d[f'A{r}'], bg=C_INPUT); ws_d[f'A{r}'].number_format = 'M/D/YYYY'
    for col in ['B','C','D','E','F','G']:
        cs(ws_d[f'{col}{r}'], bg=C_CALC)
    for col in ['H','I','J']:
        cs(ws_d[f'{col}{r}'], bg=C_INPUT)
    ws_d[f'E{r}'].number_format = '0.0%'
    ws_d[f'F{r}'].number_format = '$#,##0.00;($#,##0.00)'
    ws_d[f'G{r}'].number_format = '0.0%'
    ws_d.row_dimensions[row].height = 20

ws_d.conditional_formatting.add('F3:F102', CellIsRule('greaterThan', ['0'], fill=PatternFill("solid", fgColor=C_WIN)))
ws_d.conditional_formatting.add('F3:F102', CellIsRule('lessThan',    ['0'], fill=PatternFill("solid", fgColor=C_LOSS)))
ws_d.freeze_panes = 'A3'
ws_d.sheet_properties.tabColor = "1E8449"

# Populate Daily Tracker with unique trade dates
seen_dates = set()
unique_dates = []
for trade in TRADES:
    dt = parse_date(trade[0])
    if dt and dt not in seen_dates:
        seen_dates.add(dt)
        unique_dates.append(dt)
unique_dates.sort()

for i, dt in enumerate(unique_dates):
    row = 3 + i
    if row > 102:
        break
    ws_d[f'A{row}'] = dt
    ws_d[f'A{row}'].number_format = 'M/D/YYYY'

print(f"  → Populated {len(unique_dates)} trading days into Daily Tracker")

# ── MY RULES SHEET ────────────────────────────────────────────────────────────
ws_r.merge_cells('A1:E1')
c = ws_r['A1']
c.value = "MY TRADING STRATEGY & RULES"
cs(c, bg=C_HDR, bold=True, color=C_WTEXT, size=14)
ws_r.row_dimensions[1].height = 36
for col, w in [('A',6),('B',32),('C',44),('D',14),('E',14)]:
    ws_r.column_dimensions[col].width = w

rr = 3
ws_r.merge_cells(f'A{rr}:E{rr}')
c = ws_r[f'A{rr}']
c.value = "REQUIRED CONFLUENCES  (ALL MANDATORY MUST BE PRESENT BEFORE ENTERING)"
cs(c, bg=C_ACCENT, bold=True, color=C_WTEXT, size=11)
ws_r.row_dimensions[rr].height = 26
rr += 1

for col, text in [('B','Confluence Name'),('C','Description & Notes'),('D','Mandatory?'),('E','Timeframe')]:
    c = ws_r[f'{col}{rr}']
    c.value = text
    cs(c, bg=C_SUBHDR, bold=True, color=C_WTEXT, size=10)
ws_r.row_dimensions[rr].height = 21
rr += 1

for idx, (name, desc, mand, tf) in enumerate(CONFLUENCES, start=1):
    ws_r[f'A{rr}'].value = idx
    cs(ws_r[f'A{rr}'], bg=C_LGRAY, bold=True)
    ws_r[f'B{rr}'].value = name
    cs(ws_r[f'B{rr}'], bg=C_INPUT, bold=True, h_align='left')
    ws_r[f'C{rr}'].value = desc
    cs(ws_r[f'C{rr}'], bg=C_INPUT, h_align='left', wrap=True)
    ws_r[f'D{rr}'].value = mand
    cs(ws_r[f'D{rr}'], bg=C_INPUT)
    ws_r[f'E{rr}'].value = tf
    cs(ws_r[f'E{rr}'], bg=C_INPUT)
    ws_r.row_dimensions[rr].height = 30
    rr += 1

rr += 1
ws_r.merge_cells(f'A{rr}:E{rr}')
c = ws_r[f'A{rr}']
c.value = "RISK MANAGEMENT RULES"
cs(c, bg=C_ACCENT, bold=True, color=C_WTEXT, size=11)
ws_r.row_dimensions[rr].height = 26
rr += 1

risk_rules = [
    ("Max risk per trade (%)", "[e.g., 1% of account balance]"),
    ("Daily loss limit — walk away", "[e.g., -3R or -$300 — platform closed, done for the day]"),
    ("Max trades per day", "[e.g., 3 trades maximum]"),
    ("Max trades per session", "[e.g., 2 per session (London / NY)]"),
    ("After 2 consecutive losses", "[e.g., Stop. Close platform. Walk away for rest of session]"),
    ("Stop loss movement rule", "[e.g., NEVER move stop against the trade]"),
    ("Minimum R:R to enter", "[e.g., 2:1 minimum — no setup below this]"),
    ("Max contracts per trade", "[e.g., 2 MNQ until 3 profitable months in a row]"),
    ("Daily profit target (bank it)", "[e.g., Stop trading at +5R or +$500 for the day]"),
]
for label, placeholder in risk_rules:
    ws_r.merge_cells(f'A{rr}:B{rr}')
    ws_r[f'A{rr}'].value = label
    cs(ws_r[f'A{rr}'], bg=C_LGRAY, bold=True, h_align='left')
    ws_r.merge_cells(f'C{rr}:E{rr}')
    ws_r[f'C{rr}'].value = placeholder
    cs(ws_r[f'C{rr}'], bg=C_INPUT, h_align='left')
    ws_r.row_dimensions[rr].height = 23
    rr += 1

rr += 1
ws_r.merge_cells(f'A{rr}:E{rr}')
c = ws_r[f'A{rr}']
c.value = "EMOTIONAL & MENTAL RULES  (The ones that will save your account)"
cs(c, bg=C_RED_HDR, bold=True, color=C_WTEXT, size=11)
ws_r.row_dimensions[rr].height = 26
rr += 1

mental_rules = [
    ("If I feel revenge after a loss, I will:", "[e.g., Close the platform immediately. 30-min walk. No exceptions]"),
    ("If I feel FOMO on a missed move, I will:", "[e.g., Write: 'There will always be another setup. I am patient']"),
    ("If I'm on a losing streak (3+ losses in a row):", "[e.g., Stop trading for 48 hours. Review every loss in journal]"),
    ("Pre-market morning routine (REQUIRED):", "[e.g., Mark levels, check news, write game plan, set daily risk limit]"),
    ("I will NOT trade if I feel:", "[e.g., Angry, tired, rushed, or desperate for money]"),
    ("End-of-day review (REQUIRED before shutting down):", "[e.g., Log every trade, score rule adherence, write 1 lesson learned]"),
]
for label, placeholder in mental_rules:
    ws_r.merge_cells(f'A{rr}:B{rr}')
    ws_r[f'A{rr}'].value = label
    cs(ws_r[f'A{rr}'], bg=C_LGRAY, bold=True, h_align='left')
    ws_r.merge_cells(f'C{rr}:E{rr}')
    ws_r[f'C{rr}'].value = placeholder
    cs(ws_r[f'C{rr}'], bg=C_INPUT, h_align='left')
    ws_r.row_dimensions[rr].height = 23
    rr += 1

ws_r.freeze_panes = 'B3'
ws_r.sheet_properties.tabColor = C_RED_HDR

# ── ACCOUNT STATS SHEET ───────────────────────────────────────────────────────
ws_s = wb.create_sheet("Account Stats")
ws_s.sheet_view.showGridLines = False
ws_s.sheet_properties.tabColor = "F39C12"

for col, w in [('A',22),('B',12),('C',12),('D',14),('E',12),('F',15),('G',15)]:
    ws_s.column_dimensions[col].width = w

# Title
ws_s.merge_cells('A1:G1')
c = ws_s['A1']
c.value = "PROP FIRM ACCOUNT TRACKER"
cs(c, bg=C_HDR, bold=True, color=C_WTEXT, size=14)
ws_s.row_dimensions[1].height = 36

# ── ACCOUNT TABLE ─────────────────────────────────────────────────────────────
ws_s.merge_cells('A3:G3')
c = ws_s['A3']
c.value = "ACCOUNTS PURCHASED"
cs(c, bg=C_SUBHDR, bold=True, color=C_WTEXT, size=11)
ws_s.row_dimensions[3].height = 26

acct_headers = [('A','Firm'),('B','Cost/Acct'),('C','# Bought'),('D','Total Spent'),('E','# Failed'),('F','$ Lost to Fails'),('G','# Passed')]
for col, text in acct_headers:
    c = ws_s[f'{col}4']
    c.value = text
    cs(c, bg=C_ACCENT, bold=True, color=C_WTEXT, size=10)
ws_s.row_dimensions[4].height = 22

# Account rows — data from Google Sheet
acct_data = [
    ("E8",    80.00,  24, 24, 0),
    ("Lucid", 65.00,   4,  3, 1),
    ("Lucid", 78.00,   3,  3, 0),
    ("Lucid", 85.00,   3,  3, 0),
    ("Lucid", 111.00,  6,  6, 0),
    ("Lucid", 129.50,  1,  0, 1),
]

for i, (firm, cost, bought, failed, passed) in enumerate(acct_data):
    row = 5 + i
    total_spent  = cost * bought
    total_failed = cost * failed
    ws_s[f'A{row}'] = firm
    cs(ws_s[f'A{row}'], bg=C_LGRAY, bold=True, h_align='left')
    ws_s[f'B{row}'] = cost;         ws_s[f'B{row}'].number_format = '$#,##0.00'; cs(ws_s[f'B{row}'], bg=C_INPUT)
    ws_s[f'C{row}'] = bought;       cs(ws_s[f'C{row}'], bg=C_INPUT)
    ws_s[f'D{row}'] = total_spent;  ws_s[f'D{row}'].number_format = '$#,##0.00'; cs(ws_s[f'D{row}'], bg=C_CALC)
    ws_s[f'E{row}'] = failed;       cs(ws_s[f'E{row}'], bg=C_INPUT)
    ws_s[f'F{row}'] = total_failed; ws_s[f'F{row}'].number_format = '$#,##0.00'; cs(ws_s[f'F{row}'], bg=C_CALC)
    ws_s[f'G{row}'] = passed;       cs(ws_s[f'G{row}'], bg=C_INPUT)
    ws_s.row_dimensions[row].height = 21

# Totals row
tot_row = 5 + len(acct_data)
ws_s.merge_cells(f'A{tot_row}:C{tot_row}')
ws_s[f'A{tot_row}'] = "TOTALS"
cs(ws_s[f'A{tot_row}'], bg=C_SUBHDR, bold=True, color=C_WTEXT)
for col, fmt in [('D','$#,##0.00'),('E',None),('F','$#,##0.00'),('G',None)]:
    start = 5; end = tot_row - 1
    ws_s[f'{col}{tot_row}'] = f'=SUM({col}{start}:{col}{end})'
    if fmt: ws_s[f'{col}{tot_row}'].number_format = fmt
    cs(ws_s[f'{col}{tot_row}'], bg=C_SUBHDR, bold=True, color=C_WTEXT)
ws_s.row_dimensions[tot_row].height = 22

# ── PAYOUT & PROFIT TRACKER ───────────────────────────────────────────────────
pay_start = tot_row + 2
ws_s.merge_cells(f'A{pay_start}:G{pay_start}')
c = ws_s[f'A{pay_start}']
c.value = "PAYOUT & PROFIT SUMMARY"
cs(c, bg=C_SUBHDR, bold=True, color=C_WTEXT, size=11)
ws_s.row_dimensions[pay_start].height = 26

TAX_RATE = 0.30   # 30% — update if needed

pay_stats = [
    ("Total Payouts Received", 1,         None),
    ("Gross Payout ($)",       1260.00,   '$#,##0.00'),
    (f"Tax Reserve ({int(TAX_RATE*100)}%)", 1260 * TAX_RATE, '$#,##0.00'),
    ("Net Payout After Tax",   1260 * (1 - TAX_RATE), '$#,##0.00'),
]

for i, (label, value, fmt) in enumerate(pay_stats):
    row = pay_start + 1 + i
    ws_s.merge_cells(f'A{row}:C{row}')
    ws_s[f'A{row}'] = label
    cs(ws_s[f'A{row}'], bg=C_LGRAY, bold=True, h_align='left')
    ws_s.merge_cells(f'D{row}:G{row}')
    ws_s[f'D{row}'] = value
    if fmt: ws_s[f'D{row}'].number_format = fmt
    cs(ws_s[f'D{row}'], bg=C_WHITE, bold=(label == "Net Payout After Tax"))
    ws_s.row_dimensions[row].height = 22

# ── NET P&L (THE REAL NUMBER) ─────────────────────────────────────────────────
net_start = pay_start + len(pay_stats) + 2
ws_s.merge_cells(f'A{net_start}:G{net_start}')
c = ws_s[f'A{net_start}']
c.value = "NET P&L  (Payouts − Total Fees Spent)"
cs(c, bg=C_RED_HDR, bold=True, color=C_WTEXT, size=11)
ws_s.row_dimensions[net_start].height = 26

total_spent_val = sum(cost * bought for _, cost, bought, _, _ in acct_data)
gross_payout    = 1260.00
net_after_tax   = gross_payout * (1 - TAX_RATE)
net_pnl         = net_after_tax - total_spent_val

net_rows = [
    ("Total Fees Paid (all accounts)",  -total_spent_val,  '$#,##0.00;($#,##0.00)'),
    ("Gross Payout",                     gross_payout,      '$#,##0.00'),
    ("Net Payout After Tax",             net_after_tax,     '$#,##0.00'),
    ("TRUE NET P&L (after fees & tax)",  net_pnl,           '$#,##0.00;($#,##0.00)'),
]

for i, (label, value, fmt) in enumerate(net_rows):
    row = net_start + 1 + i
    ws_s.merge_cells(f'A{row}:C{row}')
    ws_s[f'A{row}'] = label
    is_final = label.startswith("TRUE")
    bg = C_LOSS if (value < 0 and is_final) else (C_WIN if (value > 0 and is_final) else C_LGRAY)
    cs(ws_s[f'A{row}'], bg=bg, bold=True, h_align='left')
    ws_s.merge_cells(f'D{row}:G{row}')
    ws_s[f'D{row}'] = value
    ws_s[f'D{row}'].number_format = fmt
    cs(ws_s[f'D{row}'], bg=bg, bold=is_final)
    ws_s.row_dimensions[row].height = 22 if not is_final else 26

ws_s.freeze_panes = 'A2'

# ── SAVE ──────────────────────────────────────────────────────────────────────
script_dir = os.path.dirname(os.path.abspath(__file__))
out = os.path.join(script_dir, "Futures_Trade_Journal.xlsx")
wb.save(out)
print(f"\n✅ Journal saved to: {out}")
print("Trade Log: pre-filled with all historical trades from Google Sheet")
print("My Rules: populated with your 10 confluences — fill in Risk & Mental rules")
print("Daily Tracker: all trading days pre-populated")
print("Performance: all dashboards auto-calculate from Trade Log data")
