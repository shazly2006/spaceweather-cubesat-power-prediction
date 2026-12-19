// Builds SpaceWeather_CubeSat_Power_Prediction.pptx from figures/ and results/ (no numbers are typed that are not in results/).
const pptxgen = require("pptxgenjs");
const path = require("path");
const FIG = path.join(__dirname, "..", "figures");
const NAVY = "14213D", AMBER = "E08E0B", INK = "1F2937", MUTE = "5B6472", PALE = "EEF1F6", WHITE = "FFFFFF", GREEN = "1B7F5C", RED = "B23A2E";
const HF = "Cambria", BF = "Calibri";
const dims = { fig02: [2064, 592], fig03: [1744, 1104], fig04: [2223, 608], fig09: [1743, 592], fig10: [1743, 1008], fig12: [2224, 688], fig14: [2384, 1104], fig16: [2384, 656], fig17: [1740, 1296], fig18: [1583, 752], fig19: [2061, 656], fig22: [2063, 683], fig23: [2384, 976], fig01: [1741, 976], fig15: [1584, 592], fig08: [1743, 720], fig05: [1741, 1264], fig06: [2064, 816] };
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
pres.title = "Space Weather and CubeSat Solar Panel Power Prediction";
pres.author = "Mohamed Sayed, Joyce Iseac, Shorouk Waleed";

function fig(slide, key, x, y, w, h, name) {
  const f = Object.keys(dims).find(k => key.startsWith(k));
  const [iw, ih] = dims[f]; const r = iw / ih;
  let ww = w, hh = w / r; if (hh > h) { hh = h; ww = h * r; }
  slide.addImage({ path: path.join(FIG, key + ".png"), x: x + (w - ww) / 2, y: y + (h - hh) / 2, w: ww, h: hh, altText: name || key });
}
function base(title, notes) {
  const s = pres.addSlide(); s.background = { color: WHITE };
  s.addText(title, { x: 0.6, y: 0.35, w: 12.1, h: 0.8, fontFace: HF, fontSize: 30, bold: true, color: NAVY, margin: 0, isTextBox: true, valign: "middle" });
  if (notes) s.addNotes(notes);
  return s;
}
function bullets(s, items, x, y, w, h, size) {
  s.addText(items.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < items.length - 1, paraSpaceAfter: 8 } })),
    { x, y, w, h, fontFace: BF, fontSize: size || 16, color: INK, valign: "top", margin: 0, isTextBox: true });
}
function stat(s, x, y, w, big, small, color) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h: 1.35, fill: { color: PALE }, rectRadius: 0.08, line: { color: PALE } });
  s.addText(big, { x, y: y + 0.12, w, h: 0.7, align: "center", fontFace: HF, fontSize: 30, bold: true, color: color || NAVY, margin: 0, isTextBox: true });
  s.addText(small, { x: x + 0.1, y: y + 0.8, w: w - 0.2, h: 0.5, align: "center", fontFace: BF, fontSize: 12, color: MUTE, margin: 0, isTextBox: true, valign: "top" });
}
function caption(s, text, y) {
  s.addText(text, { x: 0.6, y: y || 6.75, w: 12.1, h: 0.45, fontFace: BF, fontSize: 12, color: MUTE, italic: true, margin: 0, isTextBox: true, valign: "top" });
}

// 1 Title
{
  const s = pres.addSlide(); s.background = { color: NAVY };
  s.addText("Predicting CubeSat solar panel power from orbit phase and space weather", { x: 0.7, y: 0.8, w: 11.9, h: 1.7, fontFace: HF, fontSize: 38, bold: true, color: WHITE, margin: 0, isTextBox: true, valign: "top" });
  s.addText("What a 90-minute cycle explains, and what the May 2024 geomagnetic storm does not", { x: 0.7, y: 2.6, w: 11.9, h: 0.6, fontFace: BF, fontSize: 20, color: "F2C879", margin: 0, isTextBox: true });
  s.addText("Course: Data Analysis Algorithm", { x: 0.7, y: 3.7, w: 11.9, h: 0.45, fontFace: BF, fontSize: 18, bold: true, color: WHITE, margin: 0, isTextBox: true });
  s.addText([
    { text: "Mohamed Sayed Mahmoud Mohamed   (ID 931240309)", options: { breakLine: true } },
    { text: "Joyce Iseac Nasan Ajeeb   (ID 931240103)", options: { breakLine: true } },
    { text: "Shorouk Waleed Mahmoud   (ID 931240173)" }],
    { x: 0.7, y: 4.3, w: 11.9, h: 1.3, fontFace: BF, fontSize: 18, color: "DCE3F0", margin: 0, isTextBox: true, valign: "top", paraSpaceAfter: 6 });
  s.addText("Helwan National University  |  Space-weather and telemetry challenge, May 2024 data", { x: 0.7, y: 6.6, w: 11.9, h: 0.4, fontFace: BF, fontSize: 13, color: "9FB0CC", margin: 0, isTextBox: true });
  s.addNotes("Title slide: course and team as listed in the notebook.");
}
// 2 Problem
{
  const s = base("Problem: how well can we predict panel power, and does space weather help?");
  bullets(s, [
    "Telemetry from two CubeSat solar panels: voltage and current each minute, 1 to 27 May 2024 (38,876 rows).",
    "A separate sheet holds geomagnetic, solar-wind and particle measurements every 5 minutes, including the severe storm of 10 to 12 May.",
    "Question 1: how accurately can the next 5-minute mean of total panel power be predicted?",
    "Question 2: do the space-weather variables improve that prediction, or change panel behaviour during the storm?",
    "Requirement: leakage-free evaluation on a chronological hold-out, with statistical validation of every claim."], 0.6, 1.4, 6.9, 5, 17);
  stat(s, 8.1, 1.5, 4.6, "4.43 W", "typical total power while active (two panels)");
  stat(s, 8.1, 3.1, 4.6, "46%", "of 5-minute bins carry zero power");
  stat(s, 8.1, 4.7, 4.6, "−497 nT", "lowest SYM_H, 11 May 2024 02:15 UTC");
}
// 3 Objectives
{
  const s = base("Objectives and what counts as success");
  const rows = [
    ["1", "Understand and clean the data", "Find every quality problem, show before and after evidence."],
    ["2", "Integrate telemetry with weather", "One verified 5-minute UTC grid, no look-ahead."],
    ["3", "Build honest baselines and models", "Persistence, seasonal, profile, weather-only, ridge, forests, boosting."],
    ["4", "Evaluate and validate statistically", "MAE, RMSE, R², paired tests with a practical margin."],
    ["5", "Analyse storm effects and relationships", "Storm versus quiet, lags, panels, V/I/P consistency."]];
  rows.forEach((r, i) => {
    const y = 1.45 + i * 1.05;
    s.addShape(pres.shapes.OVAL, { x: 0.7, y: y + 0.08, w: 0.6, h: 0.6, fill: { color: NAVY }, line: { color: NAVY } });
    s.addText(r[0], { x: 0.7, y: y + 0.08, w: 0.6, h: 0.6, align: "center", valign: "middle", fontFace: HF, fontSize: 20, bold: true, color: WHITE, margin: 0, isTextBox: true });
    s.addText(r[1], { x: 1.6, y, w: 4.9, h: 0.75, fontFace: BF, fontSize: 20, bold: true, color: NAVY, margin: 0, valign: "middle", isTextBox: true });
    s.addText(r[2], { x: 6.6, y, w: 6.1, h: 0.75, fontFace: BF, fontSize: 16, color: INK, margin: 0, valign: "middle", isTextBox: true });
  });
}
// 4 Datasets
{
  const s = base("Datasets: two sources, two clocks");
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 1.45, w: 5.9, h: 3.6, fill: { color: PALE }, rectRadius: 0.1, line: { color: PALE } });
  s.addText("Satellite telemetry (CSV)", { x: 0.9, y: 1.6, w: 5.3, h: 0.5, fontFace: HF, fontSize: 20, bold: true, color: NAVY, margin: 0, isTextBox: true });
  bullets(s, ["38,876 rows, 1-minute sampling", "Raw channels: voltage (mV) and current (mA) for Panel 1 and Panel 2", "Derived V, I, P and total power agree exactly with the raw channels (difference 0.0)", "No missing values; no clipping at the maximum"], 0.9, 2.2, 5.3, 4, 15);
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 6.8, y: 1.45, w: 5.9, h: 3.6, fill: { color: PALE }, rectRadius: 0.1, line: { color: PALE } });
  s.addText("Space-weather sheet (Excel)", { x: 7.1, y: 1.6, w: 5.3, h: 0.5, fontFace: HF, fontSize: 20, bold: true, color: NAVY, margin: 0, isTextBox: true });
  bullets(s, ["8,641 rows at 5-minute spacing", "Geomagnetic indices (SYM_H, AE), solar wind, magnetic field, proton and electron fluxes", "16,156 sentinel cells (−100000, −999.9, −1000)", "Only 7,773 rows carry a timestamp"], 7.1, 2.2, 5.3, 4, 15);
  caption(s, "The integrated file used by the earlier notebook was not supplied, so it was rebuilt from the two raw files.", 5.3);
}
// 5 Integration
{
  const s = base("Integration: the weather timestamps do not describe every column");
  fig(s, "fig03_weather_alignment_check", 0.5, 1.3, 7.4, 5.3, "Weather alignment check");
  bullets(s, [
    "The particle block has stamps for 7,773 of 8,641 rows and misses three slots on 1 May.",
    "The geomagnetic and solar-wind block is a complete implicit 5-minute grid.",
    "Reading it through the timestamp column shifts it by 10 to 15 minutes for about 98% of rows.",
    "Decision: join particles on their own stamps, the other block on the row-implied grid.",
    "Check: the 10 May shock appears in solar-wind speed at 16:40, in SYM_H at 17:05 and in GOES P1 at 17:05 only under this reading."], 8.2, 1.4, 4.6, 5.2, 14);
  caption(s, "Results were repeated under the naive alignment (notebook section 7.6): the conclusions do not change.", 6.75);
}
// 6 Cleaning
{
  const s = base("Cleaning: sentinels removed, before and after");
  fig(s, "fig04_cleaning_before_after", 0.5, 1.3, 12.3, 3.4, "Cleaning before and after");
  stat(s, 0.7, 4.95, 2.8, "16,156", "sentinel cells set to NaN");
  stat(s, 3.7, 4.95, 2.8, "2", "channels dropped (E_8, E4_0, 100% invalid)");
  stat(s, 6.7, 4.95, 2.8, "7,775", "5-minute rows after aggregation");
  stat(s, 9.7, 4.95, 3.0, "74", "NaN cells left (proton density, temperature)");
}
// 7 EDA
{
  const s = base("EDA: a rigid 90-minute cycle plus Gaussian noise");
  fig(s, "fig02_orbit_cycle_evidence", 0.5, 1.3, 12.3, 3.6, "Orbit cycle evidence");
  bullets(s, [
    "Periodogram peak at exactly 90.0 minutes (432 cycles); about 45 minutes active, 45 minutes exactly zero, with ±1 minute edge jitter.",
    "While active, voltage and current are independent Gaussian noise around fixed levels: Panel 1 about 8.0 V and 300 mA, Panel 2 about 8.1 V and 250 mA.",
    "1,440 = 16 × 90, so the time-of-day profile and the orbit-phase profile carry the same information.",
    "The 90-minute pattern is consistent with an eclipse cycle. That is a hypothesis; the files contain no orbit or eclipse flag."], 0.7, 5.05, 12, 2.2, 14);
}
// 8 Features
{
  const s = base("Feature engineering and complexity");
  fig(s, "fig09_complexity_scaling", 0.5, 1.3, 7.5, 2.6, "Complexity scaling");
  bullets(s, [
    "59 features in groups: orbit phase, Fourier harmonics (17), daily clock, autoregressive lags (6) and rolling means (4), weather (22) and weather rolling (7).",
    "Every feature for horizon h uses only bins up to t−h. The sunlit fraction is never a feature.",
    "Weather relevance: best mutual information 0.040, inside the circular-shift null (95th percentile 0.048).",
    "Redundancy clustering reduces 22 weather variables to 17."], 8.3, 1.4, 4.5, 5.2, 14);
  s.addText("Measured at 7,775 bins: feature building 0.04 s and 5 MB; mutual-information screening 1.9 s and 15 MB, growing with the number of rows (notebook section 4.5).", { x: 0.7, y: 4.2, w: 7.3, h: 1.0, fontFace: BF, fontSize: 14, color: INK, margin: 0, isTextBox: true, valign: "top" });
  s.addText("Feature-set cross-validation: orbit phase alone is best (RMSE 0.1663 W); adding autoregressive terms or weather does not help.", { x: 0.7, y: 5.3, w: 7.3, h: 1.0, fontFace: BF, fontSize: 14, bold: true, color: NAVY, margin: 0, isTextBox: true, valign: "top" });
}
// 9 Methodology
{
  const s = base("Methodology: protocol designed to prevent leakage");
  const steps = [["Split", "Chronological 80/20. Test starts 22 May 14:20: 1,555 bins, 86 orbits."], ["Tuning", "Expanding-window cross-validation with a 36-bin gap, inside the training period only."], ["Fit", "Profiles, imputers and scalers are fitted on training rows only."], ["Robustness", "Five rolling-origin folds and a pre-storm hold-out (train before 10 May 17:00, evaluate 4,979 later bins)."], ["Tests", "Orbit-block bootstrap, Wilcoxon, Diebold–Mariano, Holm correction over 8 pre-specified comparisons."]];
  steps.forEach((r, i) => {
    const x = 0.6 + i * 2.45;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.6, w: 2.3, h: 3.0, fill: { color: PALE }, rectRadius: 0.08, line: { color: PALE } });
    s.addText(r[0], { x: x + 0.15, y: 1.75, w: 2.0, h: 0.5, fontFace: HF, fontSize: 20, bold: true, color: NAVY, margin: 0, isTextBox: true });
    s.addText(r[1], { x: x + 0.15, y: 2.35, w: 2.0, h: 3.4, fontFace: BF, fontSize: 14, color: INK, margin: 0, valign: "top", isTextBox: true });
  });
  caption(s, "Why not random k-fold: neighbouring 5-minute bins share an orbit, so shuffled folds would leak. Storm in training period; the test period is quiet.", 4.9);
}
// 10 Baselines
{
  const s = base("Baselines and models, with the reason for each");
  const H = (t) => ({ text: t, options: { bold: true, color: WHITE, fill: { color: NAVY }, fontFace: BF, fontSize: 13 } });
  const c = (t) => ({ text: t, options: { fontFace: BF, fontSize: 12.5, color: INK } });
  const rows = [[H("Model"), H("Why it is here"), H("Test RMSE (W)")],
    [c("Training mean"), c("Floor: no information"), c("2.160")],
    [c("Persistence (5 min)"), c("Standard baseline; breaks at every on/off edge"), c("1.303")],
    [c("Seasonal naive (90 min)"), c("Uses the cycle without learning it"), c("0.254")],
    [c("Time-of-day profile (288 slots)"), c("Clock-only, the earlier notebook's idea"), c("0.171")],
    [c("Orbit-phase profile (18 slots)"), c("Reference: mean power per 5-minute phase"), c("0.167")],
    [c("Weather only (LR, RF, GBM)"), c("Tests the space-weather hypothesis alone"), c("2.16 to 2.19")],
    [c("Ridge, random forest, boosting"), c("Linear, bagged and boosted views of the same features"), c("0.165 to 0.172")],
    [c("Noise floor (diagnostic)"), c("Best possible given the on/off timing noise"), c("0.099")]];
  s.addTable(rows, { x: 0.6, y: 1.4, w: 12.1, colW: [3.9, 5.9, 2.3], rowH: 0.5, border: { type: "solid", color: "D5DAE3", pt: 0.75 }, valign: "middle", margin: [0.03, 0.1, 0.03, 0.1] });
  caption(s, "Not run, rejected on argument: LSTM/GRU/Transformer, SARIMA, HMM (6,100 training rows, deterministic cycle plus white noise, on-board cost).", 6.2);
}
// 11 Results
{
  const s = base("Results: nothing beats the 18-number profile");
  fig(s, "fig10_model_comparison", 0.5, 1.25, 8.0, 5.3, "Model comparison");
  stat(s, 8.9, 1.4, 3.8, "0.167 W", "RMSE of the 18-slot profile (MAE 0.091 W, R² 0.994)");
  stat(s, 8.9, 3.0, 3.8, "0.165 W", "best advanced model: ridge with Fourier phase and lags");
  stat(s, 8.9, 4.6, 3.8, "R² ≈ 0", "weather-only models (RMSE 2.16 to 2.19 W)", RED);
  caption(s, "Log axis. The gap between the profile and the advanced models is about 0.001 W, far below the 0.099 W noise floor.", 6.7);
}
// 12 Residuals
{
  const s = base("Residuals and predicted versus actual");
  fig(s, "fig12_pred_vs_actual", 0.5, 1.3, 12.3, 2.9, "Predicted versus actual");
  fig(s, "fig15_error_by_phase", 0.5, 4.3, 5.6, 2.2, "Error by phase");
  bullets(s, [
    "Errors concentrate in the two transition bins (minute 0 and minute 45), which hold 68% of the squared error.",
    "These are the ±1-minute edge jitter: a timing error that no model can see in advance.",
    "Mean orbit-energy error of the reference is about 1.5% (0.050 Wh of 3.32 Wh per orbit)."], 6.4, 4.4, 6.4, 2.3, 14);
}
// 13 Conditions and storm
{
  const s = base("Prediction under different conditions and during the storm");
  fig(s, "fig16_error_by_condition", 0.5, 1.3, 12.3, 3.1, "Error by condition");
  bullets(s, [
    "The reference's RMSE during the storm window is 1.022 times its quiet-period RMSE (95% interval 0.931 to 1.113): no evidence of worse prediction.",
    "Quiet, disturbed and storm conditions, and fast, moderate and slow solar wind, give about the same error for the profile and the boosted model.",
    "The weather-only model stays far worse (RMSE 1.5 to 2.5 W) in every condition: weather does not explain power."], 0.7, 4.6, 12, 2.3, 15);
}
// 14 Stats
{
  const s = base("Statistical validation: significant is not the same as useful");
  fig(s, "fig18_statistical_comparisons", 0.5, 1.3, 7.6, 4.6, "Paired comparisons");
  bullets(s, [
    "Eight comparisons fixed in advance, Holm-corrected, orbit-block bootstrap (5,000) and Wilcoxon on 86 orbits.",
    "C3: boosting is 0.006 W worse than the profile. Significant, yet inside the 0.01 W practical margin.",
    "C4, C5: forest and ridge are equivalent to the profile.",
    "C6, C7: adding weather changes nothing.",
    "C8: weather-only against the mean is inconclusive (−0.032 to +0.025 W).",
    "The profile beat the boosted model in 5 of 5 rolling-origin folds."], 8.4, 1.4, 4.4, 5.3, 13.5);
  caption(s, "Hypotheses: H0 no difference in mean absolute error; practical margin δ = 0.01 W, a judgement stated before testing.", 6.2);
}
// 15 Bonus
{
  const s = base("Bonus analysis: panels, storm, lags, consistency");
  fig(s, "fig22_storm_orbit_comparison", 0.5, 1.25, 6.2, 2.2, "Storm orbit comparison");
  fig(s, "fig23_cross_correlation", 6.8, 1.25, 6.0, 2.5, "Cross-correlation");
  bullets(s, [
    "Panel 1 produces about 1.19 times the power of Panel 2 (8.0 V × 300 mA against 8.1 V × 250 mA); no trend over 27 days.",
    "31 storm orbits against 401 others: total-power difference −0.1 mW (interval ±16 mW, p = 0.99).",
    "Only nominal hit: Panel 1 voltage, Welch p = 0.028; Mann–Whitney 0.061, permutation 0.068; size 0.06%. It does not survive correction.",
    "No weather variable is FDR-significant at daily or orbit level; cross-correlation over ±6 h has maximum |r| ≤ 0.039, all p ≥ 0.22.",
    "V × I = P holds exactly; no clipping. Active-state noise is Gaussian and V–I correlation is about 0."], 0.7, 3.9, 12, 3.2, 13.5);
}
// 16 Decision log
{
  const s = base("Technical decision log (selected rows)");
  const H = (t) => ({ text: t, options: { bold: true, color: WHITE, fill: { color: NAVY }, fontFace: BF, fontSize: 12 } });
  const c = (t) => ({ text: t, options: { fontFace: BF, fontSize: 11, color: INK } });
  const rows = [[H("Decision"), H("Evidence"), H("Rejected alternative")],
    [c("Join particles by stamp, other block by row-implied grid"), c("Only 7,773 of 8,641 rows stamped; event timing fits only this reading"), c("Apply the timestamp column everywhere (15 min shift)")],
    [c("Aggregate to 5-minute bins"), c("Weather is 5-minute; upsampling adds rows, not information"), c("Upsample weather to 1 minute")],
    [c("Causal forward fill up to 15 min"), c("Gaps are short; no future values used"), c("Linear interpolation (leaks)")],
    [c("Encode the 90-minute phase"), c("Periodogram peak 90.0 min; 1440 = 16 × 90"), c("24-hour sine/cosine only")],
    [c("Reference = 18-slot profile"), c("Ties every advanced model on test error"), c("288-slot profile: 16× parameters, no gain")],
    [c("Weather kept as a separate variant"), c("Best MI inside the shuffled null"), c("Select the best weather variables")],
    [c("Chronological split, rolling folds"), c("Neighbouring bins are dependent"), c("Random k-fold")],
    [c("Orbit-block bootstrap, Holm, δ = 0.01 W"), c("Orbit is the independent unit (86 orbits)"), c("Paired t-test on 1,555 bins")],
    [c("Hypotheses labelled as such"), c("No eclipse, attitude or power-source data in the files"), c("Assert eclipse and array physics")]];
  s.addTable(rows, { x: 0.6, y: 1.35, w: 12.1, colW: [3.9, 4.6, 3.6], rowH: 0.5, border: { type: "solid", color: "D5DAE3", pt: 0.75 }, valign: "middle", margin: [0.03, 0.08, 0.03, 0.08] });
  caption(s, "Full 17-row log with limitations: notebook section 8 and results/decision_log.csv.", 6.85);
}
// 17 Limitations
{
  const s = base("Limitations");
  bullets(s, [
    "One spacecraft, 27 days, one storm. Variation across missions or seasons is not estimated.",
    "The storm lies in the training period; the test period is quiet. A pre-storm hold-out partly addresses this.",
    "The weather alignment rests on block structure and event timing; the original integrated file was not available to compare.",
    "The 90-minute schedule is phase-locked to UTC in these data; the models would fail if the duty cycle shifted.",
    "A weather effect smaller than 22 days of training can resolve cannot be excluded.",
    "The telemetry looks like a regulated or emulated source (constant setpoints, independent noise). That is a hypothesis, and it limits what physical conclusions the data can support.",
    "LSTM, SARIMA and HMM were rejected on argument, not tested."], 0.7, 1.4, 12, 5.5, 16);
}
// 18 Conclusions
{
  const s = base("Conclusions");
  stat(s, 0.7, 1.5, 3.8, "0.167 W", "18 numbers predict power with R² 0.994");
  stat(s, 4.75, 1.5, 3.8, "0.001 W", "gain of the best advanced model over the profile");
  stat(s, 8.8, 1.5, 3.8, "0", "detectable storm or weather effect (CIs include no effect)", GREEN);
  bullets(s, [
    "Power is a deterministic 90-minute schedule plus noise. A profile by orbit phase captures all of the learnable signal; the remaining error is edge-timing jitter.",
    "Space weather adds no predictive value here, concurrent or lagged by up to 6 hours, in quiet or storm conditions.",
    "Statistical significance and practical importance disagree for C3: that is why a margin was fixed in advance.",
    "This is a negative result for this dataset, reported as such. It does not say that storms cannot affect real solar arrays."], 0.7, 3.2, 12, 3.6, 16);
}
// 19 Future work
{
  const s = base("Future work");
  bullets(s, [
    "Obtain the handover integrated file and confirm the weather alignment directly.",
    "Collect telemetry with orbit, attitude, temperature and eclipse flags to test the eclipse hypothesis.",
    "Repeat on data from several spacecraft and several storms, so storm effects can be estimated across missions.",
    "Run the sequence models that were rejected on argument, to make that choice an experiment.",
    "Study timing jitter at the on/off edges, the part of the error that remains."], 0.7, 1.5, 12, 4.8, 18);
  s.addText("Code, data, figures and results: GitHub repository spaceweather-cubesat-power-prediction", { x: 0.7, y: 6.5, w: 12, h: 0.4, fontFace: BF, fontSize: 13, color: MUTE, italic: true, margin: 0, isTextBox: true });
}
pres.writeFile({ fileName: path.join(__dirname, "SpaceWeather_CubeSat_Power_Prediction.pptx") }).then(f => console.log("wrote", f));
