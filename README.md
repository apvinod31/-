Statistical Evaluation Metrics & Plots

This module automates the computation of key statistical indicators used to evaluate evapotranspiration (ET) models against the FAO Penman–Monteith reference method.

📐 Metrics Computed
🔹 1. Root Mean Square Error (RMSE)

Measures the average magnitude of error between estimated and reference values.

𝑅
𝑀
𝑆
𝐸
=
1
𝑛
∑
(
𝑃
−
𝑂
)
2
RMSE=
n
1
	​

∑(P−O)
2
	​

P = Predicted ET (Hargreaves / Priestley–Taylor)
O = Observed ET (FAO-PM)
Lower RMSE → Higher accuracy
🔹 2. Nash–Sutcliffe Efficiency (NSE)

Evaluates model performance relative to the mean of observed data.

𝑁
𝑆
𝐸
=
1
−
∑
(
𝑃
−
𝑂
)
2
∑
(
𝑂
−
𝑂
ˉ
)
2
NSE=1−
∑(O−
O
ˉ
)
2
∑(P−O)
2
	​

Range: (-∞ to 1)
1 → Perfect model
> 0.75 → Very good
0.5–0.75 → Acceptable
< 0.5 → Poor
🔹 3. Coefficient of Determination (R²)

Indicates how well predicted values match observed values.

𝑅
2
=
(
𝑟
)
2
R
2
=(r)
2
Range: 0 to 1
Closer to 1 → Strong agreement
🔹 4. Mean Bias Error (MBE)

Shows systematic overestimation or underestimation.

𝑀
𝐵
𝐸
=
1
𝑛
∑
(
𝑃
−
𝑂
)
MBE=
n
1
	​

∑(P−O)
MBE > 0 → Overestimation
MBE < 0 → Underestimation
MBE ≈ 0 → Unbiased model
📈 Plots Generated
🔹 Scatter Plots
FAO-PM vs Hargreaves
FAO-PM vs Priestley–Taylor

Features:

Linear regression trendline
Display of equation
R² value on chart

👉 Used to assess correlation and model fit

🔹 Error Time Series Plot
Displays:
(Hargreaves – FAO-PM)
(Priestley–Taylor – FAO-PM)

Purpose:

Visualize temporal variation in errors
Identify:
Bias trends
Seasonal deviations
Model stability
🧠 Interpretation Guide
Metric	Ideal Value	Interpretation
RMSE	Low	High accuracy
NSE	→ 1	Strong model performance
R²	→ 1	Good agreement
MBE	≈ 0	Low bias
📌 Summary

This module provides a comprehensive statistical and visual framework to:

Quantify model accuracy
Detect systematic bias
Evaluate temporal performance
Support robust comparison of ET estimation methods
