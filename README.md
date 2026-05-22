# S&P 500 Equal-Weight Fund Builder 📈🤖

[![Python 3.8+](https://img.shields.io/badge/python-3.8+-blue.svg)](https://www.python.org/downloads/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)

A sophisticated quantitative finance tool that builds a realistic **Equal-Weight S&P 500 Index Fund** portfolio. It features live data fetching, AI-powered financial summaries for top holdings, and exports a boardroom-ready Excel dashboard.

---

## ✨ Key Features

- **Dynamic Data Harvesting**: Fetches the latest S&P 500 constituents directly from live data sources.
- **Smart Allocation**: Implements a `1/N` equal-reweighting strategy with whole-share rounding and cash residual tracking.
- **AI Equity Analysis**: Integrates with the **Anthropic Claude API** to generate crisp, 2-sentence trading outlooks for top holdings.
- **Professional Dashboard**: Generates a multi-sheet Excel workbook with:
  - 📊 **Executive Dashboard**: KPI boxes and sector allocation breakdowns.
  - 📋 **Complete Holdings**: Detailed metrics (Price, Shares, Target vs. Actual Weight, Dividend Yield).
  - 🤖 **AI Analyst Notes**: Qualitative equity summaries generated on-the-fly.
  - 📖 **Methodology**: Transparent documentation of strategy and assumptions.

---

## 🚀 Getting Started

### Prerequisites

- Python 3.8 or higher
- An [Anthropic API Key](https://console.anthropic.com/) (for AI summaries)

### Installation

1. **Clone the repository**:
   ```bash
   git clone https://github.com/umarrasheed77/sp500-equal-weight-fund.git
   cd sp500-equal-weight-fund
   ```

2. **Install dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

### Usage

1. **Run the builder**:
   ```bash
   python sp500_fund.py
   ```
2. **View outcomes**:
   The script will generate a file named `SP500_EqualWeight_Fund.xlsx` in your current directory.

---

## 🛠 Tech Stack

- **Pandas & NumPy**: Data manipulation and numerical calculations.
- **OpenPyXL**: Advanced Excel workbook styling and formatting.
- **Anthropic API**: Natural language processing for equity research.
- **Requests**: Networking and data retrieval.

---

## 📝 Disclaimer

*This project is for educational purposes only. Past performance is not indicative of future results. Always consult with a certified financial advisor before making investment decisions.*

---

## 📄 License

Distributed under the MIT License. See `LICENSE` for more information.

---
**Developed with ❤️ for Quantitative Finance enthusiasts.**
