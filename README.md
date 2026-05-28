# 🔗 High-Performance LinkedIn Post Scraper & Analyzer

A production-grade Python toolchain designed to fetch, deduplicate, cache, and analyze millions of LinkedIn posts from top creators, outputting highly optimized consolidated spreadsheets, separate CSV exports, and structured author directories.

Built with built-in high-throughput network resilience, local file-system caching (avoiding repetitive Api downloads), and XML control character sanitization.

***

## 📊 Core Performance & Sourced Data

The pipeline has successfully scraped and parsed the following cohort of industry leaders:
- **Deduplicated Total Posts**: **107,840 unique posts**
- **Unique Authors Tracked**: **1,471 top industry creators** (with $\ge$ 500k followers)
- **High-Engagement Breakdown**:
  - **$\ge$ 50,000 likes (Mega-Viral)**: **622 posts** (Premium blue highlighted in Excel)
  - **$\ge$ 10,000 likes (Viral)**: **5,196 posts** (Premium green highlighted in Excel)
  - **$\ge$ 5,000 likes**: 9,682 posts
  - **$\ge$ 1,000 likes**: 31,439 posts

***

## 📁 Output Directory Structures

The builder creates a comprehensive local folder structure on the Desktop:
```markdown
~/Desktop/LinkedIn posts scraped/
├── LinkedIn_Posts_Consolidated.xlsx   # Premium 3-Sheet Excel Workbook (43.3 MB)
├── LinkedIn_Posts_All.csv             # Standalone Consolidated CSV (All posts, 100,002 rows)
├── LinkedIn_Posts_10k_Plus.csv        # Standalone CSV (Posts with >= 10k likes, 5,197 rows)
├── LinkedIn_Posts_50k_Plus.csv        # Standalone CSV (Posts with >= 50k likes, 623 rows)
├── _SUMMARY.txt                       # Global stats, count metrics, and folder manifests
└── [Author Name]/                     # 1,471 Individual Creator Folders
    ├── _PROFILE_SUMMARY.txt           # Creator-specific stats, average likes, and top 10 posts
    ├── _ALL_POSTS.csv                 # CSV of all posts by this specific author
    ├── _AI_SUMMARY_DATA.json          # Pre-compiled JSON data used for AI content strategy analysis
    └── post_NNNN_NNNlikes.json        # Raw structured JSON files for every individual post
```

***

## ⚡ Key Architectural Features

### 1. Robust Local Disk Caching
The script incorporates local file caching under `~/Downloads/linkedin_cache/`. On initial execution, datasets fetched from the Apify API are serialized and cached to disk (totaling **1.94 GB**). Subsequent structural runs or adjustments execute **instantly in under 2 seconds** rather than waiting for 10+ minutes of network downloads.

### 2. High-Fidelity Engagement Parsing
The normalization module checks if nested `"engagement"` properties are present and non-empty. When empty, it falls back to parsing top-level `numLikes`, `numComments`, and `numShares` fields. This resolves a common API response variance bug that would otherwise default metrics to `0`.

### 3. XML Control Character Sanitization
Includes a clean sanitization filter to strip illegal XML control characters (`[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]`) from post content, preventing crashes during spreadsheet cell-writing in `openpyxl`.

***

## 🚀 Getting Started

### Prerequisites
Install the required spreadsheet formatting libraries:
```bash
pip install openpyxl
```

### Execution
Run the primary organizing script:
```bash
python3 organize_linkedin_posts.py
```

Run the standalone CSV exporter:
```bash
python3 generate_csv_files.py
```
