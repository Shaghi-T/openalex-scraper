# OpenAlex Research Data Scraper

A Python tool for collecting academic researcher data from the OpenAlex API. Supports filtering by institution, h-index, publication year, and research topics.

## Features

- Search researchers across 45+ institutions
- Filter by H-index, publication year, research topics
- Parallel processing (3 institutions simultaneously)
- Auto-save progress (resume if interrupted)
- Export to Excel

## Tech Stack

- Python 3.11
- Requests
- Pandas
- OpenAlex API
- Threading (concurrent.futures)

## Installation

1. Clone the repository:
```bash
git clone https://github.com/Shaghi-T/openalex-scraper.git
cd openalex-scraper
```

2. Create virtual environment:
```bash
python -m venv venv
source venv/bin/activate  # Linux/Mac
venv\Scripts\activate     # Windows
```

3. Install dependencies:
```bash
pip install -r requirements.txt
```

4. Run the scraper:
```bash
python openalex_scraper.py
```

## Configuration

Edit the script to customize:

```python
# Target institutions
UNIVERSITIES = [
    {"name": "University Name", "country": "Country"},
    # ...
]

# Research keywords
KEYWORDS = [
    "keyword1", "keyword2", ...
]

# Filters (in code)
MIN_H_INDEX = 15
MIN_PUBLICATION_YEAR = 2024
```

## Output

The scraper generates an Excel file with:
- Name
- University
- Country
- H-Index
- Latest Publication Year
- Research Topics
- Recent Paper Titles
- OpenAlex Author ID

## Project Structure

```
openalex-scraper/
├── openalex_scraper.py   # Main script
├── requirements.txt
├── README.md
└── output/
    └── research_output.xlsx
```

## Key Features

### Parallel Processing
```python
with ThreadPoolExecutor(max_workers=3) as executor:
    # Process 3 institutions simultaneously
```

### Auto-Resume
Progress is saved after each record. If interrupted, the script continues from where it stopped.

### Filtering
- **H-index ≥ 15**: Established researchers
- **Publication year ≥ 2024**: Active researchers
- **Topic keywords**: Filter by research area
- **Exclusion keywords**: Remove unrelated fields

## API

OpenAlex API (free, no key required):
- https://api.openalex.org/institutions
- https://api.openalex.org/authors
- https://api.openalex.org/works

## Requirements

```
requests>=2.28.0
pandas>=1.5.0
openpyxl>=3.0.0
```

## License

MIT

## Author

Shaghayegh Tamouk
