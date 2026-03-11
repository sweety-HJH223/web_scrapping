# Automated Scraper & Excel Dashboard

A professional Python web scraping project that collects data from a website, cleans the data, and generates an automated Excel market report with charts and KPIs.

This project demonstrates real-world data pipeline skills including web scraping, data cleaning, error handling, logging, data analysis, and automated report generation.

#  Features
• Web scraping using BeautifulSoup  
• Data cleaning and transformation  
• Star rating conversion (text → numeric)  
• Robust error handling with nested try/except  
• Logging system for monitoring scraping activity  
• Randomized delay to simulate human browsing  
• Automated Excel report generation  
• Excel dashboard with charts and KPI metrics  
• table formatting

# Data Pipeline

Website  
↓  
Web Scraper (Requests + BeautifulSoup)  
↓  
Data Cleaning & Transformation  
↓  
Pandas DataFrame  
↓  
Data Analysis  
↓  
Automated Excel Report with Charts

#  Generated Report

The script generates an Excel report containing:

### Product Data Sheet
- Book title
- Price
- Rating
- Stock status
- Date scraped

### Dashboard Sheet
- Rating distribution pie chart
- Price comparison bar chart
- Total market value KPI
- Clean formatted data table


#  Technologies Used

Python

Libraries:

- pandas
- requests
- BeautifulSoup
- xlsxwriter
- logging
- datetime
- regex



#  Installation

Clone the repository

```bash
git clone https://github.com/yourusername/book-market-scraper.git
```

Install dependencies

```bash
pip install -r requirements.txt
```

---

#  Run the Project

```bash
python scraper.py
```

The script will:

1. Scrape book data from the website
2. Clean and process the data
3. Generate an Excel dashboard report

---

#  Project Structure

```
book-market-scraper
│
├── scraper.py
├── scraper_log.txt
├── requirements.txt
└── README.md
```



# Learning Goals

This project demonstrates:

- Web scraping fundamentals
- Data cleaning techniques
- Data pipeline design
- Error handling strategies
- Logging for production scripts
- Automated reporting with Excel dashboards
Sweety  
Computer Science Student  
Python | Data Analysis | Machine Learning
