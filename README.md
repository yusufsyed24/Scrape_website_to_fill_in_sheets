# **Excel Website Phone Extractor**

A Python tool that automatically extracts phone numbers from company websites listed in an Excel file and updates the corresponding rows. Designed specifically for UAE/Dubai business directories with support for UAE phone number formats.

## **✨ Features**

- **Automatic Phone Extraction**: Scrapes company websites to find phone numbers
- **UAE Phone Support**: Specialized patterns for UAE phone formats (+971, 0XXX, etc.)
- **Multi-threaded**: Fast processing of large Excel files
- **Resume Capability**: Continue where you left off if interrupted
- **Detailed Reporting**: Success rates and source tracking
- **Error Handling**: Graceful handling of website errors and timeouts
- **User-Agent Rotation**: Avoids detection with random user agents
- **Arabic Support**: Can parse Arabic-language websites

## **📋 Requirements**

### **Python Version**
- Python 3.7 or higher

### **Dependencies**
Install all required packages with:
```bash
pip install pandas openpyxl requests beautifulsoup4 fake-useragent tqdm
```

## **🚀 Quick Start**

### **1. Clone/Download**
```bash
git clone <repository-url>
cd excel-phone-extractor
```

### **2. Install Dependencies**
```bash
pip install -r requirements.txt
```

### **3. Prepare Your Excel File**
Your Excel file should contain at least these columns:
- `Company Name` (optional, for reference)
- `Website` (required - website URLs)
- `Phone Number` (will be populated/updated)

### **4. Run the Extractor**
```bash
python phone_extractor.py
```

### **5. Follow the Prompts**
```
============================================================
DUBAI COMPANY PHONE EXTRACTOR
============================================================

Loaded 500 companies from 'Dubai_Companies.xlsx'

Processing Options:
1. Process all companies
2. Process specific range
3. Only update empty phone numbers (skip existing)

Enter choice (1-3): 3

Starting extraction...
```

## **📁 File Structure**

```
excel-phone-extractor/
├── phone_extractor.py          # Main extraction script
├── simple_extractor.py         # Simplified version
├── requirements.txt            # Python dependencies
├── config.yaml                 # Configuration file (optional)
├── logs/                       # Log files directory
│   └── extraction_YYYY-MM-DD.log
├── examples/                   # Example files
│   ├── sample_input.xlsx
│   └── sample_output.xlsx
└── README.md                   # This file
```

## **⚙️ Configuration**

### **Command Line Arguments**
```bash
python phone_extractor.py --input companies.xlsx --output updated.xlsx --start 0 --end 100 --delay 2
```

### **Available Options:**
- `--input`: Input Excel file path (required)
- `--output`: Output Excel file path (optional)
- `--start`: Start row (0-based, default: 0)
- `--end`: End row (default: all rows)
- `--delay`: Delay between requests in seconds (default: 1-3 random)
- `--threads`: Number of threads (default: 5)
- `--skip-existing`: Skip rows with existing phone numbers
- `--log-level`: Logging level (DEBUG, INFO, WARNING, ERROR)

### **Configuration File (config.yaml)**
```yaml
scraping:
  request_delay: 2
  max_retries: 3
  timeout: 15
  user_agents_file: user_agents.txt
  
phone_patterns:
  uae:
    - "\+971\s?\d{1,3}[-\s]?\d{3}[-\s]?\d{4}"
    - "0\d{1,3}[-\s]?\d{3}[-\s]?\d{4}"
    - "\d{2}[-\s]?\d{3}[-\s]?\d{4}"
  
output:
  save_interval: 50
  backup_files: true
```

## **📊 Input/Output Format**

### **Input Excel Format**
| Company Name | Website | Phone Number | Location | Industry |
|-------------|---------|--------------|----------|----------|
| ABC Company | abc.com | | Dubai | Technology |
| XYZ Corp | xyz.ae | +971-4-1234567 | Abu Dhabi | Retail |

### **Output Excel Format**
| Company Name | Website | Phone Number | Phone Source | Last Scraped | Status |
|-------------|---------|--------------|--------------|--------------|--------|
| ABC Company | abc.com | +9714567890 | Website | 2024-01-30 14:30:00 | Active |
| XYZ Corp | xyz.ae | +971-4-1234567 | Original | 2024-01-30 14:31:00 | Active |

**New Columns Added:**
- `Phone Source`: Where the phone was found (Website, Original, Manual, etc.)
- `Last Scraped`: Timestamp of last extraction attempt
- `Status`: Extraction status (Success, Failed, No Website, etc.)

## **🔧 Advanced Usage**

### **Batch Processing**
```python
from phone_extractor import WebsitePhoneExtractor

# Initialize extractor
extractor = WebsitePhoneExtractor("input.xlsx", "output.xlsx")

# Load data
extractor.load_data()

# Process in batches
extractor.process_companies(start_row=0, end_row=1000)
extractor.save_progress()

# Generate report
report = extractor.generate_report()
print(f"Success rate: {report['success_rate']:.1f}%")
```

### **Custom Phone Patterns**
```python
# Add custom phone patterns
extractor.phone_patterns.extend([
    r'Tel:?\s*([\+\d\s\-\(\)]+)',
    r'Contact:?\s*([\+\d\s\-\(\)]+)',
    r'Call us:?\s*([\+\d\s\-\(\)]+)',
])

# Add custom keywords for phone search
extractor.phone_keywords.extend([
    'hotline', 'support', 'sales', 'customer service',
    'الدعم', 'المبيعات', 'خدمة العملاء'  # Arabic keywords
])
```

### **Proxy Support**
```python
# Enable proxies
proxies = {
    'http': 'http://proxy.example.com:8080',
    'https': 'http://proxy.example.com:8080',
}
extractor.session.proxies.update(proxies)
```

## **📈 Performance Tips**

1. **Optimal Thread Count**: 5-10 threads for best performance
2. **Delay Settings**: 1-3 seconds delay to avoid blocking
3. **Batch Size**: Process 500-1000 rows at a time
4. **Memory Usage**: Large files (>10K rows) should be processed in batches

## **⚠️ Limitations & Considerations**

### **Technical Limitations**
- JavaScript-heavy websites may not be scraped effectively
- Some websites block automated access
- Phone numbers in images cannot be extracted
- CAPTCHA-protected sites cannot be processed

### **Legal & Ethical Considerations**
1. **Check robots.txt**: Respect website scraping policies
2. **Rate Limiting**: Don't overwhelm target servers
3. **Terms of Service**: Some sites prohibit automated access
4. **Data Privacy**: Ensure compliance with GDPR/PDPL regulations
5. **Commercial Use**: May require permission for large-scale extraction

### **Success Rates**
Typical success rates vary by industry:
- **80-90%**: Large corporations, hotels, service businesses
- **60-70%**: Small businesses, startups
- **30-50%**: Personal websites, portfolio sites

## **🔍 Troubleshooting**

### **Common Issues**

| Issue | Solution |
|-------|----------|
| "File not found" error | Use absolute path or place file in same directory |
| "No module named" error | Install missing packages: `pip install package_name` |
| Slow scraping | Reduce thread count, increase delay between requests |
| Connection errors | Check internet, use proxies, increase timeout |
| Blocked by websites | Rotate user agents, use proxies, respect robots.txt |
| Memory issues | Process in smaller batches, use `--end` parameter |

### **Debug Mode**
Enable debug logging to see detailed information:
```bash
python phone_extractor.py --log-level DEBUG
```

### **Check Logs**
Logs are saved to `logs/extraction_YYYY-MM-DD.log` with details on:
- Successful extractions
- Failed attempts with error reasons
- Performance metrics
- Configuration used

## **🔄 Update & Maintenance**

### **Regular Updates Required**
1. **User-Agent Strings**: Update periodically
2. **Phone Patterns**: Add new formats as they emerge
3. **Website Selectors**: Some sites change their HTML structure

### **To Update:**
```bash
# Update dependencies
pip install --upgrade -r requirements.txt

# Check for new patterns in patterns/ directory
```

## **🤝 Contributing**

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Add tests if applicable
5. Submit a pull request

### **Areas for Contribution:**
- Additional phone number patterns for different regions
- Improved CSS selectors for common website structures
- Additional output formats (CSV, JSON, Database)
- GUI interface
- Cloud deployment scripts

## **📄 License**

This project is for educational and legitimate business purposes. Users are responsible for complying with all applicable laws and website terms of service.

## **📞 Support**

For issues and questions:
1. Check the [Troubleshooting](#troubleshooting) section
2. Review closed issues in the repository
3. Create a new issue with:
   - Error message
   - Excel file sample (without sensitive data)
   - Steps to reproduce

## **🔗 Related Tools**

- **BeautifulSoup4**: HTML parsing library
- **Requests**: HTTP library for Python
- **Pandas**: Data manipulation library
- **Openpyxl**: Excel file handling
- **Selenium**: For JavaScript-heavy websites (alternative)

## **📊 Sample Report Output**

After processing, you'll see a report like:
```
============================================================
EXTRACTION REPORT
============================================================
Total companies: 500
Companies with website: 480
Companies with phone number: 385
Success rate: 80.2%

Phone sources:
  Website: 320
  Original: 65
  No website: 20
  Error: 75
  No phone found: 20
```

---

**⚠️ Disclaimer**: Use this tool responsibly. Only scrape websites that allow it in their robots.txt and terms of service. Respect rate limits and do not overload servers. The authors are not responsible for misuse of this tool.
