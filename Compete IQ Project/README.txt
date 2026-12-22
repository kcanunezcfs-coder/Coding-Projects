Compete IQ Project
==================

Description:
A collection of 17 Python web scrapers created for competitive product documentation research. The scripts collect relevant product datasheets, manuals, brochures, and catalogues from manufacturer websites and generate organized download records and Excel summaries.

How to Run:
1. Open the directory where the scraper files and Asset Product List (1).xlsx are located.
2. Make sure Python 3 is installed.
3. Open a terminal or Command Prompt in the project directory.
4. Install the required Python libraries:
   python -m pip install pandas openpyxl requests beautifulsoup4 playwright urllib3 langdetect pypdf
5. Install the Playwright Chromium browser:
   python -m playwright install chromium
6. Review the Excel input file and output folder settings in the scraper you want to run. Several scrapers expect "Asset Product List.xlsx"; Lenze, Siemens, and WEG expect "Asset Product List(3).xlsx". Rename a copy of the workbook or adjust the configured path accordingly.
7. Choose the manufacturer you want to process from the list below and run its script, for example:
   python abb_scraper.py
8. If the script has a TEST_LIMIT setting, begin with a small test and change the limit according to the script's instructions when ready to process the remaining products.
9. Wait for the scraper to complete, then check its configured download folder, Excel results file, and any error log.

Company Scripts:
1. ABB                - abb_scraper.py
2. Danfoss            - danfoss.py
3. Schneider Electric - schneider.py
4. Inovance           - inovance.py
5. INVT               - invt.py
6. Siemens            - siemens.py
7. Delta              - delta.py
8. Fuji Electric      - fuji.py
9. KEB                - keb.py
10. Lenze             - lenze.py
11. WEG               - weg.py
12. Beckhoff          - beckhoff.py
13. Mitsubishi        - mitsubishi.py
14. Rockwell          - rockwell2.py
15. Yaskawa           - yaskawa.py
16. Bosch Rexroth     - bosch.py
17. SEW-Eurodrive     - sew.py

Important Notes:
- Some scripts contain Windows-specific paths. Update them to match your computer before running.
- Manufacturer websites may change, block automated requests, or require permissions. Respect their terms, access controls, and rate limits.
- Use only datasets and documents you are authorized to access or share. Never commit private API keys, credentials, or confidential company data.
- These are historical, company-specific scripts; successful downloads depend on the current websites.
