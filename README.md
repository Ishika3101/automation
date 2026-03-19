# Strategy Intern Automation Assignment

## Overview
This automation extracts the latest available revenue from operations of companies, assigns tiers based on revenue bands, and enriches contact information with LinkedIn profile URLs, work emails via Hunter.io API, and current job titles extracted from Google search snippets.

## Setup and Usage

1. Place the input Excel file `companies.xlsx` in the folder `strategy/input/`.
2. Ensure Python 3.x is installed with required packages:
pip install pandas requests beautifulsoup4 google-search-results
3. Insert your API keys for SerpAPI and Hunter.io in `automation.py`:
4. Run the script:
python automation.py
5. Output files `output.xlsx` and `output.json` will be generated in the project root.

## Approach

- Company revenues are fetched automatically by querying Google using SerpAPI, extracting revenue data from search snippets.
- Tiers are assigned using predefined revenue ranges (Appendix A).
- Contacts are enriched automatically by fetching LinkedIn URLs through Google search, work emails using Hunter.io, and extracting job titles from search snippets.
- Domains are generated from company names when missing to assist email retrieval.

## Limitations

- Job titles are extracted from publicly available snippets and may be incomplete or show "Unknown" due to data availability and privacy restrictions.
- LinkedIn profile scraping beyond snippets is restricted; hence, job titles have limited accuracy.
- API rate limits may affect data completeness.
- Improvements could involve licensed API access or manual validation.

## Output Files

- `output.xlsx` contains two sheets:
- `PartA_Companies`: Company data, revenue, and tier assignments.
- `PartB_Contacts`: Contact data enriched with LinkedIn URLs, emails, and job titles.
- `output.json`: Structured JSON representation of the above data.

## Contact

For questions or clarifications, contact [Your Name] at [your_email@example.com].
