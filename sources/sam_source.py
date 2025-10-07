import requests
from datetime import datetime, timedelta

class SAMSource:
    name = "SAM.gov"
    api_key = "SAM-1739e70b-5dca-4ef0-b3ae-368a0fd2cab9"  # New key with 89-day validity

    def fetch(self, days_back, limit, posted_from=None, posted_to=None):
        if not posted_from:
            posted_from = (datetime.now() - timedelta(days=days_back)).strftime("%m/%d/%Y")
        if not posted_to:
            posted_to = datetime.now().strftime("%m/%d/%Y")
        url = f"https://api.sam.gov/prod/opportunities/v2/search?api_key={self.api_key}&postedFrom={posted_from}&postedTo={posted_to}&limit={limit}&ptype=o&q=opportunity&noticeType=COMBINE"
        try:
            response = requests.get(url, timeout=30)
            response.raise_for_status()
            data = response.json()
            print(f"SAM.gov response status: {response.status_code}, total records: {data.get('totalRecords', 0)}, full response: {data}")  # Enhanced debug log
            return data.get("data", [])  # v2 response uses 'data' key
        except requests.exceptions.HTTPError as e:
            if response.status_code == 404:
                raise Exception(f"404 Not Found: Check endpoint or parameters - {e}")
            elif response.status_code == 400:
                raise Exception(f"400 Bad Request: {e} - Verify postedFrom and postedTo parameters")
            elif response.status_code == 429:
                raise Exception(f"Rate limit exceeded (429): {e}")
            elif response.status_code == 500:
                raise Exception(f"Server error (500): {e} - Try again later or check API key")
            else:
                raise Exception(f"HTTP error ({response.status_code}): {e}")
        except Exception as e:
            raise Exception(f"Request failed: {e}")