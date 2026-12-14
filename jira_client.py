"""
Jira Cloud client using the current search endpoint.

Atlassian removed GET /rest/api/3/search; issues are now searched with
/rest/api/3/search/jql, which pages with nextPageToken instead of startAt.
"""
import time

import requests

RETRY_STATUS = {429, 502, 503, 504}


class JiraClient:
    def __init__(self, base_url: str, email: str, token: str, session: requests.Session | None = None, timeout: int = 30):
        self.base = base_url.rstrip("/")
        self.session = session or requests.Session()
        self.session.auth = (email, token)
        self.session.headers.update({"Accept": "application/json"})
        self.timeout = timeout

    def _get(self, endpoint: str, params: dict, attempts: int = 4) -> dict:
        url = f"{self.base}/rest/api/3/{endpoint}"
        for attempt in range(attempts):
            response = self.session.get(url, params=params, timeout=self.timeout)
            if response.status_code in RETRY_STATUS and attempt < attempts - 1:
                # Respect Jira's rate limiting; fall back to exponential backoff
                time.sleep(float(response.headers.get("Retry-After", 2 ** attempt)))
                continue
            response.raise_for_status()
            return response.json()
        raise RuntimeError("unreachable")

    def myself(self) -> dict:
        """The authenticated user. Fails with 401 on bad credentials, which a search does not:
        Jira runs it as an anonymous user and returns no issues."""
        return self._get("myself", {})

    def search_issues(self, jql: str, fields: list, page_size: int = 100) -> list:
        """All issues matching a JQL query."""
        issues, token = [], None
        while True:
            params = {"jql": jql, "fields": ",".join(fields), "maxResults": page_size}
            if token:
                params["nextPageToken"] = token
            page = self._get("search/jql", params)
            issues.extend(page.get("issues", []))
            token = page.get("nextPageToken")
            if page.get("isLast", True) or not token:
                return issues
