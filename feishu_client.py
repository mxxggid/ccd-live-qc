import json
import ssl
import time
import urllib.parse
import urllib.request


class FeishuError(RuntimeError):
    pass


class FeishuClient:
    def __init__(self, app_id, app_secret, app_token, table_id):
        self.app_id = app_id
        self.app_secret = app_secret
        self.app_token = app_token
        self.table_id = table_id
        self._tenant_token = None
        self._token_expire_at = 0
        self._opener = urllib.request.build_opener(
            urllib.request.ProxyHandler({}),
            urllib.request.HTTPSHandler(context=ssl._create_unverified_context()),
        )

    def request(self, method, path, payload=None, query=None, auth=True):
        if query:
            path = f"{path}?{urllib.parse.urlencode(query)}"
        url = "https://open.feishu.cn/open-apis" + path
        data = None
        headers = {
            "Content-Type": "application/json; charset=utf-8",
            "User-Agent": "LiveQC/1.0",
        }
        if payload is not None:
            data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        if auth:
            headers["Authorization"] = f"Bearer {self.tenant_access_token()}"

        req = urllib.request.Request(url, data=data, headers=headers, method=method)
        with self._opener.open(req, timeout=20) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
        body = json.loads(raw)
        if body.get("code", 0) != 0:
            raise FeishuError(f"Feishu API error {body.get('code')}: {body.get('msg')}")
        return body

    def tenant_access_token(self):
        if self._tenant_token and time.time() < self._token_expire_at - 120:
            return self._tenant_token
        url = "https://open.feishu.cn/open-apis/auth/v3/tenant_access_token/internal"
        payload = {"app_id": self.app_id, "app_secret": self.app_secret}
        req = urllib.request.Request(
            url,
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json; charset=utf-8"},
            method="POST",
        )
        with self._opener.open(req, timeout=20) as resp:
            body = json.loads(resp.read().decode("utf-8", errors="replace"))
        if body.get("code", 0) != 0:
            raise FeishuError(f"tenant_access_token error {body.get('code')}: {body.get('msg')}")
        self._tenant_token = body["tenant_access_token"]
        self._token_expire_at = time.time() + int(body.get("expire", 7200))
        return self._tenant_token

    def list_records(self, page_size=500):
        records = []
        page_token = None
        while True:
            query = {"page_size": page_size}
            if page_token:
                query["page_token"] = page_token
            body = self.request(
                "GET",
                f"/bitable/v1/apps/{self.app_token}/tables/{self.table_id}/records",
                query=query,
            )
            data = body.get("data") or {}
            records.extend(data.get("items") or [])
            if not data.get("has_more"):
                break
            page_token = data.get("page_token")
            if not page_token:
                break
        return records

    def update_record(self, record_id, fields):
        return self.request(
            "PUT",
            f"/bitable/v1/apps/{self.app_token}/tables/{self.table_id}/records/{record_id}",
            payload={"fields": fields},
        )
