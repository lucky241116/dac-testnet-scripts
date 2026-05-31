from __future__ import annotations

import re
import time
import os
from typing import Any

import requests


class XAuth:
    TWITTER_AUTHORITY = "twitter.com"
    TWITTER_ORIGIN = "https://twitter.com"
    TWITTER_API_BASE = "https://twitter.com/i/api/2"
    USER_AGENT = (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
    )
    AUTHORIZATION = os.getenv("X_WEB_AUTHORIZATION", "")
    MAX_RETRIES = 3
    RETRY_INTERVAL = 1
    ACCOUNT_STATE = {
        32: "Bad Token",
        64: "SUSPENDED",
        141: "SUSPENDED",
        326: "LOCKED",
    }

    def __init__(self, auth_token: str, proxies: dict[str, str] | None = None):
        if not auth_token:
            raise ValueError("auth_token 不能为空")
        if not self.AUTHORIZATION:
            raise ValueError("请先通过环境变量 X_WEB_AUTHORIZATION 配置 X Web Bearer")
        self.auth_token = auth_token
        self.session = self._create_session(proxies=proxies)
        self.session2 = self._create_session(include_twitter_headers=False, proxies=proxies)

    def _create_session(
        self,
        include_twitter_headers: bool = True,
        proxies: dict[str, str] | None = None,
    ) -> requests.Session:
        session = requests.Session()
        headers = {"user-agent": self.USER_AGENT}
        if include_twitter_headers:
            headers.update(
                {
                    "authority": self.TWITTER_AUTHORITY,
                    "origin": self.TWITTER_ORIGIN,
                    "x-twitter-auth-type": "OAuth2Session",
                    "x-twitter-active-user": "yes",
                    "authorization": self.AUTHORIZATION,
                }
            )
        session.headers.update(headers)
        session.cookies.set("auth_token", self.auth_token)
        if proxies:
            session.proxies.update(proxies)
        return session

    def _request_with_retry(
        self,
        session: requests.Session,
        method: str,
        url: str,
        **kwargs: Any,
    ) -> requests.Response:
        last_response: requests.Response | None = None
        for attempt in range(self.MAX_RETRIES + 1):
            response = session.request(method, url, **kwargs)
            last_response = response
            if response.status_code != 429:
                return response
            if attempt == self.MAX_RETRIES:
                break
            time.sleep(self.RETRY_INTERVAL)
        if last_response is None:
            raise ValueError("请求失败，未收到响应")
        last_response.raise_for_status()
        return last_response

    @staticmethod
    def _extract_first(content: str, patterns: list[str]) -> str | None:
        for pattern in patterns:
            match = re.search(pattern, content)
            if match:
                value = match.group(1)
                if value:
                    return value
        return None

    def get_auth_code(self, params: dict[str, str], timeout: float | None = None) -> str:
        if not params:
            raise ValueError("授权参数不能为空")
        csrf_attempted = False
        for _ in range(2):
            response = self._request_with_retry(
                self.session,
                "GET",
                f"{self.TWITTER_API_BASE}/oauth2/authorize",
                params=params,
                timeout=timeout,
            )
            data = response.json()
            if data.get("code") == 353 and not csrf_attempted:
                ct0 = response.cookies.get("ct0") or self.session.cookies.get("ct0")
                if not ct0:
                    raise ValueError("未找到 ct0 cookie")
                self.session.headers["x-csrf-token"] = ct0
                csrf_attempted = True
                continue
            if "errors" in data and data["errors"]:
                error_code = data["errors"][0].get("code")
                if error_code in self.ACCOUNT_STATE:
                    raise ValueError(f"token 状态错误: {self.ACCOUNT_STATE[error_code]}")
            auth_code = data.get("auth_code")
            if not auth_code:
                raise ValueError("响应中未找到 auth_code")
            return auth_code
        raise ValueError("获取 auth_code 失败")

    def oauth2(self, params: dict[str, str], timeout: float | None = None) -> str:
        auth_code = self.get_auth_code(params, timeout=timeout)
        response = self._request_with_retry(
            self.session,
            "POST",
            f"{self.TWITTER_API_BASE}/oauth2/authorize",
            data={"approval": "true", "code": auth_code},
            timeout=timeout,
        )
        payload = response.json()
        if not isinstance(payload, dict) or not payload.get("redirect_uri"):
            raise ValueError("响应中未找到 redirect_uri")
        return auth_code
