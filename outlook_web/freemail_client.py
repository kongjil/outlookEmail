"""HTTP client speaking the Freemail (idinging/freemail v5.3.3 + domain-rotation) API."""

import re
from typing import Any, Dict, List, Optional
from urllib.parse import quote
import requests

_SAFE_PATH_ID_RE = re.compile(r'^[A-Za-z0-9._-]{1,256}$')


def _safe_path_id(value: Any, label: str = 'ID') -> str:
    text = str(value or '').strip()
    if not text or text in {'.', '..'} or not _SAFE_PATH_ID_RE.fullmatch(text):
        raise FreemailApiError(f'无效的 {label}', 400)
    return quote(text, safe='')


class FreemailApiError(RuntimeError):
    """Raised when a remote Freemail API request fails."""

    def __init__(self, message: str, status_code: int = 502):
        super().__init__(message)
        self.status_code = status_code


class FreemailClient:
    """Thin authenticated HTTP client for a Freemail Cloudflare Worker instance."""

    def __init__(self, base_url: str, admin_token: str, *, timeout: int = 20):
        self.base_url = str(base_url or '').strip().rstrip('/')
        self.admin_token = str(admin_token or '').strip()
        self.timeout = max(5, int(timeout or 20))
        if not self.base_url:
            raise FreemailApiError('Freemail 服务地址未配置', 400)
        if not self.admin_token:
            raise FreemailApiError('Freemail 管理员 Token 未配置', 400)

    def _headers(self, extra: Optional[Dict[str, str]] = None) -> Dict[str, str]:
        headers = {
            'Authorization': f'Bearer {self.admin_token}',
            'X-Admin-Token': self.admin_token,
            'Accept': 'application/json',
        }
        if extra:
            headers.update(extra)
        return headers

    def _request_json(
        self,
        method: str,
        path: str,
        *,
        params: Optional[Dict[str, Any]] = None,
        json_body: Any = None,
    ) -> Any:
        url = f'{self.base_url}{path}'
        headers = self._headers({'Content-Type': 'application/json'} if json_body is not None else None)
        try:
            resp = requests.request(
                method.upper(),
                url,
                headers=headers,
                params=params,
                json=json_body,
                timeout=self.timeout,
                allow_redirects=False,
            )
        except requests.Timeout as exc:
            raise FreemailApiError(f'连接 Freemail 超时（{self.timeout}s）', 504) from exc
        except requests.RequestException as exc:
            raise FreemailApiError(f'连接 Freemail 失败：{exc}', 502) from exc

        if 300 <= resp.status_code < 400:
            raise FreemailApiError(f'Freemail 接口返回非预期重定向（HTTP {resp.status_code}）', 502)

        if resp.status_code == 401:
            raise FreemailApiError('Freemail 管理员 Token 鉴权失败（401 Unauthorized）', 401)
        if resp.status_code == 403:
            raise FreemailApiError(f'Freemail 拒绝访问（403）：{resp.text[:200]}', 403)
        if resp.status_code == 404:
            raise FreemailApiError(f'Freemail 目标不存在（404）：{resp.text[:200]}', 404)
        if resp.status_code >= 400:
            msg = resp.text[:300].strip()
            try:
                err_json = resp.json()
                if isinstance(err_json, dict):
                    msg = str(err_json.get('error') or err_json.get('message') or msg)
            except Exception:
                pass
            raise FreemailApiError(f'Freemail 接口报错（HTTP {resp.status_code}）：{msg}', resp.status_code)

        try:
            return resp.json()
        except Exception as exc:
            raise FreemailApiError(f'Freemail 响应不是有效 JSON（HTTP {resp.status_code}）', 502) from exc

    def get_session(self) -> Dict[str, Any]:
        data = self._request_json('GET', '/api/session')
        return data if isinstance(data, dict) else {}

    def get_domains(self) -> List[str]:
        data = self._request_json('GET', '/api/domains')
        if isinstance(data, list):
            return [str(d).strip().lower() for d in data if str(d or '').strip()]
        if isinstance(data, dict) and isinstance(data.get('domains'), list):
            return [str(d).strip().lower() for d in data['domains'] if str(d or '').strip()]
        return []

    def get_quota(self) -> Dict[str, Any]:
        data = self._request_json('GET', '/api/user/quota')
        return data if isinstance(data, dict) else {}

    def list_mailboxes(
        self,
        *,
        page: int = 1,
        size: int = 200,
        domain: str = '',
        q: str = '',
    ) -> Dict[str, Any]:
        params: Dict[str, Any] = {
            'page': max(1, int(page or 1)),
            'size': max(1, min(500, int(size or 200))),
        }
        if domain:
            params['domain'] = str(domain).strip().lower()
        if q:
            params['q'] = str(q).strip()
        data = self._request_json('GET', '/api/mailboxes', params=params)
        if isinstance(data, dict):
            items = data.get('list') if isinstance(data.get('list'), list) else []
            total = int(data.get('total') or len(items))
            return {'list': items, 'total': total}
        if isinstance(data, list):
            return {'list': data, 'total': len(data)}
        return {'list': [], 'total': 0}

    def generate_random_mailbox(self, *, domain_index: int = 0, length: int = 0) -> Dict[str, Any]:
        params: Dict[str, Any] = {'domainIndex': max(0, int(domain_index or 0))}
        if length and int(length) > 0:
            params['length'] = int(length)
        data = self._request_json('GET', '/api/generate', params=params)
        return data if isinstance(data, dict) else {}

    def create_custom_mailbox(self, local: str, *, domain_index: int = 0) -> Dict[str, Any]:
        data = self._request_json(
            'POST',
            '/api/create',
            json_body={
                'local': str(local or '').strip().lower(),
                'domainIndex': max(0, int(domain_index or 0)),
            },
        )
        return data if isinstance(data, dict) else {}

    def generate_batch_all_domains(self, count_per_domain: int = 3) -> Dict[str, Any]:
        count = max(1, min(20, int(count_per_domain or 3)))
        data = self._request_json('POST', '/api/generate-batch', json_body={'countPerDomain': count})
        return data if isinstance(data, dict) else {}

    def delete_mailbox(self, address: str) -> Dict[str, Any]:
        data = self._request_json('DELETE', '/api/mailboxes', params={'address': str(address or '').strip().lower()})
        return data if isinstance(data, dict) else {'success': True}

    def batch_delete_mailboxes(self, addresses: List[str]) -> Dict[str, Any]:
        cleaned = [str(a or '').strip().lower() for a in addresses if str(a or '').strip()]
        if not cleaned:
            return {'success': True, 'success_count': 0, 'fail_count': 0, 'results': []}
        total_ok = 0
        total_fail = 0
        all_results: List[Any] = []
        for idx in range(0, len(cleaned), 100):
            chunk = cleaned[idx:idx + 100]
            res = self._request_json('POST', '/api/mailboxes/batch-delete', json_body={'addresses': chunk})
            if isinstance(res, dict):
                total_ok += int(res.get('success_count') or 0)
                total_fail += int(res.get('fail_count') or 0)
                if isinstance(res.get('results'), list):
                    all_results.extend(res['results'])
        return {'success': True, 'success_count': total_ok, 'fail_count': total_fail, 'results': all_results}

    def list_emails(self, mailbox: str, *, limit: int = 50) -> List[Dict[str, Any]]:
        safe_limit = max(1, min(50, int(limit or 20)))
        data = self._request_json(
            'GET',
            '/api/emails',
            params={'mailbox': str(mailbox or '').strip().lower(), 'limit': safe_limit},
        )
        return data if isinstance(data, list) else []

    def get_email_detail(self, message_id: Any) -> Dict[str, Any]:
        safe_id = _safe_path_id(message_id, '邮件 ID')
        data = self._request_json('GET', f'/api/email/{safe_id}')
        return data if isinstance(data, dict) else {}

    def download_raw_email(self, message_id: Any) -> Optional[str]:
        safe_id = _safe_path_id(message_id, '邮件 ID')
        url = f'{self.base_url}/api/email/{safe_id}/download'
        try:
            resp = requests.get(url, headers=self._headers(), timeout=self.timeout, allow_redirects=False)
        except requests.RequestException as exc:
            raise FreemailApiError(f'下载原始邮件失败：{exc}', 502) from exc
        if 300 <= resp.status_code < 400:
            raise FreemailApiError(f'下载原始邮件返回非预期重定向（HTTP {resp.status_code}）', 502)
        if resp.status_code == 404:
            return None
        if resp.status_code >= 400:
            raise FreemailApiError(f'下载原始邮件失败（HTTP {resp.status_code}）', resp.status_code)
        return resp.text

    def delete_email(self, message_id: Any) -> Dict[str, Any]:
        safe_id = _safe_path_id(message_id, '邮件 ID')
        data = self._request_json('DELETE', f'/api/email/{safe_id}')
        return data if isinstance(data, dict) else {'success': True}

    def clear_mailbox_emails(self, mailbox: str) -> Dict[str, Any]:
        data = self._request_json('DELETE', '/api/emails', params={'mailbox': str(mailbox or '').strip().lower()})
        return data if isinstance(data, dict) else {'success': True}

    # ---------- Domain Rotation & DNS Admin (konglingl/freemail) ----------

    def list_mail_domains(self) -> Dict[str, Any]:
        data = self._request_json('GET', '/api/admin/mail-domains')
        return data if isinstance(data, dict) else {'rootZone': '', 'items': []}

    def add_manual_mail_domain(self, domain: str) -> Dict[str, Any]:
        data = self._request_json('POST', '/api/admin/mail-domains/manual', json_body={'domain': str(domain or '').strip()})
        return data if isinstance(data, dict) else {}

    def rotate_random_domain(self) -> Dict[str, Any]:
        data = self._request_json('POST', '/api/admin/mail-domains/rotate-random', json_body={})
        return data if isinstance(data, dict) else {}

    def rotate_custom_domain(self, label: str) -> Dict[str, Any]:
        data = self._request_json('POST', '/api/admin/mail-domains/rotate-custom', json_body={'label': str(label or '').strip()})
        return data if isinstance(data, dict) else {}

    def restore_mail_domain_dns(self, domain: str, duration_minutes: int = 30) -> Dict[str, Any]:
        mins = max(1, min(1440, int(duration_minutes or 30)))
        data = self._request_json(
            'POST',
            '/api/admin/mail-domains/restore-dns',
            json_body={'domain': str(domain or '').strip().lower(), 'durationMinutes': mins},
        )
        return data if isinstance(data, dict) else {}

    def remove_mail_domain_dns(self, domain: str) -> Dict[str, Any]:
        data = self._request_json(
            'POST',
            '/api/admin/mail-domains/remove-dns',
            json_body={'domain': str(domain or '').strip().lower()},
        )
        return data if isinstance(data, dict) else {}

    # ---------- Multi-Provider Send & Sent History ----------

    def send_email(
        self,
        *,
        from_addr: str,
        to: Any,
        subject: str,
        text: str = '',
        html: str = '',
        from_name: str = '',
    ) -> Dict[str, Any]:
        payload: Dict[str, Any] = {
            'from': str(from_addr or '').strip().lower(),
            'to': to,
            'subject': str(subject or ''),
        }
        if from_name:
            payload['fromName'] = str(from_name).strip()
        if text:
            payload['text'] = str(text)
        if html:
            payload['html'] = str(html)
        data = self._request_json('POST', '/api/send', json_body=payload)
        return data if isinstance(data, dict) else {'success': True}

    def list_sent_emails(self, from_addr: str, *, limit: int = 20) -> List[Dict[str, Any]]:
        safe_limit = max(1, min(50, int(limit or 20)))
        data = self._request_json(
            'GET',
            '/api/sent',
            params={'from': str(from_addr or '').strip().lower(), 'limit': safe_limit},
        )
        return data if isinstance(data, list) else []

    def get_sent_email_detail(self, sent_id: Any) -> Dict[str, Any]:
        safe_id = _safe_path_id(sent_id, '发件记录 ID')
        data = self._request_json('GET', f'/api/sent/{safe_id}')
        return data if isinstance(data, dict) else {}

    def delete_sent_email(self, sent_id: Any) -> Dict[str, Any]:
        safe_id = _safe_path_id(sent_id, '发件记录 ID')
        data = self._request_json('DELETE', f'/api/sent/{safe_id}')
        return data if isinstance(data, dict) else {'success': True}
