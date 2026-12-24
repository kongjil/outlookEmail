(function () {
  const REQUEST_TIMEOUT_MS = 15000;
  const cachedCsrfTokens = new Map();

  function trimUrl(serverUrl) {
    return String(serverUrl || '').trim().replace(/\/+$/, '');
  }

  function getCachedCsrf(serverUrl) {
    return cachedCsrfTokens.get(trimUrl(serverUrl)) || '';
  }

  function setCachedCsrf(serverUrl, token) {
    const key = trimUrl(serverUrl);
    if (!key) return;
    if (token) {
      cachedCsrfTokens.set(key, String(token));
    } else {
      cachedCsrfTokens.delete(key);
    }
  }

  function extractErrorMessage(payload, fallback = '请求失败') {
    if (!payload) return fallback;
    if (typeof payload.error === 'string' && payload.error.trim()) {
      return payload.error;
    }
    if (payload.error && typeof payload.error === 'object') {
      if (typeof payload.error.message === 'string' && payload.error.message.trim()) {
        return payload.error.message;
      }
      if (typeof payload.error.details === 'string' && payload.error.details.trim()) {
        return payload.error.details;
      }
    }
    if (typeof payload.message === 'string' && payload.message.trim()) {
      return payload.message;
    }
    return fallback;
  }

  function buildOriginPattern(serverUrl) {
    const parsed = new URL(serverUrl);
    return `${parsed.protocol}//${parsed.host}/*`;
  }

  function isInsecureRemoteHttpUrl(serverUrl) {
    const raw = trimUrl(serverUrl);
    if (!raw) return false;
    try {
      const parsed = new URL(raw);
      if (parsed.protocol !== 'http:') return false;
      const host = String(parsed.hostname || '').toLowerCase();
      return !['localhost', '127.0.0.1', '::1', '[::1]', '0.0.0.0'].includes(host);
    } catch {
      return false;
    }
  }

  function requestPermission(permissions) {
    if (typeof chrome === 'undefined' || !chrome.permissions || typeof chrome.permissions.request !== 'function') {
      return Promise.resolve(true);
    }
    return new Promise((resolve) => {
      try {
        chrome.permissions.request(permissions, (granted) => {
          if (chrome.runtime && chrome.runtime.lastError) {
            resolve(false);
            return;
          }
          resolve(granted === true);
        });
      } catch {
        resolve(false);
      }
    });
  }

  function containsPermission(permissions) {
    if (typeof chrome === 'undefined' || !chrome.permissions || typeof chrome.permissions.contains !== 'function') {
      return Promise.resolve(true);
    }
    return new Promise((resolve) => {
      try {
        chrome.permissions.contains(permissions, (granted) => {
          if (chrome.runtime && chrome.runtime.lastError) {
            resolve(false);
            return;
          }
          resolve(granted === true);
        });
      } catch {
        resolve(false);
      }
    });
  }

  async function ensureHostPermission(serverUrl) {
    const origin = buildOriginPattern(serverUrl);
    const permissions = { origins: [origin] };
    if (await containsPermission(permissions)) {
      return true;
    }
    return requestPermission(permissions);
  }

  async function fetchRaw(url, options = {}) {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), options.timeoutMs || REQUEST_TIMEOUT_MS);
    const requestOptions = {
      ...options,
      credentials: 'include',
      signal: controller.signal,
    };
    delete requestOptions.timeoutMs;

    try {
      return await fetch(url, requestOptions);
    } finally {
      clearTimeout(timer);
    }
  }

  async function fetchJson(url, options = {}) {
    const { allowFailurePayload = false, ...rawOptions } = options || {};
    const response = await fetchRaw(url, rawOptions);
    let payload = null;
    try {
      payload = await response.json();
    } catch {
      payload = null;
    }

    if (!response.ok) {
      const message = extractErrorMessage(payload, `HTTP ${response.status}`);
      const error = new Error(message);
      error.status = response.status;
      error.payload = payload;
      throw error;
    }
    if (!allowFailurePayload && payload && payload.success === false) {
      const error = new Error(extractErrorMessage(payload, '操作失败'));
      error.status = response.status;
      error.payload = payload;
      throw error;
    }
    return payload;
  }

  async function fetchText(url, options = {}) {
    const response = await fetchRaw(url, options);
    const text = await response.text();
    const contentType = String(response.headers?.get?.('content-type') || '').toLowerCase();
    if (!response.ok) {
      let payload = null;
      try {
        payload = JSON.parse(text);
      } catch {
        payload = null;
      }
      const message = extractErrorMessage(payload, `HTTP ${response.status}`);
      const error = new Error(message);
      error.status = response.status;
      error.payload = payload;
      throw error;
    }
    if (contentType.includes('application/json')) {
      let payload = null;
      try {
        payload = JSON.parse(text);
      } catch {
        payload = null;
      }
      if (payload && payload.success === false) {
        const error = new Error(extractErrorMessage(payload, '操作失败'));
        error.status = response.status;
        error.payload = payload;
        throw error;
      }
    }
    return text;
  }

  function friendlyError(error) {
    if (error && error.name === 'AbortError') {
      return '请求超时，请检查服务地址或网络';
    }
    if (error instanceof TypeError && /fetch/i.test(error.message)) {
      return '无法连接服务端，请检查地址和浏览器权限';
    }
    return (error && error.message) || '未知错误';
  }

  function isMissingExtensionLogin(error) {
    if (error && Number(error.status) === 404) {
      return true;
    }
    const message = String((error && error.message) || '').toLowerCase();
    return message.includes('404 not found') || message.includes('not found on the server');
  }

  function waitForTabComplete(tabId, timeoutMs = 15000) {
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        chrome.tabs.onUpdated.removeListener(onUpdated);
        reject(new Error('登录页加载超时'));
      }, timeoutMs);

      function onUpdated(updatedTabId, changeInfo) {
        if (updatedTabId !== tabId || changeInfo.status !== 'complete') {
          return;
        }
        clearTimeout(timer);
        chrome.tabs.onUpdated.removeListener(onUpdated);
        resolve();
      }

      chrome.tabs.onUpdated.addListener(onUpdated);
    });
  }

  async function loginForLaunch(config, nextPath = '/') {
    const serverUrl = trimUrl(config.serverUrl);
    const password = String(config.password || '');
    if (!serverUrl) {
      throw new Error('请先填写服务地址');
    }
    if (!password) {
      throw new Error('请先填写登录密码');
    }

    const granted = await ensureHostPermission(serverUrl);
    if (!granted) {
      throw new Error('需要允许访问服务地址后才能继续');
    }

    const payload = await fetchJson(`${serverUrl}/api/extension/login`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        password,
        next: nextPath || '/',
      }),
    });

    if (!payload || payload.success === false || !payload.launch_url) {
      throw new Error((payload && (payload.error || payload.message)) || '登录失败');
    }

    const launchUrl = new URL(payload.launch_url, serverUrl).href;
    let token = String(payload.token || '').trim();
    if (!token) {
      const match = String(payload.launch_url || '').match(/\/extension-login\/([^/?#]+)/);
      if (match) {
        token = decodeURIComponent(match[1]);
      }
    }
    return {
      launchUrl,
      token,
      expiresIn: payload.expires_in || 60,
    };
  }

  async function loginWithPasswordSession(config) {
    const serverUrl = trimUrl(config.serverUrl);
    const password = String(config.password || '');
    if (!serverUrl || !password) {
      throw new Error('请先填写服务地址和登录密码');
    }

    const granted = await ensureHostPermission(serverUrl);
    if (!granted) {
      throw new Error('需要允许访问服务地址后才能继续');
    }

    const payload = await fetchJson(`${serverUrl}/login`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ password }),
    });

    if (!payload || payload.success !== true) {
      throw new Error((payload && (payload.error || payload.message)) || '登录失败');
    }
    return true;
  }

  async function openConsole(config, nextPath = '/') {
    try {
      const result = await loginForLaunch(config, nextPath);
      await chrome.tabs.create({ url: result.launchUrl });
      return result;
    } catch (error) {
      if (!isMissingExtensionLogin(error)) {
        throw error;
      }
      return openConsoleWithLoginPage(config, nextPath);
    }
  }

  async function getEmbeddedConsoleUrl(config, nextPath = '/') {
    const serverUrl = trimUrl(config.serverUrl);
    try {
      const result = await loginForLaunch(config, nextPath);
      return result.launchUrl;
    } catch (error) {
      if (!isMissingExtensionLogin(error)) {
        throw error;
      }
      await loginWithPasswordSession(config);
      return `${serverUrl}${nextPath || '/'}`;
    }
  }

  async function openConsoleWithLoginPage(config, nextPath = '/') {
    const serverUrl = trimUrl(config.serverUrl);
    const password = String(config.password || '');
    if (!serverUrl || !password) {
      throw new Error('请先填写服务地址和登录密码');
    }

    const granted = await ensureHostPermission(serverUrl);
    if (!granted) {
      throw new Error('需要允许访问服务地址后才能继续');
    }

    const tab = await chrome.tabs.create({ url: `${serverUrl}/login`, active: true });
    if (!tab || !tab.id) {
      throw new Error('无法打开登录页');
    }

    await waitForTabComplete(tab.id);
    const results = await chrome.scripting.executeScript({
      target: { tabId: tab.id },
      args: [password, nextPath || '/'],
      func: async (loginPassword, targetPath) => {
        function showLoginError(message) {
          const errorMessage = document.getElementById('errorMessage');
          if (errorMessage) {
            errorMessage.textContent = message;
            errorMessage.classList.add('show');
          }
        }

        try {
          const response = await fetch('/login', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ password: loginPassword }),
          });
          const data = await response.json();
          if (!data || data.success !== true) {
            const message = (data && (data.error || data.message)) || '登录失败';
            showLoginError(message);
            return { success: false, error: message };
          }
          window.location.href = targetPath || '/';
          return { success: true };
        } catch (err) {
          const message = (err && err.message) || '登录失败';
          showLoginError(message);
          return { success: false, error: message };
        }
      },
    });

    const result = results && results[0] ? results[0].result : null;
    if (!result || result.success !== true) {
      throw new Error((result && result.error) || '登录失败');
    }
    return { fallback: 'login-page' };
  }

  async function getCsrfToken(config) {
    const serverUrl = trimUrl(config.serverUrl);
    const payload = await fetchJson(`${serverUrl}/api/csrf-token`, {
      method: 'GET',
      headers: { Accept: 'application/json' },
    });
    const token = payload && payload.csrf_token ? payload.csrf_token : '';
    setCachedCsrf(serverUrl, token);
    return token;
  }

  async function ensureSession(config, { forceRefresh = false } = {}) {
    const serverUrl = trimUrl(config.serverUrl);
    if (!serverUrl) {
      throw new Error('请先填写服务地址');
    }

    const granted = await ensureHostPermission(serverUrl);
    if (!granted) {
      throw new Error('需要允许访问服务地址后才能继续');
    }

    if (!forceRefresh) {
      try {
        const existingToken = getCachedCsrf(serverUrl);
        if (existingToken) {
          return true;
        }
        await getCsrfToken(config);
        return true;
      } catch {
        setCachedCsrf(serverUrl, '');
      }
    } else {
      setCachedCsrf(serverUrl, '');
    }

    try {
      const launch = await loginForLaunch(config, '/');
      let loggedInViaPost = false;
      if (launch.token) {
        try {
          const postResp = await fetchRaw(`${serverUrl}/extension-login`, {
            method: 'POST',
            headers: {
              Accept: 'application/json',
              'Content-Type': 'application/json',
            },
            body: JSON.stringify({ token: launch.token }),
          });
          loggedInViaPost = postResp.ok;
        } catch {
          loggedInViaPost = false;
        }
      }
      if (!loggedInViaPost) {
        await fetchRaw(launch.launchUrl, { method: 'GET' });
      }
      await getCsrfToken(config);
      return true;
    } catch (error) {
      setCachedCsrf(serverUrl, '');
      if (!isMissingExtensionLogin(error)) {
        throw error;
      }
    }

    await loginWithPasswordSession(config);
    await getCsrfToken(config);
    return true;
  }

  function shouldRetryWithFreshSession(error, normalizedPath) {
    if (!error) return false;
    if (error.payload && error.payload.csrf_error === true) return true;
    if (/csrf/i.test(String(error.message || ''))) return true;
    if (Number(error.status) === 401 && normalizedPath !== '/api/export/verify') {
      return true;
    }
    return false;
  }

  async function logoutSession(config) {
    const serverUrl = trimUrl(config.serverUrl);
    if (!serverUrl) {
      throw new Error('请先填写服务地址');
    }
    const granted = await ensureHostPermission(serverUrl);
    if (!granted) {
      throw new Error('需要允许访问服务地址后才能继续');
    }
    let token = getCachedCsrf(serverUrl);
    if (!token) {
      try {
        token = await getCsrfToken(config);
      } catch {
        token = '';
      }
    }
    const headers = {
      Accept: 'application/json',
      'Content-Type': 'application/json',
    };
    if (token) {
      headers['X-CSRFToken'] = token;
    }
    try {
      await fetchRaw(`${serverUrl}/logout`, {
        method: 'POST',
        headers,
        body: JSON.stringify({}),
      });
    } finally {
      setCachedCsrf(serverUrl, '');
    }
    return true;
  }

  async function apiRequest(config, path, options = {}) {
    const serverUrl = trimUrl(config.serverUrl);
    const method = String(options.method || 'GET').toUpperCase();
    const normalizedPath = String(path || '').startsWith('/') ? path : `/${path}`;
    let body = options.body;
    const baseHeaders = { Accept: 'application/json', ...(options.headers || {}) };

    if (body && typeof body !== 'string') {
      baseHeaders['Content-Type'] = 'application/json';
      body = JSON.stringify(body);
    }

    for (let attempt = 0; attempt < 2; attempt += 1) {
      await ensureSession(config, { forceRefresh: attempt > 0 });
      const headers = { ...baseHeaders };
      const csrfToken = getCachedCsrf(serverUrl);
      if (method !== 'GET' && method !== 'HEAD' && csrfToken) {
        headers['X-CSRFToken'] = csrfToken;
      }
      try {
        return await fetchJson(`${serverUrl}${normalizedPath}`, {
          method,
          headers,
          body,
          timeoutMs: options.timeoutMs,
          allowFailurePayload: options.allowFailurePayload,
        });
      } catch (error) {
        if (attempt === 0 && shouldRetryWithFreshSession(error, normalizedPath)) {
          setCachedCsrf(serverUrl, '');
          continue;
        }
        throw error;
      }
    }
    return null;
  }

  async function apiTextRequest(config, path, options = {}) {
    const serverUrl = trimUrl(config.serverUrl);
    const method = String(options.method || 'GET').toUpperCase();
    const normalizedPath = String(path || '').startsWith('/') ? path : `/${path}`;
    let body = options.body;
    const baseHeaders = { ...(options.headers || {}) };

    if (body && typeof body !== 'string') {
      baseHeaders['Content-Type'] = 'application/json';
      body = JSON.stringify(body);
    }

    for (let attempt = 0; attempt < 2; attempt += 1) {
      await ensureSession(config, { forceRefresh: attempt > 0 });
      const headers = { ...baseHeaders };
      const csrfToken = getCachedCsrf(serverUrl);
      if (method !== 'GET' && method !== 'HEAD' && csrfToken) {
        headers['X-CSRFToken'] = csrfToken;
      }
      try {
        return await fetchText(`${serverUrl}${normalizedPath}`, {
          method,
          headers,
          body,
          timeoutMs: options.timeoutMs,
        });
      } catch (error) {
        if (attempt === 0 && shouldRetryWithFreshSession(error, normalizedPath)) {
          setCachedCsrf(serverUrl, '');
          continue;
        }
        throw error;
      }
    }
    return '';
  }

  async function apiStreamRequest(config, path, onEvent, options = {}) {
    const serverUrl = trimUrl(config.serverUrl);
    const method = String(options.method || 'GET').toUpperCase();
    const normalizedPath = String(path || '').startsWith('/') ? path : `/${path}`;
    let body = options.body;
    const baseHeaders = { ...(options.headers || {}) };

    if (body && typeof body !== 'string') {
      baseHeaders['Content-Type'] = 'application/json';
      body = JSON.stringify(body);
    }

    let response = null;
    for (let attempt = 0; attempt < 2; attempt += 1) {
      await ensureSession(config, { forceRefresh: attempt > 0 });
      const headers = { ...baseHeaders };
      const csrfToken = getCachedCsrf(serverUrl);
      if (method !== 'GET' && method !== 'HEAD' && csrfToken) {
        headers['X-CSRFToken'] = csrfToken;
      }
      response = await fetchRaw(`${serverUrl}${normalizedPath}`, {
        method,
        headers,
        body,
        timeoutMs: options.timeoutMs || 10 * 60 * 1000,
      });

      if (!response.ok) {
        const text = await response.text();
        let payload = null;
        try {
          payload = JSON.parse(text);
        } catch {
          payload = null;
        }
        const message = extractErrorMessage(payload, `HTTP ${response.status}`);
        const error = new Error(message);
        error.status = response.status;
        error.payload = payload;
        if (attempt === 0 && shouldRetryWithFreshSession(error, normalizedPath)) {
          setCachedCsrf(serverUrl, '');
          continue;
        }
        throw error;
      }
      break;
    }

    function emitBlock(block) {
      const dataLines = block
        .split(/\r?\n/)
        .filter((line) => line.startsWith('data:'))
        .map((line) => line.slice(5).trimStart());
      if (!dataLines.length) return;
      const rawData = dataLines.join('\n').trim();
      if (!rawData) return;
      try {
        onEvent(JSON.parse(rawData));
      } catch {
        onEvent({ type: 'message', message: rawData });
      }
    }

    if (!response.body || !response.body.getReader) {
      const text = await response.text();
      text.split(/\n\n+/).forEach(emitBlock);
      return true;
    }

    const reader = response.body.getReader();
    const decoder = new TextDecoder();
    let buffer = '';

    while (true) {
      const { done, value } = await reader.read();
      if (done) break;
      buffer += decoder.decode(value, { stream: true });
      const blocks = buffer.split(/\n\n+/);
      buffer = blocks.pop() || '';
      blocks.forEach(emitBlock);
    }

    buffer += decoder.decode();
    if (buffer.trim()) {
      emitBlock(buffer);
    }
    return true;
  }

  window.OutlookExtensionApi = {
    trimUrl,
    isInsecureRemoteHttpUrl,
    ensureHostPermission,
    loginForLaunch,
    loginWithPasswordSession,
    openConsole,
    openConsoleWithLoginPage,
    getEmbeddedConsoleUrl,
    getCsrfToken,
    ensureSession,
    logoutSession,
    apiRequest,
    apiTextRequest,
    apiStreamRequest,
    friendlyError,
    extractErrorMessage,
    isMissingExtensionLogin,
  };
})();
