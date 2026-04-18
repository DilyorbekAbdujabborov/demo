const BASE_URL = "https://api.itstudy.uz";

class HttpError extends Error {
  constructor(message, statusCode, details = null) {
    super(message);
    this.statusCode = statusCode;
    this.details = details;
  }
}

const MAX_RETRIES = 3;
const INITIAL_DELAY = 1000;

async function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

async function request(method, path, accessToken, body = null, options = {}) {
  const headers = {
    accept: options.accept || "application/json",
    "accept-language": "uz-Latn-UZ",
    origin: "https://itstudy.uz",
    priority: "u=1, i",
    referer: "https://itstudy.uz/",
    "sec-ch-ua": "\"Chromium\";v=\"146\", \"Not-A.Brand\";v=\"24\", \"Google Chrome\";v=\"146\"",
    "sec-ch-ua-mobile": "?0",
    "sec-ch-ua-platform": "\"Linux\"",
    "sec-fetch-dest": "empty",
    "sec-fetch-mode": "cors",
    "sec-fetch-site": "same-site",
    "user-agent": "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/146.0.0.0 Safari/537.36",
  };

  if (accessToken) {
    headers.authorization = `Bearer ${accessToken}`;
  }

  if (body && options.contentType !== false) {
    headers["content-type"] = options.contentType || "application/json";
  }

  const fetchOptions = {
    method,
    headers,
    credentials: options.credentials || "include",
    mode: options.mode || "cors",
    referrer: options.referrer || "https://itstudy.uz/",
  };

  if (body) {
    fetchOptions.body = headers["content-type"] === "application/json" ? JSON.stringify(body) : body;
  }

  let lastError;

  for (let attempt = 1; attempt <= MAX_RETRIES; attempt++) {
    try {
      const response = await fetch(`${BASE_URL}${path}`, fetchOptions);

      if (response.status === 204) {
        return null;
      }

      const contentType = response.headers.get("content-type") || "";
      
      if (contentType.includes("application/octet-stream") || contentType.includes("application/pdf")) {
        return { _binary: true, status: response.status };
      }

      const text = await response.text();
      let data = null;

      try {
        data = text ? JSON.parse(text) : null;
      } catch {
        data = text;
      }

      if (!response.ok) {
        throw new HttpError(
          data?.message || `HTTP ${response.status}`,
          response.status,
          data
        );
      }

      return data;

    } catch (err) {
      lastError = err;

      if (err instanceof HttpError) {
        if (err.statusCode >= 400 && err.statusCode < 500 && err.statusCode !== 429) {
          throw err;
        }
      }

      if (attempt < MAX_RETRIES) {
        const delay = INITIAL_DELAY * Math.pow(2, attempt - 1);
        console.log(`[http] Retry ${attempt}/${MAX_RETRIES} for ${method} ${path} after ${delay}ms (${err.message})`);
        await sleep(delay);
      }
    }
  }

  throw lastError;
}

module.exports = { HttpError, request, BASE_URL };
