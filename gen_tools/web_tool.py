import json
import os
import re
import time
import random
from pathlib import Path
from urllib.parse import urlparse
from urllib.request import urlretrieve, Request, urlopen
from urllib.error import URLError, HTTPError


_WEB_CACHE = {}


def _human_size(n: int) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024: return f"{n:.1f} {unit}"
        n /= 1024
    return f"{n:.1f} TB"


def _clean_html_text(html: str) -> str:
    text = re.sub(r"<style[^>]*>.*?</style>", "", html, flags=re.DOTALL)
    text = re.sub(r"<script[^>]*>.*?</script>", "", text, flags=re.DOTALL)
    text = re.sub(r"<[^>]+>", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text[:50000]


def _cache_key(prefix: str, *args) -> str:
    return f"{prefix}:{':'.join(str(a) for a in args)}"


def _fetch_with_retry(req, timeout, max_retries=3, backoff=1.5):
    """Fetch a URL with exponential backoff retry on transient errors."""
    last_error = None
    for attempt in range(max_retries):
        try:
            return urlopen(req, timeout=timeout), None
        except HTTPError as e:
            # 4xx errors (except 429) are not retriable
            if e.code < 500 and e.code != 429:
                return None, e
            last_error = e
        except URLError as e:
            last_error = e
        except Exception as e:
            last_error = e
        if attempt < max_retries - 1:
            wait = backoff ** attempt + random.uniform(0, 0.5)
            time.sleep(wait)
    return None, last_error


def fetch_url(params: dict) -> dict:
    url = params.get("url")
    if not url: return {"success": False, "error": "url parameter is required."}

    method = params.get("method", "GET").upper()
    default_headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"}
    headers = {**default_headers, **params.get("headers", {})}
    body = params.get("body")
    timeout = params.get("timeout", 30)
    download = params.get("download", False)
    output_filename = params.get("filename")
    encoding = params.get("encoding", "utf-8")
    extract = params.get("extract", False)
    use_cache = params.get("use_cache", True)
    max_retries = params.get("retries", 3)

    ck = _cache_key("fetch", url, method, str(body)) if use_cache else None
    if ck and ck in _WEB_CACHE:
        return {**_WEB_CACHE[ck], "_cached": True}

    try:
        req = Request(url, method=method, headers=headers)
        if body and method in ("POST", "PUT", "PATCH"):
            if isinstance(body, str): req.data = body.encode(encoding)
            elif isinstance(body, dict):
                req.data = json.dumps(body).encode(encoding)
                if "Content-Type" not in headers:
                    req.add_header("Content-Type", "application/json")

        if download:
            # For downloads, try requests library first if available, fallback to urlretrieve with retry
            try:
                import requests as reqs
                for attempt in range(max_retries):
                    try:
                        r = reqs.get(url, headers=headers, timeout=timeout, stream=True)
                        r.raise_for_status()
                        break
                    except Exception:
                        if attempt < max_retries - 1:
                            time.sleep(1.5 ** attempt)
                        else:
                            raise
                parsed = urlparse(url)
                out = output_filename or Path(parsed.path).name or "download"
                if not Path(out).suffix: out += ".bin"
                with open(out, "wb") as f:
                    for chunk in r.iter_content(chunk_size=8192):
                        f.write(chunk)
                stat = os.stat(out)
                result = {"success": True, "path": out, "filename": Path(out).name, "size_bytes": stat.st_size, "size_human": _human_size(stat.st_size), "source_url": url}
                if ck: _WEB_CACHE[ck] = result
                return result
            except ImportError:
                parsed = urlparse(url)
                out = output_filename or Path(parsed.path).name or "download"
                if not Path(out).suffix: out += ".bin"
                urlretrieve(url, out)
                stat = os.stat(out)
                result = {"success": True, "path": out, "filename": Path(out).name, "size_bytes": stat.st_size, "size_human": _human_size(stat.st_size), "source_url": url}
                if ck: _WEB_CACHE[ck] = result
                return result

        resp, err = _fetch_with_retry(req, timeout, max_retries=max_retries)
        if err:
            if isinstance(err, HTTPError):
                return {"success": False, "error": f"HTTP {err.code}: {err.reason}", "status_code": err.code}
            return {"success": False, "error": f"URL error: {err.reason}"}

        raw = resp.read()
        content_type = resp.headers.get("Content-Type", "")
        status = resp.status

        result = {"success": True, "status_code": status, "content_type": content_type, "source_url": url}

        if extract and "text/html" in content_type:
            try:
                import trafilatura
                html_str = raw.decode(encoding, errors="replace")
                extracted = trafilatura.extract(html_str, include_links=True, include_tables=True, include_images=True, output_format="markdown") or ""
                content_text = extracted if extracted.strip() else _clean_html_text(html_str)
                result["extracted"] = True
                result["content_text"] = content_text
                if output_filename:
                    with open(output_filename, "w", encoding=encoding) as f:
                        f.write(content_text)
                    result["path"] = output_filename
            except ImportError:
                result["note"] = "trafilatura not installed; use fallback extraction"
                html_str = raw.decode(encoding, errors="replace")
                result["content_text"] = _clean_html_text(html_str)
                if output_filename:
                    with open(output_filename, "w", encoding=encoding) as f:
                        f.write(result["content_text"])
                    result["path"] = output_filename
        elif "application/json" in content_type:
            result["data"] = json.loads(raw.decode(encoding))
            result["content_text"] = json.dumps(result["data"], indent=2)
        else:
            result["content_text"] = raw.decode(encoding, errors="replace")
            if output_filename:
                with open(output_filename, "w", encoding=encoding) as f:
                    f.write(result["content_text"])
                result["path"] = output_filename

        if ck: _WEB_CACHE[ck] = result
        return result

    except HTTPError as e:
        return {"success": False, "error": f"HTTP {e.code}: {e.reason}", "status_code": e.code}
    except URLError as e:
        return {"success": False, "error": f"URL error: {e.reason}"}
    except Exception as e:
        return {"success": False, "error": str(e)}


def fetch_json(params: dict) -> dict:
    merged = {**params, "headers": {**params.get("headers", {}), "Accept": "application/json"}}
    r = fetch_url(merged)
    if r.get("success") and r.get("data"): return r
    if r.get("success") and r.get("content_text"):
        try: r["data"] = json.loads(r["content_text"])
        except json.JSONDecodeError: return {"success": False, "error": "Response was not valid JSON"}
    return r


def web_search(params: dict) -> dict:
    query = params.get("query")
    if not query: return {"success": False, "error": "query is required."}

    max_results = min(params.get("max_results", 8), 20)
    region = params.get("region", "wt-wt")
    safesearch = params.get("safesearch", "moderate")
    timelimit = params.get("timelimit")
    use_cache = params.get("use_cache", True)

    ck = _cache_key("search", query, str(max_results), str(timelimit)) if use_cache else None
    if ck and ck in _WEB_CACHE:
        return {**_WEB_CACHE[ck], "_cached": True}

    try:
        from ddgs import DDGS
    except ImportError:
        try:
            from duckduckgo_search import DDGS
        except ImportError:
            return {"success": False, "error": "ddgs required. pip install ddgs"}

    try:
        results = []
        kw = {"max_results": max_results, "region": region, "safesearch": safesearch}
        if timelimit: kw["timelimit"] = timelimit
        for r in DDGS().text(query, **kw):
            results.append({
                "title": r.get("title", ""),
                "href": r.get("href", ""),
                "body": r.get("body", ""),
            })
        result = {"success": True, "query": query, "total": len(results), "results": results}
        if ck: _WEB_CACHE[ck] = result
        return result
    except Exception as e:
        return {"success": False, "error": f"Search failed: {e}"}


def web_extract(params: dict) -> dict:
    url = params.get("url")
    if not url: return {"success": False, "error": "url is required."}

    output_filename = params.get("filename")
    include_tables = params.get("include_tables", True)
    include_links = params.get("include_links", True)
    include_images = params.get("include_images", False)
    output_format = params.get("output_format", "markdown")
    use_cache = params.get("use_cache", True)

    ck = _cache_key("extract", url, output_format) if use_cache else None
    if ck and ck in _WEB_CACHE:
        c = _WEB_CACHE[ck]
        fn = output_filename
        if fn and c.get("content_text"):
            with open(fn, "w", encoding="utf-8") as f:
                f.write(c["content_text"])
        return {**c, "_cached": True}

    try:
        import trafilatura
    except ImportError:
        return {"success": False, "error": "trafilatura required. pip install trafilatura"}

    try:
        downloaded = trafilatura.fetch_url(url)
        if not downloaded:
            return {"success": False, "error": f"Failed to download {url}"}

        extracted = trafilatura.extract(
            downloaded,
            output_format=output_format,
            include_tables=include_tables,
            include_links=include_links,
            include_images=include_images,
            include_formatting=True,
        )
        if not extracted:
            return {"success": False, "error": f"No content could be extracted from {url}"}

        content_text = extracted.strip()
        metadata = trafilatura.basics(downloaded) if hasattr(trafilatura, "basics") else {}

        result = {
            "success": True,
            "source_url": url,
            "title": metadata.get("title", ""),
            "author": metadata.get("author", ""),
            "date": metadata.get("date", ""),
            "content_text": content_text,
            "content_length": len(content_text),
            "format": output_format,
        }

        if output_filename:
            with open(output_filename, "w", encoding="utf-8") as f:
                f.write(content_text)
            result["path"] = output_filename

        if ck: _WEB_CACHE[ck] = result
        return result

    except Exception as e:
        return {"success": False, "error": f"Extraction failed: {e}"}


def web_research(params: dict) -> dict:
    """Multi-query search + optional content extraction. 
    Accepts a list of queries or a single query string.
    Searches each query, deduplicates URLs, and optionally extracts content from each.
    """
    queries = params.get("queries", params.get("query"))
    if isinstance(queries, str):
        queries = [queries]
    if not queries or not isinstance(queries, list):
        return {"success": False, "error": "queries (list of strings) is required."}

    max_results = min(params.get("max_results", 5), 10)
    extract = params.get("extract", True)
    output_format = params.get("output_format", "markdown")
    use_cache = params.get("use_cache", True)

    seen_urls = set()
    compiled = []

    for q in queries:
        sr = web_search({"query": q, "max_results": max_results, "use_cache": use_cache})
        if not sr["success"]:
            continue
        for item in sr["results"]:
            url = item.get("href", "")
            if url in seen_urls:
                continue
            seen_urls.add(url)
            entry = {
                "query": q,
                "title": item.get("title", ""),
                "url": url,
                "snippet": item.get("body", ""),
            }
            if extract and url:
                er = web_extract({"url": url, "output_format": output_format, "use_cache": use_cache})
                if er["success"]:
                    entry["extracted"] = True
                    entry["content_text"] = er.get("content_text", "")[:10000]
                    entry["extract_title"] = er.get("title", "")
                    entry["extract_author"] = er.get("author", "")
                else:
                    entry["extracted"] = False
                    entry["extract_error"] = er.get("error", "")
            compiled.append(entry)

    return {
        "success": True,
        "queries": queries,
        "total": len(compiled),
        "results": compiled,
    }
