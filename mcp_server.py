"""
FastMCP server exposing Salesforce-focused tools for meeting analysis.
"""
import json
import logging
import os
import argparse
import asyncio
from pathlib import Path
from datetime import datetime, timezone
from typing import Dict, List, Optional

from fastmcp import FastMCP
from fastmcp.resources.types import FileResource
from azure.identity import DefaultAzureCredential, get_bearer_token_provider
from openai import AzureOpenAI

logger = logging.getLogger(__name__)

# Ensure logs show up in console when running MCP directly
if not logging.getLogger().handlers:
    logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")

mcp = FastMCP("salesforce-meeting-tools")

_WIDGET_PATH = Path(__file__).resolve().parent / "ui" / "widget" / "portfolio-radar.html"
mcp.add_resource(
    FileResource(
        uri="ui://widget/portfolio-radar.html",
        path=_WIDGET_PATH,
        mime_type="text/html+skybridge",
        meta={
            "openai/widgetCSP": {
                "connect_domains": [],
                "resource_domains": []
            }
        },
    )
)


def _load_local_settings_env():
    """Load Azure Functions local.settings.json Values into environment for local MCP runs."""
    try:
        base_dir = os.path.dirname(os.path.abspath(__file__))
        # Load from env/.env.local and .env if python-dotenv is available
        try:
            from dotenv import load_dotenv
            env_local = Path(base_dir) / "env" / ".env.local"
            if env_local.exists():
                load_dotenv(env_local)
            load_dotenv()
        except Exception:
            pass
        settings_path = os.path.join(base_dir, "local.settings.json")
        if not os.path.exists(settings_path):
            logger.warning("⚠ local.settings.json not found for MCP server")
            return
        with open(settings_path, "r", encoding="utf-8-sig") as f:
            data = json.load(f)
        values = (data or {}).get("Values", {})
        for key, value in values.items():
            if key and not os.environ.get(key):
                os.environ[key] = str(value)
        logger.info(f"✓ MCP env loaded from local.settings.json")
        logger.info(f"✓ SALESFORCE_DOMAIN={os.environ.get('SALESFORCE_DOMAIN')}")
    except Exception as e:
        logger.warning(f"⚠ Could not load local.settings.json: {e}")


_load_local_settings_env()


def _get_aoai_settings():
    return (
        os.environ.get("AZURE_OPENAI_ENDPOINT"),
        os.environ.get("SECRET_AZURE_OPENAI_API_KEY") or os.environ.get("AZURE_OPENAI_API_KEY"),
        os.environ.get("AZURE_OPENAI_DEPLOYMENT")
    )


def _create_aoai_client(azure_endpoint: str, api_key: Optional[str]):
    auth_mode = (os.getenv("AZURE_OPENAI_AUTH") or "auto").lower()
    force_aad = auth_mode in {"aad", "entra", "msi", "managedidentity"}

    # Prefer Entra ID token auth for local dev (keys may be disabled by policy)
    credential = DefaultAzureCredential()
    try:
        credential.get_token("https://cognitiveservices.azure.com/.default")
        token_provider = get_bearer_token_provider(
            credential,
            "https://cognitiveservices.azure.com/.default"
        )
        return AzureOpenAI(
            api_version="2024-02-01",
            azure_endpoint=azure_endpoint,
            azure_ad_token_provider=token_provider
        )
    except Exception:
        if api_key and not force_aad:
            return AzureOpenAI(
                api_key=api_key,
                api_version="2024-02-01",
                azure_endpoint=azure_endpoint
            )
        raise


def _parse_dt(value: Optional[str]) -> Optional[datetime]:
    if not value:
        return None
    if isinstance(value, datetime):
        return value
    try:
        if isinstance(value, str):
            v = value.strip()
            if v.endswith("Z"):
                v = v.replace("Z", "+00:00")

            # Normalize timezone offsets like +0000 or -0700 to +00:00
            import re
            tz_match = re.match(r"^(.*)([+-]\d{4})$", v)
            if tz_match:
                base, tz = tz_match.group(1), tz_match.group(2)
                v = f"{base}{tz[:3]}:{tz[3:]}"

            try:
                return datetime.fromisoformat(v)
            except Exception:
                # Fallback to common Salesforce formats
                try:
                    return datetime.strptime(v, "%Y-%m-%dT%H:%M:%S.%f%z")
                except Exception:
                    try:
                        return datetime.strptime(v, "%Y-%m-%dT%H:%M:%S%z")
                    except Exception:
                        # Last resort: parse without tz and assume UTC
                        try:
                            dt = datetime.strptime(v, "%Y-%m-%dT%H:%M:%S.%f")
                        except Exception:
                            dt = datetime.strptime(v, "%Y-%m-%dT%H:%M:%S")
                        return dt.replace(tzinfo=timezone.utc)
    except Exception:
        return None


def _bucket_key(dt: datetime, granularity: str) -> str:
    if granularity == "day":
        return dt.strftime("%Y-%m-%d")
    if granularity == "week":
        year, week, _ = dt.isocalendar()
        return f"{year}-W{week:02d}"
    if granularity == "month":
        return dt.strftime("%Y-%m")
    return dt.strftime("%Y-%m-%d")


def _parse_analysis(description: Optional[str]) -> Optional[dict]:
    if not description:
        return None
    try:
        return json.loads(description)
    except Exception:
        # Attempt to extract JSON object from description text
        try:
            start = description.find("{")
            end = description.rfind("}")
            if start >= 0 and end > start:
                return json.loads(description[start:end + 1])
        except Exception:
            return None
    return None


def _load_events(start_date: Optional[str], end_date: Optional[str], limit: int) -> List[dict]:
    from salesforce_client import salesforce_client
    return salesforce_client.list_events_with_analysis(
        start_date=start_date,
        end_date=end_date,
        limit=limit
    )


def _extract_meeting_insight(analysis: dict) -> dict:
    return analysis.get("meeting_insight", {}) if isinstance(analysis, dict) else {}


def _extract_products(analysis: dict) -> list:
    return analysis.get("discussed_products_funds", []) if isinstance(analysis, dict) else []


@mcp.tool()
def get_meeting_sentiment_trend(
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
    granularity: str = "month",
    limit: int = 200
) -> List[Dict]:
    """Return trend of overall meeting sentiment (Positive/Neutral/Negative) over time."""
    events = _load_events(start_date, end_date, limit)
    buckets: Dict[str, Dict] = {}

    for ev in events:
        analysis = _parse_analysis(ev.get("Description"))
        if not analysis:
            continue
        insight = _extract_meeting_insight(analysis)
        sentiment = (insight.get("sentiment") or {}).get("overall")
        if not sentiment:
            continue
        dt = _parse_dt(ev.get("StartDateTime")) or _parse_dt(ev.get("EndDateTime")) or datetime.now(timezone.utc)
        key = _bucket_key(dt, granularity)
        bucket = buckets.setdefault(key, {"bucket": key, "total": 0, "Positive": 0, "Neutral": 0, "Negative": 0})
        bucket["total"] += 1
        if sentiment in bucket:
            bucket[sentiment] += 1

    results = sorted(buckets.values(), key=lambda x: x["bucket"])
    for r in results:
        r["dominant"] = max(["Positive", "Neutral", "Negative"], key=lambda k: r.get(k, 0)) if r["total"] else None
    return results


@mcp.tool()
def get_meeting_sentiment_segment_trend(
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
    granularity: str = "month",
    limit: int = 200
) -> List[Dict]:
    """Return trend of positive/neutral/negative percentages over time."""
    events = _load_events(start_date, end_date, limit)
    buckets: Dict[str, Dict] = {}

    for ev in events:
        analysis = _parse_analysis(ev.get("Description"))
        if not analysis:
            continue
        insight = _extract_meeting_insight(analysis)
        sentiment = insight.get("sentiment") or {}
        if not sentiment:
            continue
        dt = _parse_dt(ev.get("StartDateTime")) or _parse_dt(ev.get("EndDateTime")) or datetime.now(timezone.utc)
        key = _bucket_key(dt, granularity)
        bucket = buckets.setdefault(key, {"bucket": key, "count": 0, "positive": 0.0, "neutral": 0.0, "negative": 0.0})
        bucket["count"] += 1
        bucket["positive"] += float(sentiment.get("positive_percentage", 0) or 0)
        bucket["neutral"] += float(sentiment.get("neutral_percentage", 0) or 0)
        bucket["negative"] += float(sentiment.get("negative_percentage", 0) or 0)

    results = []
    for key in sorted(buckets.keys()):
        b = buckets[key]
        count = b["count"] or 1
        results.append({
            "bucket": key,
            "avg_positive": round(b["positive"] / count, 2),
            "avg_neutral": round(b["neutral"] / count, 2),
            "avg_negative": round(b["negative"] / count, 2),
            "meetings": b["count"]
        })
    return results


@mcp.tool()
def get_number_products_trend(
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
    granularity: str = "month",
    limit: int = 200
) -> List[Dict]:
    """Return trend of how many products/funds were discussed per meeting over time."""
    events = _load_events(start_date, end_date, limit)
    buckets: Dict[str, Dict] = {}

    for ev in events:
        analysis = _parse_analysis(ev.get("Description"))
        if not analysis:
            continue
        products = _extract_products(analysis)
        dt = _parse_dt(ev.get("StartDateTime")) or _parse_dt(ev.get("EndDateTime")) or datetime.now(timezone.utc)
        key = _bucket_key(dt, granularity)
        bucket = buckets.setdefault(key, {"bucket": key, "meetings": 0, "products": 0})
        bucket["meetings"] += 1
        bucket["products"] += len(products)

    results = []
    for key in sorted(buckets.keys()):
        b = buckets[key]
        avg = round(b["products"] / b["meetings"], 2) if b["meetings"] else 0
        results.append({
            "bucket": key,
            "meetings": b["meetings"],
            "total_products": b["products"],
            "avg_products_per_meeting": avg
        })
    return results


@mcp.tool()
def get_product_detail(
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
    limit: int = 200,
    top_n: int = 50
) -> List[Dict]:
    """Return products by mentions with classification levels."""
    events = _load_events(start_date, end_date, limit)
    agg: Dict[str, Dict] = {}

    for ev in events:
        analysis = _parse_analysis(ev.get("Description"))
        if not analysis:
            continue
        products = _extract_products(analysis)
        for p in products:
            name = (p.get("product") or "").strip()
            if not name:
                continue
            key = name.lower()
            item = agg.setdefault(key, {
                "product": name,
                "mentions": 0,
                "asset_class": "",
                "level_1": "",
                "level_2": "",
                "level_3": "",
                "level_4": "",
                "level_5": ""
            })
            item["mentions"] += 1
            for field in ["asset_class", "level_1", "level_2", "level_3", "level_4", "level_5"]:
                if not item[field] and p.get(field):
                    item[field] = p.get(field)

    results = sorted(agg.values(), key=lambda x: x["mentions"], reverse=True)
    return results[:top_n]


@mcp.tool()
def get_product_trend(
    product: str,
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
    granularity: str = "month",
    limit: int = 200
) -> List[Dict]:
    """Return trend of mentions for a specific product over time."""
    if not product:
        return []
    product_key = product.strip().lower()
    events = _load_events(start_date, end_date, limit)
    buckets: Dict[str, Dict] = {}

    for ev in events:
        analysis = _parse_analysis(ev.get("Description"))
        if not analysis:
            continue
        products = _extract_products(analysis)
        if not any((p.get("product") or "").strip().lower() == product_key for p in products):
            continue
        dt = _parse_dt(ev.get("StartDateTime")) or _parse_dt(ev.get("EndDateTime")) or datetime.now(timezone.utc)
        key = _bucket_key(dt, granularity)
        bucket = buckets.setdefault(key, {"bucket": key, "mentions": 0})
        bucket["mentions"] += 1

    return sorted(buckets.values(), key=lambda x: x["bucket"])


@mcp.tool(
    annotations={"readOnlyHint": True},
    meta={
        "openai/outputTemplate": "ui://widget/portfolio-radar.html",
        "openai/toolInvocation/invoking": "Loading portfolio radar…",
        "openai/toolInvocation/invoked": "Portfolio radar ready."
    }
)
def get_insight(
    product: Optional[str] = None,
    asset_class: Optional[str] = None,
    level_1: Optional[str] = None,
    level_2: Optional[str] = None,
    level_3: Optional[str] = None,
    level_4: Optional[str] = None,
    level_5: Optional[str] = None,
    sentiment: Optional[str] = None,
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
    limit: int = 200
) -> Dict:
    """Return filtered insights across meetings and products. Uses Azure OpenAI when available."""
    events = _load_events(start_date, end_date, limit)
    matches = []

    for ev in events:
        analysis = _parse_analysis(ev.get("Description"))
        if not analysis:
            continue
        insight = _extract_meeting_insight(analysis)
        products = _extract_products(analysis)

        # Filter by meeting sentiment if provided
        if sentiment:
            overall = (insight.get("sentiment") or {}).get("overall")
            if overall and overall.lower() != sentiment.lower():
                continue

        # Filter products by criteria if provided
        if any([product, asset_class, level_1, level_2, level_3, level_4, level_5]):
            def _match(p: dict) -> bool:
                if product and (p.get("product") or "").lower() != product.lower():
                    return False
                if asset_class and (p.get("asset_class") or "").lower() != asset_class.lower():
                    return False
                if level_1 and (p.get("level_1") or "").lower() != level_1.lower():
                    return False
                if level_2 and (p.get("level_2") or "").lower() != level_2.lower():
                    return False
                if level_3 and (p.get("level_3") or "").lower() != level_3.lower():
                    return False
                if level_4 and (p.get("level_4") or "").lower() != level_4.lower():
                    return False
                if level_5 and (p.get("level_5") or "").lower() != level_5.lower():
                    return False
                return True

            filtered_products = [p for p in products if _match(p)]
            if not filtered_products:
                continue
        else:
            filtered_products = products

        matches.append({
            "event_id": ev.get("Id"),
            "subject": ev.get("Subject"),
            "start": ev.get("StartDateTime"),
            "summary": insight.get("summary"),
            "sentiment": insight.get("sentiment"),
            "products": filtered_products
        })

    # Build a lightweight summary
    total_meetings = len(matches)
    total_products = sum(len(m.get("products") or []) for m in matches)
    summary = {
        "total_meetings": total_meetings,
        "total_products": total_products
    }

    # Aggregate sentiment and products for dashboard
    sentiment_counts = {"Positive": 0, "Neutral": 0, "Negative": 0}
    split_totals = {"positive": 0.0, "neutral": 0.0, "negative": 0.0}
    product_agg: Dict[str, Dict] = {}
    asset_class_counts: Dict[str, int] = {}
    timeline: Dict[str, Dict] = {}
    product_trends: Dict[str, Dict[str, int]] = {}

    for m in matches:
        s = (m.get("sentiment") or {})
        overall = s.get("overall")
        if overall in sentiment_counts:
            sentiment_counts[overall] += 1
        split_totals["positive"] += float(s.get("positive_percentage", 0) or 0)
        split_totals["neutral"] += float(s.get("neutral_percentage", 0) or 0)
        split_totals["negative"] += float(s.get("negative_percentage", 0) or 0)

        # Timeline bucket
        start_val = m.get("start")
        dt = _parse_dt(start_val)
        if dt is None and isinstance(start_val, str) and len(start_val) >= 10:
            bkey = start_val[:10]
        else:
            dt = dt or datetime.now(timezone.utc)
            bkey = _bucket_key(dt, "day")
        t = timeline.setdefault(bkey, {"bucket": bkey, "count": 0, "positive": 0.0, "neutral": 0.0, "negative": 0.0})
        t["count"] += 1
        t["positive"] += float(s.get("positive_percentage", 0) or 0)
        t["neutral"] += float(s.get("neutral_percentage", 0) or 0)
        t["negative"] += float(s.get("negative_percentage", 0) or 0)

        for p in (m.get("products") or []):
            name = (p.get("product") or "").strip()
            if not name:
                continue
            key = name.lower()
            item = product_agg.setdefault(key, {
                "product": name,
                "mentions": 0,
                "asset_class": p.get("asset_class", ""),
                "level_1": p.get("level_1", ""),
                "level_5": p.get("level_5", ""),
                "sentiment_counts": {"Positive": 0, "Neutral": 0, "Negative": 0}
            })
            item["mentions"] += 1
            if not item.get("asset_class") and p.get("asset_class"):
                item["asset_class"] = p.get("asset_class")
            if not item.get("level_1") and p.get("level_1"):
                item["level_1"] = p.get("level_1")
            if not item.get("level_5") and p.get("level_5"):
                item["level_5"] = p.get("level_5")

            # Per-product sentiment aggregation
            p_sent = (p.get("sentiment") or {})
            p_overall = p_sent.get("overall")
            if p_overall in item["sentiment_counts"]:
                item["sentiment_counts"][p_overall] += 1

            # Per-product mention trend (daily)
            tkey = _bucket_key(dt or datetime.now(timezone.utc), "day")
            trend = product_trends.setdefault(key, {})
            trend[tkey] = trend.get(tkey, 0) + 1

            ac = (p.get("asset_class") or "").strip()
            if ac:
                asset_class_counts[ac] = asset_class_counts.get(ac, 0) + 1

    avg_split = {
        "positive": round(split_totals["positive"] / total_meetings, 2) if total_meetings else 0.0,
        "neutral": round(split_totals["neutral"] / total_meetings, 2) if total_meetings else 0.0,
        "negative": round(split_totals["negative"] / total_meetings, 2) if total_meetings else 0.0
    }

    timeline_series = []
    for key in sorted(timeline.keys()):
        t = timeline[key]
        count = t["count"] or 1
        timeline_series.append({
            "bucket": key,
            "avg_positive": round(t["positive"] / count, 2),
            "avg_neutral": round(t["neutral"] / count, 2),
            "avg_negative": round(t["negative"] / count, 2),
            "meetings": t["count"]
        })

    start_debug = []
    for m in matches:
        if m.get("start"):
            start_debug.append(m.get("start"))
    start_debug = sorted(set(start_debug))[:10]

    # Enrich products with sentiment split and trend series
    for key, item in product_agg.items():
        counts = item.get("sentiment_counts") or {}
        total = sum(counts.values()) or 0
        if total:
            item["sentiment_split"] = {
                "positive": round((counts.get("Positive", 0) / total) * 100, 2),
                "neutral": round((counts.get("Neutral", 0) / total) * 100, 2),
                "negative": round((counts.get("Negative", 0) / total) * 100, 2)
            }
            item["dominant_sentiment"] = max(["Positive", "Neutral", "Negative"], key=lambda k: counts.get(k, 0))
        else:
            item["sentiment_split"] = {"positive": 0.0, "neutral": 0.0, "negative": 0.0}
            item["dominant_sentiment"] = "Neutral"

        trend_series = []
        for bucket in sorted((product_trends.get(key) or {}).keys()):
            trend_series.append({"bucket": bucket, "mentions": product_trends[key][bucket]})
        item["mentions_trend"] = trend_series

    top_products = sorted(product_agg.values(), key=lambda x: x["mentions"], reverse=True)[:5]

    # Optional Azure OpenAI insight generation
    insight_text = None
    AZURE_OPENAI_ENDPOINT, AZURE_OPENAI_API_KEY, AZURE_OPENAI_DEPLOYMENT = _get_aoai_settings()
    if AZURE_OPENAI_ENDPOINT and AZURE_OPENAI_DEPLOYMENT and total_meetings > 0:
        try:
            from openai import AzureOpenAI
            client = _create_aoai_client(AZURE_OPENAI_ENDPOINT, AZURE_OPENAI_API_KEY)
            system_text = (
                "You are a senior investment insights analyst supporting fund and product managers "
                "at a top UK asset manager. Use the meeting summaries, sentiment (overall and split), "
                "product mentions, and asset class/level taxonomy to extract meaningful, actionable insights. "
                "Be specific, avoid generic statements, and ground insights in the provided data. "
                "Highlight demand signals, risks, positioning themes, sentiment shifts, and product narratives. "
                "If evidence is thin, say so explicitly and avoid speculation. "
                "Return the insight as concise Markdown with headings and bullet lists."
            )
            prompt = {
                "filters": {
                    "product": product,
                    "asset_class": asset_class,
                    "level_1": level_1,
                    "level_2": level_2,
                    "level_3": level_3,
                    "level_4": level_4,
                    "level_5": level_5,
                    "sentiment": sentiment,
                    "start_date": start_date,
                    "end_date": end_date
                },
                "summary": summary,
                "meetings": matches[:50]
            }
            response = client.chat.completions.create(
                model=AZURE_OPENAI_DEPLOYMENT,
                messages=[
                    {"role": "system", "content": system_text},
                    {
                        "role": "user",
                        "content": (
                            "Produce a concise but rich insight report (max ~10 bullets) tailored to UK "
                            "fund and product managers. Structure: 1) Key sentiment signals (overall + split), "
                            "2) Product and asset-class themes, 3) Notable risks/concerns, 4) Opportunities/next actions. "
                            "Reference specific products and levels when relevant.\n\n"
                            + json.dumps(prompt)
                        )
                    }
                ],
                max_completion_tokens=1200,
                timeout=20
            )
            raw_content = None
            try:
                raw_content = response.choices[0].message.content
            except Exception:
                raw_content = None

            def _extract_content(value):
                if value is None:
                    return ""
                if isinstance(value, str):
                    return value
                if isinstance(value, list):
                    parts = []
                    for item in value:
                        if isinstance(item, str):
                            parts.append(item)
                        elif isinstance(item, dict):
                            text = item.get("text") or item.get("content")
                            if text:
                                parts.append(str(text))
                    return "\n".join(parts)
                if isinstance(value, dict):
                    return str(value.get("text") or value.get("content") or "")
                return str(value)

            extracted = _extract_content(raw_content)
            if extracted and extracted.strip():
                insight_text = extracted.strip()
            else:
                logger.warning("⚠ OpenAI insight generation returned empty content")
                try:
                    logger.warning(f"⚠ OpenAI raw response (truncated): {str(response)[:800]}")
                except Exception:
                    pass
        except Exception as e:
            logger.warning(f"⚠ OpenAI insight generation failed: {e}")

    # Fallback insight summary if AI insight is unavailable
    if not insight_text:
        if total_meetings == 0:
            insight_text = (
                "No analyzed meetings found in Salesforce. Ensure the Event Description contains analysis JSON "
                "and that the meeting approvals completed successfully."
            )
        else:
            dominant = max(sentiment_counts, key=lambda k: sentiment_counts.get(k, 0)) if sentiment_counts else "Neutral"
            top_products_text = ", ".join([
                f"{p.get('product')} ({p.get('mentions')})"
                for p in top_products if p.get("product")
            ]) or "None"
            top_asset_classes = sorted(asset_class_counts.items(), key=lambda x: x[1], reverse=True)[:3]
            asset_text = ", ".join([f"{name} ({count})" for name, count in top_asset_classes]) or "None"
            insight_lines = [
                f"• Meetings analyzed: {total_meetings} across {summary.get('total_products', 0)} products.",
                f"• Sentiment split (avg): {avg_split.get('positive', 0)}% positive / {avg_split.get('neutral', 0)}% neutral / {avg_split.get('negative', 0)}% negative; dominant: {dominant}.",
                f"• Top products by mention: {top_products_text}.",
                f"• Asset-class focus: {asset_text}.",
            ]
            insight_text = "\n".join(insight_lines)

    return {
        "summary": summary,
        "insight": insight_text,
        "matches": matches,
        "dashboard": {
            "sentiment_counts": sentiment_counts,
            "avg_sentiment_split": avg_split,
            "top_products": top_products,
            "asset_class_counts": asset_class_counts,
            "timeline": timeline_series,
            "timeline_debug": sorted(timeline.keys()),
            "start_debug": start_debug
        }
    }


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Salesforce MCP server")
    parser.add_argument("--http", action="store_true", help="Run MCP server over HTTP")
    parser.add_argument("--host", default="127.0.0.1", help="HTTP host (default: 127.0.0.1)")
    parser.add_argument("--port", type=int, default=7072, help="HTTP port (default: 7072)")
    parser.add_argument("--path", default="/mcp", help="HTTP path (default: /mcp)")
    parser.add_argument("--transport", default="sse", choices=["http", "streamable-http", "sse"], help="HTTP transport (default: sse)")
    args = parser.parse_args()

    if args.http:
        asyncio.run(
            mcp.run_http_async(
                host=args.host,
                port=args.port,
                path=args.path,
                transport=args.transport
            )
        )
    else:
        mcp.run()
