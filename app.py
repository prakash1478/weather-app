#!/usr/bin/env python3
"""
Weather Agent: Open-Meteo + FreeNewsAPI.io -> Gmail. Standard library only (Python 3.8+).

SETUP (once)
  1. Turn on 2-Step Verification in your Google Account.
  2. Create an App Password: https://myaccount.google.com/apppasswords
  3. Get a FreeNewsAPI.io API key: https://freenewsapi.io/user/register.php
  4. Fill GMAIL_ADDRESS, GMAIL_APP_PASSWORD, RECEIVER_EMAIL, and
     FREENEWSAPI_KEY in the .env file. The report location and time are configured there too.

USAGE
  Run python app.py to send one report.
  Daily scheduling is configured only by .github/workflows/weather-email.yml.
  Use pythonw.exe app.py on Windows to send without a console window.
"""

import csv
import email
import html
import imaplib
import io
import json
import logging
import os
import re
import smtplib
import ssl
import sys
import time
import urllib.parse
import urllib.request
from email.header import decode_header, make_header
from email.message import EmailMessage
from email.utils import parseaddr

API_URL = "https://api.open-meteo.com/v1/forecast"
NEWS_API_URL = "https://api.freenewsapi.io/v1"
TAG = "weather-request"
DONE_LABEL = "weather-done"
LOGGER = logging.getLogger("weather_agent")

WEATHER_CODES = {
    0: "Clear sky", 1: "Mainly clear", 2: "Partly cloudy", 3: "Overcast",
    45: "Fog", 48: "Rime fog", 51: "Light drizzle", 53: "Drizzle",
    55: "Heavy drizzle", 56: "Freezing drizzle", 57: "Heavy freezing drizzle",
    61: "Light rain", 63: "Rain", 65: "Heavy rain", 66: "Freezing rain",
    67: "Heavy freezing rain", 71: "Light snow", 73: "Snow", 75: "Heavy snow",
    77: "Snow grains", 80: "Light showers", 81: "Showers", 82: "Violent showers",
    85: "Snow showers", 86: "Heavy snow showers", 95: "Thunderstorm",
    96: "Thunderstorm with hail", 99: "Severe thunderstorm with hail",
}


EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


def validate_email(address):
    """Validate a single email address and return its stripped form."""
    cleaned = address.strip()
    if not EMAIL_RE.fullmatch(cleaned):
        raise ValueError(f"Invalid email address: '{cleaned}'")
    return cleaned


def parse_recipients(raw):
    """Parse and validate a comma-separated list of receiver email addresses."""
    seen = []
    for part in raw.split(","):
        item = part.strip()
        if not item:
            continue
        addr = validate_email(item)
        if addr.lower() not in {x.lower() for x in seen}:
            seen.append(addr)
    if not seen:
        raise ValueError("At least one receiver email address is required.")
    return seen


def check_coords(lat, lon):
    lat, lon = float(lat), float(lon)
    if not (-90 <= lat <= 90 and -180 <= lon <= 180):
        raise ValueError("Latitude must be -90 to 90 and longitude -180 to 180.")
    return lat, lon


# ---------- Tool 1: get weather ----------
def fetch_weather(lat, lon):
    params = {
        "latitude": lat,
        "longitude": lon,
        "current": "temperature_2m,apparent_temperature,relative_humidity_2m,"
                   "precipitation,weather_code,wind_speed_10m",
        "daily": "weather_code,temperature_2m_max,temperature_2m_min,"
                 "precipitation_probability_max,uv_index_max,sunrise,sunset",
        "timezone": "auto",
        "forecast_days": 5,
    }
    url = f"{API_URL}?{urllib.parse.urlencode(params)}"
    with urllib.request.urlopen(url, timeout=20) as response:
        return json.load(response)


def load_env_file(path=None):
    """Load simple KEY=VALUE settings from .env without replacing process variables."""
    env_path = path or os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env")
    if not os.path.isfile(env_path):
        return
    with open(env_path, "r", encoding="utf-8") as env_file:
        for line in env_file:
            stripped = line.strip()
            if not stripped or stripped.startswith("#"):
                continue
            if stripped.startswith("export "):
                stripped = stripped[7:].lstrip()
            key, separator, value = stripped.partition("=")
            if not separator:
                continue
            key = key.strip()
            value = value.strip()
            if len(value) >= 2 and value[0] == value[-1] and value[0] in ("'", '"'):
                value = value[1:-1]
            if key and key not in os.environ:
                os.environ[key] = value


def fetch_news(api_key):
    """Fetch two Indian headlines and two recent international/world headlines."""
    headers = {"X-Api-Key": api_key, "User-Agent": "weather-agent/1.0"}
    last_request_at = None

    def request_api(endpoint, params):
        nonlocal last_request_at
        if last_request_at is not None:
            wait = 0.5 - (time.monotonic() - last_request_at)
            if wait > 0:
                time.sleep(wait)
        last_request_at = time.monotonic()
        url = f"{NEWS_API_URL}/{endpoint}?{urllib.parse.urlencode(params)}"
        request = urllib.request.Request(url, headers=headers)
        with urllib.request.urlopen(request, timeout=20) as response:
            result = json.load(response)
        if not isinstance(result, dict):
            raise RuntimeError("FreeNewsAPI returned an invalid response.")
        if result.get("error"):
            raise RuntimeError(f"FreeNewsAPI request failed: {result['error']}")
        return result

    india = request_api("news", {
        "country": "in",
        "language": "en",
        "order_by": "recent",
    }).get("data", [])
    international = request_api("news", {
        "topic": "world",
        "language": "en",
        "order_by": "recent",
    }).get("data", [])
    india = [article for article in india if article.get("title")]
    international = [article for article in international if article.get("title")]
    if len(india) < 2:
        raise RuntimeError("FreeNewsAPI returned fewer than two Indian headlines.")
    if len(international) < 2:
        raise RuntimeError("FreeNewsAPI returned fewer than two international headlines.")

    def normalize(article):
        url = article.get("original_url")
        if not url:
            uuid = article.get("uuid")
            if not uuid:
                raise RuntimeError("FreeNewsAPI article has no UUID for fetching its link.")
            detail = request_api("details", {"uuid": uuid}).get("data", {})
            url = detail.get("original_url")
        parsed_url = urllib.parse.urlsplit(url or "")
        if parsed_url.scheme not in ("http", "https") or not parsed_url.netloc:
            raise RuntimeError("FreeNewsAPI returned an article without a valid link.")
        return {
            "title": article["title"],
            "url": url,
            "source": {"name": article.get("publisher") or "Unknown source"},
            "publishedAt": article.get("published_at", ""),
        }

    return {
        "Indian news": [normalize(article) for article in india[:2]],
        "International news": [normalize(article) for article in international[:2]],
    }


# ---------- Tool 2: decide what to advise ----------
CONDITION_ADVICE = [
    ({96, 99}, "Thunderstorm with hail active — stay indoors away from windows, avoid open fields, and keep vehicles sheltered if possible."),
    ({95}, "Thunderstorm nearby — move indoors, stay clear of tall trees and open water, and delay outdoor travel until it passes."),
    ({56, 57, 66, 67}, "Freezing precipitation is creating icy surfaces — avoid unnecessary travel, step carefully, and watch for black ice on roads."),
    ({75, 86}, "Heavy snow falling — wear insulated waterproof outer layers, allow extra commute time, and avoid non-essential driving."),
    ({71, 73, 77, 85}, "Snowy weather — dress in warm waterproof layers, wear slip-resistant footwear, and watch for slick pavements."),
    ({65, 82}, "Heavy rain right now — wear waterproof gear, steer clear of flooded streets, and drive slowly with headlights on."),
    ({61, 63, 80, 81}, "Rainy conditions right now — bring waterproof rain gear or a rain cover before stepping out, and watch your footing on wet surfaces."),
    ({51, 53, 55}, "Light drizzle outside — carry a light water-resistant jacket or folding cover if walking or commuting."),
    ({45, 48}, "Foggy conditions reducing visibility — use low-beam headlights, maintain extra following distance, and allow more travel time."),
    ({3}, "Overcast skies right now — mild outdoor lighting, though keep rain protection handy if clouds thicken."),
    ({2}, "Partly cloudy skies — comfortable conditions overall for outdoor errands and travel."),
]

PRECIP_OR_STORM_CODES = {
    51, 53, 55, 56, 57, 61, 63, 65, 66, 67, 71, 73, 75, 77, 80, 81, 82, 85, 86, 95, 96, 99
}


def _is_daytime(now, day):
    """Return True if current local time falls between today's sunrise and sunset."""
    try:
        now_hm = now["time"].split("T")[1][:5]
        sunrise_hm = day["sunrise"][0].split("T")[1][:5]
        sunset_hm = day["sunset"][0].split("T")[1][:5]
        return sunrise_hm <= now_hm <= sunset_hm
    except (KeyError, IndexError, TypeError, AttributeError):
        return True


def make_advice(data):
    """Generate practical, actionable advice based on current weather and today's outlook."""
    now = data.get("current", {})
    day = data.get("daily", {})

    code = now.get("weather_code")
    precip = now.get("precipitation")
    precip = 0 if precip is None else precip
    temp = now.get("temperature_2m")
    feels = now.get("apparent_temperature")
    humidity = now.get("relative_humidity_2m")
    wind = now.get("wind_speed_10m")
    wind = 0 if wind is None else wind

    day_code = (day.get("weather_code") or [0])[0] or 0
    rain_prob = (day.get("precipitation_probability_max") or [0])[0] or 0
    high = (day.get("temperature_2m_max") or [None])[0]
    low = (day.get("temperature_2m_min") or [None])[0]
    uv = (day.get("uv_index_max") or [0])[0] or 0
    daytime = _is_daytime(now, day)

    tips = []

    # 1. Existing sky / precipitation conditions
    matched_condition = False
    for codes, message in CONDITION_ADVICE:
        if code in codes:
            tips.append(message)
            matched_condition = True
            break

    if matched_condition:
        if precip > 0 and code not in PRECIP_OR_STORM_CODES:
            tips.append("Active precipitation reported — bring waterproof protection and expect damp surfaces.")
    elif code in (0, 1):
        tips.append(
            "Clear skies right now — great visibility for travel and outdoor plans."
            if daytime
            else "Clear skies tonight — good visibility for evening travel."
        )
        if precip > 0:
            tips.append("Active precipitation reported — bring waterproof protection and expect damp surfaces.")
    elif precip > 0:
        tips.append("Active precipitation detected — bring waterproof protection and expect damp surfaces.")

    # 2. Forecast changes later today not yet shown by current condition
    if day_code >= 95 and code not in (95, 96, 99):
        tips.append("Thunderstorms are forecast later today — plan indoor backups and monitor updates before heading out.")
    elif rain_prob >= 50 and code not in PRECIP_OR_STORM_CODES and precip <= 0:
        tips.append(f"High chance of rain later today ({rain_prob}%) — pack a waterproof jacket or rain cover just in case.")

    # 3. Temperature and feels-like comfort
    extreme_heat_now = False
    if temp is not None:
        if temp <= 0 or (feels is not None and feels <= -2):
            tips.append("Freezing temperatures — bundle up in thermal layers, gloves, and a warm hat, and limit long exposure.")
        elif temp <= 10:
            tips.append("Cold weather — wear a warm coat and layered clothing before heading outside.")
        elif temp <= 18:
            tips.append("Cool temperatures — bring a light jacket or sweater, especially in shaded or breezy spots.")
        elif temp >= 35 or (feels is not None and feels >= 38):
            tips.append("Extreme heat right now — drink plenty of water, wear light breathable clothing, and limit strenuous outdoor activity.")
            extreme_heat_now = True
        elif temp >= 29 or (feels is not None and feels >= 32):
            tips.append("Warm conditions — wear breathable clothing and keep drinking water handy outdoors.")

    if not extreme_heat_now and temp is not None and high is not None and high >= 35:
        tips.append(f"High heat expected later today (up to {high} °C) — stay hydrated and schedule demanding outdoor tasks outside peak afternoon sun.")

    if high is not None and low is not None and (high - low) >= 12:
        tips.append(f"Wide temperature swing today ({low} to {high} °C) — dress in layers you can adjust as the day changes.")

    # 4. Wind conditions
    if wind >= 40:
        tips.append("Strong winds — secure loose outdoor items, watch for falling branches, and ride or drive with extra care.")
    elif wind >= 25:
        tips.append("Breezy conditions — expect noticeable crosswinds when cycling, walking, or driving on open roads.")

    # 5. Humidity
    if humidity is not None:
        if humidity >= 85 and temp is not None and temp >= 24:
            tips.append("High humidity makes the air feel muggy — pace outdoor exertion and hydrate often.")
        elif humidity <= 25:
            tips.append("Very dry air — drink water regularly and use moisturizer or lip balm if outdoors for long.")

    # 6. Daytime UV protection
    if daytime:
        if uv >= 8:
            tips.append("Very high UV index today — apply broad-spectrum sunscreen, wear sunglasses and a hat, and seek shade around midday.")
        elif uv >= 6:
            tips.append("High UV levels today — use sunscreen and sunglasses if spending extended time outdoors.")

    return tips or ["Conditions look calm — enjoy your day and stay weather-aware."]


def forecast_rows(data):
    d = data["daily"]
    rows = []
    for i, date in enumerate(d["time"]):
        rain = d["precipitation_probability_max"][i]
        rows.append([
            date,
            WEATHER_CODES.get(d["weather_code"][i], "Unknown"),
            d["temperature_2m_min"][i],
            d["temperature_2m_max"][i],
            "N/A" if rain is None else rain,
        ])
    return rows


HEADERS = ["Date", "Condition", "Min °C", "Max °C", "Rain %"]


# ---------- Tool 3: compose the email ----------
def build_email(data, lat, lon, sender, recipients, news=None):
    now = data["current"]
    day = data["daily"]
    condition = WEATHER_CODES.get(now["weather_code"], "Unknown")
    rows = forecast_rows(data)
    tips = make_advice(data)

    rain_prob = (day.get("precipitation_probability_max") or [None])[0]
    uv_max = (day.get("uv_index_max") or [None])[0]

    details = [
        ("Condition", condition),
        ("Temperature", f"{now['temperature_2m']} °C"),
        ("Feels like", f"{now['apparent_temperature']} °C"),
        ("Humidity", f"{now['relative_humidity_2m']} %"),
        ("Wind", f"{now['wind_speed_10m']} km/h"),
        ("Precipitation", f"{now['precipitation']} mm"),
        ("Rain chance (today)", "N/A" if rain_prob is None else f"{rain_prob} %"),
        ("Max UV index", "N/A" if uv_max is None else f"{uv_max}"),
        ("Sunrise", day["sunrise"][0].split("T")[1]),
        ("Sunset", day["sunset"][0].split("T")[1]),
    ]
    local_time = now["time"].replace("T", " ")

    msg = EmailMessage()
    msg["From"] = f"Weather Agent <{sender}>"
    msg["To"] = ", ".join(recipients)
    msg["Subject"] = f"Weather and news: {condition}, {now['temperature_2m']} °C ({lat}, {lon})"

    text = [f"Weather at {lat}, {lon} (local time {local_time})", ""]
    text += [f"{k}: {v}" for k, v in details]
    text += ["", "What to do (Weather Advice):"] + [f"- {t}" for t in tips]
    text += ["", " | ".join(HEADERS)]
    text += [" | ".join(map(str, r)) for r in rows]
    for section, articles in (news or {}).items():
        text.extend(["", section])
        for article in articles:
            source = (article.get("source") or {}).get("name") or "Unknown source"
            published = article.get("publishedAt")
            published_text = f", {published}" if published else ""
            text.append(f"- {article['title']} ({source}{published_text})")
            if article.get("url"):
                text.append(f"  {article['url']}")
    msg.set_content("\n".join(text))

    def table(table_rows):
        cell = 'style="border:1px solid #ccc;padding:6px 10px"'
        return '<table style="border-collapse:collapse">' + "".join(
            "<tr>" + "".join(f"<td {cell}>{html.escape(str(c))}</td>" for c in r) + "</tr>"
            for r in table_rows
        ) + "</table>"

    map_link = f"https://www.google.com/maps?q={lat},{lon}"
    msg.add_alternative(f"""\
<html><body style="font-family:Arial,sans-serif">
<h2>Weather report</h2>
<p><a href="{map_link}">{lat}, {lon}</a> · local time {local_time}</p>
{table(details)}
<h3>What to do (Weather Advice)</h3>
<div style="background:#f5f8fa;border-left:4px solid #2b6cb0;padding:8px 14px;margin:8px 0">
<ul style="margin:4px 0;padding-left:18px">{"".join(f"<li>{html.escape(t)}</li>" for t in tips)}</ul>
</div>
<h3>5-day forecast</h3>
{table([HEADERS] + rows)}
{''.join(
    '<h3>' + html.escape(section) + '</h3><ul>' + ''.join(
        '<li>' +
        (
            '<a href="' + html.escape(article['url'], quote=True) + '">' +
            html.escape(article['title']) + '</a>'
            if article.get('url')
            else html.escape(article['title'])
        ) +
        ' — ' + html.escape((article.get('source') or {}).get('name') or 'Unknown source') +
        (
            '<br>' + html.escape(article['publishedAt'])
            if article.get('publishedAt') else ''
        ) +
        '</li>'
        for article in articles
    ) + '</ul>'
    for section, articles in (news or {}).items()
)}
<p style="color:#777;font-size:12px">Data: Open-Meteo.com</p>
<p style="color:#777;font-size:12px">News: FreeNewsAPI.io</p>
</body></html>""", subtype="html")

    buffer = io.StringIO()
    writer = csv.writer(buffer)
    writer.writerow(HEADERS)
    writer.writerows(rows)
    msg.add_attachment(buffer.getvalue().encode("utf-8-sig"),
                       maintype="text", subtype="csv", filename="forecast.csv")
    return msg


# ---------- Tool 4: send through Gmail ----------
def send_email(msg, sender, password, recipients=None):
    context = ssl.create_default_context()
    with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=context, timeout=30) as smtp:
        smtp.login(sender, password)
        smtp.send_message(msg, from_addr=sender, to_addrs=recipients)


def run_agent(lat, lon, sender, password, recipients, news_api_key):
    LOGGER.info("Fetching report data for configured coordinates.")
    data = fetch_weather(lat, lon)
    now = data["current"]
    condition = WEATHER_CODES.get(now["weather_code"], "Unknown")
    news = fetch_news(news_api_key)
    msg = build_email(data, lat, lon, sender, recipients, news)
    send_email(msg, sender, password, recipients)
    LOGGER.info("Weather and news report sent successfully.")


def run_once_safe(lat, lon, sender, password, recipients, news_api_key,
                  continue_on_error=True):
    """Run one report cycle; optionally absorb transient OSError while still failing fast on auth errors."""
    try:
        run_agent(lat, lon, sender, password, recipients, news_api_key)
    except smtplib.SMTPAuthenticationError:
        raise
    except OSError as error:
        if not continue_on_error:
            raise
        LOGGER.exception("Report failed; the next scheduled run will retry: %s", error)
    except RuntimeError as error:
        if not continue_on_error:
            raise
        LOGGER.exception("Report failed; the next scheduled run will retry: %s", error)


# ---------- Inbox mode: read requests from Gmail ----------
def check_inbox(sender, password, recipients=None):
    context = ssl.create_default_context()
    with imaplib.IMAP4_SSL("imap.gmail.com", 993, ssl_context=context) as imap:
        imap.login(sender, password)
        imap.select("INBOX")
        # Gmail search syntax. Only your own mails are accepted.
        query = f'"from:{sender} subject:{TAG} newer_than:1d -label:{DONE_LABEL}"'
        status, found = imap.search(None, "X-GM-RAW", query)
        if status != "OK":
            raise RuntimeError("Gmail search failed.")

        target_recipients = recipients or [sender]
        for number in found[0].split():
            _, parts = imap.fetch(number, "(BODY.PEEK[HEADER])")
            header = email.message_from_bytes(parts[0][1])
            if parseaddr(header.get("From", ""))[1].lower() != sender.lower():
                continue
            subject = str(make_header(decode_header(header.get("Subject", ""))))
            match = re.search(rf"{TAG}\s+(-?\d+(?:\.\d+)?)\s*,\s*(-?\d+(?:\.\d+)?)",
                              subject, re.IGNORECASE)
            try:
                if not match:
                    raise ValueError(f"Use the subject: {TAG} 11.0168,76.9558")
                lat, lon = check_coords(*match.groups())
                run_agent(
                    lat, lon, sender, password, target_recipients,
                    os.getenv("FREENEWSAPI_KEY", ""),
                )
            except ValueError as error:
                LOGGER.warning("Skipped invalid inbox request %r: %s", subject, error)
            except Exception as error:  # network problem: retry on next check
                LOGGER.exception("Inbox request %r failed and will be retried: %s", subject, error)
                continue
            imap.store(number, "+X-GM-LABELS", f'("{DONE_LABEL}")')


def resolve_sender(cli_sender):
    """Get and validate the sender Gmail address from environment configuration."""
    raw = cli_sender or os.getenv("GMAIL_ADDRESS")
    if not raw:
        raise ValueError("GMAIL_ADDRESS is missing from .env.")
    return validate_email(raw)


def resolve_password():
    """Get the sender Gmail App Password from environment configuration."""
    raw = os.getenv("GMAIL_APP_PASSWORD")
    cleaned = "".join(raw.split()) if raw else ""
    if not cleaned:
        raise ValueError("GMAIL_APP_PASSWORD is missing from .env.")
    return cleaned


def resolve_recipients(cli_to=None, use_env=True):
    """Get and validate receiver email address(es) from environment configuration."""
    raw = cli_to or (os.getenv("RECEIVER_EMAIL") if use_env else None)
    if not raw:
        raise ValueError("RECEIVER_EMAIL is missing from .env.")
    return parse_recipients(raw)


def main():
    log_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "weather_agent.log")
    handler = logging.FileHandler(log_path, encoding="utf-8")
    handler.setFormatter(logging.Formatter(
        "%(asctime)s %(levelname)s %(message)s",
    ))
    LOGGER.addHandler(handler)
    LOGGER.setLevel(logging.INFO)
    LOGGER.propagate = False
    load_env_file()
    try:
        if len(sys.argv) > 1:
            raise ValueError("This app is configured only through the .env file; do not pass command-line options.")

        sender = resolve_sender(None)
        password = resolve_password()
        recipients = resolve_recipients()
        news_api_key = os.getenv("FREENEWSAPI_KEY", "").strip()
        if not news_api_key:
            raise ValueError("FREENEWSAPI_KEY is missing from .env.")
        lat, lon = check_coords(
            os.getenv("WEATHER_LAT", ""),
            os.getenv("WEATHER_LON", ""),
        )
        LOGGER.info("Sending one weather and news report.")
        run_once_safe(
            lat, lon, sender, password, recipients, news_api_key,
            continue_on_error=False,
        )
        return 0
    except KeyboardInterrupt:
        LOGGER.info("Scheduler stopped.")
    except (OSError, ValueError, RuntimeError, smtplib.SMTPException,
            imaplib.IMAP4.error) as error:
        LOGGER.exception("Weather agent stopped: %s", error)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())