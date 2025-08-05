import datetime
import json
from collections import defaultdict
from typing import Dict, Set

import pandas as pd
import reverse_geocode


def parse_row(row):
    if "activity" in row:
        coords = row["activity"]["end"]["latLng"]
        timestamp = row["endTime"]
        return coords, timestamp
    if "visit" in row:
        coords = row["visit"]["topCandidate"]["placeLocation"]["latLng"]
        timestamp = row["endTime"]
        return coords, timestamp
    if "timelinePath" in row:
        return row["timelinePath"][0]["point"], row["timelinePath"][0]["time"]
    if "timelineMemory" in row:
        return None, None
    raise KeyError()


def iter_stuff(semantic_segments):
    date_to_country = get_date_to_country(semantic_segments)

    date_start, days_span, date_to_country = fill_all_days(date_to_country)

    all_countries, country_index = get_all_countries(date_to_country)

    df = pd.DataFrame({"date": date_to_country.keys(), "countries": date_to_country.values()}).set_index("date").sort_index()
    df.index = pd.to_datetime(df.index)
    for country in all_countries:
        df[country] = df["countries"].apply(lambda x: 1 if country in x else None)
    df = df.drop(["countries"], axis=1)
    df_365_window = df.rolling("365d").sum()
    df_90_window = df.rolling("90d").sum()
    df_180_window = df.rolling("180d").sum()

    with pd.ExcelWriter("result.xlsx") as writer:
        df.to_excel(writer, sheet_name="Days", freeze_panes=(1, 1))
        df_365_window.to_excel(writer, sheet_name="365 Window", freeze_panes=(1, 1))
        df_90_window.to_excel(writer, sheet_name="90 Window", freeze_panes=(1, 1))
        df_180_window.to_excel(writer, sheet_name="180 Window", freeze_panes=(1, 1))


def get_all_countries(date_to_country):
    all_countries = list(sorted(set(c for cs in date_to_country.values() for c in cs)))
    country_index = {c: i for i, c in enumerate(all_countries)}
    return all_countries, country_index


def fill_all_days(date_to_country):
    date_start, date_end = min(date_to_country.keys()), max(date_to_country.keys())
    days_span = (date_end - date_start).days
    prev_countries = date_to_country[date_start]
    for day in range(days_span + 1):
        date = date_start + datetime.timedelta(days=day)
        prev_countries = date_to_country.get(date, prev_countries)
        date_to_country[date] = prev_countries
    return date_start, days_span, date_to_country


def get_date_to_country(semantic_segments):
    result: Dict[datetime.date, Set[str]] = defaultdict(set)
    for i, row in enumerate(semantic_segments):
        point, timestamp = parse_row(row)
        if point is None:
            continue
        coords = point.replace("°", "").split(",")
        ts = datetime.datetime.fromisoformat(timestamp).astimezone(datetime.timezone.utc)
        country = reverse_geocode.get(coords)["country"]
        result[ts.date()].add(country)
    return result


def main():
    with open("Timeline.json") as f:
        data = json.load(f)
    ss = data["semanticSegments"]
    iter_stuff(ss)


if __name__ == '__main__':
    main()
