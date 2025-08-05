import datetime
import json
from collections import defaultdict
from typing import Dict, Set, Optional, Tuple

import click
import pandas as pd
import reverse_geocode
from dateutil.relativedelta import relativedelta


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


def iter_stuff(semantic_segments, focus: Optional[str], since: Optional[datetime.datetime], project: Optional[str],
               reverse: bool = True):
    date_to_country: Dict[datetime.date, Set[str]] = get_date_to_country(semantic_segments, since, focus)

    date_start, days_span, date_to_country = fill_all_days(date_to_country, project)

    all_countries, country_index = get_all_countries(date_to_country)

    df = pd.DataFrame({"date": date_to_country.keys(), "countries": date_to_country.values()}).set_index(
        "date").sort_index()
    df.index = pd.to_datetime(df.index)
    for country in all_countries:
        df[country] = df["countries"].apply(lambda x: 1 if country in x else None)
    df = df.drop(["countries"], axis=1)
    dfs = {
        "Days": df,
        "1Y Window": df.rolling("365d").sum(),
        "90d Window": df.rolling("90d").sum(),
        "180d Window": df.rolling("180d").sum(),
        "5Y Window": df.rolling(f"{365 * 5}d").sum(),
    }

    if reverse:
        for sheet in list(dfs.keys()):
            dfs[sheet] = dfs[sheet].iloc[::-1]

    with pd.ExcelWriter("result.xlsx", engine="xlsxwriter", datetime_format="yyyy-mm-dd") as writer:
        for sheet_name, sheet in dfs.items():
            sheet.to_excel(writer, sheet_name=sheet_name, freeze_panes=(1, 1))
            writer.sheets[sheet_name].autofit()


def get_all_countries(date_to_country):
    all_countries = list(sorted(set(c for cs in date_to_country.values() for c in cs)))
    country_index = {c: i for i, c in enumerate(all_countries)}
    return all_countries, country_index


def fill_all_days(date_to_country: Dict[datetime.date, Set[str]], project: Optional[str]) -> Tuple[
    datetime.date, int, Dict[datetime.date, Set[str]]]:
    date_start, date_end = min(date_to_country.keys()), max(date_to_country.keys())
    if project is not None:
        date_end = date_end + parse_interval(project, date_end)
    days_span = (date_end - date_start).days
    prev_countries = date_to_country[date_start]
    for day in range(days_span + 1):
        date = date_start + datetime.timedelta(days=day)
        prev_countries = date_to_country.get(date, prev_countries)
        date_to_country[date] = prev_countries
    print(f"Filled {days_span} days from {date_start} to {date_end}")
    return date_start, days_span, date_to_country


def get_date_to_country(semantic_segments, since: Optional[datetime.datetime], focus: Optional[str]) -> Dict[
    datetime.date, Set[str]]:
    result: Dict[datetime.date, Set[str]] = defaultdict(set)
    for i, row in enumerate(semantic_segments):
        point, timestamp = parse_row(row)
        if point is None:
            continue
        ts = datetime.datetime.fromisoformat(timestamp).astimezone(datetime.timezone.utc)
        if since is not None and ts < since.astimezone(datetime.timezone.utc):
            continue
        coords = point.replace("°", "").split(",")
        country = reverse_geocode.get(coords)["country"]
        if focus is None:
            result[ts.date()].add(country)
        else:
            if country == focus:
                result[ts.date()] = {country}
            else:
                if len(result[ts.date()]) == 0:
                    result[ts.date()].add(f"not {focus}")
    return result


def parse_interval(interval_str, date_end):
    try:
        end = datetime.datetime.strptime(interval_str, "%Y-%m-%d").date()
        return end - date_end
    except ValueError:
        pass
    unit = interval_str[-1].upper()
    value = int(interval_str[:-1])

    if unit == 'Y':
        return relativedelta(years=value)
    elif unit == 'M':
        return relativedelta(months=value)
    elif unit == 'D':
        return relativedelta(days=value)
    else:
        raise ValueError(f"Unsupported unit: {unit}")


@click.command()
@click.argument("timeline_path", nargs=1)
@click.option("--since", type=click.DateTime(formats=["%Y-%m-%d"]), )
@click.option("--project", type=click.STRING)
@click.option("--focus", type=click.STRING)
@click.option("--reverse/--no-reverse", type=click.BOOL, default=True)
def main(timeline_path: str, focus: Optional[str], since: Optional[datetime.datetime], project: Optional[str],
         reverse: bool) -> None:
    with open(timeline_path) as f:
        data = json.load(f)
    ss = data["semanticSegments"]
    iter_stuff(ss, focus, since, project, reverse)


if __name__ == '__main__':
    main()
