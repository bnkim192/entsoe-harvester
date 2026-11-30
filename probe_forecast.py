"""
날씨·수요 전망 자동 수집 시험 (2026-11-30, WA법인 김성만 팀장 요청 2)

1) Open-Meteo Seasonal API (ECMWF 계절예보), 5개 도시
   하루 평균 : temperature_2m_mean · cloud_cover_mean · wind_speed_100m_mean  (변수마다 따로 요청해 실패를 나눠 봄)
   6시간 값  : temperature_2m · cloud_cover · wind_speed_100m
   기간      : 217일(7개월) → 안 되면 183일 → 기본값 순으로 시도
   확인할 것 : 변수별로 며칠 앞까지 값이 나오는지(법인 표: 기온·운량 M+6, 풍속 M+1.5), 월평균
2) PSE pk5l-wp (5개년 조정계획 기본값) : 전력수요 · 풍력 · 태양광 전망
   내일부터 2027-12 까지 표본 날짜(앞쪽은 촘촘히, 뒤는 매달 15일)를 하루씩 받아
   시간별 값이 실제 전망처럼 움직이는지(서로 다른 값 개수, 최소·최대)를 본다.
   법인 표: M+11, 화면에서는 한 번에 14일까지만 조회 가능

산출  probe_forecast.json  (공개 자료만, 기존 파일은 건드리지 않음)
주의  Open-Meteo 무료 API 는 비상업용 조건
"""
import json, time
import datetime as dt
import requests

CITIES = [("warszawa", "바르샤바", 52.2297, 21.0122), ("szczecin", "슈체친", 53.4285, 14.5528),
          ("wroclaw", "브로츠와프", 51.1079, 17.0385), ("gdansk", "그단스크", 54.3520, 18.6466),
          ("poznan", "포즈난", 52.4064, 16.9252)]
SEAS = "https://seasonal-api.open-meteo.com/v1/seasonal"
PSE = "https://api.raporty.pse.pl/api/pk5l-wp"
UA = {"User-Agent": "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36",
      "Accept": "application/json"}
TZ = "Europe/Warsaw"
DAILY = ["temperature_2m_mean", "cloud_cover_mean", "wind_speed_100m_mean"]
SIX = ["temperature_2m", "cloud_cover", "wind_speed_100m"]
PSE_COLS = ["grid_demand_fcst", "fcst_wi_tot_gen", "fcst_pv_tot_gen"]
OUT = "probe_forecast.json"
TODAY = dt.date.today()
LOG = []


def log(msg):
    print(msg, flush=True)


def get(url, params, headers=None):
    """(json, 상태코드). 400·404 는 바로 포기, 그 밖의 오류는 3번까지."""
    code = None
    for k in range(3):
        try:
            r = requests.get(url, params=params, headers=headers, timeout=180)
            code = r.status_code
            if code == 200:
                return r.json(), 200
            LOG.append({"url": url, "params": {a: b for a, b in params.items() if a not in ("latitude", "longitude")},
                        "status": code, "head": r.text[:300]})
            if code in (400, 404):
                return None, code
        except (requests.RequestException, ValueError) as e:
            LOG.append({"url": url, "error": repr(e)[:200]})
        time.sleep(5 * (k + 1))
    return None, code


def member_keys(block, var):
    keys = [k for k in block if k != "time" and (k == var or k.startswith(var + "_member"))]
    mem = [k for k in keys if "member" in k]
    return mem or keys


def ens_mean(block, var):
    """앙상블 멤버 평균 시계열. 멤버 절반 이상 값이 있는 시각만."""
    times = block.get("time", []) or []
    mem = member_keys(block, var)
    need = max(1, len(mem) // 2)
    out = {}
    for i, t in enumerate(times):
        vs = []
        for k in mem:
            col = block.get(k) or []
            if i < len(col) and col[i] is not None:
                vs.append(col[i])
        if len(vs) >= need:
            out[t] = round(sum(vs) / len(vs), 2)
    return out, len(mem), (times[0] if times else None), (times[-1] if times else None)


def monthly(series):
    acc = {}
    for t, v in series.items():
        acc.setdefault(t[:7], []).append(v)
    return {m: round(sum(v) / len(v), 2) for m, v in sorted(acc.items())}


def seasonal_one(lat, lon, kind, var):
    """kind = 'daily' 또는 'six_hourly'. 217 → 183 → 기본 기간 순으로 시도."""
    base = {"latitude": lat, "longitude": lon, kind: var, "wind_speed_unit": "ms", "timezone": TZ}
    tried = []
    for fd in (217, 183, None):
        p = dict(base)
        if fd:
            p["forecast_days"] = fd
        js, code = get(SEAS, p)
        tried.append({"forecast_days": fd, "status": code})
        if js and js.get(kind):
            return js[kind], tried
        time.sleep(1)
    return None, tried


def run_seasonal():
    res = {"cities": {}, "avg_monthly": {}}
    for kind, vars_ in (("daily", DAILY), ("six_hourly", SIX)):
        for var in vars_:
            per_city = {}
            for key, ko, lat, lon in CITIES:
                blk, tried = seasonal_one(lat, lon, kind, var)
                if blk is None:
                    per_city[key] = None
                    res["cities"].setdefault(key, {})["%s:%s" % (kind, var)] = {"ok": False, "tried": tried}
                    log("[계절] %s %s %s 받지 못함 %s" % (ko, kind, var, tried))
                    continue
                s, nmem, first, last = ens_mean(blk, var)
                days = sorted({t[:10] for t in s})
                info = {"ok": True, "tried": tried, "members": nmem, "first": first, "last": last,
                        "points": len(s), "days_with_value": len(days),
                        "last_value_day": days[-1] if days else None,
                        "days_ahead": (dt.date.fromisoformat(days[-1]) - TODAY).days if days else None,
                        "monthly": monthly(s)}
                if kind == "daily":
                    info["first_7"] = {t: s[t] for t in sorted(s)[:7]}
                res["cities"].setdefault(key, {})["%s:%s" % (kind, var)] = info
                per_city[key] = info["monthly"]
                log("[계절] %s %s %s · 멤버 %d · %s ~ %s (값 있는 마지막 %s, %s일 앞)" %
                    (ko, kind, var, nmem, first, last, info["last_value_day"], info["days_ahead"]))
                time.sleep(1)
            months = sorted({m for v in per_city.values() if v for m in v})
            avg = {}
            for m in months:
                vs = [v[m] for v in per_city.values() if v and m in v]
                if len(vs) == len(CITIES):
                    avg[m] = round(sum(vs) / len(vs), 2)
            res["avg_monthly"]["%s:%s" % (kind, var)] = avg
    return res


def pse_targets():
    ds = {TODAY + dt.timedelta(days=n) for n in (1, 3, 5, 7, 8, 9, 10, 11, 12, 14, 17, 21, 30, 45, 60, 90)}
    y, m = TODAY.year, TODAY.month
    while (y, m) <= (2027, 12):
        d = dt.date(y, m, 15)
        if d > TODAY:
            ds.add(d)
        m += 1
        if m == 13:
            y, m = y + 1, 1
    return sorted(ds)


def run_pse():
    out = []
    for d in pse_targets():
        flt = "business_date ge '%s' and business_date lt '%s'" % (d.isoformat(), (d + dt.timedelta(days=1)).isoformat())
        js, code = get(PSE, {"$filter": flt}, headers=UA)
        rows = (js or {}).get("value", []) if js else []
        row = {"date": d.isoformat(), "days_ahead": (d - TODAY).days, "status": code, "rows": len(rows)}
        if rows:
            row["publication_ts"] = rows[0].get("publication_ts")
            for c in PSE_COLS:
                vs = []
                for r in rows:
                    try:
                        vs.append(float(r.get(c)))
                    except (TypeError, ValueError):
                        pass
                if vs:
                    row[c] = {"mean": round(sum(vs) / len(vs), 1), "min": round(min(vs), 1), "max": round(max(vs), 1),
                              "distinct": len(set(round(v, 1) for v in vs))}
        out.append(row)
        log("[PSE] %s (+%d일) 상태 %s · %d줄 · 수요 %s · 풍력 %s · 태양광 %s" % (
            row["date"], row["days_ahead"], code, len(rows),
            (row.get("grid_demand_fcst") or {}).get("mean"), (row.get("fcst_wi_tot_gen") or {}).get("mean"),
            (row.get("fcst_pv_tot_gen") or {}).get("mean")))
        time.sleep(0.5)
    return out


def main():
    seas, pse = {}, []
    try:
        seas = run_seasonal()
    except Exception as e:
        log("[계절] 오류 %r" % e)
        LOG.append({"seasonal_error": repr(e)[:300]})
    try:
        pse = run_pse()
    except Exception as e:
        log("[PSE] 오류 %r" % e)
        LOG.append({"pse_error": repr(e)[:300]})
    res = {"fetched_utc": dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds"),
           "today": TODAY.isoformat(),
           "note": "시험 수집. 계절예보 = 앙상블 멤버 평균, 단위 기온 °C · 운량 % · 풍속 m/s. PSE = 하루 24시각 값 요약(MW). "
                   "distinct = 그날 시간별 값 중 서로 다른 값 개수(1~2면 고정값으로 의심)",
           "cities": [{"key": k, "name": n, "lat": a, "lon": b} for k, n, a, b in CITIES],
           "seasonal": seas, "pse_pk5l_wp": pse, "log": LOG[-150:]}
    with open(OUT, "w", encoding="utf-8") as f:
        json.dump(res, f, ensure_ascii=False, indent=1, default=str)
    log("[완료] %s 저장 · 로그 %d건" % (OUT, len(LOG)))


if __name__ == "__main__":
    main()
