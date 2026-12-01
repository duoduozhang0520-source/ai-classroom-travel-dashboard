from __future__ import annotations

from collections import Counter, defaultdict
from datetime import date, datetime
import json
from pathlib import Path
from statistics import median

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parent
SOURCE = Path(
    "/Users/yiting/Library/Containers/com.bytedance.macos.feishu/Data/Downloads/"
    "26年全年分贝通-清洗数据.xlsx"
)
MONTHS = [f"{month}月" for month in range(1, 12)]
TRAVEL_TYPES = {"酒店": "酒店", "国内机票": "机票", "机票": "机票", "火车": "火车"}
ALL_TYPES = ["机票", "酒店", "火车", "用车"]


def num(value):
    try:
        return float(value or 0)
    except (TypeError, ValueError):
        return 0.0


def person_name(row):
    value = row[13] or row[9] or ""
    return str(value).strip()


def subgroup(value):
    text = str(value or "")
    if "AI课堂业务/" in text:
        return text.split("AI课堂业务/", 1)[1].split("/", 1)[0] or "其他"
    return "其他"


def date_text(value):
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, date):
        return value.isoformat()
    text = str(value or "").strip()
    return text[:10] if len(text) >= 10 else text


def load_quota(path: Path):
    result = {}
    for line in path.read_text(encoding="utf-8").splitlines():
        cols = line.split("\t")
        if len(cols) < 7 or not cols[1].startswith("AI课堂业务"):
            continue
        values = [num(value) for value in cols[2:7]]
        result[cols[0].strip()] = {
            "group": subgroup(cols[1]),
            "monthly": {
                "1月": values[0],
                "2月": values[1],
                "3月": values[2],
                "4月": values[3],
                "5月": values[4] / 3,
                "6月": values[4] / 3,
                "7月": values[4] / 3,
            },
        }
    return result


def load_quota_records(kind: str):
    payload = json.loads((ROOT / "quota-october.json").read_text(encoding="utf-8"))
    rows = payload[kind]
    result = {}
    if kind == "travel":
        month_fields = ["1月差旅", "2月差旅", "3月差旅", "4月差旅"]
        quarter_field = "二季度额度（5-7月）"
        third_quarter_field = "3季度额度（8-10月）"
    else:
        month_fields = ["1月用车", "2月用车", "3月用车", "4月用车"]
        quarter_field = "2季度用车（5-7月）"
        third_quarter_field = "3季度用车（8-10月）"
    for row in rows:
        name = str(row.get("姓名") or "").strip()
        department = str(row.get("部门") or "")
        if not name or "AI课堂业务" not in department:
            continue
        quarter_monthly = num(row.get(quarter_field)) / 3
        third_quarter_monthly = num(row.get(third_quarter_field)) / 3
        result[name] = {
            "group": subgroup(department),
            "monthly": {
                "1月": num(row.get(month_fields[0])),
                "2月": num(row.get(month_fields[1])),
                "3月": num(row.get(month_fields[2])),
                "4月": num(row.get(month_fields[3])),
                "5月": quarter_monthly,
                "6月": quarter_monthly,
                "7月": quarter_monthly,
                "8月": third_quarter_monthly,
                "9月": third_quarter_monthly,
                "10月": third_quarter_monthly,
                "11月": third_quarter_monthly,
            },
        }
    return result


travel_quota = load_quota_records("travel")
car_quota = load_quota_records("car")

workbook = load_workbook(SOURCE, read_only=True, data_only=True)
sheet = workbook.active

raw = []
for row in sheet.iter_rows(min_row=2, values_only=True):
    department = str(row[12] or "")
    month = str(row[0] or "")
    source_type = str(row[1] or "")
    if not department.startswith("AI课堂业务") or month not in MONTHS[:6]:
        continue
    expense_type = TRAVEL_TYPES.get(source_type) or ("用车" if source_type == "用车" else None)
    if not expense_type:
        continue
    name = person_name(row)
    if not name:
        continue
    start_date = date_text(row[30]) or date_text(row[5])
    destination = str(row[28] or row[26] or "").strip()
    origin = str(row[26] or "").strip()
    status = str(row[8] or "")
    raw.append(
        {
            "month": month,
            "type": expense_type,
            "name": name,
            "group": subgroup(department),
            "amount": round(num(row[60]), 2),
            "order": str(row[2] or row[3] or ""),
            "date": start_date,
            "origin": origin,
            "destination": destination,
            "route": f"{origin}-{destination}" if origin and destination else "",
            "status": status,
            "refund": "退票" in status or "退订" in status,
            "change": "改签" in status,
            "overstandard": str(row[73] or "") == "是",
            "reason": str(row[64] or row[63] or "").strip(),
        }
    )

for row in json.loads((ROOT / "july-records.json").read_text(encoding="utf-8")):
    department = str(row.get("department") or "")
    source_type = str(row.get("sourceType") or "")
    expense_type = TRAVEL_TYPES.get(source_type) or ("用车" if source_type == "用车" else None)
    if "AI课堂业务" not in department or row.get("month") != "7月" or not expense_type:
        continue
    name = str(row.get("name") or "").strip()
    if not name:
        continue
    origin = str(row.get("origin") or "").strip()
    destination = str(row.get("destination") or "").strip()
    status = str(row.get("status") or "")
    raw.append(
        {
            "month": "7月",
            "type": expense_type,
            "name": name,
            "group": subgroup(department),
            "amount": round(num(row.get("amount")), 2),
            "order": str(row.get("order") or ""),
            "date": "",
            "origin": origin,
            "destination": destination,
            "route": f"{origin}-{destination}" if origin and destination else "",
            "status": status,
            "refund": "退票" in status or "退订" in status,
            "change": "改签" in status,
            "overstandard": False,
            "reason": "",
        }
    )


def rich_text(value):
    if isinstance(value, list):
        return "".join(str(item.get("text", "")) for item in value if isinstance(item, dict)).strip()
    return str(value or "").strip()


late_records = json.loads((ROOT / "august-records.json").read_text(encoding="utf-8")) + json.loads((ROOT / "september-records.json").read_text(encoding="utf-8"))
late_records += json.loads((ROOT / "october-records.json").read_text(encoding="utf-8"))
late_records += json.loads((ROOT / "november-records.json").read_text())
for item in late_records:
    row = item.get("fields", item)
    department = rich_text(row.get("预订|下单人层级部门"))
    source_type = rich_text(row.get("业务线"))
    expense_type = TRAVEL_TYPES.get(source_type) or ("用车" if source_type == "用车" else None)
    if "AI课堂业务" not in department or rich_text(row.get("月份")) not in {"8月", "9月", "10月", "11月"} or not expense_type:
        continue
    name = rich_text(row.get("预订|下单|用餐人"))
    if not name:
        continue
    origin = rich_text(row.get("出发城市|下单城市|取车城市"))
    destination = rich_text(row.get("到达城市|入住城市|目的城市|用餐城市|还车城市"))
    status = rich_text(row.get("机票|订单|支付状态"))
    raw.append(
        {
            "month": rich_text(row.get("月份")),
            "type": expense_type,
            "name": name,
            "group": subgroup(department),
            "amount": round(num(row.get("企业支付总金额")), 2),
            "order": str(item.get("record_id") or ""),
            "date": "",
            "origin": origin,
            "destination": destination,
            "route": f"{origin}-{destination}" if origin and destination else "",
            "status": status,
            "refund": "退票" in status or "退订" in status,
            "change": "改签" in status,
            "overstandard": False,
            "reason": "",
        }
    )

# New sales staff inherit the existing ordinary-sales travel standard.
# First observed expense month is the dashboard start proxy, not a hire date.
supplemented_quota = {}
for name in sorted({row["name"] for row in raw} - set(travel_quota)):
    rows = [row for row in raw if row["name"] == name]
    first = min(MONTHS.index(row["month"]) for row in rows)
    if first < 6 or "," in name or "，" in name:
        continue
    travel_quota[name] = {
        "group": rows[0]["group"],
        "monthly": {month: 3500 if i >= first else 0 for i, month in enumerate(MONTHS)},
    }
    supplemented_quota[name] = MONTHS[first]

people_names = sorted(set(travel_quota) | set(car_quota) | {row["name"] for row in raw})
people = []
for name in people_names:
    rows = [row for row in raw if row["name"] == name]
    group = (
        travel_quota.get(name, {}).get("group")
        or car_quota.get(name, {}).get("group")
        or (rows[0]["group"] if rows else "其他")
    )
    monthly = []
    for month in MONTHS:
        month_rows = [row for row in rows if row["month"] == month]
        travel_spent = sum(row["amount"] for row in month_rows if row["type"] != "用车")
        car_spent = sum(row["amount"] for row in month_rows if row["type"] == "用车")
        tq = travel_quota.get(name, {}).get("monthly", {}).get(month, 0)
        cq = car_quota.get(name, {}).get("monthly", {}).get(month, 0)
        monthly.append(
            {
                "month": month,
                "travelSpent": round(travel_spent, 2),
                "carSpent": round(car_spent, 2),
                "spent": round(travel_spent + car_spent, 2),
                "travelQuota": round(tq, 2),
                "carQuota": round(cq, 2),
                "quota": round(tq + cq, 2),
            }
        )

    travel_spent = sum(row["amount"] for row in rows if row["type"] != "用车")
    car_spent = sum(row["amount"] for row in rows if row["type"] == "用车")
    spent = travel_spent + car_spent
    tq = sum(row["travelQuota"] for row in monthly)
    cq = sum(row["carQuota"] for row in monthly)
    quota = tq + cq
    order_count = len({row["order"] for row in rows if row["order"] and row["amount"] > 0})
    destinations = Counter(row["destination"] for row in rows if row["destination"])
    routes = Counter(row["route"] for row in rows if row["route"])
    active_months = len({row["month"] for row in rows if row["amount"] > 0})
    travel_days = len({row["date"] for row in rows if row["date"] and row["amount"] > 0})
    city_count = len(destinations)
    route_count = len(routes)
    top_route_share = (
        routes.most_common(1)[0][1] / sum(routes.values())
        if routes and sum(routes.values())
        else 0
    )
    monthly_orders = order_count / active_months if active_months else 0
    if active_months >= 5 and city_count >= 8:
        sales_profile = "广覆盖高频"
    elif active_months >= 4 and city_count <= 6:
        sales_profile = "区域深耕"
    elif active_months <= 3 and order_count >= 12:
        sales_profile = "阶段性攻坚"
    elif active_months <= 2:
        sales_profile = "低频观察"
    else:
        sales_profile = "常规拓展"
    refund_count = sum(row["refund"] for row in rows)
    change_count = sum(row["change"] for row in rows)
    over_count = sum(row["overstandard"] for row in rows)
    people.append(
        {
            "name": name,
            "group": group,
            "travelSpent": round(travel_spent, 2),
            "carSpent": round(car_spent, 2),
            "spent": round(spent, 2),
            "travelQuota": round(tq, 2),
            "carQuota": round(cq, 2),
            "quota": round(quota, 2),
            "rate": round(spent / quota, 6) if quota else None,
            "orderCount": order_count,
            "avgOrder": round(spent / order_count, 2) if order_count else 0,
            "refundCount": refund_count,
            "changeCount": change_count,
            "overstandardCount": over_count,
            "activeMonths": active_months,
            "travelDays": travel_days,
            "cityCount": city_count,
            "routeCount": route_count,
            "topRouteShare": round(top_route_share, 6),
            "monthlyOrders": round(monthly_orders, 2),
            "salesProfile": sales_profile,
            "topCities": [item[0] for item in destinations.most_common(5)],
            "topRoutes": [item[0] for item in routes.most_common(4)],
            "monthly": monthly,
            "labels": [],
            "score": 0,
        }
    )

group_medians = {}
for group in sorted({person["group"] for person in people}):
    values = [person["spent"] for person in people if person["group"] == group and person["spent"] > 0]
    group_medians[group] = median(values) if values else 0

for person in people:
    labels = []
    score = 0
    if person["quota"] == 0 and person["spent"] > 0:
        labels.append("无额度但有消费")
        score += 5
    elif person["rate"] is not None and person["rate"] >= 1:
        labels.append("累计额度超额")
        score += 5
    elif person["rate"] is not None and person["rate"] >= 0.8:
        labels.append("累计额度预警")
        score += 3

    latest = person["monthly"][-1]["spent"]
    history = [item["spent"] for item in person["monthly"][:-1] if item["spent"] > 0]
    history_avg = sum(history) / len(history) if history else 0
    if latest > 1500 and history_avg and latest >= history_avg * 1.8:
        labels.append("11月显著上升")
        score += 2

    peer_median = group_medians.get(person["group"], 0)
    if person["spent"] > 3000 and peer_median and person["spent"] >= peer_median * 1.8:
        labels.append("高于同组中位数")
        score += 2
    if person["refundCount"] >= 3:
        labels.append("退票/退订较多")
        score += 2
    if person["changeCount"] >= 3:
        labels.append("改签较多")
        score += 1
    if person["overstandardCount"] >= 3:
        labels.append("超规记录较多")
        score += 2
    if len(person["topCities"]) >= 5:
        labels.append("出行城市分散")
        score += 1
    person["labels"] = labels
    person["score"] = score
    person["peerMedian"] = round(peer_median, 2)
    over_amount = max(person["spent"] - person["quota"], 0) if person["quota"] else person["spent"]
    if "无额度但有消费" in labels:
        management_level = "重点关注"
        management_reason = "无额度但发生消费"
        management_action = "了解人员状态、费用归属和额度配置，当周完成配置或费用调整。"
        certainty = 1.0
    elif person["rate"] is not None and person["rate"] >= 1.15:
        management_level = "重点关注"
        management_reason = f"累计超额{round(over_amount):,}元"
        management_action = "了解超额业务背景；合理投入补额度，行为问题优化路线与预订规则。"
        certainty = 0.9
    elif person["overstandardCount"] >= 8 and person["spent"] >= 10000:
        management_level = "重点关注"
        management_reason = f"超规记录{person['overstandardCount']}次"
        management_action = "逐笔复核超规原因，区分政策不适配与个人预订行为。"
        certainty = 0.85
    elif score >= 3:
        management_level = "待了解"
        management_reason = "、".join(labels[:2])
        management_action = "结合负责区域、活动和拜访安排补充费用背景，暂不直接压降。"
        certainty = 0.55
    else:
        management_level = "常规观察"
        management_reason = "暂未发现确定性异常"
        management_action = "保持月度监控，关注费用趋势和覆盖变化。"
        certainty = 0.2
    person["overAmount"] = round(over_amount, 2)
    person["managementLevel"] = management_level
    person["managementReason"] = management_reason
    person["managementAction"] = management_action
    person["priorityScore"] = round(
        over_amount
        + person["spent"] * 0.08
        + person["overstandardCount"] * 180
        + (3500 if management_level == "重点关注" else 1200 if management_level == "待了解" else 0)
        + certainty * 1000,
        2,
    )

people.sort(key=lambda item: (-item["priorityScore"], -item["spent"]))

groups = []
for group in sorted({person["group"] for person in people}):
    members = [person for person in people if person["group"] == group]
    spenders = [person for person in members if person["spent"] != 0]
    spent = sum(person["spent"] for person in members)
    tq = sum(person["travelQuota"] for person in members)
    cq = sum(person["carQuota"] for person in members)
    quota = tq + cq
    warning_people = sum(person["score"] >= 3 for person in members)
    immediate_people = sum(person["managementLevel"] == "重点关注" for person in members)
    verify_people = sum(person["managementLevel"] == "待了解" for person in members)
    over_amount = sum(person["overAmount"] for person in members)
    if immediate_people:
        management_level = "重点关注"
        problem = f"{immediate_people}人建议优先关注，累计超额/无额度影响约{round(over_amount):,}元"
        action = "部门负责人逐人确认额度配置、业务必要性和超规原因。"
    elif verify_people:
        management_level = "待了解"
        problem = f"{verify_people}人建议补充区域覆盖或活动安排"
        action = "补充活动、项目和拜访背景后，再判断额度是否需要调整。"
    else:
        management_level = "常规观察"
        problem = "当前未发现确定性高的异常"
        action = "维持月度监控，重点观察人均和单次费用变化。"
    groups.append(
        {
            "group": group,
            "headcount": sum(person["quota"] > 0 for person in members),
            "spenderCount": len(spenders),
            "spent": round(spent, 2),
            "travelSpent": round(sum(person["travelSpent"] for person in members), 2),
            "carSpent": round(sum(person["carSpent"] for person in members), 2),
            "quota": round(quota, 2),
            "travelQuota": round(tq, 2),
            "carQuota": round(cq, 2),
            "rate": round(spent / quota, 6) if quota else None,
            "perHead": round(spent / max(sum(person["quota"] > 0 for person in members), 1), 2),
            "perSpender": round(spent / len(spenders), 2) if spenders else 0,
            "warningPeople": warning_people,
            "warningRate": round(warning_people / len(members), 6) if members else 0,
            "immediatePeople": immediate_people,
            "verifyPeople": verify_people,
            "overAmount": round(over_amount, 2),
            "managementLevel": management_level,
            "problem": problem,
            "action": action,
            "priorityScore": round(
                over_amount + immediate_people * 5000 + verify_people * 1200 + spent * 0.03,
                2,
            ),
            "topPeople": [person["name"] for person in sorted(members, key=lambda item: item["spent"], reverse=True)[:3]],
        }
    )

monthly = []
for month in MONTHS:
    rows = [row for row in raw if row["month"] == month]
    month_people = [person for person in people if any(item["month"] == month and item["spent"] != 0 for item in person["monthly"])]
    item = {
        "month": month,
        "spent": round(sum(row["amount"] for row in rows), 2),
        "spenders": len(month_people),
        "orders": len({row["order"] for row in rows if row["order"] and row["amount"] > 0}),
    }
    for expense_type in ALL_TYPES:
        item[expense_type] = round(sum(row["amount"] for row in rows if row["type"] == expense_type), 2)
    item["quota"] = round(
        sum(person_month["quota"] for person in people for person_month in person["monthly"] if person_month["month"] == month),
        2,
    )
    item["perSpender"] = round(item["spent"] / item["spenders"], 2) if item["spenders"] else 0
    item["avgOrder"] = round(item["spent"] / item["orders"], 2) if item["orders"] else 0
    monthly.append(item)

event_groups = defaultdict(list)
for row in raw:
    if row["date"] and row["destination"] and row["amount"] > 0:
        event_groups[(row["date"], row["destination"])].append(row)
events = []
for (event_date, destination), rows in event_groups.items():
    names = sorted({row["name"] for row in rows})
    if len(names) < 3:
        continue
    events.append(
        {
            "date": event_date,
            "destination": destination,
            "people": names,
            "count": len(names),
            "amount": round(sum(row["amount"] for row in rows), 2),
            "groups": sorted({row["group"] for row in rows}),
        }
    )
events.sort(key=lambda item: (item["count"], item["amount"]), reverse=True)

summary = {
    "travelSpent": round(sum(person["travelSpent"] for person in people), 2),
    "carSpent": round(sum(person["carSpent"] for person in people), 2),
    "spent": round(sum(person["spent"] for person in people), 2),
    "travelQuota": round(sum(person["travelQuota"] for person in people), 2),
    "carQuota": round(sum(person["carQuota"] for person in people), 2),
    "quota": round(sum(person["quota"] for person in people), 2),
    "headcount": sum(person["quota"] > 0 for person in people),
    "spenderCount": sum(person["spent"] != 0 for person in people),
    "warningPeople": sum(person["score"] >= 3 for person in people),
    "overPeople": sum("累计额度超额" in person["labels"] for person in people),
    "noQuotaPeople": sum("无额度但有消费" in person["labels"] for person in people),
    "immediatePeople": sum(person["managementLevel"] == "重点关注" for person in people),
    "verifyPeople": sum(person["managementLevel"] == "待了解" for person in people),
}
summary["rate"] = round(summary["spent"] / summary["quota"], 6) if summary["quota"] else 0
summary["perHead"] = round(summary["spent"] / summary["headcount"], 2) if summary["headcount"] else 0
summary["perSpender"] = round(summary["spent"] / summary["spenderCount"], 2) if summary["spenderCount"] else 0

output = {
    "title": "AI课堂业务部-分贝通看板",
    "generatedAt": datetime.now().strftime("%Y-%m-%d %H:%M"),
    "period": "2026年1–11月",
    "sourceRows": len(raw),
    "summary": summary,
    "supplementedQuota": {"monthlyTravel": 3500, "startMonths": supplemented_quota},
    "monthly": monthly,
    "groups": sorted(groups, key=lambda item: item["priorityScore"], reverse=True),
    "people": people,
    "events": events[:20],
}

fuel_quota = {"高瑞":1000,"杨乐":1000,"孙涛":1000,"刘艳":1000,"郭小敏":800,"董泊然":900,"马永亮":800,"徐帅":1000,"戴李茜":800,"胡才君":1000,"章菲":400,"孟凡超":200,"赵尊妮":300}
fuel_groups = dict(zip(fuel_quota, ["山东","湖北","山东","山东","广东","山东","福建","安徽","广东","广东","安徽","江苏","四川"]))
fuel_previous = json.loads((ROOT / "fuel-october.json").read_text())
fuel_rows = json.loads((ROOT / "fuel-november.json").read_text())
fuel_people = []
for name in sorted(set(fuel_quota) | {r["name"] for r in fuel_rows}):
    spent = round(sum(r["amount"] for r in fuel_rows if r["name"] == name), 2)
    quota = fuel_quota.get(name, 0)
    fuel_people.append({"name":name,"group":fuel_groups.get(name,next((r["group"] for r in fuel_rows if r["name"] == name),"其他")),"quota":quota,"spent":spent,"remaining":round(quota-spent,2)})
output["fuel"] = {"month":"11月","quota":sum(fuel_quota.values()),"spent":round(sum(r["amount"] for r in fuel_rows),2),"records":len(fuel_rows),"people":fuel_people}

output["fuel"]["cumulativeSpent"] = round(sum(r["amount"] for r in fuel_previous + fuel_rows), 2)

(ROOT / "ai-data.json").write_text(
    json.dumps(output, ensure_ascii=False, separators=(",", ":")),
    encoding="utf-8",
)
print(json.dumps(summary, ensure_ascii=False, indent=2))
print(f"AI records: {len(raw)}, people: {len(people)}, event clusters: {len(events)}")
