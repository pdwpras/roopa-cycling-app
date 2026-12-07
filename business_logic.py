from __future__ import annotations

from math import ceil, floor
from typing import Any


def default_extra_for_unit(unit_price: float) -> int:
    if unit_price >= 5_000_000:
        return 100_000
    if unit_price > 1_000_000:
        return 50_000
    if unit_price > 500_000:
        return 25_000
    if unit_price > 250_000:
        return 20_000
    if unit_price >= 50_000:
        return 15_000
    return 5_000 if unit_price > 0 else 0


def extra_total_for_part(quantity: float, unit_price: float, extra_amount: float) -> float:
    if quantity <= 0:
        return 0
    return extra_amount if 0 < unit_price < 50_000 else quantity * extra_amount


def calculate_transaction(
    parts: list[dict[str, Any]],
    labor: float,
    repaint: float,
    shipping: float,
    operational: float,
    markup_percent: float,
    final_price: float | None = None,
    part_sales: float | None = None,
) -> dict[str, float]:
    part_base_cost = sum(
        max(0, float(part.get("quantity", 0))) * max(0, float(part.get("unit_price", 0)))
        for part in parts
    )
    part_extra_cost = sum(
        extra_total_for_part(
            max(0, float(part.get("quantity", 0))),
            max(0, float(part.get("unit_price", 0))),
            max(
                0,
                float(
                    part.get("extra_amount")
                    if part.get("extra_manual")
                    else default_extra_for_unit(max(0, float(part.get("unit_price", 0))))
                ),
            ),
        )
        for part in parts
    )
    hpp = part_base_cost + part_extra_cost
    labor = max(0, float(labor))
    repaint = max(0, float(repaint))
    shipping = max(0, float(shipping))
    operational = max(0, float(operational))
    service_revenue = labor + repaint + shipping
    total_costs = hpp + operational
    recommended_part_sales = (
        ceil(total_costs * (1 + max(0, markup_percent) / 100) / 1000) * 1000
        if total_costs
        else 0
    )
    recommended = recommended_part_sales + service_revenue
    final_price = recommended if final_price is None else max(0, float(final_price))
    part_sales = max(0, final_price - service_revenue) if part_sales is None else max(0, float(part_sales))
    revenue_adjustment = final_price - part_sales - service_revenue
    gross_profit = final_price - hpp
    net_profit = gross_profit - operational
    return {
        "part_base_cost": part_base_cost,
        "part_extra_cost": part_extra_cost,
        "hpp": hpp,
        "labor": labor,
        "repaint": repaint,
        "shipping": shipping,
        "service_revenue": service_revenue,
        "operational": operational,
        "total_costs": total_costs,
        "recommended_part_sales": recommended_part_sales,
        "recommended": recommended,
        "final": final_price,
        "part_sales": part_sales,
        "revenue_adjustment": revenue_adjustment,
        "part_profit": part_sales - hpp,
        "gross_profit": gross_profit,
        "net_profit": net_profit,
    }


def allocate_mechanic_shares(
    pool: float,
    mechanics: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    total_hours = sum(float(item["hours"]) for item in mechanics)
    if pool <= 0 or total_hours <= 0:
        return [{**item, "payout": 0} for item in mechanics]

    allocations = []
    for item in mechanics:
        exact_payout = pool * float(item["hours"]) / total_hours
        allocations.append(
            {
                **item,
                "payout": floor(exact_payout),
                "remainder": exact_payout - floor(exact_payout),
            }
        )

    remaining = int(round(pool)) - sum(item["payout"] for item in allocations)
    remainder_order = sorted(
        range(len(allocations)),
        key=lambda index: (-allocations[index]["remainder"], allocations[index]["name"].casefold()),
    )
    for index in remainder_order[:remaining]:
        allocations[index]["payout"] += 1
    return [{key: value for key, value in item.items() if key != "remainder"} for item in allocations]


def summarize_month(
    records: list[dict[str, Any]],
    expenses: dict[str, float],
    month: str,
    current_month: str,
) -> dict[str, Any]:
    month_records = [record for record in records if str(record["date"]).startswith(month)]
    transaction_operations = sum(float(record.get("operational", 0)) for record in month_records)
    monthly_expenses = (
        float(expenses.get("electricity", 0))
        + float(expenses.get("rent", 0))
        + (float(expenses.get("equipment", 0)) if expenses.get("equipment_manual") else 0)
        if month < current_month
        else 0
    )
    transaction_profit = sum(float(record.get("net_profit", 0)) for record in month_records)
    parts_cost = sum(float(record.get("hpp", 0)) for record in month_records)
    part_profit = sum(float(record.get("part_profit", 0)) for record in month_records)

    detailed_records = [
        record
        for record in month_records
        if all(key in record for key in ("labor", "repaint", "operational"))
    ]
    service_records = [
        record
        for record in detailed_records
        if float(record.get("labor", 0)) + float(record.get("repaint", 0)) > 0
    ]
    missing_hours_records = [
        record for record in service_records if not record.get("mechanics")
    ]
    eligible_records = [record for record in service_records if record.get("mechanics")]
    service_revenue = sum(
        float(record.get("labor", 0)) + float(record.get("repaint", 0))
        for record in eligible_records
    )
    service_operations = sum(
        float(record.get("operational", 0)) for record in eligible_records
    )
    service_net = service_revenue - service_operations - monthly_expenses
    mechanic_pool = max(0, round(service_net))
    business_net = transaction_profit - monthly_expenses
    workshop_net = business_net - mechanic_pool

    mechanic_totals: dict[str, dict[str, Any]] = {}
    for record in eligible_records:
        for mechanic in record["mechanics"]:
            key = mechanic["name"].strip().casefold()
            total = mechanic_totals.setdefault(
                key, {"name": mechanic["name"].strip(), "hours": 0.0}
            )
            total["hours"] += float(mechanic["hours"])

    allocations = allocate_mechanic_shares(mechanic_pool, list(mechanic_totals.values()))
    return {
        "records": month_records,
        "transaction_operations": transaction_operations,
        "monthly_expenses": monthly_expenses,
        "transaction_profit": transaction_profit,
        "parts_cost": parts_cost,
        "part_profit": part_profit,
        "service_revenue": service_revenue,
        "service_operations": service_operations,
        "service_net": service_net,
        "mechanic_pool": mechanic_pool,
        "business_net": business_net,
        "workshop_net": workshop_net,
        "allocations": allocations,
        "missing_hours_count": len(missing_hours_records),
        "legacy_count": len(month_records) - len(detailed_records),
    }
