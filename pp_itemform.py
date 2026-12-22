"""Turn a Petpooja item record into the payload the portal's own edit form saves.

Saving an item replaces the whole form, so every field has to be carried across.
tests/test_itemform.py holds portal-produced examples that this must match exactly.
"""
import math

EXPOSE, ORDER_TYPES, UNITS = (1, 3, 50, 9), (1, 2, 3), {str(n) for n in range(1, 16)}
DESCRIPTION_TAGS = {"veg": {578, 581, 582}, "non-veg": {579, 580, 581, 582}, "egg": {581, 582}}


def num(v):
    """JavaScript Number(): None when it is not a finite number. Whole numbers come back as int."""
    if isinstance(v, bool):
        return int(v)
    try:
        n = float(v if v not in ("",) else 0)
    except (TypeError, ValueError):
        return None
    if not math.isfinite(n):
        return None
    return int(n) if n == int(n) else n


def _text(d, k):
    v = d.get(k)
    return v if isinstance(v, str) else ""


def _optional(v):
    return None if v is None or v == "" else num(v)


def _unit(v):
    if v is None or v == "":
        return None
    n = num(v)
    return n if str(n) in UNITS else None


def _markup(price, pct):
    return math.floor((price * (1 + pct / 100) + 2 ** -52) * 100 + 0.5) / 100


def _platform_rows(rows):
    return [r for r in rows if (r.get("order_type") or 0) > 3]


def _uneven(rows):
    seen = [num(r["modified_price"]) for r in _platform_rows(rows)
            if r["modified_price"] not in ("", None)]
    return len(set(n for n in seen if n is not None)) > 1


def _integrated_pricing(item):
    """i_c: 1 = platforms are base + %, 2 = each platform has its own price, 3 = one shared price."""
    saved = (item["info"].get("extra_info") or {}).get("i_c")
    saved = saved if isinstance(saved, dict) else {}
    key = "" if saved.get("key") is None else str(saved["key"])
    value = "" if saved.get("value") is None else str(saved["value"])
    variants, rows = item["modifiers"]["variants"], item["channels"]["in_house"]
    if key == "1":
        pct = num(value) or 0
        groups = ([(v["price"], v["area_prices"]) for v in variants] if variants
                  else [(item["info"].get("price") or 0, rows)])
        if all(num(r["modified_price"]) == _markup(price, pct)
               for price, rs in groups for r in _platform_rows(rs)):
            ok = value.strip() and num(value) is not None and 0 < pct <= 100
            return {"key": "1", "value": str(num(math.floor(pct * 100 + 0.5) / 100)) if ok else ""}
    uneven = any(_uneven(v["area_prices"]) for v in variants) if variants else _uneven(rows)
    return {"key": "2" if key == "2" or uneven else "3", "value": ""}


def _addon(g):
    return {k: g[k] for k in ("addon_group_id", "addon_item_selection",
                              "addon_item_selection_min", "addon_item_selection_max")}


def _modifiers(m):
    variants = [dict(v, addon_groups=[_addon(g) for g in v["addon_groups"]]) for v in m["variants"]]
    groups = [_addon(g) for g in m["addon_groups"]]
    if variants and not (m["addon_based_on"] == 1 and not groups):
        for v in variants:      # item-level add-ons move onto every variation
            merged = {g["addon_group_id"]: g for g in groups}
            for g in v["addon_groups"]:
                merged.setdefault(g["addon_group_id"], g)
            v["addon_groups"] = list(merged.values())
        groups = []
    addons = any(v["addon_groups"] for v in variants) if variants else bool(groups)
    return {"allow_variation": int(bool(variants)), "allow_addon": int(addons),
            "addon_based_on": int(bool(variants)),
            "variants": [{**({} if v.get("variation_id") is None else {"variation_id": v["variation_id"]}),
                          "name": v["name"], "online_display_name": v["online_display_name"],
                          "short_name": v["short_name"], "price": v["price"],
                          "packing_charges": v["packing_charges"] or 0,
                          "status": int(v["status"] == 1), "sap_code": (v.get("sap_code") or "").strip(),
                          "profit_margin": v["profit_margin"], "area_prices": v["area_prices"],
                          "addon_groups": v["addon_groups"]} for v in variants],
            "addon_groups": groups}


def payload(item):
    """The unchanged form for this item. Edit the result, then PUT it."""
    i, tags = item["info"], item["tags"]
    x = i.get("extra_info") or {}
    mods, dietary = _modifiers(item["modifiers"]), i.get("dietary") or "veg"
    has_variants = bool(mods["variants"])
    prep = i.get("minimum_delivery_time")
    size = x.get("portion_size_value", None)
    size = size if size is not None else x.get("p_size_value")
    tag = tags.get("description_tag")
    was_open = i.get("open_item") == 1
    info = {
        "category_id": num(i.get("category_id")) or 0, "name": i.get("name") or "",
        "online_display_name": i.get("online_display_name") or None,
        "short_name": i.get("short_name") or "", "dietary": dietary,
        "price": 0 if has_variants else i.get("price") or 0,
        "reduced_price": None if has_variants else i.get("reduced_price"),
        "packing_charges": 0 if has_variants else i.get("packing_charges") or 0,
        "type": "M", "description": i.get("description") or None,
        "minimum_delivery_time": prep if isinstance(prep, (int, float)) and prep >= 1 else 0,
        "ignore_taxes": int(i.get("ignore_taxes") == 1),
        "ignore_discounts": int(i.get("ignore_discounts") == 1),
        **({"open_item": 0} if was_open and (has_variants or mods["allow_addon"]) else {}),
        "hsn_code": i.get("hsn_code") or None,
        "sap_code": None if has_variants else i.get("sap_code") or None,
        "goods_attribute": i.get("goods_attribute") or None, "days_id": i.get("days_id"),
        "schedule": _schedule(i["schedule"]),
        "order_type": [v for v in i.get("order_type") or [] if v in EXPOSE],
        "desktop_order_type": [v for v in i.get("desktop_order_type") or [] if v in ORDER_TYPES],
        "extra_info": {
            "alt_lang": _text(x, "alt_lang"), "alt_lang_desc": _text(x, "alt_lang_desc"),
            "portion_size": _unit(x.get("portion_size")), "portion_size_value": _optional(size),
            "weight": _optional(x.get("weight")), "weight_unit": _unit(x.get("weight_unit")),
            "m_d": _text(x, "m_d") or None, "e_d": _text(x, "e_d") or None, "serving_size": "",
            "bone_property": (_text(x, "bone_property") or "NOT_APPLICABLE") if dietary == "non-veg" else None,
            "rm_dinein_qr": int(num(x.get("rm_dinein_qr")) == 1),
            "ignore_addon": int(num(x.get("ignore_addon")) == 1),
            "ig_pc": int(num(x.get("ig_pc")) == 1),
            "i_c": _integrated_pricing(item), "ih_c": {"key": "2", "value": ""}}}
    rows = item["channels"]["in_house"]
    return {
        "info": info, "modifiers": mods,
        **({"channels": {"in_house": [
            {"restaurant_area_id": r["restaurant_area_id"], "modified_price": r["modified_price"],
             "modified_reduced_price": r.get("modified_reduced_price"), "status": int(r["status"] == 1)}
            for r in rows], "integrated": []}} if rows else {}),
        "taxes": {"tax_ids": _ids(item["taxes"]["tax_ids"])},
        "tags": {"attributes": _ids(tags["attributes"]), "recommended": tags.get("recommended") is True,
                 "favorite": tags.get("favorite") is True,
                 "description_tag": num(tag) if tag and num(tag) in DESCRIPTION_TAGS.get(dietary, ()) else None},
        "upsell": {"suggested_items": _ids([u["id"] for u in item["upsell"]["suggested_items"]])}}


def _ids(values):
    return [n for n in map(num, values) if isinstance(n, int) and n > 0]


def _schedule(s):
    blocks = []
    for b in s.get("blocks") or []:
        days = [d for d in dict.fromkeys(b["days"]) if isinstance(d, int) and 0 <= d <= 6]
        windows = [{"from": w["from"], "to": w["to"]} for w in b["windows"] if w["from"] and w["to"]]
        if days and windows:
            blocks.append({"days": days, "windows": windows})
    on = bool(s.get("enabled") and blocks)
    return {"enabled": on, "blocks": blocks if on else []}


def new_item(name, category_id, price, code, areas, on_areas, **o):
    """The payload the portal's Add Item page sends for a plain item without variations."""
    blank = {"info": {"category_id": category_id, "name": name, "online_display_name": o.get("online_name"),
                      "short_name": code, "dietary": o.get("dietary") or "veg", "price": price,
                      "packing_charges": o.get("packing") or 0, "description": o.get("description"),
                      "minimum_delivery_time": 30, "hsn_code": o.get("hsn"),
                      "goods_attribute": o.get("supply") or "services", "days_id": None,
                      "schedule": {}, "order_type": [1, 3, 9, 50], "desktop_order_type": [1, 2, 3],
                      "extra_info": {}},
             "modifiers": {"variants": [], "addon_groups": [], "addon_based_on": 0},
             "channels": {"in_house": [
                 {"restaurant_area_id": a["id"], "modified_price": price,
                  "status": int(a["id"] in on_areas)} for a in areas]},
             "taxes": {"tax_ids": o.get("tax_ids") or []},
             "tags": {"attributes": []}, "upsell": {"suggested_items": []}}
    return {**payload(blank), "nutrition": {
        **dict.fromkeys(["food_amount", "calories", "protein", "carbohydrate", "total_fat", "fiber", "total_sugar",
                         "sodium", "cholesterol", "trans_fat", "saturated_fat", "added_sugar", "per_product"]),
        "vitamins": [], "minerals": [], "additive_map": {}, "allergens": [],
        **dict.fromkeys(["additional_info", "remark", "serving_info", "ingredients"], "")}}
