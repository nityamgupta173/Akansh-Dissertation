import re
RULES = [
 # (archetype, regex) evaluated in order
 ("Collective / market infra", r"RBSH|Rural Business|CA/Cold|Cold Storage|grading lines|Reefer|Refrigeration vehicle|Custom Hiring|CHCs|Machinery Banks|Milk SHG|Milk Value Addition|Fodder Depots|FPO|Common Facilitation|Highland Pastures|Soil Testing|Village Seed Banks|Seed Processing Unit|Grain Storage|Revolving Fund|Honey Collection|CSP - Organizational|Animal health camps|requirements for AI|micro irrigation/water harvesting/inter linking|Skill Development|Startup Skilling|Spawn Production Labs|Feed Manufacturing|Composite Broiler|Pasteurized Compost Making Unit|Apiculture Equipment Manufacturing|Mushroom Canning"),
 ("Long-gestation asset", r"Orchard|orchards|Nursery|nurseries|nursery|Mother Block|Root Stock|fruit Plantation|boundary plantation|Heifer|Mulberry plantation|MAP cultivation|RAIN FED|Fisheries units|LIT Mother"),
 ("Seasonal input", r"Open Field Vegetable|Area expansion|crop seed|vegetable seeds|spawn of mushroom|Pasteurized Compost Bags|varietal demonstration|Fodder Production in orchards|Fodder slips|FODDER RESOURCES|mineral mixture|poultry birds|Planting Material|integrate farming system"),
]
def archetype(act):
    for name, rx in RULES:
        if re.search(rx, act, flags=re.I):
            # 'Fodder Production in orchards' is a seasonal input, not an orchard
            if name=="Long-gestation asset" and re.search(r"Fodder Production in orchards", act, re.I):
                continue
            return name
    return "Quick-yield asset"
