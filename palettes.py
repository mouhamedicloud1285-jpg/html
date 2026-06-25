"""Colour palette definitions for the PPTX agent builder."""

PALETTES = {
    "ocean": {
        "primary":    "1A4F6E",
        "secondary":  "2E86AB",
        "accent":     "A8DADC",
        "background": "F0F7FA",
        "text":       "1C2B36",
    },
    "earth": {
        "primary":    "5C3D1E",
        "secondary":  "A0522D",
        "accent":     "D4A373",
        "background": "FDF6EC",
        "text":       "2C1810",
    },
    "forest": {
        "primary":    "1B4332",
        "secondary":  "2D6A4F",
        "accent":     "74C69D",
        "background": "F0FAF4",
        "text":       "0D1F17",
    },
    "sunset": {
        "primary":    "9E2A2B",
        "secondary":  "E07A5F",
        "accent":     "F2CC8F",
        "background": "FEF9F0",
        "text":       "2C0A0A",
    },
    "midnight": {
        "primary":    "0D1B2A",
        "secondary":  "1B2A4A",
        "accent":     "5BC0EB",
        "background": "E8ECF1",
        "text":       "0D1B2A",
    },
    "savanna": {
        "primary":    "7B4F2E",
        "secondary":  "C17F3A",
        "accent":     "E9C46A",
        "background": "FDF8EE",
        "text":       "2E1503",
    },
}

PALETTE_KEYWORDS = {
    "ocean":    ["water", "ocean", "sea", "climate", "fish", "fisheries", "blue", "marine", "coastal"],
    "earth":    ["agriculture", "farm", "land", "soil", "crop", "food", "meat", "livestock", "protein"],
    "forest":   ["forest", "green", "nature", "environment", "biodiversity", "tree", "carbon"],
    "sunset":   ["energy", "fire", "transformation", "urgency", "crisis", "gap", "imbalance"],
    "midnight": ["data", "technology", "digital", "ai", "cyber", "finance", "analytics"],
    "savanna":  ["africa", "senegal", "sahel", "savanna", "west africa", "pastoral", "traditional"],
}


def auto_select_palette(topic: str) -> str:
    """Return the best-matching palette name for a given topic string."""
    topic_lower = topic.lower()
    scores = {name: 0 for name in PALETTES}
    for name, keywords in PALETTE_KEYWORDS.items():
        for kw in keywords:
            if kw in topic_lower:
                scores[name] += 1
    best = max(scores, key=lambda k: scores[k])
    return best if scores[best] > 0 else "earth"
