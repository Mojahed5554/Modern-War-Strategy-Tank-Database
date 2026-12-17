# قاموس حقول V0.3

- **id** (string, identifier): Stable equipment identifier used by Godot and relational tables. — lowercase kebab-case; unique
- **variant** (string|null, text): Specific variant name when the record is variant-specific. — null when the record is a family-level profile
- **engineering_specs.combat_weight_kg** (number|null, kg): Published combat/configuration weight when source-supported. — null if unavailable; configuration differences must be noted
- **engineering_specs.length_m/width_m/height_m** (number|null, m): Published dimensions with source-specific measurement convention. — do not mix hull and overall dimensions
- **engineering_specs.crew_count** (integer|null, people): Published crew size. — null if not verified
- **engineering_specs.horsepower** (number|null, hp): Published engine power. — not a game score
- **engineering_specs.max_speed_kmh** (number|string|null, km/h): Published maximum speed. — preserve ranges as strings when sources disagree
- **armament.*** (mixed, varies): General public armament facts only. — no ammunition construction, penetration, weaknesses, or usage instructions
- **armor_and_protection.*** (mixed, qualitative): General protection-system presence or type. — no thicknesses, weak points, or penetration calculations
- **electronics.*** (mixed, qualitative): Publicly documented electronic and sighting systems. — unknown when no source supports the field
- **game_stats.*** (integer|null, 1-10): Abstract game-balance values. — design estimates, never military facts; null until scored by the agreed rubric
- **images.*** (mixed, URL/status): Reference page, direct image, attribution and reuse status. — commercial_reuse is not_verified unless file-level license is checked
- **sources** (array[string], source IDs): Foreign keys into Sources. — every ID must exist in the source table
- **confidence** (string, qualitative): Overall confidence for the current record. — confirmed, high, medium, low, unknown; field-level evidence still takes precedence
- **last_verified** (date, YYYY-MM-DD): Date the current evidence set was last processed. — not necessarily a fresh verification of every field