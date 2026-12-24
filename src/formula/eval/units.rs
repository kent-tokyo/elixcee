//! CONVERT's units, spelled the way Excel spells them (case matters).

use super::engineering::UnitDef;

/// `(names, category, size in the category's base unit, takes metric prefixes)`
#[rustfmt::skip]
const UNITS: &[(&str, &str, f64, bool)] = &[
    ("g", "mass", 0.001, true), ("sg", "mass", 14.5939029372064, false),
    ("lbm", "mass", 0.45359237, false), ("u", "mass", 1.660538782e-27, true),
    ("ozm", "mass", 0.028349523125, false), ("grain", "mass", 6.479891e-5, false),
    ("cwt shweight", "mass", 45.359237, false), ("uk_cwt lcwt hweight", "mass", 50.80234544, false),
    ("stone", "mass", 6.35029318, false), ("ton", "mass", 907.18474, false),
    ("uk_ton LTON brton", "mass", 1016.0469088, false),
    ("m", "length", 1.0, true), ("mi", "length", 1609.344, false),
    ("Nmi", "length", 1852.0, false), ("in", "length", 0.0254, false),
    ("ft", "length", 0.3048, false), ("yd", "length", 0.9144, false),
    ("ang", "length", 1e-10, true), ("ell", "length", 1.143, false),
    ("ly", "length", 9.4607304725808e15, true), ("parsec pc", "length", 3.08567758128155e16, true),
    ("Picapt Pica", "length", 0.0254 / 72.0, false), ("pica", "length", 0.0254 / 6.0, false),
    ("survey_mi", "length", 1609.3472186944373, false),
    ("yr", "time", 31_557_600.0, false), ("day d", "time", 86_400.0, false),
    ("hr", "time", 3_600.0, false), ("mn min", "time", 60.0, false), ("sec s", "time", 1.0, true),
    ("Pa p", "pressure", 1.0, true), ("atm at", "pressure", 101_325.0, true),
    ("mmHg", "pressure", 133.322, true), ("psi", "pressure", 6_894.757293168361, false),
    ("Torr", "pressure", 133.32236842105263, false),
    ("N", "force", 1.0, true), ("dyn dy", "force", 1e-5, true),
    ("lbf", "force", 4.4482216152605, false), ("pond", "force", 0.00980665, true),
    ("J", "energy", 1.0, true), ("e", "energy", 1e-7, true), ("c", "energy", 4.184, true),
    ("cal", "energy", 4.1868, true), ("eV ev", "energy", 1.602176487e-19, true),
    ("HPh hh", "energy", 2_684_519.537696173, false), ("Wh wh", "energy", 3_600.0, true),
    ("flb", "energy", 1.3558179483314003, false), ("BTU btu", "energy", 1_055.05585262, false),
    ("HP h", "power", 745.6998715822701, false), ("PS", "power", 735.49875, false),
    ("W w", "power", 1.0, true),
    ("T", "magnetism", 1.0, true), ("ga", "magnetism", 1e-4, true),
    ("tsp", "volume", 4.92892159375e-6, false), ("tspm", "volume", 5e-6, false),
    ("tbs", "volume", 1.478676478125e-5, false), ("oz", "volume", 2.95735295625e-5, false),
    ("cup", "volume", 2.365882365e-4, false), ("pt us_pt", "volume", 4.73176473e-4, false),
    ("uk_pt", "volume", 5.6826125e-4, false), ("qt", "volume", 9.46352946e-4, false),
    ("uk_qt", "volume", 1.1365225e-3, false), ("gal", "volume", 3.785411784e-3, false),
    ("uk_gal", "volume", 4.54609e-3, false), ("l L lt", "volume", 0.001, true),
    ("barrel", "volume", 0.158987294928, false), ("bushel", "volume", 0.03523907016688, false),
    ("GRT regton", "volume", 2.8316846592, false), ("MTON", "volume", 1.13267386368, false),
    ("uk_acre", "area", 4_046.8564224, false), ("us_acre", "area", 4_046.872609874252, false),
    ("ar", "area", 100.0, true), ("ha", "area", 10_000.0, false), ("Morgen", "area", 2_500.0, false),
    ("admkn", "speed", 0.5147733333333333, false), ("kn", "speed", 1852.0 / 3600.0, false),
    ("m/h m/hr", "speed", 1.0 / 3600.0, true), ("m/s m/sec", "speed", 1.0, true),
    ("mph", "speed", 0.44704, false),
    ("bit", "information", 1.0, true), ("byte", "information", 8.0, true),
];

#[rustfmt::skip]
const PREFIXES: &[(&str, f64)] = &[
    ("da", 1e1), ("Y", 1e24), ("Z", 1e21), ("E", 1e18), ("P", 1e15), ("T", 1e12), ("G", 1e9),
    ("M", 1e6), ("k", 1e3), ("h", 1e2), ("e", 1e1), ("d", 1e-1), ("c", 1e-2), ("m", 1e-3),
    ("u", 1e-6), ("n", 1e-9), ("p", 1e-12), ("f", 1e-15), ("a", 1e-18), ("z", 1e-21), ("y", 1e-24),
];

/// Prefixes of `bit` and `byte` only.
#[rustfmt::skip]
const BINARY_PREFIXES: &[(&str, i32)] = &[
    ("Yi", 80), ("Zi", 70), ("Ei", 60), ("Pi", 50), ("Ti", 40), ("Gi", 30), ("Mi", 20), ("ki", 10),
];

fn exact(name: &str) -> Option<&'static (&'static str, &'static str, f64, bool)> {
    UNITS.iter().find(|u| u.0.split(' ').any(|n| n == name))
}

/// The unit and the factor its prefix adds.
fn prefixed(name: &str) -> Option<(&'static str, f64, f64)> {
    if let Some(u) = exact(name) {
        return Some((u.1, u.2, 1.0));
    }
    for &(prefix, bits) in BINARY_PREFIXES {
        if let Some(u) = name.strip_prefix(prefix).and_then(exact)
            && u.1 == "information"
        {
            return Some((u.1, u.2, 2f64.powi(bits)));
        }
    }
    PREFIXES.iter().find_map(|&(prefix, factor)| {
        let u = exact(name.strip_prefix(prefix)?).filter(|u| u.3)?;
        Some((u.1, u.2, factor))
    })
}

/// `(category, size, offset)`: base = (value + offset) * size.
pub(super) fn excel_unit(name: &str) -> Option<UnitDef> {
    let temperature = |scale, offset| {
        Some(UnitDef {
            category: "temperature",
            scale,
            offset,
        })
    };
    match name {
        "C" | "cel" => return temperature(1.0, 0.0),
        "F" | "fah" => return temperature(5.0 / 9.0, -32.0),
        "K" | "kel" => return temperature(1.0, -273.15),
        "Rank" => return temperature(5.0 / 9.0, -491.67),
        "Reau" => return temperature(1.25, 0.0),
        _ => {}
    }
    if let Some((category, size, factor)) = prefixed(name) {
        return Some(UnitDef {
            category,
            scale: size * factor,
            offset: 0.0,
        });
    }
    // Squared and cubed lengths: `km2`, `ft^3`.
    let (base, power) = if let Some(base) = name.strip_suffix('2') {
        (base, 2)
    } else {
        (name.strip_suffix('3')?, 3)
    };
    let (category, size, factor) = prefixed(base.strip_suffix('^').unwrap_or(base))?;
    (category == "length").then(|| UnitDef {
        category: if power == 2 { "area" } else { "volume" },
        scale: (size * factor).powi(power),
        offset: 0.0,
    })
}
