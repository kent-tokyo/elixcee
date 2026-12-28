//! The cell formats of a `.xlsx` package's `styles.xml` in full, for the
//! binary writers: fonts, fills, borders and alignment.

#![cfg_attr(target_family = "wasm", allow(dead_code))]

use super::*;

pub(crate) type Rgb = [u8; 3];

#[derive(Clone, Debug, PartialEq, Eq, Hash)]
pub(crate) struct Font {
    pub(crate) name: String,
    /// In twentieths of a point.
    pub(crate) height: u16,
    pub(crate) bold: bool,
    pub(crate) italic: bool,
    pub(crate) underline: bool,
    pub(crate) strike: bool,
    pub(crate) color: Option<Rgb>,
}

impl Default for Font {
    fn default() -> Self {
        Self {
            name: "Calibri".to_string(),
            height: 220,
            bold: false,
            italic: false,
            underline: false,
            strike: false,
            color: None,
        }
    }
}

/// One edge: the BIFF line style code (0 is none) and its color.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq, Hash)]
pub(crate) struct Edge {
    pub(crate) line: u8,
    pub(crate) color: Option<Rgb>,
}

#[derive(Clone, Debug, Default, PartialEq, Eq, Hash)]
pub(crate) struct CellFormat {
    pub(crate) font: Font,
    /// The color of a solid fill.
    pub(crate) fill: Option<Rgb>,
    /// Left, right, top, bottom.
    pub(crate) borders: [Edge; 4],
    /// 0 general, 1 left, 2 center, 3 right, 4 fill, 5 justify,
    /// 6 center across, 7 distributed.
    pub(crate) horizontal: u8,
    /// 0 top, 1 center, 2 bottom, 3 justify, 4 distributed.
    pub(crate) vertical: Option<u8>,
    pub(crate) wrap: bool,
    pub(crate) indent: u8,
}

/// Office's theme colors in `theme="n"` order.
const OFFICE_THEME: [u32; 10] = [
    0xFFFFFF, 0x000000, 0xE7E6E6, 0x44546A, 0x4472C4, 0xED7D31, 0xA5A5A5, 0xFFC000, 0x5B9BD5,
    0x70AD47,
];

/// The first 64 entries of the legacy indexed palette.
const INDEXED: [u32; 64] = [
    0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, 0x000000,
    0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, 0x800000, 0x008000,
    0x000080, 0x808000, 0x800080, 0x008080, 0xC0C0C0, 0x808080, 0x9999FF, 0x993366, 0xFFFFCC,
    0xCCFFFF, 0x660066, 0xFF8080, 0x0066CC, 0xCCCCFF, 0x000080, 0xFF00FF, 0xFFFF00, 0x00FFFF,
    0x800080, 0x800000, 0x008080, 0x0000FF, 0x00CCFF, 0xCCFFFF, 0xCCFFCC, 0xFFFF99, 0x99CCFF,
    0xFF99CC, 0xCC99FF, 0xFFCC99, 0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00, 0xFF9900, 0xFF6600,
    0x666699, 0x969696, 0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366, 0x333399,
    0x333333,
];

fn rgb(value: u32) -> Rgb {
    [(value >> 16) as u8, (value >> 8) as u8, value as u8]
}

/// The theme's colors in `theme="n"` order, from `theme1.xml`.
fn theme_colors(xml: Option<&str>) -> [u32; 10] {
    let mut colors = OFFICE_THEME;
    let Some(xml) = xml else {
        return colors;
    };
    // The scheme lists dk1 and lt1 the other way round from the indices.
    let names = [
        "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5",
        "accent6",
    ];
    let mut slot = None;
    let mut iter = XmlIter::new(xml);
    while let Some(event) = iter.next_ev() {
        if let Ev::Open(tag, attrs) | Ev::SelfClose(tag, attrs) = event {
            let local = tag.rsplit(':').next().unwrap_or(tag);
            if let Some(found) = names.iter().position(|&n| n == local) {
                slot = Some(found);
            } else if let Some(at) = slot {
                let value = match local {
                    "srgbClr" => attr_get(&attrs, "val"),
                    "sysClr" => attr_get(&attrs, "lastClr"),
                    _ => None,
                };
                if let Some(value) = value.and_then(|v| u32::from_str_radix(v, 16).ok()) {
                    colors[at] = value;
                    slot = None;
                }
            }
        }
    }
    colors
}

/// Lighten (positive) or darken (negative) by a theme tint.
fn tinted(color: Rgb, tint: f64) -> Rgb {
    color.map(|part| {
        let part = f64::from(part);
        let mixed = if tint < 0.0 {
            part * (1.0 + tint)
        } else {
            part + (255.0 - part) * tint
        };
        mixed.round().clamp(0.0, 255.0) as u8
    })
}

fn color(attrs: &[Attr<'_>], theme: &[u32; 10]) -> Option<Rgb> {
    let base = if let Some(value) = attr_get(attrs, "rgb") {
        let digits = value.get(value.len().checked_sub(6)?..)?;
        rgb(u32::from_str_radix(digits, 16).ok()?)
    } else if let Some(index) = attr_get(attrs, "theme") {
        rgb(*theme.get(index.parse::<usize>().ok()?)?)
    } else {
        rgb(*INDEXED.get(attr_get(attrs, "indexed")?.parse::<usize>().ok()?)?)
    };
    let tint = attr_get(attrs, "tint").and_then(|t| t.parse::<f64>().ok());
    Some(match tint {
        Some(tint) if tint.is_finite() => tinted(base, tint),
        _ => base,
    })
}

fn flag(attrs: &[Attr<'_>]) -> bool {
    !matches!(attr_get(attrs, "val"), Some("0" | "false" | "none"))
}

fn font(xml: &str, theme: &[u32; 10]) -> Font {
    let mut font = Font::default();
    let mut iter = XmlIter::new(xml);
    while let Some(event) = iter.next_ev() {
        if let Ev::Open(tag, attrs) | Ev::SelfClose(tag, attrs) = event {
            match tag.rsplit(':').next().unwrap_or(tag) {
                "name" => {
                    if let Some(name) = attr_get(&attrs, "val").filter(|n| n.len() <= 93) {
                        font.name = xml_unescape(name);
                    }
                }
                "sz" => {
                    if let Some(size) = attr_get(&attrs, "val").and_then(|v| v.parse::<f64>().ok())
                    {
                        font.height = (size * 20.0).round().clamp(20.0, 8191.0) as u16;
                    }
                }
                "b" => font.bold = flag(&attrs),
                "i" => font.italic = flag(&attrs),
                "u" => font.underline = flag(&attrs),
                "strike" => font.strike = flag(&attrs),
                "color" => font.color = color(&attrs, theme),
                _ => {}
            }
        }
    }
    font
}

fn fill(xml: &str, theme: &[u32; 10]) -> Option<Rgb> {
    let mut solid = false;
    let mut iter = XmlIter::new(xml);
    while let Some(event) = iter.next_ev() {
        if let Ev::Open(tag, attrs) | Ev::SelfClose(tag, attrs) = event {
            match tag.rsplit(':').next().unwrap_or(tag) {
                "patternFill" => solid = attr_get(&attrs, "patternType") == Some("solid"),
                "fgColor" if solid => return color(&attrs, theme),
                _ => {}
            }
        }
    }
    None
}

fn line_code(style: &str) -> u8 {
    [
        "thin",
        "medium",
        "dashed",
        "dotted",
        "thick",
        "double",
        "hair",
        "mediumDashed",
        "dashDot",
        "mediumDashDot",
        "dashDotDot",
        "mediumDashDotDot",
        "slantDashDot",
    ]
    .iter()
    .position(|&known| known == style)
    .map_or(0, |at| at as u8 + 1)
}

fn borders(xml: &str, theme: &[u32; 10]) -> [Edge; 4] {
    let mut edges = [Edge::default(); 4];
    let mut current = None;
    let mut iter = XmlIter::new(xml);
    while let Some(event) = iter.next_ev() {
        if let Ev::Open(tag, attrs) | Ev::SelfClose(tag, attrs) = event {
            let side = match tag.rsplit(':').next().unwrap_or(tag) {
                "left" | "start" => Some(0),
                "right" | "end" => Some(1),
                "top" => Some(2),
                "bottom" => Some(3),
                "color" => {
                    if let Some(side) = current {
                        let edge: &mut Edge = &mut edges[side];
                        edge.color = color(&attrs, theme);
                    }
                    continue;
                }
                _ => None,
            };
            current = side;
            if let Some(side) = side {
                edges[side].line = attr_get(&attrs, "style").map_or(0, line_code);
            }
        }
    }
    edges
}

fn alignment(xml: &str, format: &mut CellFormat) {
    let mut iter = XmlIter::new(xml);
    while let Some(event) = iter.next_ev() {
        let (Ev::Open(tag, attrs) | Ev::SelfClose(tag, attrs)) = event else {
            continue;
        };
        if tag.rsplit(':').next() != Some("alignment") {
            continue;
        }
        format.horizontal = match attr_get(&attrs, "horizontal") {
            Some("left") => 1,
            Some("center") => 2,
            Some("right") => 3,
            Some("fill") => 4,
            Some("justify") => 5,
            Some("centerContinuous") => 6,
            Some("distributed") => 7,
            _ => 0,
        };
        format.vertical = match attr_get(&attrs, "vertical") {
            Some("top") => Some(0),
            Some("center") => Some(1),
            Some("bottom") => Some(2),
            Some("justify") => Some(3),
            Some("distributed") => Some(4),
            _ => None,
        };
        format.wrap = matches!(attr_get(&attrs, "wrapText"), Some("1" | "true"));
        format.indent = attr_get(&attrs, "indent")
            .and_then(|v| v.parse::<u8>().ok())
            .map_or(0, |v| v.min(15));
    }
}

/// The `<cellXfs>` entries of `styles.xml`, in order: a cell's `s="n"` is an
/// index into the result.
pub(crate) fn cell_formats(styles: &str, theme: Option<&str>) -> Vec<CellFormat> {
    let theme = theme_colors(theme);
    let fonts: Vec<Font> = extract_records(styles, "fonts", "font")
        .iter()
        .map(|xml| font(xml, &theme))
        .collect();
    let fills: Vec<Option<Rgb>> = extract_records(styles, "fills", "fill")
        .iter()
        .map(|xml| fill(xml, &theme))
        .collect();
    let edges: Vec<[Edge; 4]> = extract_records(styles, "borders", "border")
        .iter()
        .map(|xml| borders(xml, &theme))
        .collect();
    extract_records(styles, "cellXfs", "xf")
        .iter()
        .map(|xml| {
            let mut format = CellFormat::default();
            let mut iter = XmlIter::new(xml);
            if let Some(Ev::Open(_, attrs) | Ev::SelfClose(_, attrs)) = iter.next_ev() {
                let index =
                    |name| attr_get(&attrs, name).and_then(|v: &str| v.parse::<usize>().ok());
                if let Some(font) = index("fontId").and_then(|n| fonts.get(n)) {
                    format.font = font.clone();
                }
                format.fill = index("fillId").and_then(|n| fills.get(n).copied().flatten());
                if let Some(border) = index("borderId").and_then(|n| edges.get(n)) {
                    format.borders = *border;
                }
            }
            alignment(xml, &mut format);
            format
        })
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn fonts_fills_borders_and_alignment() {
        let styles = r#"<styleSheet><fonts><font><sz val="11"/><name val="Calibri"/></font>
            <font><b/><i val="0"/><sz val="16"/><color theme="4" tint="-0.5"/><name val="A&amp;B"/></font></fonts>
            <fills><fill><patternFill patternType="none"/></fill>
            <fill><patternFill patternType="solid"><fgColor indexed="10"/></patternFill></fill></fills>
            <borders><border/><border><left style="thin"><color rgb="FF0000FF"/></left><right/>
            <bottom style="double"/></border></borders>
            <cellXfs><xf fontId="0" fillId="0" borderId="0"/>
            <xf fontId="1" fillId="1" borderId="1"><alignment horizontal="center" wrapText="1"/></xf>
            <xf fontId="99" fillId="99" borderId="99"/></cellXfs></styleSheet>"#;
        let formats = cell_formats(styles, None);
        assert_eq!(formats.len(), 3);
        assert_eq!(formats[0], CellFormat::default());
        let format = &formats[1];
        assert_eq!(
            (format.font.bold, format.font.italic, format.font.height),
            (true, false, 320)
        );
        assert_eq!(format.font.name, "A&B");
        assert_eq!(format.font.color, Some([0x22, 0x39, 0x62]));
        assert_eq!(format.fill, Some([0xFF, 0, 0]));
        assert_eq!(
            format.borders[0],
            Edge {
                line: 1,
                color: Some([0, 0, 0xFF])
            }
        );
        assert_eq!(format.borders[3].line, 6);
        assert_eq!((format.horizontal, format.wrap), (2, true));
        assert_eq!(formats[2], CellFormat::default());
    }
}
