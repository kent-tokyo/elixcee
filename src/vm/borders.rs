//! `Range.Borders` / `Range.Borders(xlEdgeBottom)` / `Range.BorderAround`:
//! `LineStyle`, `Weight`, `Color` and `ColorIndex`, saved through the same
//! pending style edits as `Font`/`Interior`.

use super::*;
use crate::reader::{BorderEdit, BorderSideEdit};

const XL_NONE: i64 = -4142;
const XL_AUTOMATIC: i64 = -4105;
const XL_CONTINUOUS: i64 = 1;
const XL_DASH: i64 = -4115;
const XL_DOT: i64 = -4118;
const XL_DOUBLE: i64 = -4119;
const XL_DASH_DOT: i64 = 4;
const XL_DASH_DOT_DOT: i64 = 5;
const XL_SLANT_DASH_DOT: i64 = 13;
const XL_HAIRLINE: i64 = 1;
const XL_THIN: i64 = 2;
const XL_MEDIUM: i64 = -4138;
const XL_THICK: i64 = 4;

/// `xlEdgeLeft` 7 .. `xlInsideHorizontal` 12.
const XL_EDGE_LEFT: i64 = 7;
const XL_EDGE_TOP: i64 = 8;
const XL_EDGE_BOTTOM: i64 = 9;
const XL_EDGE_RIGHT: i64 = 10;
const XL_INSIDE_VERTICAL: i64 = 11;
const XL_INSIDE_HORIZONTAL: i64 = 12;

#[derive(Clone, Copy, PartialEq, Debug)]
enum Side {
    Left,
    Right,
    Top,
    Bottom,
}

/// The OOXML border style for a VBA `LineStyle` and `Weight`; `None` is no
/// line.
fn style_name(line_style: i64, weight: i64) -> Result<Option<&'static str>, String> {
    let medium = weight == XL_MEDIUM || weight == XL_THICK;
    Ok(Some(match line_style {
        XL_NONE => return Ok(None),
        XL_CONTINUOUS => match weight {
            XL_HAIRLINE => "hair",
            XL_MEDIUM => "medium",
            XL_THICK => "thick",
            _ => "thin",
        },
        XL_DASH if medium => "mediumDashed",
        XL_DASH => "dashed",
        XL_DOT => "dotted",
        XL_DOUBLE => "double",
        XL_DASH_DOT if medium => "mediumDashDot",
        XL_DASH_DOT => "dashDot",
        XL_DASH_DOT_DOT if medium => "mediumDashDotDot",
        XL_DASH_DOT_DOT => "dashDotDot",
        XL_SLANT_DASH_DOT => "slantDashDot",
        other => return Err(format!("Unable to set the LineStyle property: {other}")),
    }))
}

/// `(LineStyle, Weight)` of an OOXML border style.
fn style_parts(style: Option<&str>) -> (i64, i64) {
    match style {
        None | Some("none") | Some("") => (XL_NONE, XL_THIN),
        Some("hair") => (XL_CONTINUOUS, XL_HAIRLINE),
        Some("medium") => (XL_CONTINUOUS, XL_MEDIUM),
        Some("thick") => (XL_CONTINUOUS, XL_THICK),
        Some("dashed") => (XL_DASH, XL_THIN),
        Some("mediumDashed") => (XL_DASH, XL_MEDIUM),
        Some("dotted") => (XL_DOT, XL_THIN),
        Some("double") => (XL_DOUBLE, XL_THICK),
        Some("dashDot") => (XL_DASH_DOT, XL_THIN),
        Some("mediumDashDot") => (XL_DASH_DOT, XL_MEDIUM),
        Some("dashDotDot") => (XL_DASH_DOT_DOT, XL_THIN),
        Some("mediumDashDotDot") => (XL_DASH_DOT_DOT, XL_MEDIUM),
        Some("slantDashDot") => (XL_SLANT_DASH_DOT, XL_MEDIUM),
        Some(_) => (XL_CONTINUOUS, XL_THIN),
    }
}

fn side_of(edit: &BorderEdit, side: Side) -> Option<&BorderSideEdit> {
    match side {
        Side::Left => edit.left.as_ref(),
        Side::Right => edit.right.as_ref(),
        Side::Top => edit.top.as_ref(),
        Side::Bottom => edit.bottom.as_ref(),
    }
}

fn border_edit_for(side: Side, value: BorderSideEdit) -> BorderEdit {
    let mut edit = BorderEdit::default();
    match side {
        Side::Left => edit.left = Some(value),
        Side::Right => edit.right = Some(value),
        Side::Top => edit.top = Some(value),
        Side::Bottom => edit.bottom = Some(value),
    }
    edit
}

/// The cell rectangles and sides one `Borders(index)` covers in `area`.
fn targets(area: Rect, index: Option<i64>) -> Result<Vec<(Rect, Side)>, String> {
    let strip_col = |col| Rect {
        start_col: col,
        end_col: col,
        ..area
    };
    let strip_row = |row| Rect {
        start_row: row,
        end_row: row,
        ..area
    };
    Ok(match index {
        None => vec![
            (area, Side::Left),
            (area, Side::Right),
            (area, Side::Top),
            (area, Side::Bottom),
        ],
        Some(XL_EDGE_LEFT) => vec![(strip_col(area.start_col), Side::Left)],
        Some(XL_EDGE_RIGHT) => vec![(strip_col(area.end_col), Side::Right)],
        Some(XL_EDGE_TOP) => vec![(strip_row(area.start_row), Side::Top)],
        Some(XL_EDGE_BOTTOM) => vec![(strip_row(area.end_row), Side::Bottom)],
        Some(XL_INSIDE_VERTICAL) if area.cols() > 1 => vec![
            (
                Rect {
                    end_col: area.end_col - 1,
                    ..area
                },
                Side::Right,
            ),
            (
                Rect {
                    start_col: area.start_col + 1,
                    ..area
                },
                Side::Left,
            ),
        ],
        Some(XL_INSIDE_HORIZONTAL) if area.rows() > 1 => vec![
            (
                Rect {
                    end_row: area.end_row - 1,
                    ..area
                },
                Side::Bottom,
            ),
            (
                Rect {
                    start_row: area.start_row + 1,
                    ..area
                },
                Side::Top,
            ),
        ],
        Some(XL_INSIDE_VERTICAL | XL_INSIDE_HORIZONTAL) => Vec::new(),
        Some(other) => {
            return Err(format!(
                "Borders({other}): only xlEdgeLeft..xlInsideHorizontal (7..12) are supported"
            ));
        }
    })
}

impl Vm {
    /// The border side currently pending on `(row, col)`, if a VBA or API
    /// edit set one this run.
    fn pending_border_side(&self, sheet: &str, row: u32, col: u32, side: Side) -> BorderSideEdit {
        self.0
            .xl
            .pending_style_attrs
            .get(sheet)
            .and_then(|cells| cells.get(&(row, col)))
            .and_then(|edit| edit.border.as_ref())
            .and_then(|border| side_of(border, side))
            .cloned()
            .unwrap_or_default()
    }

    /// `r.Borders(index).<property> = value`.
    pub(super) fn borders_set(
        &mut self,
        range: &RangeRef,
        index: Option<i64>,
        property: &str,
        value: &Variant,
    ) -> Result<(), String> {
        self.check_sheet_not_protected(&range.sheet, &range.sheet)?;
        for area in range.areas.clone() {
            for (rect, side) in targets(area, index)? {
                let current =
                    self.pending_border_side(&range.sheet, rect.start_row, rect.start_col, side);
                let (mut line_style, mut weight) = style_parts(current.style.as_deref());
                let mut color = current.color_argb.clone();
                match property {
                    "linestyle" => {
                        line_style = to_i64_rounded(value)?;
                        if line_style == XL_DOUBLE {
                            weight = XL_THICK;
                        }
                    }
                    "weight" => {
                        weight = to_i64_rounded(value)?;
                        if line_style == XL_NONE {
                            line_style = XL_CONTINUOUS;
                        }
                    }
                    "color" | "colorindex" => {
                        let n = to_i64_rounded(value)?;
                        color = if property == "color" {
                            Some(formatting::vba_to_argb(value)?)
                        } else if n == XL_AUTOMATIC || n == XL_NONE {
                            None
                        } else {
                            Some(formatting::color_index_argb(n)?)
                        };
                        if line_style == XL_NONE {
                            line_style = XL_CONTINUOUS;
                        }
                    }
                    "tintandshade" => continue,
                    other => {
                        return self.skip_unsupported(&format!(
                            "Border property '{other}' is not implemented"
                        ));
                    }
                }
                let style = style_name(line_style, weight)?;
                let side_edit = BorderSideEdit {
                    style: style.map(str::to_string),
                    color_argb: if style.is_some() { color } else { None },
                };
                let edit = StyleAttrEdit {
                    border: Some(border_edit_for(side, side_edit)),
                    ..Default::default()
                };
                if rect.rows() as u64 * rect.cols() as u64 > 1_000_000 {
                    return Err(
                        "Borders on more than 1,000,000 cells are not supported".to_string()
                    );
                }
                self.set_style_on_sheet(
                    &range.sheet,
                    rect.start_row,
                    rect.start_col,
                    rect.end_row,
                    rect.end_col,
                    &edit,
                );
            }
        }
        Ok(())
    }

    /// `r.Borders(index).<property>` read, from this run's edits (a loaded
    /// file's own borders read as none).
    pub(super) fn borders_read(
        &mut self,
        range: &RangeRef,
        index: Option<i64>,
        property: &str,
    ) -> Result<Variant, String> {
        let area = *range
            .areas
            .first()
            .ok_or_else(|| "Range has no areas".to_string())?;
        let Some((rect, side)) = targets(area, index.or(Some(XL_EDGE_TOP)))?
            .into_iter()
            .next()
        else {
            return Ok(Variant::Null);
        };
        let current = self.pending_border_side(&range.sheet, rect.start_row, rect.start_col, side);
        let (line_style, weight) = style_parts(current.style.as_deref());
        Ok(match property {
            "linestyle" => Variant::Integer(line_style),
            "weight" => Variant::Integer(weight),
            "color" => Variant::Integer(
                current
                    .color_argb
                    .as_deref()
                    .map_or(0, formatting::argb_to_vba),
            ),
            "colorindex" => Variant::Integer(XL_AUTOMATIC),
            other => return Err(format!("Border property '{other}' is not implemented")),
        })
    }

    /// `r.BorderAround([LineStyle], [Weight], [ColorIndex], [Color])`.
    pub(super) fn border_around(&mut self, range: &RangeRef, args: &[Expr]) -> Result<(), String> {
        let values = self.chain_args(
            args,
            &["linestyle", "weight", "colorindex", "color"],
            "Range.BorderAround",
        )?;
        for edge in [XL_EDGE_LEFT, XL_EDGE_TOP, XL_EDGE_BOTTOM, XL_EDGE_RIGHT] {
            let line_style = values[0].clone().unwrap_or(Variant::Integer(XL_CONTINUOUS));
            self.borders_set(range, Some(edge), "linestyle", &line_style)?;
            if let Some(weight) = &values[1] {
                self.borders_set(range, Some(edge), "weight", weight)?;
            }
            if let Some(index) = &values[2] {
                self.borders_set(range, Some(edge), "colorindex", index)?;
            }
            if let Some(color) = &values[3] {
                self.borders_set(range, Some(edge), "color", color)?;
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn style_names_round_trip() {
        for (ls, w) in [
            (XL_CONTINUOUS, XL_HAIRLINE),
            (XL_CONTINUOUS, XL_THIN),
            (XL_CONTINUOUS, XL_MEDIUM),
            (XL_CONTINUOUS, XL_THICK),
            (XL_DASH, XL_THIN),
            (XL_DASH, XL_MEDIUM),
            (XL_DOT, XL_THIN),
            (XL_DASH_DOT, XL_MEDIUM),
            (XL_DASH_DOT_DOT, XL_THIN),
        ] {
            let name = style_name(ls, w).unwrap();
            assert_eq!(style_parts(name), (ls, w), "{name:?}");
        }
        assert_eq!(style_name(XL_NONE, XL_THIN).unwrap(), None);
        assert!(style_name(99, XL_THIN).is_err());
    }

    #[test]
    fn inside_borders_cover_both_neighbours() {
        let area = Rect {
            start_row: 1,
            start_col: 1,
            end_row: 2,
            end_col: 3,
        };
        let t = targets(area, Some(XL_INSIDE_VERTICAL)).unwrap();
        assert_eq!(t.len(), 2);
        assert_eq!(t[0].0.end_col, 2);
        assert_eq!(t[1].0.start_col, 2);
        assert!(
            targets(Rect { end_col: 1, ..area }, Some(XL_INSIDE_VERTICAL))
                .unwrap()
                .is_empty()
        );
    }
}
