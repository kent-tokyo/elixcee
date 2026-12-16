//! Every drawing-shape rewrite against well-formed and malformed anchors:
//! edits land on the right anchor, and broken markup is refused, not mangled.

use super::*;
use std::collections::HashMap;

const SHAPE: &str = "<xdr:sp><xdr:nvSpPr><xdr:cNvPr id=\"2\" name=\"S\"/></xdr:nvSpPr>\
<xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"1\" cy=\"1\"/></a:xfrm>\
<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr>\
<xdr:txBody><a:p><a:r><a:t>hi</a:t></a:r></a:p></xdr:txBody></xdr:sp>";

fn anchor(kind: &str, attrs: &str, body: &str) -> String {
    format!("<xdr:{kind}{attrs}>{body}<xdr:clientData/></xdr:{kind}>")
}

fn drawings() -> Vec<(&'static str, String)> {
    let styled = SHAPE.replace(
        "</a:prstGeom></xdr:spPr>",
        "</a:prstGeom><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>\
<a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill><a:prstDash val=\"solid\"/></a:ln></xdr:spPr>",
    );
    vec![
        ("plain", anchor("twoCellAnchor", "", SHAPE)),
        (
            "two anchors",
            anchor("oneCellAnchor", " editAs=\"oneCell\"", SHAPE)
                + &anchor("absoluteAnchor", "", &styled),
        ),
        ("styled", anchor("twoCellAnchor", " editAs=\"x\"", &styled)),
        (
            "rot flip set",
            anchor(
                "twoCellAnchor",
                "",
                &SHAPE.replace("<a:xfrm>", "<a:xfrm rot='60000' flipH=\"1\" flipV='0'>"),
            ),
        ),
        (
            "rot bad quote",
            anchor(
                "twoCellAnchor",
                "",
                &SHAPE.replace("<a:xfrm>", "<a:xfrm rot=5 flipH=1>"),
            ),
        ),
        (
            "rot unterminated",
            anchor(
                "twoCellAnchor",
                "",
                &SHAPE.replace("<a:xfrm>", "<a:xfrm rot=\"5 flipH=\"1>"),
            ),
        ),
        (
            "no xfrm",
            anchor(
                "twoCellAnchor",
                "",
                &SHAPE.replace(
                    "<a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"1\" cy=\"1\"/></a:xfrm>",
                    "",
                ),
            ),
        ),
        (
            "empty spPr",
            anchor(
                "twoCellAnchor",
                "",
                "<xdr:sp><xdr:nvSpPr><xdr:cNvPr id=\"2\" name=\"S\"/></xdr:nvSpPr><xdr:spPr/></xdr:sp>",
            ),
        ),
        (
            "no spPr",
            anchor("twoCellAnchor", "", "<xdr:pic><xdr:nvPicPr/></xdr:pic>"),
        ),
        (
            "unterminated anchor",
            "<xdr:twoCellAnchor>".to_string() + SHAPE,
        ),
        (
            "unterminated xfrm",
            anchor("twoCellAnchor", "", "<xdr:sp><xdr:spPr><a:xfrm"),
        ),
        ("no anchors", "<xdr:wsDr/>".to_string()),
    ]
}

fn outcome(result: Result<String, String>, source: &str) -> String {
    match result {
        Ok(out) if out == source => "same".to_string(),
        Ok(out) => {
            // Report only the changed attributes/elements, in a short form.
            let mut marks = Vec::new();
            for needle in [
                "rot=\"",
                "flipH=\"",
                "flipV=\"",
                "<a:solidFill>",
                "<a:ln",
                "w=\"",
                "prstDash val=\"",
                "prst=\"",
                "hidden=\"",
                "descr=\"",
                "title=\"",
                "name=\"",
                "<a:t>",
            ] {
                let count = out.matches(needle).count();
                if count != source.matches(needle).count() {
                    marks.push(format!("{needle}{count}"));
                }
            }
            format!("ok {}", marks.join(" "))
        }
        Err(e) => format!("err {e}"),
    }
}

#[test]
fn drawing_shape_rewrites_on_every_anchor_shape() {
    let mut lines = Vec::new();
    for (label, xml) in drawings() {
        for index in [0usize, 1] {
            let one = |v: &str| HashMap::from([(index, v.to_string())]);
            let results = [
                (
                    "rotation",
                    rewrite_drawing_shape_rotation(&xml, &HashMap::from([(index, 45)])),
                ),
                (
                    "flip",
                    rewrite_drawing_shape_flip(
                        &xml,
                        &HashMap::from([(index, (Some(true), Some(false)))]),
                    ),
                ),
                (
                    "flip h",
                    rewrite_drawing_shape_flip(
                        &xml,
                        &HashMap::from([(index, (Some(false), None))]),
                    ),
                ),
                ("fill", rewrite_drawing_shape_fill(&xml, &one("00FF00"))),
                (
                    "line color",
                    rewrite_drawing_shape_line_color(&xml, &one("0000FF")),
                ),
                (
                    "line width",
                    rewrite_drawing_shape_line_width(&xml, &HashMap::from([(index, 25400)])),
                ),
                (
                    "line dash",
                    rewrite_drawing_shape_line_dash(&xml, &one("dash")),
                ),
                (
                    "geometry",
                    rewrite_drawing_shape_geometry(&xml, &one("ellipse")),
                ),
                (
                    "hidden",
                    rewrite_drawing_shape_attribute(&xml, &one("1"), "hidden"),
                ),
                (
                    "descr",
                    rewrite_drawing_shape_attribute(&xml, &one("d"), "descr"),
                ),
                ("text", rewrite_drawing_shape_text(&xml, &one("new"))),
                (
                    "text run",
                    rewrite_drawing_shape_text_runs(
                        &xml,
                        &HashMap::from([((index, 0), "r".to_string())]),
                    ),
                ),
                (
                    "text run 3",
                    rewrite_drawing_shape_text_runs(
                        &xml,
                        &HashMap::from([((index, 3), "r".to_string())]),
                    ),
                ),
            ];
            for (edit, result) in results {
                lines.push(format!("{label}/{index}/{edit}: {}", outcome(result, &xml)));
            }
        }
    }
    let expected: Vec<&str> = include_str!("drawing_rewrite_sweep_expected.txt")
        .lines()
        .collect();
    assert_eq!(lines, expected);
}
