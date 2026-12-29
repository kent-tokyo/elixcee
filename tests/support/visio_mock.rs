//! A Visio-like mock application shared by the host tests.

use elixcee::types::Variant;
use elixcee::vm::host::{HostError, HostEvent, HostValue, VbaHost};
use std::collections::BTreeMap;
use std::sync::{Arc, Mutex};

pub const APP: u64 = 1;
pub const PAGE: u64 = 2;
pub const SHAPES: u64 = 3;
/// Shape `n` has id `SHAPE + n`; its cell object has `CELL + n * 16 + k`.
pub const SHAPE: u64 = 1000;
pub const CELL: u64 = 100_000;
const CELL_NAMES: [&str; 2] = ["width", "height"];

#[derive(Default)]
pub struct Shape {
    pub text: String,
    pub cells: [String; 2],
}

#[derive(Default)]
pub struct Drawing {
    pub shapes: BTreeMap<u64, Shape>,
    pub next: u64,
    /// Events of shapes added since the last call, when `emit` is set.
    pub emit: bool,
    pub queue: Vec<HostEvent>,
}

pub struct Mock(pub Arc<Mutex<Drawing>>);

pub fn vba_to_str(value: &Variant) -> String {
    value.to_string()
}

fn text(value: &HostValue) -> Result<String, HostError> {
    match value {
        HostValue::Value(value) => Ok(vba_to_str(value)),
        _ => Err("expected a value".into()),
    }
}

fn value(value: Variant) -> Result<HostValue, HostError> {
    Ok(HostValue::Value(value))
}

impl VbaHost for Mock {
    fn global(&mut self, name: &str) -> Option<u64> {
        match name {
            "application" | "visio" => Some(APP),
            "activepage" => Some(PAGE),
            _ => None,
        }
    }

    fn constant(&mut self, name: &str) -> Option<Variant> {
        (name == "vissectionobject").then_some(Variant::Integer(1))
    }

    fn get(
        &mut self,
        object: u64,
        member: &str,
        args: &[HostValue],
    ) -> Result<HostValue, HostError> {
        let mut drawing = self.0.lock().unwrap();
        let missing = || Err(HostError::new(438, format!("unknown member '{member}'")));
        match object {
            APP if member == "activepage" => Ok(HostValue::Object(PAGE)),
            PAGE => match member {
                "shapes" if args.is_empty() => Ok(HostValue::Object(SHAPES)),
                "shapes" => {
                    let index: u64 = text(&args[0])?.parse().map_err(|_| "bad index")?;
                    drawing
                        .shapes
                        .keys()
                        .nth(index as usize - 1)
                        .map(|n| HostValue::Object(SHAPE + n))
                        .ok_or_else(|| "Subscript out of range".into())
                }
                "drawrectangle" => {
                    drawing.next += 1;
                    let n = drawing.next;
                    drawing.shapes.insert(n, Shape::default());
                    if drawing.emit {
                        let shape = HostValue::Object(SHAPE + n);
                        let event = HostEvent::new(PAGE, "ShapeAdded", vec![shape]);
                        drawing.queue.push(event);
                    }
                    Ok(HostValue::Object(SHAPE + n))
                }
                _ => missing(),
            },
            SHAPES => match member {
                "count" => value(Variant::Integer(drawing.shapes.len() as i64)),
                "item" => {
                    let index: usize = text(&args[0])?.parse().map_err(|_| "bad index")?;
                    drawing
                        .shapes
                        .keys()
                        .nth(index - 1)
                        .map(|n| HostValue::Object(SHAPE + n))
                        .ok_or_else(|| "Subscript out of range".into())
                }
                _ => missing(),
            },
            CELL.. => {
                let (n, k) = ((object - CELL) / 16, ((object - CELL) % 16) as usize);
                let cell = &drawing.shapes.get(&n).ok_or("deleted shape")?.cells[k];
                match member {
                    "formulau" | "formula" => value(Variant::Str(cell.clone().into())),
                    "resultiu" => value(Variant::Float(
                        cell.trim_end_matches(" in").parse().unwrap_or(0.0),
                    )),
                    _ => missing(),
                }
            }
            SHAPE.. => {
                let n = object - SHAPE;
                let shape = drawing.shapes.get(&n).ok_or("deleted shape")?;
                match member {
                    "text" => value(Variant::Str(shape.text.clone().into())),
                    "id" => value(Variant::Integer(n as i64)),
                    "cellsu" | "cells" => {
                        let name = text(&args[0])?.to_lowercase();
                        let k = CELL_NAMES
                            .iter()
                            .position(|cell| *cell == name)
                            .ok_or("no such cell")?;
                        Ok(HostValue::Object(CELL + n * 16 + k as u64))
                    }
                    "delete" => {
                        drawing.shapes.remove(&n);
                        value(Variant::Empty)
                    }
                    _ => missing(),
                }
            }
            _ => missing(),
        }
    }

    fn set(
        &mut self,
        object: u64,
        member: &str,
        _args: &[HostValue],
        new: HostValue,
    ) -> Result<(), HostError> {
        let mut drawing = self.0.lock().unwrap();
        let new = text(&new)?;
        if object >= CELL {
            let (n, k) = ((object - CELL) / 16, ((object - CELL) % 16) as usize);
            drawing.shapes.get_mut(&n).ok_or("deleted shape")?.cells[k] = new;
        } else if member == "text" {
            drawing
                .shapes
                .get_mut(&(object - SHAPE))
                .ok_or("deleted shape")?
                .text = new;
        } else {
            return Err(format!("'{member}' is read-only").into());
        }
        Ok(())
    }

    fn items(&mut self, object: u64) -> Result<Vec<HostValue>, HostError> {
        if object != SHAPES {
            return Err("not a collection".into());
        }
        let drawing = self.0.lock().unwrap();
        Ok(drawing
            .shapes
            .keys()
            .map(|n| HostValue::Object(SHAPE + n))
            .collect())
    }

    fn take_events(&mut self) -> Vec<HostEvent> {
        std::mem::take(&mut self.0.lock().unwrap().queue)
    }

    fn parameter_names(&mut self, object: u64, member: &str) -> Option<Vec<String>> {
        (object == PAGE && member == "drawrectangle")
            .then(|| ["x1", "y1", "x2", "y2"].map(String::from).to_vec())
    }

    fn type_name(&mut self, object: u64) -> String {
        match object {
            APP => "Application",
            PAGE => "Page",
            SHAPES => "Shapes",
            CELL.. => "Cell",
            _ => "Shape",
        }
        .into()
    }
}
