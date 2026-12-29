//! 窗口尺寸与多屏 DPI 位置保存/恢复（`window.json`）。

use std::{fs, io, path::Path};

use serde_json::{json, Value};

pub const MIN_CONTENT_WIDTH: f64 = 720.0;
pub const MIN_CONTENT_HEIGHT: f64 = 520.0;
pub const DEFAULT_WIDTH: f64 = 1120.0;
pub const DEFAULT_HEIGHT: f64 = 820.0;
pub const MAC_TITLE_BAR: f64 = 28.0;

#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Rect {
    pub x: f64,
    pub y: f64,
    pub width: f64,
    pub height: f64,
}

impl Rect {
    pub const fn new(x: f64, y: f64, width: f64, height: f64) -> Self {
        Self { x, y, width, height }
    }

    fn right(&self) -> f64 {
        self.x + self.width
    }

    fn bottom(&self) -> f64 {
        self.y + self.height
    }

    fn overlap(&self, other: &Rect) -> f64 {
        let w = self.right().min(other.right()) - self.x.max(other.x);
        let h = self.bottom().min(other.bottom()) - self.y.max(other.y);
        if w > 0.0 && h > 0.0 { w * h } else { 0.0 }
    }
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Screen {
    pub work_area: Rect,
    pub scale: f64,
}

fn select_screen(saved: &Rect, screens: &[Screen], primary: usize) -> usize {
    let mut best = primary;
    let mut largest = 0.0;
    for (index, screen) in screens.iter().enumerate() {
        let area = saved.overlap(&screen.work_area);
        if area > largest {
            largest = area;
            best = index;
        }
    }
    best
}

pub fn windows_minimum_outer(scale: f64) -> (f64, f64) {
    let fw = (16.0 * scale).ceil();
    let fh = (39.0 * scale).ceil();
    ((MIN_CONTENT_WIDTH * scale).ceil() + fw, (MIN_CONTENT_HEIGHT * scale).ceil() + fh)
}

fn int_field(saved: &Value, key: &str) -> Option<i64> {
    saved.get(key).and_then(Value::as_i64)
}

pub fn windows_restore(saved: &Value, screens: &[Screen], primary: usize) -> Rect {
    let width = int_field(saved, "width")
        .filter(|v| (MIN_CONTENT_WIDTH as i64..=16000).contains(v))
        .map(|v| v as f64)
        .unwrap_or(DEFAULT_WIDTH);
    let height = int_field(saved, "height")
        .filter(|v| (MIN_CONTENT_HEIGHT as i64..=16000).contains(v))
        .map(|v| v as f64)
        .unwrap_or(DEFAULT_HEIGHT);
    let dpi = int_field(saved, "dpi").filter(|v| (48..=960).contains(v));
    let saved_scale = dpi.map(|v| v as f64 / 96.0).unwrap_or(screens[primary].scale);
    let position = int_field(saved, "x").zip(int_field(saved, "y"));
    let (screen, mut x, mut y) = match position {
        Some((left, top)) => {
            let x = if dpi.is_some() { left as f64 } else { (left as f64 * saved_scale).round() };
            let y = if dpi.is_some() { top as f64 } else { (top as f64 * saved_scale).round() };
            let probe = Rect::new(x, y, (width * saved_scale).round(), (height * saved_scale).round());
            (select_screen(&probe, screens, primary), x, y)
        }
        None => (primary, 0.0, 0.0),
    };
    let area = screens[screen].work_area;
    let scale = screens[screen].scale;
    let (w, h) = ((width * scale).round(), (height * scale).round());
    if position.is_none() {
        x = area.x + ((area.width - w) / 2.0).trunc();
        y = area.y + ((area.height - h) / 2.0).trunc();
    }
    constrain(Rect::new(x, y, w, h), area, windows_minimum_outer(scale))
}

pub fn constrain(saved: Rect, area: Rect, minimum: (f64, f64)) -> Rect {
    let width = area.width.min(minimum.0.max(saved.width));
    let height = area.height.min(minimum.1.max(saved.height));
    let x = area.x.max(saved.x.min(area.right() - width));
    let y = area.y.max(saved.y.min(area.bottom() - height));
    Rect::new(x, y, width, height)
}

pub fn windows_save(bounds: Rect, scale: f64) -> Value {
    json!({
        "width": (bounds.width / scale).round() as i64,
        "height": (bounds.height / scale).round() as i64,
        "x": bounds.x.round() as i64,
        "y": bounds.y.round() as i64,
        "dpi": (scale * 96.0).round() as i64,
    })
}

pub fn parse_ns_rect(text: &str) -> Option<Rect> {
    let numbers: Vec<f64> = text
        .split(|c: char| !(c.is_ascii_digit() || matches!(c, '.' | '-' | '+' | 'e' | 'E')))
        .filter(|part| !part.is_empty())
        .map(str::parse)
        .collect::<Result<_, _>>()
        .ok()?;
    match numbers[..] {
        [x, y, width, height] if width > 0.0 && height > 0.0 => Some(Rect::new(x, y, width, height)),
        _ => None,
    }
}

pub fn format_ns_rect(rect: Rect) -> String {
    format!("{{{{{}, {}}}, {{{}, {}}}}}", rect.x, rect.y, rect.width, rect.height)
}

pub fn flip_y(frame: Rect, primary_height: f64) -> Rect {
    Rect::new(frame.x, primary_height - (frame.y + frame.height), frame.width, frame.height)
}

pub fn mac_constrain(frame: Rect, visible: &[Rect], minimum: (f64, f64)) -> Option<Rect> {
    let mut chosen = *visible.first()?;
    let mut largest = 0.0;
    for screen in visible {
        let area = frame.overlap(screen);
        if area > largest {
            chosen = *screen;
            largest = area;
        }
    }
    let width = frame.width.min(chosen.width).max(minimum.0);
    let height = frame.height.max(minimum.1).min(chosen.height);
    Some(Rect::new(
        chosen.x.max(frame.x.min(chosen.right() - width)),
        frame.y.max(chosen.y).min(chosen.bottom() - height),
        width,
        height,
    ))
}

pub fn mac_restore(saved: &Value, visible: &[Rect], primary_height: f64) -> Option<Rect> {
    let frame = parse_ns_rect(saved.get("frame")?.as_str()?)?;
    mac_constrain(
        flip_y(frame, primary_height),
        visible,
        (MIN_CONTENT_WIDTH, MIN_CONTENT_HEIGHT + MAC_TITLE_BAR),
    )
}

pub fn mac_save(frame_top_left: Rect, primary_height: f64) -> Value {
    json!({"frame": format_ns_rect(flip_y(frame_top_left, primary_height))})
}

pub fn read_state(path: &Path) -> Option<Value> {
    let bytes = fs::read(path).ok()?;
    serde_json::from_slice(&bytes).ok()
}

pub fn write_state(path: &Path, value: &Value) -> io::Result<()> {
    if let Some(parent) = path.parent() {
        fs::create_dir_all(parent)?;
    }
    let tmp = path.with_extension("json.tmp");
    let raw = serde_json::to_vec(value).map_err(io::Error::other)?;
    fs::write(&tmp, raw)?;
    fs::rename(&tmp, path)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn screens() -> Vec<Screen> {
        vec![
            Screen { work_area: Rect::new(0.0, 0.0, 1920.0, 1040.0), scale: 1.0 },
            Screen { work_area: Rect::new(1920.0, 0.0, 3840.0, 2100.0), scale: 2.0 },
        ]
    }

    #[test]
    fn windows_cross_dpi_round_trip_is_stable() {
        let mut saved = json!({"width": 1000, "height": 700, "x": 2400, "y": 100, "dpi": 192});
        for _ in 0..4 {
            let rect = windows_restore(&saved, &screens(), 0);
            assert_eq!(rect, Rect::new(2400.0, 100.0, 2000.0, 1400.0));
            saved = windows_save(rect, 2.0);
        }
        assert_eq!(saved, json!({"width": 1000, "height": 700, "x": 2400, "y": 100, "dpi": 192}));
    }

    #[test]
    fn mac_restore_constrains_offscreen_window() {
        let visible = [Rect::new(0.0, 25.0, 1440.0, 875.0)];
        let off = json!({"frame": "{{5000, 5000}, {300, 200}}"});
        let rect = mac_restore(&off, &visible, 900.0).unwrap();
        assert_eq!(rect, Rect::new(720.0, 25.0, 720.0, 548.0));
    }

    #[test]
    fn state_file_round_trip() {
        let dir = tempfile::tempdir().unwrap();
        let file = dir.path().join("window.json");
        let value = mac_save(Rect::new(100.0, 50.0, 1120.0, 820.0), 900.0);
        write_state(&file, &value).unwrap();
        assert_eq!(read_state(&file).unwrap(), value);
    }
}
