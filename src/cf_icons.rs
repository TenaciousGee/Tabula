//! The pictures of Excel's icon sets, as paths in a 16 by 16 square, for the screen and for paper.

use std::collections::HashMap;
use std::sync::LazyLock;

/// One icon: a shape, and another on top of it.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Icon {
    pub under: String,
    pub under_color: u32,
    pub over: String,
    pub over_color: u32,
}

/// Every set, by Excel's name for it, with how many icons it has: the order they're offered in.
pub const SETS: [(&str, &str); 20] = [
    ("3Arrows", "3 Arrows (Coloured)"),
    ("3ArrowsGray", "3 Arrows (Grey)"),
    ("3Triangles", "3 Triangles"),
    ("4ArrowsGray", "4 Arrows (Grey)"),
    ("4Arrows", "4 Arrows (Coloured)"),
    ("5ArrowsGray", "5 Arrows (Grey)"),
    ("5Arrows", "5 Arrows (Coloured)"),
    ("3TrafficLights1", "3 Traffic Lights (Unrimmed)"),
    ("3TrafficLights2", "3 Traffic Lights (Rimmed)"),
    ("3Signs", "3 Signs"),
    ("4TrafficLights", "4 Traffic Lights"),
    ("4RedToBlack", "Red To Black"),
    ("3Symbols", "3 Symbols (Circled)"),
    ("3Symbols2", "3 Symbols (Uncircled)"),
    ("3Flags", "3 Flags"),
    ("3Stars", "3 Stars"),
    ("4Rating", "4 Ratings"),
    ("5Quarters", "5 Quarters"),
    ("5Rating", "5 Ratings"),
    ("5Boxes", "5 Boxes"),
];

pub fn count(set: &str) -> usize {
    set.chars().next().and_then(|c| c.to_digit(10)).unwrap_or(3) as usize
}

const RED: u32 = 0xD65532;
const YELLOW: u32 = 0xEAC282;
const GREEN: u32 = 0x68A490;
const GREY: u32 = 0x777777;
const BLACK: u32 = 0x505050;
const PINK: u32 = 0xF0A58F;
const PALE: u32 = 0xC8C8C8;
const GOLD: u32 = 0xE9B64D;
const BLUE: u32 = 0x4F7DB8;
const WHITE: u32 = 0xFFFFFF;

fn poly(p: &[(f32, f32)]) -> String {
    let mut s = String::new();
    for (i, (x, y)) in p.iter().enumerate() {
        s += &format!("{} {:.2} {:.2} ", if i == 0 { "M" } else { "L" }, x, y);
    }
    s + "Z "
}

fn turn(p: &[(f32, f32)], deg: f32) -> Vec<(f32, f32)> {
    let (s, c) = deg.to_radians().sin_cos();
    p.iter().map(|(x, y)| (8.0 + (x - 8.0) * c - (y - 8.0) * s, 8.0 + (x - 8.0) * s + (y - 8.0) * c)).collect()
}

fn circle(cx: f32, cy: f32, r: f32) -> String {
    let k = r * 0.5523;
    format!(
        "M {:.2} {:.2} C {:.2} {:.2} {:.2} {:.2} {:.2} {:.2} C {:.2} {:.2} {:.2} {:.2} {:.2} {:.2} C {:.2} {:.2} {:.2} {:.2} {:.2} {:.2} C {:.2} {:.2} {:.2} {:.2} {:.2} {:.2} Z ",
        cx, cy - r, cx + k, cy - r, cx + r, cy - k, cx + r, cy, cx + r, cy + k, cx + k, cy + r, cx, cy + r, cx - k, cy + r, cx - r, cy + k, cx - r, cy, cx - r, cy - k, cx - k, cy - r, cx, cy - r
    )
}

fn rect(x: f32, y: f32, w: f32, h: f32) -> String {
    poly(&[(x, y), (x + w, y), (x + w, y + h), (x, y + h)])
}

fn arrow(deg: f32) -> String {
    poly(&turn(&[(8.0, 1.0), (14.5, 8.0), (10.5, 8.0), (10.5, 15.0), (5.5, 15.0), (5.5, 8.0), (1.5, 8.0)], deg))
}

/// A tick, an exclamation mark or a cross, `z` times its size inside a circle.
fn mark(i: usize, z: f32) -> String {
    let at = |p: &[(f32, f32)]| poly(&p.iter().map(|(x, y)| (8.0 + x * z, 8.0 + y * z)).collect::<Vec<_>>());
    match i {
        0 => at(&[(-4.0, -2.6), (-2.6, -4.0), (0.0, -1.4), (2.6, -4.0), (4.0, -2.6), (1.4, 0.0), (4.0, 2.6), (2.6, 4.0), (0.0, 1.4), (-2.6, 4.0), (-4.0, 2.6), (-1.4, 0.0)]),
        1 => at(&[(-1.1, -4.6), (1.1, -4.6), (0.8, 1.4), (-0.8, 1.4)]) + &at(&[(-1.0, 2.5), (1.0, 2.5), (1.0, 4.5), (-1.0, 4.5)]),
        _ => at(&[(-4.4, 0.2), (-3.0, -1.2), (-1.3, 0.6), (3.0, -4.0), (4.4, -2.6), (-1.3, 3.5)]),
    }
}

fn star() -> Vec<(f32, f32)> {
    (0..10)
        .map(|i| {
            let a = (i as f32 * 36.0 - 90.0).to_radians();
            let r = if i % 2 == 0 { 7.6 } else { 3.1 };
            (8.0 + r * a.cos(), 8.5 + r * a.sin())
        })
        .collect()
}

fn draw(set: &str, i: usize) -> Icon {
    let n = count(set);
    let ramp = if i == 0 {
        RED
    } else if i + 1 == n {
        GREEN
    } else {
        YELLOW
    };
    let one = |d: String, c: u32| Icon { under: d, under_color: c, ..Default::default() };
    let two = |d: String, c: u32, e: String, f: u32| Icon { under: d, under_color: c, over: e, over_color: f };
    match &set[1..] {
        "Arrows" | "ArrowsGray" => {
            let deg = match n {
                3 => [180.0, 90.0, 0.0][i],
                4 => [180.0, 135.0, 45.0, 0.0][i],
                _ => [180.0, 135.0, 90.0, 45.0, 0.0][i],
            };
            one(arrow(deg), if set.ends_with("Gray") { GREY } else { ramp })
        }
        "Triangles" => one(
            match i {
                0 => poly(&[(1.5, 4.5), (14.5, 4.5), (8.0, 11.5)]),
                1 => rect(1.5, 6.5, 13.0, 3.0),
                _ => poly(&[(1.5, 11.5), (14.5, 11.5), (8.0, 4.5)]),
            },
            ramp,
        ),
        "TrafficLights1" => one(circle(8.0, 8.0, 6.8), ramp),
        "TrafficLights2" => two(rect(0.5, 0.5, 15.0, 15.0), BLACK, circle(8.0, 8.0, 5.8), ramp),
        "TrafficLights" => one(circle(8.0, 8.0, 6.8), [BLACK, RED, YELLOW, GREEN][i]),
        "RedToBlack" => one(circle(8.0, 8.0, 6.8), [BLACK, PALE, PINK, RED][i]),
        "Signs" => match i {
            0 => one(poly(&[(8.0, 0.8), (15.2, 8.0), (8.0, 15.2), (0.8, 8.0)]), RED),
            1 => one(poly(&[(8.0, 1.5), (15.2, 14.5), (0.8, 14.5)]), YELLOW),
            _ => one(circle(8.0, 8.0, 6.8), GREEN),
        },
        "Symbols" => two(circle(8.0, 8.0, 7.2), ramp, mark(i, 0.95), WHITE),
        "Symbols2" => one(mark(i, 1.55), ramp),
        "Flags" => two(rect(2.5, 1.0, 1.6, 14.5), GREY, poly(&[(4.1, 1.5), (14.5, 5.2), (4.1, 9.5)]), ramp),
        "Stars" => {
            let s = star();
            let half: Vec<(f32, f32)> = std::iter::once(s[0]).chain(s[5..].iter().copied()).collect();
            two(poly(&s), if i == 2 { GOLD } else { PALE }, if i == 1 { poly(&half) } else { String::new() }, GOLD)
        }
        "Rating" => {
            let lit = if n == 4 { i + 1 } else { i };
            let bar = |k: usize| rect(1.0 + k as f32 * 3.7, 11.5 - k as f32 * 3.2, 2.9, 3.5 + k as f32 * 3.2);
            two((lit..4).map(bar).collect(), PALE, (0..lit).map(bar).collect(), BLUE)
        }
        "Quarters" => {
            // from the top, clockwise
            let k = 6.8 * 0.5523;
            let (c, r) = (8.0f32, 6.8f32);
            let to = [(c + r, c, c + k, c - r, c + r, c - k), (c, c + r, c + r, c + k, c + k, c + r), (c - r, c, c - k, c + r, c - r, c + k), (c, c - r, c - r, c - k, c - k, c - r)];
            let mut d = String::new();
            if i > 0 {
                d = format!("M {} {} L {} {} ", c, c, c, c - r);
                for t in &to[..i] {
                    d += &format!("C {:.2} {:.2} {:.2} {:.2} {:.2} {:.2} ", t.2, t.3, t.4, t.5, t.0, t.1);
                }
                d += "Z ";
            }
            two(circle(8.0, 8.0, 6.8), PALE, d, BLACK)
        }
        "Boxes" => {
            // bottom left, bottom right, top left, top right
            let b = |k: usize| rect([1.5, 8.5][k % 2], [8.5, 1.5][k / 2], 6.0, 6.0);
            two((i..4).map(b).collect(), PALE, (0..i).map(b).collect(), BLUE)
        }
        _ => one(circle(8.0, 8.0, 6.8), ramp),
    }
}

/// The icon for the `i`th step up from the lowest.
pub fn get(set: &str, i: usize) -> &'static Icon {
    static ALL: LazyLock<HashMap<String, Vec<Icon>>> = LazyLock::new(|| SETS.iter().map(|(s, _)| (s.to_string(), (0..count(s)).map(|i| draw(s, i)).collect())).collect());
    let v = ALL.get(set).unwrap_or(&ALL["3TrafficLights1"]);
    &v[i.min(v.len() - 1)]
}
