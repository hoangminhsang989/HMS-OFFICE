//! Outlines of the preset shapes that SmartArt uses and that the editor has no drawing for.

use crate::xml_util::Node;

const TURN: f64 = 21_600_000.0;

struct Path {
    w: f64,
    h: f64,
    node: Node,
}

impl Path {
    fn add(&mut self, command: &str, points: &[[f64; 2]]) {
        let mut n = Node::new(command, &[]);
        for [x, y] in points {
            let [x, y] = [x, y].map(|v| v.round().to_string());
            n = n.with(Node::new("a:pt", &[("x", &x), ("y", &y)]));
        }
        self.node = std::mem::take(&mut self.node).with(n);
    }

    fn polygon(&mut self, points: &[[f64; 2]]) {
        self.add("a:moveTo", &points[..1]);
        points[1..].iter().for_each(|p| self.add("a:lnTo", &[*p]));
        self.add("a:close", &[]);
    }

    /// The point of an ellipse around the middle. Angles are clockwise from the right.
    fn on(&self, rx: f64, ry: f64, angle: f64) -> [f64; 2] {
        let (sin, cos) = (angle / TURN * std::f64::consts::TAU).sin_cos();
        [self.w / 2.0 + rx * cos, self.h / 2.0 + ry * sin]
    }

    fn arc(&mut self, rx: f64, ry: f64, start: f64, sweep: f64) {
        let [rx, ry, start, sweep] = [rx, ry, start, sweep].map(|v| v.round().to_string());
        let attrs = [("wR", rx), ("hR", ry), ("stAng", start), ("swAng", sweep)];
        let attrs: Vec<(&str, &str)> = attrs.iter().map(|(k, v)| (*k, v.as_str())).collect();
        self.node = std::mem::take(&mut self.node).with(Node::new("a:arcTo", &attrs));
    }

    /// A ring, or a part of it, with an arrowhead of the angle `head` at its end.
    fn band(&mut self, size: [f64; 2], thickness: f64, start: f64, sweep: f64, head: f64) {
        let [rx, ry] = size;
        let (ix, iy) = ((rx - thickness).max(0.0), (ry - thickness).max(0.0));
        let end = start + sweep;
        self.add("a:moveTo", &[self.on(rx, ry, start)]);
        self.arc(rx, ry, start, sweep);
        if head != 0.0 {
            let half = thickness / 2.0;
            self.add("a:lnTo", &[self.on(rx + half, ry + half, end)]);
            self.add("a:lnTo", &[self.on(rx - half, ry - half, end + head)]);
            self.add("a:lnTo", &[self.on(ix - half, iy - half, end)]);
        }
        self.add("a:lnTo", &[self.on(ix, iy, end)]);
        self.arc(ix, iy, end, -sweep);
        self.add("a:close", &[]);
    }
}

/// Give a shape with a preset that the editor does not know its outline instead.
pub fn draw(shape: &mut Node) {
    let Some(path) = outline(shape) else { return };
    let props = shape.child_mut("p:spPr");
    let geometry = props.and_then(|p| p.nodes_mut().find(|n| n.name == "a:prstGeom"));
    if let Some(geometry) = geometry {
        *geometry = path;
    }
}

/// `<a:custGeom>` for the preset geometry of `shape`, or `None` if the editor knows the preset.
fn outline(shape: &Node) -> Option<Node> {
    let props = shape.child("p:spPr")?;
    let preset = props.child("a:prstGeom")?;
    let size = |k| props.at(&["a:xfrm", "a:ext"])?.attr(k)?.parse::<f64>().ok();
    let (w, h) = (size("cx")?, size("cy")?);
    let small = w.min(h);
    let adj = |i: usize, default: f64| {
        let names = [format!("adj{i}"), "adj".to_string()];
        let list = preset.child("a:avLst");
        let mut guides = list.iter().flat_map(|l| l.nodes());
        let guide = guides.find(|g| {
            let name = g.attr("name").unwrap_or("");
            name == names[0] || (i == 1 && name == names[1])
        });
        let value = guide.and_then(|g| g.attr("fmla")?.strip_prefix("val ")?.parse().ok());
        value.unwrap_or(default)
    };
    // The part of the shorter side that an adjustment stands for
    let part = |i, default| small * adj(i, default) / 100_000.0;
    let mut p = Path {
        w,
        h,
        node: Node::new("a:path", &[("w", &w.to_string()), ("h", &h.to_string())]),
    };
    let ring = [w / 2.0, h / 2.0];
    match preset.attr("prst")? {
        "chevron" => {
            let x = part(1, 50_000.0);
            let right = [[w - x, 0.0], [w, h / 2.0], [w - x, h]];
            p.polygon(&[
                [0.0, 0.0],
                right[0],
                right[1],
                right[2],
                [0.0, h],
                [x, h / 2.0],
            ]);
        }
        "triangle" if adj(1, 50_000.0) != 50_000.0 => {
            let x = w * adj(1, 50_000.0) / 100_000.0;
            p.polygon(&[[x, 0.0], [w, h], [0.0, h]]);
        }
        "homePlate" => {
            let x = part(1, 50_000.0);
            p.polygon(&[[0.0, 0.0], [w - x, 0.0], [w, h / 2.0], [w - x, h], [0.0, h]]);
        }
        "hexagon" => {
            let x = part(1, 25_000.0);
            let right = [[w - x, 0.0], [w, h / 2.0], [w - x, h]];
            p.polygon(&[
                [0.0, h / 2.0],
                [x, 0.0],
                right[0],
                right[1],
                right[2],
                [x, h],
            ]);
        }
        "trapezoid" => {
            let x = part(1, 25_000.0);
            p.polygon(&[[0.0, h], [x, 0.0], [w - x, 0.0], [w, h]]);
        }
        "leftArrow" | "leftRightArrow" => {
            let both = preset.attr("prst") == Some("leftRightArrow");
            let (half, head) = (h * adj(1, 50_000.0) / 200_000.0, part(2, 50_000.0));
            let (top, bottom) = (h / 2.0 - half, h / 2.0 + half);
            let mut points = vec![[0.0, h / 2.0], [head, 0.0], [head, top]];
            if both {
                let x = w - head;
                points.extend([[x, top], [x, 0.0], [w, h / 2.0], [x, h], [x, bottom]]);
            } else {
                points.extend([[w, top], [w, bottom]]);
            }
            points.extend([[head, bottom], [head, h]]);
            p.polygon(&points);
        }
        "upArrow" | "downArrow" => {
            let (half, head) = (w * adj(1, 50_000.0) / 200_000.0, part(2, 50_000.0));
            let (left, right) = (w / 2.0 - half, w / 2.0 + half);
            let mut points = [
                [w / 2.0, 0.0],
                [w, head],
                [right, head],
                [right, h],
                [left, h],
                [left, head],
                [0.0, head],
            ];
            if preset.attr("prst") == Some("downArrow") {
                points.iter_mut().for_each(|p| p[1] = h - p[1]);
            }
            p.polygon(&points);
        }
        "round2SameRect" => {
            let r = part(1, 16_667.0);
            p.add("a:moveTo", &[[0.0, h]]);
            p.add("a:lnTo", &[[0.0, r]]);
            p.arc(r, r, TURN / 2.0, TURN / 4.0);
            p.add("a:lnTo", &[[w - r, 0.0]]);
            p.arc(r, r, TURN * 0.75, TURN / 4.0);
            p.add("a:lnTo", &[[w, h]]);
            p.add("a:close", &[]);
        }
        "donut" => p.band(ring, part(1, 25_000.0), 0.0, TURN - 1.0, 0.0),
        "blockArc" => {
            let (start, end) = (adj(1, TURN / 2.0), adj(2, 0.0));
            let sweep = (end - start).rem_euclid(TURN);
            p.band(ring, part(3, 25_000.0), start, sweep, 0.0);
        }
        "circularArrow" => {
            let (end, start) = (adj(3, 20_457_681.0), adj(4, TURN / 2.0));
            let sweep = (end - start).rem_euclid(TURN);
            let inset = part(5, 12_500.0);
            let ring = ring.map(|r| r - inset);
            p.band(ring, part(1, 12_500.0), start, sweep, adj(2, 1_142_319.0));
        }
        "leftCircularArrow" => {
            let (end, start) = (adj(3, 1_142_319.0), adj(4, TURN / 2.0));
            let sweep = -(start - end).rem_euclid(TURN);
            let inset = part(5, 12_500.0);
            let ring = ring.map(|r| r - inset);
            p.band(
                ring,
                part(1, 12_500.0),
                start,
                sweep,
                -adj(2, 1_142_319.0).abs(),
            );
        }
        "pie" => {
            let (start, end) = (adj(1, 0.0), adj(2, TURN * 0.75));
            p.add("a:moveTo", &[[w / 2.0, h / 2.0]]);
            p.add("a:lnTo", &[p.on(ring[0], ring[1], start)]);
            p.arc(ring[0], ring[1], start, (end - start).rem_euclid(TURN));
            p.add("a:close", &[]);
        }
        _ => return None,
    }
    Some(Node::new("a:custGeom", &[]).with(Node::new("a:pathLst", &[]).with(p.node)))
}
