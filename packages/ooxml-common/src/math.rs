//! OMML (Office Math Markup Language, ECMA-376 §22.1) extraction into the shared
//! math AST consumed by `@silurus/ooxml-core`'s math engine. The serialized JSON
//! must match the TS `MathNode` types in `packages/core/src/types/math.ts`:
//! a `kind` discriminator with camelCase variant tags and fields.
//!
//! OMML is the same across WordprocessingML, PresentationML and SpreadsheetML
//! (the `m:` namespace is shared), so this parser is format-agnostic and is used
//! by the docx, pptx and xlsx parsers alike. It matches on element local names,
//! which keeps it independent of how each host document declares the math prefix
//! (e.g. PowerPoint wraps `m:oMathPara` in `a14:m` / `mc:AlternateContent`).

use roxmltree::{Node, NodeId};
use serde::{Deserialize, Serialize};
use std::collections::HashSet;

use crate::depth::DepthGuard;
use crate::xml_node::child as mchild;

/// Font size and colour of one math run (`m:r`) or control character
/// (`m:ctrlPr`), as the host document's run properties resolve them. Private
/// parser-to-renderer wire like `__script`: the published `MathNode` types stay
/// as they are, and the fields are present only when the equation mixes them.
#[derive(Debug, Default, Serialize, Deserialize, Clone, PartialEq)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
pub struct MathLook {
    /// From a host reader: points. In a node: ratio to the equation's size.
    #[serde(rename = "__size", default, skip_serializing_if = "Option::is_none")]
    pub size: Option<f64>,
    /// Hex RGB as the host reader writes it. In a node, `currentColor` is the equation's colour.
    #[serde(rename = "__color", default, skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
    /// §21.1.2.3.9 `a:rPr@spc`, the space after every character of a run. From a
    /// host reader: points. In a node: em of the run. PowerPoint and Excel draw
    /// it in equations; Word ignores `w:spacing` there.
    #[serde(rename = "__spacing", default, skip_serializing_if = "Option::is_none")]
    pub spacing: Option<f64>,
    /// From a host reader only: `m:nor` text takes bold and italic from it.
    #[serde(skip)]
    pub bold: bool,
    #[serde(skip)]
    pub italic: bool,
}

/// Properties of `m:mPr` and `m:eqArrPr`, private wire like [`MathLook`].
#[derive(Debug, Default, Serialize, Deserialize, Clone, PartialEq)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
pub struct ArrayFormat {
    /// §22.1.2.65 `m:mcJc` of each matrix column, separated by spaces; absent
    /// when all are centred.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub columns: Option<String>,
    /// §22.1.2.19 `m:cGpRule`: the space between matrix columns in em.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub gap: Option<f64>,
    /// §22.1.2.9 `m:baseJc`: 1 when the first row stands on the baseline of the
    /// equation, -1 when the last one does; absent when the array is centred.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub line: Option<i8>,
    /// The cells are in display style, as the equation is.
    #[serde(default, skip_serializing_if = "is_false")]
    pub display: bool,
}

// `Deserialize` is derived for symmetry with the pptx/xlsx parser type trees
// (every node there derives both); the math AST is only ever serialized in
// practice. `default` on the skip-serialized fields keeps a round-trip valid.
#[derive(Debug, Serialize, Deserialize, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(tag = "kind", rename_all = "camelCase")]
pub enum MathNode {
    Run {
        text: String,
        /// "roman" | "italic" | "bold" | "boldItalic"
        style: String,
        /// ECMA-376 §22.1.2.94 `m:scr`; private parser-to-renderer wire so the
        /// migration does not expand the published `MathNode` API.
        #[serde(rename = "__script", default, skip_serializing_if = "Option::is_none")]
        script: Option<String>,
        /// ECMA-376 §22.1.2.74 `m:nor`: plain text without math spacing.
        #[serde(rename = "__nor", default, skip_serializing_if = "is_false")]
        nor: bool,
        /// §22.1.2.15 `m:brk`: a manual line break before the run. The value is
        /// `m:alnAt`, 0 without one; in WordprocessingML the indent of the line
        /// in twips (`MathSettings::wrap_indent`).
        #[serde(rename = "__break", default, skip_serializing_if = "Option::is_none")]
        line_break: Option<u32>,
        #[serde(flatten)]
        look: MathLook,
    },
    Fraction {
        num: Vec<MathNode>,
        den: Vec<MathNode>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        bar: Option<bool>,
        /// `m:type` `skw`: numerator and denominator beside a slanted bar.
        #[serde(rename = "__skewed", default, skip_serializing_if = "is_false")]
        skewed: bool,
        /// The script level of numerator and denominator (0 text, 1 script)
        /// where it is not the one TeX gives them.
        #[serde(rename = "__level", default, skip_serializing_if = "Option::is_none")]
        level: Option<u8>,
    },
    Sup {
        base: Vec<MathNode>,
        sup: Vec<MathNode>,
    },
    Sub {
        base: Vec<MathNode>,
        sub: Vec<MathNode>,
    },
    SubSup {
        base: Vec<MathNode>,
        sub: Vec<MathNode>,
        sup: Vec<MathNode>,
    },
    #[serde(rename_all = "camelCase")]
    Nary {
        op: String,
        #[serde(default, skip_serializing_if = "String::is_empty")]
        lim_loc: String,
        #[serde(default, skip_serializing_if = "Vec::is_empty")]
        sub: Vec<MathNode>,
        #[serde(default, skip_serializing_if = "Vec::is_empty")]
        sup: Vec<MathNode>,
        body: Vec<MathNode>,
    },
    #[serde(rename_all = "camelCase")]
    Delimiter {
        beg_char: String,
        end_char: String,
        items: Vec<Vec<MathNode>>,
        /// ECMA-376 §22.1.2.95 `m:sepChr`, present with two or more items.
        #[serde(rename = "__sep", default, skip_serializing_if = "Option::is_none")]
        sep: Option<String>,
        /// §22.1.2.43 `m:grow` off: the delimiters keep their text size.
        #[serde(rename = "__fixed", default, skip_serializing_if = "is_false")]
        fixed: bool,
    },
    Radical {
        #[serde(default, skip_serializing_if = "Vec::is_empty")]
        index: Vec<MathNode>,
        radicand: Vec<MathNode>,
    },
    Limit {
        base: Vec<MathNode>,
        #[serde(default, skip_serializing_if = "Vec::is_empty")]
        lower: Vec<MathNode>,
        #[serde(default, skip_serializing_if = "Vec::is_empty")]
        upper: Vec<MathNode>,
    },
    Array {
        rows: Vec<Vec<Vec<MathNode>>>,
        /// "eq" (alternating right/left) | "center" (matrix) | "left"
        align: String,
        #[serde(rename = "__format", default, skip_serializing_if = "Option::is_none")]
        format: Option<ArrayFormat>,
    },
    #[serde(rename_all = "camelCase")]
    GroupChr {
        #[serde(rename = "char")]
        chr: String,
        pos: String,
        base: Vec<MathNode>,
    },
    Bar {
        pos: String,
        base: Vec<MathNode>,
    },
    Accent {
        #[serde(rename = "char")]
        chr: String,
        base: Vec<MathNode>,
    },
    Func {
        name: Vec<MathNode>,
        arg: Vec<MathNode>,
    },
    Group {
        items: Vec<MathNode>,
        #[serde(flatten)]
        look: MathLook,
    },
    /// ECMA-376 §22.1.2.81 `m:phant` — a phantom object: it contributes the
    /// SPACING of its base `e` while optionally hiding the base and/or zeroing
    /// individual dimensions (§22.1.2.82 phantPr children). Before this variant
    /// existed the parser flattened `m:phant` and its (possibly hidden) base
    /// leaked into the visible output.
    #[serde(rename_all = "camelCase")]
    Phant {
        /// §22.1.2.96 `m:show` — `false` hides the base (invisible but occupies
        /// space, i.e. MathML `<mphantom>`). Default `true`: the base is shown and
        /// the phant only tweaks spacing via the zero* flags. Serialized always so
        /// the TS side need not re-derive the default.
        show: bool,
        /// §22.1.2.122/.123 (+ zeroWid) — suppress width / ascent / descent so the
        /// base occupies no space along that axis while still rendering (or, with
        /// `show=false`, while reserving the other axes).
        #[serde(default, skip_serializing_if = "is_false")]
        zero_wid: bool,
        #[serde(default, skip_serializing_if = "is_false")]
        zero_asc: bool,
        #[serde(default, skip_serializing_if = "is_false")]
        zero_desc: bool,
        base: Vec<MathNode>,
    },
    /// ECMA-376 §22.1.2.99 `m:sPre` — a pre-sub-superscript object: a subscript
    /// and superscript placed to the LEFT of the base (e.g. ²₁A). Maps to MathML
    /// `<mmultiscripts>` with an `<mprescripts/>` marker.
    #[serde(rename_all = "camelCase")]
    SPre {
        sub: Vec<MathNode>,
        sup: Vec<MathNode>,
        base: Vec<MathNode>,
    },
    /// ECMA-376 §22.1.2.13 `m:box` — a logical grouping of equation components
    /// (operator emulator / line-break control / grouping). It draws NO border;
    /// it is a transparent `<mrow>` around its base for rendering purposes.
    #[serde(rename_all = "camelCase")]
    Box {
        base: Vec<MathNode>,
        /// §22.1.2.80 `m:opEmu`: the box is spaced as a binary operator.
        #[serde(rename = "__operator", default, skip_serializing_if = "is_false")]
        operator: bool,
        /// As on `Run`; only where `MathSettings::box_breaks` reads it.
        #[serde(rename = "__break", default, skip_serializing_if = "Option::is_none")]
        line_break: Option<u32>,
    },
    /// ECMA-376 §22.1.2.11 `m:borderBox` — a border drawn around mathematical
    /// text. `borderBoxPr` (§22.1.2.12) selects which edges/strikes appear;
    /// absent ⇒ a full rectangular border. Maps to MathML `<menclose>`.
    #[serde(rename_all = "camelCase")]
    BorderBox {
        /// §22.1.2 hideTop/hideBot/hideLeft/hideRight — when false the edge is
        /// drawn. Default (all absent) ⇒ a full 4-edge box.
        #[serde(default, skip_serializing_if = "is_false")]
        hide_top: bool,
        #[serde(default, skip_serializing_if = "is_false")]
        hide_bot: bool,
        #[serde(default, skip_serializing_if = "is_false")]
        hide_left: bool,
        #[serde(default, skip_serializing_if = "is_false")]
        hide_right: bool,
        /// §22.1.2 strikeH/strikeV/strikeBLTR/strikeTLBR — optional strike-through
        /// lines. strikeBLTR = bottom-left→top-right, strikeTLBR = top-left→
        /// bottom-right.
        #[serde(default, skip_serializing_if = "is_false")]
        strike_h: bool,
        #[serde(default, skip_serializing_if = "is_false")]
        strike_v: bool,
        #[serde(default, skip_serializing_if = "is_false")]
        strike_bltr: bool,
        #[serde(default, skip_serializing_if = "is_false")]
        strike_tlbr: bool,
        base: Vec<MathNode>,
    },
}

/// serde skip helper: a `false` bool is the default and omitted from JSON.
fn is_false(b: &bool) -> bool {
    !*b
}

fn mval(node: Node, child: &str) -> Option<String> {
    mchild(node, child).and_then(|n| {
        // The `m:val` attribute lives in the math namespace — Transitional or
        // Strict (ISO/IEC 29500) — falling back to the unqualified form.
        crate::ns::attr_ns(
            &n,
            crate::ns::math::TRANSITIONAL,
            crate::ns::math::STRICT,
            "val",
        )
        .map(|s| s.to_string())
    })
}

/// ECMA-376 §22.9.2.7 CT_OnOff semantics for a math on/off child element.
/// - element ABSENT      ⇒ `default`
/// - element present, no `m:val` ⇒ `true` (the property is applied)
/// - element present with `m:val` ⇒ `0`/`false` ⇒ false, otherwise true
fn on_off(parent: Node, child: &str, default: bool) -> bool {
    match mchild(parent, child) {
        None => default,
        // Present ⇒ true unless `m:val` explicitly turns it off.
        Some(_) => !matches!(mval(parent, child).as_deref(), Some("0") | Some("false")),
    }
}

/// Parse the math children directly under `el` into a node list.
///
/// OMML nests arbitrarily (a fraction's numerator can hold another fraction,
/// etc.), so this recurses; the descent is bounded by a [`DepthGuard`] to stop a
/// hand-crafted, thousands-deep math tree from overflowing the WASM stack and
/// trapping the whole parse. A depth crossing latches a typed resource failure;
/// the package operation rejects the provisional model before publishing it.
pub fn parse_omath_nodes(el: Node) -> Vec<MathNode> {
    parse_omath_nodes_d(
        el,
        Context {
            depth: DepthGuard::root(),
            looks: None,
            settings: MathSettings::default(),
            display: false,
            level: 0,
        },
    )
}

/// What the host says about an equation beside its own markup: its kind and,
/// in WordprocessingML, the document's `m:mathPr`. The default is Word's own.
#[derive(Debug, Default, Clone, Copy)]
pub struct MathSettings {
    /// Below `m:oMathPara`, not in a line of text.
    pub display: bool,
    /// §22.1.2.98 `m:smallFrac`.
    pub small_fractions: bool,
    /// §22.1.2.49 `m:intLim` is `undOvr`.
    pub integral_limits_over: bool,
    /// §22.1.2.71 `m:naryLim` is `subSup`.
    pub nary_limits_beside: bool,
    /// PowerPoint ignores the alignment and gap of the columns of a matrix
    /// (`m:mcJc`, `m:cGpRule`, `m:cGp`; not `m:baseJc`; its PDF). Excel is not
    /// measured.
    pub plain_matrices: bool,
    /// Whether `m:brk` (§22.1.2.15) of an operator emulator box starts a new
    /// line. In PowerPoint it does not (Windows PDF), in Word where the equation
    /// is too wide; Excel is not measured.
    pub box_breaks: bool,
    /// WordprocessingML only: §22.1.2.120 `m:wrapIndent` in twips, the indent of
    /// the lines after the first. Word starts them there and ignores `m:alnAt`
    /// (its Windows PDF); PowerPoint aligns with `m:alnAt`.
    pub wrap_indent: Option<u32>,
}

impl MathSettings {
    /// Read `m:mathPr` out of the root of a settings part.
    pub fn read(settings: Node) -> Self {
        let Some(pr) = mchild(settings, "mathPr") else {
            return Self::default();
        };
        Self {
            display: false,
            small_fractions: on_off(pr, "smallFrac", false),
            integral_limits_over: mval(pr, "intLim").as_deref() == Some("undOvr"),
            nary_limits_beside: mval(pr, "naryLim").as_deref() == Some("subSup"),
            plain_matrices: false,
            box_breaks: false,
            wrap_indent: mval(pr, "wrapIndent").and_then(|v| v.parse().ok()),
        }
    }

    /// [MS-OI29500] §22.1.2.71: the document setting places the limits of an
    /// operator without `m:limLoc`. Empty is the renderer's default, beside an
    /// integral and over and under the others.
    fn default_limits(self, op: &str) -> &'static str {
        match is_integral(op) {
            true if self.integral_limits_over => "undOvr",
            false if self.nary_limits_beside => "subSup",
            _ => "",
        }
    }
}

/// The equations of an `a:p` that stand alone on their line, those PowerPoint
/// and Excel draw as displays; beside text even one in an `m:oMathPara` is
/// drawn like a bare `m:oMath`. A line ends at an `a:br` and between the equations of one
/// `m:oMathPara`. Any character is text, a space or a tab too; an empty run is
/// none. Measured in the PDFs of both.
pub fn display_equations(paragraph: Node) -> HashSet<NodeId> {
    #[derive(Default)]
    struct Line {
        text: bool,
        equations: Vec<NodeId>,
        displays: HashSet<NodeId>,
    }
    impl Line {
        fn end(&mut self) {
            if !std::mem::take(&mut self.text) {
                self.displays.extend(self.equations.drain(..));
            }
            self.equations.clear();
        }
    }
    fn walk(node: Node, line: &mut Line) {
        match node.tag_name().name() {
            "oMath" => line.equations.push(node.id()),
            "oMathPara" => {
                let equations = node.children().filter(|n| n.tag_name().name() == "oMath");
                for (i, om) in equations.enumerate() {
                    if i > 0 {
                        line.end();
                    }
                    line.equations.push(om.id());
                }
            }
            "br" => line.end(),
            "r" | "fld" => {
                line.text |= mchild(node, "t")
                    .and_then(|t| t.text())
                    .is_some_and(|t| !t.is_empty())
            }
            "p" | "m" | "AlternateContent" | "Choice" => {
                for c in node.children().filter(|n| n.is_element()) {
                    walk(c, line);
                }
            }
            _ => {}
        }
    }
    let mut line = Line::default();
    walk(paragraph, &mut line);
    line.end();
    line.displays
}

/// Whether a `w:p` holds nothing but the bare `m:oMath`, or several side by
/// side. Word then draws it like one in an `m:oMathPara` without properties,
/// although §22.1.2.77 calls it inline; a space, a tab or a hyperlink around it
/// makes it inline. Measured in its Windows PDFs. `without_deletions`: tracked deletions show nothing.
pub fn is_alone_in_paragraph(equation: Node, without_deletions: bool) -> bool {
    let empty = |n: &Node| match n.tag_name().name() {
        "pPr" | "oMath" | "endParaRPr" | "bookmarkStart" | "bookmarkEnd" | "proofErr"
        | "commentRangeStart" | "commentRangeEnd" => true,
        "del" | "moveFrom" | "moveFromRangeStart" | "moveFromRangeEnd" => without_deletions,
        "r" => n.children().filter(|n| n.is_element()).all(|n| {
            n.tag_name().name() == "rPr" || n.tag_name().name() == "t" && n.text().is_none()
        }),
        _ => false,
    };
    let mut node = equation;
    while let Some(parent) = node.parent_element() {
        let level = parent.tag_name().name();
        // The branches of an mc:AlternateContent are not siblings on the page.
        if level != "AlternateContent"
            && !parent
                .children()
                .filter(|n| n.is_element() && *n != node)
                .all(|n| empty(&n))
        {
            return false;
        }
        match level {
            "p" => return true,
            "ins" | "m" | "Choice" | "AlternateContent" => node = parent,
            _ => return false,
        }
    }
    false
}

/// One equation with the font size (pt) and colour the host gives it.
pub struct StyledMath {
    pub nodes: Vec<MathNode>,
    pub size: Option<f64>,
    pub color: Option<String>,
}

/// §22.1.2.88 `m:jc` of an `m:oMathPara`.
pub fn justification(display: Node) -> Option<String> {
    mval(mchild(display, "oMathParaPr")?, "jc")
}

/// Reads the run properties below one `m:r` or `m:ctrlPr`.
pub type LookReader<'a> = &'a dyn Fn(Node) -> MathLook;

/// Parse one `m:oMath` with its font sizes and colours. Office draws each run
/// with its own properties and the characters an object adds (fraction bar,
/// radical, delimiters, n-ary operator, group character) with the object's
/// `m:ctrlPr`; verified in a Word PDF with 20 pt runs and controls of 8, 14, 20
/// and 36 pt, in displays and in text, with and without a font or a colour. The
/// equation takes the size of its first run. When everything has one size and
/// one colour the nodes carry nothing; otherwise every run and control states
/// its own, so that a run never inherits from the object around it.
pub fn parse_styled_omath(el: Node, settings: MathSettings, read: LookReader) -> StyledMath {
    let looks: Vec<(bool, MathLook)> = el
        .descendants()
        .filter(|n| crate::ns::is_m_ns(n.tag_name().namespace()))
        .filter_map(|n| match n.tag_name().name() {
            "r" => Some((true, read(n))),
            "ctrlPr" => Some((false, read(n))),
            _ => (is_object(n) && control(n).is_none()).then(|| (false, read(n))),
        })
        .collect();
    let first_size = |run: bool| {
        looks
            .iter()
            .filter(|(is_run, _)| *is_run == run)
            .find_map(|(_, look)| look.size.filter(|size| *size > 0.0))
    };
    let size = first_size(true).or_else(|| first_size(false));
    let color = looks.first().and_then(|(_, look)| look.color.clone());
    let mixed_color = looks.iter().any(|(_, look)| look.color != color);
    let context = Looks {
        read,
        base_size: size.filter(|base| {
            looks
                .iter()
                .any(|(_, look)| look.size.is_some_and(|size| size > 0.0 && size != *base))
        }),
        mixed_color,
        size,
    };
    StyledMath {
        nodes: parse_omath_nodes_d(
            el,
            Context {
                depth: DepthGuard::root(),
                looks: Some(&context),
                settings,
                display: settings.display,
                level: 0,
            },
        ),
        size,
        color: color.filter(|_| !mixed_color),
    }
}

/// How the nodes of one equation state their size and colour.
struct Looks<'a> {
    read: LookReader<'a>,
    /// The equation's size, when its parts differ in size.
    base_size: Option<f64>,
    mixed_color: bool,
    /// The equation's size in points.
    size: Option<f64>,
}

#[derive(Clone, Copy)]
struct Context<'a> {
    depth: DepthGuard,
    looks: Option<&'a Looks<'a>>,
    settings: MathSettings,
    /// In display style, which a fraction and a script end.
    display: bool,
    /// 0 for text size, 1 for script, 2 for a script of a script.
    level: u8,
}

impl Context<'_> {
    /// A script, limit or degree `levels` smaller.
    fn script(mut self, levels: u8) -> Self {
        self.display = false;
        self.level = std::cmp::min(self.level + levels, 2);
        self
    }

    /// Inside a bar or noBar fraction, with the level the wire has to state. TeX
    /// sets the parts of every fraction but a display's one level smaller.
    /// Office makes them smaller once: in a display not at all, unless
    /// `m:smallFrac` is on ([MS-OI29500] §22.1.2.98), and in a line of text or a
    /// script never below script size. Measured in Word and PowerPoint PDFs.
    fn fraction(mut self) -> (Self, Option<u8>) {
        let tex = match self.display {
            true => self.level,
            false => std::cmp::min(self.level + 1, 2),
        };
        let text = self.display || self.settings.display && !self.settings.small_fractions;
        if self.level > 0 || !text {
            self.level = std::cmp::max(self.level, 1);
        }
        self.display = false;
        (self, (self.level != tex).then_some(self.level))
    }

    /// The font size in points of an object's control characters.
    fn control_points(&self, properties: Option<Node>) -> Option<f64> {
        let looks = self.looks?;
        properties
            .and_then(|pr| mchild(pr, "ctrlPr"))
            .and_then(|ctrl| (looks.read)(ctrl).size)
            .or(looks.size)
            .filter(|size| *size > 0.0)
    }

    /// The look of a run, with its letter spacing.
    fn run_look(&self, node: Node) -> MathLook {
        let spacing = self.looks.and_then(|looks| {
            let own = (looks.read)(node);
            let size = own.size.filter(|size| *size > 0.0).or(looks.size)?;
            own.spacing.filter(|v| *v != 0.0).map(|v| v / size)
        });
        MathLook {
            spacing,
            ..self.look(node)
        }
    }

    fn look(&self, node: Node) -> MathLook {
        let Some(looks) = self
            .looks
            .filter(|looks| looks.base_size.is_some() || looks.mixed_color)
        else {
            return MathLook::default();
        };
        let own = (looks.read)(node);
        MathLook {
            size: looks
                .base_size
                .map(|base| own.size.filter(|size| *size > 0.0).unwrap_or(base) / base),
            color: looks
                .mixed_color
                .then(|| own.color.unwrap_or_else(|| "currentColor".to_string())),
            ..Default::default()
        }
    }
}

fn parse_omath_nodes_d(el: Node, context: Context) -> Vec<MathNode> {
    // descend() records the hard failure before this bounded return. Container
    // helpers share this guard; the package boundary rejects their projection.
    let Some(depth) = context.depth.descend() else {
        return Vec::new();
    };
    let context = Context { depth, ..context };
    let mut out = Vec::new();
    for child in el.children().filter(|n| n.is_element()) {
        let start = out.len();
        match child.tag_name().name() {
            "r" => {
                for (line, text) in run_text(child).split(LINE_BREAK).enumerate() {
                    if line > 0 {
                        out.push(symbol(LINE_BREAK));
                    }
                    if text.is_empty() {
                        continue;
                    }
                    let nor = mchild(child, "rPr").is_some_and(|pr| on_off(pr, "nor", false));
                    // §22.1.2.74: m:nor turns the math style off, not the host's.
                    let style = match context.looks.filter(|_| nor).map(|l| (l.read)(child)) {
                        Some(look) => match (look.bold, look.italic) {
                            (true, true) => "boldItalic",
                            (true, false) => "bold",
                            (false, true) => "italic",
                            (false, false) => "roman",
                        }
                        .to_string(),
                        None => run_style(child),
                    };
                    out.push(MathNode::Run {
                        text: text.to_string(),
                        style,
                        script: run_script(child),
                        nor,
                        line_break: mchild(child, "rPr")
                            .and_then(|pr| line_break(pr, context.settings)),
                        look: context.run_look(child),
                    });
                }
            }
            "f" => {
                let kind = mchild(child, "fPr").and_then(|pr| mval(pr, "type"));
                let (parts, level) = match kind.as_deref() {
                    Some("lin") => (context, None),
                    Some("skw") if !context.display => (context.script(1), None),
                    Some("skw") => (context.script(0), None),
                    _ => context.fraction(),
                };
                let num = nodes_in(child, "num", parts);
                let den = nodes_in(child, "den", parts);
                if kind.as_deref() == Some("lin") {
                    // §22.1.2.36: numerator, slash and denominator on one line.
                    // The slash has a group of its own, which mathml.ts knows it by.
                    let slash = group(vec![symbol("/")]);
                    out.push(group(vec![group(num), slash, group(den)]));
                } else {
                    out.push(MathNode::Fraction {
                        num,
                        den,
                        bar: (kind.as_deref() == Some("noBar")).then_some(false),
                        skewed: kind.as_deref() == Some("skw"),
                        level,
                    });
                }
            }
            "sSup" => out.push(MathNode::Sup {
                base: nodes_in(child, "e", context),
                sup: nodes_in(child, "sup", context),
            }),
            "sSub" => out.push(MathNode::Sub {
                base: nodes_in(child, "e", context),
                sub: nodes_in(child, "sub", context),
            }),
            "sSubSup" => out.push(MathNode::SubSup {
                base: nodes_in(child, "e", context),
                sub: nodes_in(child, "sub", context),
                sup: nodes_in(child, "sup", context),
            }),
            "nary" => {
                let pr = mchild(child, "naryPr");
                let op = pr
                    .and_then(|p| mval(p, "chr"))
                    .unwrap_or_else(|| "\u{222B}".to_string()); // default ∫
                                                                // Word and PowerPoint keep the limits of an integral in a line of
                                                                // text beside it, whatever m:limLoc says (Windows PDFs).
                let lim_loc = if is_integral(&op) && !context.settings.display {
                    "subSup".to_string()
                } else {
                    pr.and_then(|p| mval(p, "limLoc"))
                        .unwrap_or_else(|| context.settings.default_limits(&op).to_string())
                };
                out.push(MathNode::Nary {
                    op,
                    lim_loc,
                    sub: nodes_in(child, "sub", context),
                    sup: nodes_in(child, "sup", context),
                    body: nodes_in(child, "e", context),
                });
            }
            "d" => {
                let pr = mchild(child, "dPr");
                let beg_char = pr
                    .and_then(|p| mval(p, "begChr"))
                    .unwrap_or_else(|| "(".to_string());
                let end_char = pr
                    .and_then(|p| mval(p, "endChr"))
                    .unwrap_or_else(|| ")".to_string());
                let items: Vec<Vec<MathNode>> = child
                    .children()
                    .filter(|n| n.is_element() && n.tag_name().name() == "e")
                    .map(|e| parse_omath_nodes_d(e, context))
                    .collect();
                out.push(MathNode::Delimiter {
                    beg_char,
                    end_char,
                    // §22.1.2.95: an absent sepChr is a vertical line.
                    sep: (items.len() > 1).then(|| {
                        pr.filter(|p| mchild(*p, "sepChr").is_some())
                            .map_or("|".to_string(), |p| mval(p, "sepChr").unwrap_or_default())
                    }),
                    fixed: pr.is_some_and(|p| !on_off(p, "grow", true)),
                    items,
                });
            }
            "rad" => out.push(MathNode::Radical {
                index: nodes_in(child, "deg", context),
                radicand: nodes_in(child, "e", context),
            }),
            "limLow" => out.push(MathNode::Limit {
                base: nodes_in(child, "e", context),
                lower: nodes_in(child, "lim", context),
                upper: Vec::new(),
            }),
            "limUpp" => out.push(MathNode::Limit {
                base: nodes_in(child, "e", context),
                lower: Vec::new(),
                upper: nodes_in(child, "lim", context),
            }),
            "m" => out.push(parse_matrix(child, context)),
            "eqArr" => out.push(parse_eqarr(child, context)),
            "groupChr" => {
                let pr = mchild(child, "groupChrPr");
                let pos = pr
                    .and_then(|p| mval(p, "pos"))
                    .unwrap_or_else(|| "bot".to_string());
                let chr = pr.and_then(|p| mval(p, "chr")).unwrap_or_else(|| {
                    if pos == "top" {
                        "\u{23DE}".to_string()
                    } else {
                        "\u{23DF}".to_string()
                    }
                });
                let vert_jc = pr.and_then(|p| mchild(p, "vertJc").map(|_| mval(p, "vertJc")));
                // §22.1.2.119: absent vertJc is top, a bare one bot.
                let on_top = match &vert_jc {
                    None => true,
                    Some(value) => value.as_deref() == Some("top"),
                };
                let base = nodes_in(child, "e", context);
                // The same table: when the character's own side stands on the
                // baseline, the character is the base and the argument a label
                // in script size ("yields" over an arrow). Braces and brackets
                // keep the argument at text size below or above them.
                if (pos == "top") == on_top && is_arrow(&chr) {
                    let (lower, upper) = if on_top {
                        (base, Vec::new())
                    } else {
                        (Vec::new(), base)
                    };
                    out.push(MathNode::Limit {
                        base: vec![symbol(&chr)],
                        lower,
                        upper,
                    });
                } else {
                    out.push(MathNode::GroupChr { chr, pos, base });
                }
            }
            "bar" => {
                let pr = mchild(child, "barPr");
                let pos = pr
                    .and_then(|p| mval(p, "pos"))
                    // [MS-OI29500] §22.1.2.84: Office's default is an underbar.
                    .unwrap_or_else(|| "bot".to_string());
                out.push(MathNode::Bar {
                    pos,
                    base: nodes_in(child, "e", context),
                });
            }
            "acc" => {
                let pr = mchild(child, "accPr");
                let chr = pr
                    .and_then(|p| mval(p, "chr"))
                    .unwrap_or_else(|| "\u{0302}".to_string());
                out.push(MathNode::Accent {
                    chr,
                    base: nodes_in(child, "e", context),
                });
            }
            "func" => out.push(MathNode::Func {
                name: nodes_in(child, "fName", context),
                arg: nodes_in(child, "e", context),
            }),
            "phant" => {
                // §22.1.2.81/.82 — read the phantPr on/off children. `show` defaults
                // to TRUE (base shown) and is only turned off by <m:show m:val="0">;
                // the zero* dimension flags default to FALSE.
                let pr = mchild(child, "phantPr");
                let show = pr
                    .map(|p| on_off(p, "show", true)) // present-without-val ⇒ true
                    .unwrap_or(true);
                out.push(MathNode::Phant {
                    show,
                    zero_wid: pr.map(|p| on_off(p, "zeroWid", false)).unwrap_or(false),
                    zero_asc: pr.map(|p| on_off(p, "zeroAsc", false)).unwrap_or(false),
                    zero_desc: pr.map(|p| on_off(p, "zeroDesc", false)).unwrap_or(false),
                    base: nodes_in(child, "e", context),
                });
            }
            "sPre" => out.push(MathNode::SPre {
                sub: nodes_in(child, "sub", context),
                sup: nodes_in(child, "sup", context),
                base: nodes_in(child, "e", context),
            }),
            "box" => {
                let pr = mchild(child, "boxPr");
                let operator = pr.is_some_and(|pr| on_off(pr, "opEmu", false));
                out.push(MathNode::Box {
                    base: nodes_in(child, "e", context),
                    operator,
                    line_break: pr
                        .filter(|_| operator && context.settings.box_breaks)
                        .and_then(|pr| line_break(pr, context.settings)),
                });
            }
            "borderBox" => {
                // §22.1.2.11/.12 — the borderBoxPr on/off children select edges and
                // strikes; absent borderBoxPr ⇒ a full rectangular border (all hide*
                // false). The zero-default `on_off(..., false)` yields that full box.
                let pr = mchild(child, "borderBoxPr");
                let f = |name: &str| pr.map(|p| on_off(p, name, false)).unwrap_or(false);
                out.push(MathNode::BorderBox {
                    hide_top: f("hideTop"),
                    hide_bot: f("hideBot"),
                    hide_left: f("hideLeft"),
                    hide_right: f("hideRight"),
                    strike_h: f("strikeH"),
                    strike_v: f("strikeV"),
                    strike_bltr: f("strikeBLTR"),
                    strike_tlbr: f("strikeTLBR"),
                    base: nodes_in(child, "e", context),
                });
            }
            // Containers / unknowns: descend so inner runs survive (degrade gracefully).
            _ => out.extend(parse_omath_nodes_d(child, context)),
        }
        // The object's own characters take the look of its control properties.
        // Without any, Word takes the look of plain text in the paragraph.
        if is_object(child) {
            let look = context.look(control(child).unwrap_or(child));
            if look != MathLook::default() {
                let items = out.split_off(start);
                out.push(MathNode::Group { items, look });
            }
        }
    }
    out
}

/// Whether an element draws or places characters of its own (§22.1.2).
fn is_object(n: Node) -> bool {
    crate::ns::is_m_ns(n.tag_name().namespace())
        && matches!(
            n.tag_name().name(),
            "acc"
                | "bar"
                | "box"
                | "borderBox"
                | "d"
                | "eqArr"
                | "f"
                | "func"
                | "groupChr"
                | "limLow"
                | "limUpp"
                | "m"
                | "nary"
                | "phant"
                | "rad"
                | "sPre"
                | "sSub"
                | "sSubSup"
                | "sSup"
        )
}

/// What states the size of the objects in a Word equation: its first run or
/// object in document order, tracked ones included; of an object the
/// `m:ctrlPr`, or without one the object itself.
pub fn first_part<'a, 'input>(equation: Node<'a, 'input>) -> Option<Node<'a, 'input>> {
    let is_run =
        |n: Node| crate::ns::is_m_ns(n.tag_name().namespace()) && n.tag_name().name() == "r";
    let first = equation
        .descendants()
        .find(|n| is_run(*n) || is_object(*n))?;
    Some(control(first).unwrap_or(first))
}

/// The look PowerPoint and Excel give the parts of an equation: every object has
/// the size of the first run or control that states one, whatever its own
/// `m:ctrlPr` says, and keeps its colour. The fraction bars in their PDFs prove
/// it: 0.6 pt for 10 pt and 1.32 pt for 20 pt, for controls of 10 and 20 pt in
/// either order, a 10 pt run before a fraction with or without a control, and a
/// fraction without a control before or behind one with it.
///
/// An object without a control has the colour of the run or control before it in
/// the markup, else of the first one behind it. In their PDFs a fraction after a
/// blue run or right inside green parentheses has a blue or green bar, a radical
/// in the denominator of a red numerator is red, and parentheses at the start
/// take the green of the fraction in them. A control without a colour has that
/// of the text around the equation, as in Word, which gives it to an object
/// without a control too.
pub fn drawing_look<'a>(equation: Node, read: LookReader<'a>) -> impl Fn(Node) -> MathLook + 'a {
    let part = |n: &Node| matches!(n.tag_name().name(), "r" | "ctrlPr");
    let parts: Vec<_> = equation
        .descendants()
        .filter(|n| part(n) && crate::ns::is_m_ns(n.tag_name().namespace()))
        .map(|n| (n.id().get(), read(n)))
        .collect();
    let first = parts
        .iter()
        .find_map(|(_, look)| look.size.filter(|size| *size > 0.0));
    move |node| {
        let own = read(node);
        if node.tag_name().name() == "r" {
            return own;
        }
        let color = match node.tag_name().name() {
            "ctrlPr" => own.color,
            _ => {
                let before = parts.partition_point(|(id, _)| *id < node.id().get());
                parts
                    .get(before.saturating_sub(1))
                    .and_then(|(_, look)| look.color.clone())
            }
        };
        MathLook {
            size: first,
            color,
            ..own
        }
    }
}

/// The control character properties of an object (§22.1.2.23).
fn control<'a, 'input>(object: Node<'a, 'input>) -> Option<Node<'a, 'input>> {
    object
        .children()
        .filter(|n| n.is_element() && n.tag_name().name().ends_with("Pr"))
        .find_map(|pr| mchild(pr, "ctrlPr"))
}

fn group(items: Vec<MathNode>) -> MathNode {
    MathNode::Group {
        items,
        look: MathLook::default(),
    }
}

/// A character the object itself supplies.
fn symbol(text: &str) -> MathNode {
    MathNode::Run {
        text: text.to_string(),
        style: "roman".to_string(),
        script: None,
        nor: false,
        line_break: None,
        look: MathLook::default(),
    }
}

fn is_integral(op: &str) -> bool {
    op.chars()
        .next()
        .is_some_and(|c| matches!(c, '\u{222B}'..='\u{2233}' | '\u{2A0C}'..='\u{2A17}'))
}

/// Unicode arrow blocks: Arrows, Supplemental Arrows-A and -B.
fn is_arrow(chr: &str) -> bool {
    chr.chars().next().is_some_and(|c| {
        matches!(c, '\u{2190}'..='\u{21FF}' | '\u{27F0}'..='\u{27FF}' | '\u{2900}'..='\u{297F}')
    })
}

/// Flatten a math node list to its literal characters (for plain-text / markdown export).
pub fn nodes_to_text(nodes: &[MathNode]) -> String {
    let mut s = String::new();
    for n in nodes {
        match n {
            MathNode::Run { text, .. } if text == LINE_BREAK => s.push(' '),
            MathNode::Run { text, .. } => s.push_str(text),
            MathNode::Fraction { num, den, .. } => {
                s.push_str(&nodes_to_text(num));
                s.push('/');
                s.push_str(&nodes_to_text(den));
            }
            MathNode::Sup { base, sup } => {
                s.push_str(&nodes_to_text(base));
                s.push('^');
                s.push_str(&nodes_to_text(sup));
            }
            MathNode::Sub { base, sub } => {
                s.push_str(&nodes_to_text(base));
                s.push('_');
                s.push_str(&nodes_to_text(sub));
            }
            MathNode::SubSup { base, sub, sup } => {
                s.push_str(&nodes_to_text(base));
                s.push('_');
                s.push_str(&nodes_to_text(sub));
                s.push('^');
                s.push_str(&nodes_to_text(sup));
            }
            MathNode::Nary {
                op, sub, sup, body, ..
            } => {
                s.push_str(op);
                s.push_str(&nodes_to_text(sub));
                s.push_str(&nodes_to_text(sup));
                s.push_str(&nodes_to_text(body));
            }
            MathNode::Delimiter {
                beg_char,
                end_char,
                items,
                sep,
                ..
            } => {
                s.push_str(beg_char);
                for (i, it) in items.iter().enumerate() {
                    if i > 0 {
                        s.push_str(sep.as_deref().unwrap_or(","));
                    }
                    s.push_str(&nodes_to_text(it));
                }
                s.push_str(end_char);
            }
            MathNode::Radical { index, radicand } => {
                s.push('√');
                if !index.is_empty() {
                    s.push('[');
                    s.push_str(&nodes_to_text(index));
                    s.push(']');
                }
                s.push('(');
                s.push_str(&nodes_to_text(radicand));
                s.push(')');
            }
            MathNode::Func { name, arg } => {
                s.push_str(&nodes_to_text(name));
                s.push(' ');
                s.push_str(&nodes_to_text(arg));
            }
            MathNode::Group { items, .. } => s.push_str(&nodes_to_text(items)),
            MathNode::Limit { base, lower, upper } => {
                s.push_str(&nodes_to_text(base));
                if !lower.is_empty() {
                    s.push('_');
                    s.push_str(&nodes_to_text(lower));
                }
                if !upper.is_empty() {
                    s.push('^');
                    s.push_str(&nodes_to_text(upper));
                }
            }
            MathNode::Array { rows, .. } => {
                for (ri, row) in rows.iter().enumerate() {
                    if ri > 0 {
                        s.push_str("; ");
                    }
                    for (ci, cell) in row.iter().enumerate() {
                        if ci > 0 {
                            s.push(' ');
                        }
                        s.push_str(&nodes_to_text(cell));
                    }
                }
            }
            MathNode::GroupChr { base, .. } => s.push_str(&nodes_to_text(base)),
            MathNode::Bar { base, .. } => s.push_str(&nodes_to_text(base)),
            MathNode::Accent { base, .. } => s.push_str(&nodes_to_text(base)),
            // §22.1.2.81 phant: a HIDDEN base (show=false) contributes no visible
            // text; a shown phant projects its base. Box / borderBox are
            // transparent groupings; sPre projects its scripts around the base.
            MathNode::Phant { show, base, .. } => {
                if *show {
                    s.push_str(&nodes_to_text(base));
                }
            }
            MathNode::SPre { sub, sup, base } => {
                s.push_str(&nodes_to_text(sub));
                s.push_str(&nodes_to_text(sup));
                s.push_str(&nodes_to_text(base));
            }
            MathNode::Box { base, .. } => s.push_str(&nodes_to_text(base)),
            MathNode::BorderBox { base, .. } => s.push_str(&nodes_to_text(base)),
        }
    }
    s
}

/// `m:m` matrix -> array of rows (m:mr) of cells (m:e), centered.
///
/// `context` holds the guard from the enclosing `parse_omath_nodes_d`; each cell body
/// recurses under it so a matrix nested deep in a math tree still honours the
/// shared depth limit.
fn parse_matrix(el: Node, context: Context) -> MathNode {
    let mut rows = Vec::new();
    for mr in el
        .children()
        .filter(|n| n.is_element() && n.tag_name().name() == "mr")
    {
        let cells: Vec<Vec<MathNode>> = mr
            .children()
            .filter(|n| n.is_element() && n.tag_name().name() == "e")
            .map(|e| parse_omath_nodes_d(e, context))
            .collect();
        rows.push(cells);
    }
    let pr = mchild(el, "mPr");
    let own = pr.filter(|_| !context.settings.plain_matrices);
    // §22.1.2.64: one m:mc describes `m:count` adjacent columns; without it a
    // column is centred.
    let mut columns: Vec<String> = Vec::new();
    for mc in own
        .and_then(|pr| mchild(pr, "mcs"))
        .into_iter()
        .flat_map(|mcs| mcs.children().filter(|n| n.tag_name().name() == "mc"))
    {
        let mc = mchild(mc, "mcPr");
        let count = mc
            .and_then(|mc| mval(mc, "count"))
            .and_then(|v| v.parse().ok())
            .unwrap_or(1);
        let jc = mc
            .and_then(|mc| mval(mc, "mcJc"))
            .filter(|jc| jc == "left" || jc == "right")
            .unwrap_or_else(|| "center".to_string());
        // [MS-OI29500] §22.1.2.67: a matrix has at most 64 columns.
        columns.extend(std::iter::repeat_n(jc, std::cmp::min(count, 64)));
        if columns.len() >= 64 {
            break;
        }
    }
    let gap = |name: &str| {
        own.and_then(|pr| mval(pr, name))
            .and_then(|v| v.parse::<f64>().ok())
            .filter(|v| *v >= 0.0)
            .unwrap_or(0.0)
    };
    let size = context.control_points(pr);
    let column_gap = match gap("cGpRule") as u8 {
        1 => 1.5,
        2 => 2.0,
        // Twips.
        3 => size.map_or(1.0, |size| gap("cGp") / 20.0 / size),
        // Half ems.
        4 => gap("cGp") / 2.0,
        _ => 1.0,
    };
    // A gap of 22 inches, the largest matrix length ([MS-OI29500] §22.1.2.22)
    // and page width of Office, leaves no page to show two columns on.
    let column_gap = if column_gap * size.unwrap_or(12.0) < 1584.0 {
        column_gap
    } else {
        1.0
    };
    MathNode::Array {
        rows,
        align: "center".to_string(),
        format: Some(ArrayFormat {
            columns: columns
                .iter()
                .any(|jc| jc != "center")
                .then(|| columns.join(" ")),
            gap: Some(column_gap),
            line: base_line(pr),
            display: context.display,
        }),
    }
}

/// `m:eqArr` -> array where each `m:e` is a row, split into cells at `&` alignment marks.
///
/// `context` is threaded from the caller so each row body respects the shared
/// recursion-depth limit (see [`parse_matrix`]).
fn parse_eqarr(el: Node, context: Context) -> MathNode {
    let mut rows = Vec::new();
    for e in el
        .children()
        .filter(|n| n.is_element() && n.tag_name().name() == "e")
    {
        rows.push(split_align_cells(parse_omath_nodes_d(e, context)));
    }
    MathNode::Array {
        rows,
        align: "eq".to_string(),
        format: Some(ArrayFormat {
            line: base_line(mchild(el, "eqArrPr")),
            display: context.display,
            ..Default::default()
        })
        .filter(|format| *format != ArrayFormat::default()),
    }
}

/// §22.1.2.9 `m:baseJc`, also in `m:eqArrPr` ([MS-OI29500]).
fn base_line(properties: Option<Node>) -> Option<i8> {
    match mval(properties?, "baseJc")?.as_str() {
        "top" => Some(1),
        "bottom" => Some(-1),
        _ => None,
    }
}

/// `m:brk` with the operator of the first line it aligns with (`m:alnAt`), or
/// Word's indent of the line.
fn line_break(properties: Node, settings: MathSettings) -> Option<u32> {
    let brk = mchild(properties, "brk")?;
    settings.wrap_indent.or(Some(
        crate::ns::attr_ns(
            &brk,
            crate::ns::math::TRANSITIONAL,
            crate::ns::math::STRICT,
            "alnAt",
        )
        .and_then(|v| v.parse().ok())
        .unwrap_or(0),
    ))
}

/// Split a row's nodes into alignment cells at run-text `&` markers.
fn split_align_cells(nodes: Vec<MathNode>) -> Vec<Vec<MathNode>> {
    let mut cells: Vec<Vec<MathNode>> = vec![Vec::new()];
    for node in nodes {
        if let MathNode::Run {
            text,
            style,
            script,
            nor,
            line_break,
            look,
        } = &node
        {
            if text.contains('&') {
                for (i, part) in text.split('&').enumerate() {
                    if i > 0 {
                        cells.push(Vec::new());
                    }
                    if !part.is_empty() {
                        // `cells` is seeded with one Vec and only ever pushed to,
                        // so `last_mut()` is always Some.
                        // ast-grep-ignore: no-unwrap-in-parser-production
                        cells.last_mut().unwrap().push(MathNode::Run {
                            text: part.to_string(),
                            style: style.clone(),
                            script: script.clone(),
                            nor: *nor,
                            line_break: *line_break,
                            look: look.clone(),
                        });
                    }
                }
                continue;
            }
        }
        // Same invariant: `cells` always holds at least one Vec.
        // ast-grep-ignore: no-unwrap-in-parser-production
        cells.last_mut().unwrap().push(node);
    }
    cells
}

/// Parse the math content of the named child element (`m:<name>`).
fn nodes_in(parent: Node, name: &str, context: Context) -> Vec<MathNode> {
    let context = match name {
        "sub" | "sup" | "lim" => context.script(1),
        "deg" => context.script(2),
        _ => context,
    };
    match mchild(parent, name) {
        Some(n) => parse_omath_nodes_d(n, context),
        None => Vec::new(),
    }
}

/// The text of the run that stands for a `w:br` in an equation. Word starts a
/// new line of the equation there (its PDF).
const LINE_BREAK: &str = "\u{2028}";

/// Whether a node stands for a line break in an equation (`w:br`, `a:br`).
pub fn is_line_break(node: &MathNode) -> bool {
    matches!(node, MathNode::Run { text, .. } if text == LINE_BREAK)
}

/// Concatenate all `m:t` text under a math run, with its line breaks.
fn run_text(r: Node) -> String {
    let mut s = String::new();
    for t in r.children().filter(|n| n.is_element()) {
        match t.tag_name().name() {
            "br" => s.push_str(LINE_BREAK),
            "t" => {}
            _ => continue,
        }
        for tn in t.children() {
            if let Some(txt) = tn.text() {
                s.push_str(txt);
            }
        }
    }
    s
}

/// Map `m:rPr/m:sty` (and `m:nor`) to the TS `MathStyle` strings. Math default is italic.
fn run_style(r: Node) -> String {
    let rpr = mchild(r, "rPr");
    if let Some(rpr) = rpr {
        if on_off(rpr, "nor", false) {
            return "roman".to_string();
        }
        match mval(rpr, "sty").as_deref() {
            Some("p") => return "roman".to_string(),
            Some("b") => return "bold".to_string(),
            Some("bi") => return "boldItalic".to_string(),
            Some("i") => return "italic".to_string(),
            _ => {}
        }
    }
    "italic".to_string()
}

/// Preserve the authored OMML script family for the MathML renderer. Per
/// ECMA-376 §22.1.2.94, a present `m:scr` without `m:val` defaults to `roman`.
/// An absent element is omitted from the wire because roman is also the script
/// default and this keeps existing parser payloads stable.
fn run_script(r: Node) -> Option<String> {
    let rpr = mchild(r, "rPr")?;
    mchild(rpr, "scr")?;
    let script = mval(rpr, "scr").unwrap_or_else(|| "roman".to_string());
    matches!(
        script.as_str(),
        "double-struck" | "fraktur" | "monospace" | "roman" | "sans-serif" | "script"
    )
    .then_some(script)
}

#[cfg(test)]
mod tests {
    use super::*;

    const M: &str = "http://schemas.openxmlformats.org/officeDocument/2006/math";

    fn parse(xml: &str) -> Vec<MathNode> {
        let doc = roxmltree::Document::parse(xml).unwrap();
        parse_omath_nodes(doc.root_element())
    }

    #[test]
    fn omml_depth_crossing_is_a_typed_resource_failure() {
        use crate::resource::{OoxmlFormat, ResourceGovernor};
        let governor = ResourceGovernor::from_wasm(OoxmlFormat::Docx, None, None, None);
        let _scope = governor.scope("math-test");
        let document = roxmltree::Document::parse("<oMath><f><num><r/></num></f></oMath>").unwrap();
        let _provisional = parse_omath_nodes_d(
            document.root_element(),
            Context {
                depth: DepthGuard::with_limit(1),
                looks: None,
                settings: MathSettings::default(),
                display: false,
                level: 0,
            },
        );
        let error = governor
            .first_error()
            .expect("depth crossing must poison the operation");
        assert!(error.starts_with("OOXML_RESOURCE_LIMIT:"), "{error}");
        assert!(error.contains("\"metric\":\"depth\""), "{error}");
    }

    fn run(text: &str) -> String {
        format!("<m:r><m:t>{text}</m:t></m:r>")
    }

    fn json(body: &str) -> String {
        serde_json::to_string(&parse(&format!(
            r#"<m:oMath xmlns:m="{M}">{body}</m:oMath>"#
        )))
        .unwrap()
    }

    #[test]
    fn fraction_types_keep_their_layout() {
        let f = |kind: &str| {
            json(&format!(
                r#"<m:f><m:fPr><m:type m:val="{kind}"/></m:fPr><m:num>{}</m:num><m:den>{}</m:den></m:f>"#,
                run("a"),
                run("b")
            ))
        };
        assert!(f("bar").contains(r#""kind":"fraction""#) && !f("bar").contains("__skewed"));
        assert!(f("skw").contains(r#""__skewed":true"#));
        assert!(f("noBar").contains(r#""bar":false"#));
        let lin = f("lin");
        assert!(!lin.contains("fraction"), "{lin}");
        assert!(lin.contains(r#""text":"/""#), "{lin}");
    }

    #[test]
    fn delimiter_separator_and_growth_reach_the_wire() {
        let d = |pr: &str, items: usize| {
            json(&format!(
                "<m:d><m:dPr>{pr}</m:dPr>{}</m:d>",
                format!("<m:e>{}</m:e>", run("a")).repeat(items)
            ))
        };
        assert!(!d("", 1).contains("__"));
        assert!(d("", 2).contains(r#""__sep":"|""#));
        assert!(d(r#"<m:sepChr m:val=";"/>"#, 2).contains(r#""__sep":";""#));
        assert!(d("<m:sepChr/>", 2).contains(r#""__sep":"""#));
        assert!(d(r#"<m:grow m:val="0"/>"#, 1).contains(r#""__fixed":true"#));
        assert!(!d("<m:grow/>", 1).contains("__fixed"));
    }

    #[test]
    fn group_character_on_the_baseline_takes_the_argument_as_a_label() {
        let g = |pr: &str| {
            json(&format!(
                r#"<m:groupChr><m:groupChrPr>{pr}</m:groupChrPr><m:e>{}</m:e></m:groupChr>"#,
                run("x")
            ))
        };
        let arrow = |pr: &str| g(&format!(r#"<m:chr m:val="→"/>{pr}"#));
        // §22.1.2.119 table: the arrow stands on the baseline in two of the
        // four combinations.
        let above = arrow(r#"<m:vertJc m:val="bot"/>"#);
        assert!(
            above.contains(r#""kind":"limit""#) && above.contains(r#""upper""#),
            "{above}"
        );
        let below = arrow(r#"<m:pos m:val="top"/>"#);
        assert!(
            below.contains(r#""kind":"limit""#) && below.contains(r#""lower""#),
            "{below}"
        );
        assert!(arrow(r#"<m:pos m:val="top"/><m:vertJc m:val="bot"/>"#).contains("groupChr"));
        assert!(arrow("").contains("groupChr"));
        // A brace keeps its argument at text size.
        assert!(g(r#"<m:vertJc m:val="bot"/>"#).contains("groupChr"));
    }

    #[test]
    fn bar_without_a_position_is_an_underbar() {
        assert!(json(&format!("<m:bar><m:e>{}</m:e></m:bar>", run("x"))).contains(r#""pos":"bot""#));
    }

    #[test]
    fn normal_text_is_marked_and_keeps_its_spaces() {
        let nor = json(r#"<m:r><m:rPr><m:nor/></m:rPr><m:t> if x-y </m:t></m:r>"#);
        assert!(
            nor.contains(r#""__nor":true"#) && nor.contains(r#"" if x-y ""#),
            "{nor}"
        );
        assert!(
            json(r#"<m:r><m:rPr><m:nor m:val="0"/></m:rPr><m:t>x</m:t></m:r>"#)
                .ends_with(r#""text":"x","style":"italic"}]"#)
        );
    }

    /// Reads `size` and `color` attributes written on the run or control.
    fn styled(body: &str) -> StyledMath {
        let xml = format!(r#"<m:oMath xmlns:m="{M}">{body}</m:oMath>"#);
        let doc = roxmltree::Document::parse(&xml).unwrap();
        parse_styled_omath(doc.root_element(), MathSettings::default(), &|n| MathLook {
            size: n.attribute("size").and_then(|v| v.parse().ok()),
            color: n.attribute("color").map(str::to_string),
            spacing: n.attribute("spacing").and_then(|v| v.parse().ok()),
            bold: n.attribute("bold").is_some(),
            italic: n.attribute("italic").is_some(),
        })
    }

    #[test]
    fn normal_text_is_bold_and_italic_as_the_host_says() {
        let style = |look: &str, nor: &str| {
            let math = styled(&format!(
                "<m:r {look}><m:rPr>{nor}</m:rPr><m:t>x</m:t></m:r>"
            ));
            serde_json::to_string(&math.nodes).unwrap()
        };
        assert!(style("", "<m:nor/>").contains(r#""style":"roman""#));
        assert!(style(r#"bold="1""#, "<m:nor/>").contains(r#""style":"bold""#));
        assert!(style(r#"bold="1" italic="1""#, "<m:nor/>").contains(r#""style":"boldItalic""#));
        // Math text has its style from m:sty alone.
        assert!(style(r#"bold="1""#, "").contains(r#""style":"italic""#));
    }

    #[test]
    fn one_look_belongs_to_the_equation() {
        let math = styled(
            r#"<m:f><m:fPr><m:ctrlPr size="12" color="FF0000"/></m:fPr><m:num><m:r size="12" color="FF0000"><m:t>a</m:t></m:r></m:num><m:den/></m:f>"#,
        );
        assert_eq!(
            (math.size, math.color.as_deref()),
            (Some(12.0), Some("FF0000"))
        );
        assert!(!serde_json::to_string(&math.nodes).unwrap().contains("__"));
    }

    #[test]
    fn objects_have_the_size_of_the_first_stated_one() {
        let sizes = |body: &str| {
            let xml = format!(r#"<m:oMath xmlns:m="{M}">{body}</m:oMath>"#);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let read = |n: Node| MathLook {
                size: n.attribute("size").and_then(|v| v.parse().ok()),
                ..Default::default()
            };
            let look = drawing_look(doc.root_element(), &read);
            doc.descendants()
                .filter(|n| is_object(*n) || n.tag_name().name() == "ctrlPr")
                .map(|n| look(n).size.unwrap())
                .collect::<Vec<_>>()
        };
        let run = |size: u8| format!(r#"<m:r size="{size}"><m:t>x</m:t></m:r>"#);
        let fraction = |control: &str| {
            let part = run(20);
            format!("<m:f>{control}<m:num>{part}</m:num><m:den>{part}</m:den></m:f>")
        };
        let control = |size: &str| fraction(&format!("<m:fPr><m:ctrlPr {size}/></m:fPr>"));
        let (small, large) = (control(r#"size="10""#), control(r#"size="20""#));
        assert_eq!(sizes(&(small.clone() + &large)), [10.0; 4]);
        assert_eq!(sizes(&(large + &small)), [20.0; 4]);
        assert_eq!(sizes(&(small.clone() + &fraction(""))), [10.0; 3]);
        assert_eq!(sizes(&(fraction("") + &small)), [20.0; 3]);
        // The run before counts, and the first one, not the nearest.
        assert_eq!(sizes(&(run(10) + &run(20) + &fraction(""))), [10.0]);
        assert_eq!(sizes(&(run(10) + &control(""))), [10.0; 2]);
    }

    #[test]
    fn a_drawing_object_without_a_control_has_the_colour_before_it() {
        // The objects of `math-colour-ppt` and `-excel`, in document order.
        let colors = |body: &str| {
            let xml = format!(r#"<m:oMath xmlns:m="{M}">{body}</m:oMath>"#);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let read = |n: Node| MathLook {
                color: n.attribute("color").map(str::to_string),
                ..Default::default()
            };
            let look = drawing_look(doc.root_element(), &read);
            doc.descendants()
                .filter(|n| is_object(*n))
                .map(|n| look(control(n).unwrap_or(n)).color.unwrap_or("-".into()))
                .collect::<Vec<_>>()
                .join(" ")
        };
        let run = |color: &str| format!(r#"<m:r color="{color}"><m:t>x</m:t></m:r>"#);
        let (red, blue) = (run("red"), run("blue"));
        let plain = "<m:r><m:t>x</m:t></m:r>";
        let green = |pr: &str| format!(r#"<m:{pr}><m:ctrlPr color="green"/></m:{pr}>"#);
        let fraction = |pr: &str, num: &str, den: &str| {
            format!("<m:f>{pr}<m:num>{num}</m:num><m:den>{den}</m:den></m:f>")
        };
        let radical = |pr: &str| format!("<m:rad>{pr}<m:e>{red}</m:e></m:rad>");
        let paren = |pr: &str, e: &str| format!("<m:d>{pr}<m:e>{e}</m:e></m:d>");
        let bare = fraction("", &red, &blue);
        assert_eq!(colors(&bare), "red");
        assert_eq!(colors(&(blue.clone() + &bare)), "blue");
        assert_eq!(
            colors(&(plain.to_string() + &bare + &radical(""))),
            "- blue"
        );
        let colourless = "<m:fPr><m:ctrlPr/></m:fPr>";
        assert_eq!(colors(&(fraction(colourless, &red, &red))), "-");
        let inner = |f: &str, rad: &str| fraction(f, &red, &radical(rad));
        assert_eq!(
            colors(&paren(&green("dPr"), &inner("", ""))),
            "green green red"
        );
        assert_eq!(
            colors(&paren("", &inner(&green("fPr"), &green("radPr")))),
            "green green green"
        );
    }

    #[test]
    fn letter_spacing_of_a_run_is_in_its_em() {
        let run = r#"<m:r size="20" spacing="3"><m:t>ab</m:t></m:r>"#;
        let json = serde_json::to_string(&styled(run).nodes).unwrap();
        assert!(
            json.ends_with(r#""style":"italic","__spacing":0.15}]"#),
            "{json}"
        );
        let none = run.replace(r#"spacing="3""#, r#"spacing="0""#);
        let json = serde_json::to_string(&styled(&none).nodes).unwrap();
        assert!(!json.contains("__"), "{json}");
    }

    #[test]
    fn mixed_looks_are_stated_by_every_run_and_control() {
        let math = styled(
            r#"<m:r size="12"><m:t>x</m:t></m:r><m:d><m:dPr><m:ctrlPr size="9"/></m:dPr><m:e><m:r size="12" color="FF0000"><m:t>y</m:t></m:r></m:e></m:d>"#,
        );
        assert_eq!((math.size, math.color), (Some(12.0), None));
        let json = serde_json::to_string(&math.nodes).unwrap();
        assert!(
            json.contains(r#""text":"x","style":"italic","__size":1.0,"__color":"currentColor""#),
            "{json}"
        );
        assert!(
            json.contains(r#""text":"y","style":"italic","__size":1.0,"__color":"FF0000""#),
            "{json}"
        );
        assert!(
            json.ends_with(r#"],"__size":0.75,"__color":"currentColor"}]"#),
            "{json}"
        );
    }

    fn with_settings(body: &str, pr: &str, display: bool) -> String {
        let xml = format!(r#"<m:x xmlns:m="{M}"><m:mathPr>{pr}</m:mathPr><m:o>{body}</m:o></m:x>"#);
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let settings = MathSettings {
            display,
            ..MathSettings::read(doc.root_element())
        };
        let math = doc.root_element().last_element_child().unwrap();
        let look = MathLook {
            size: Some(12.0),
            ..Default::default()
        };
        serde_json::to_string(&parse_styled_omath(math, settings, &|_| look.clone()).nodes).unwrap()
    }

    #[test]
    fn document_settings_place_the_limits_without_a_lim_loc() {
        let nary = |chr: &str, lim_loc: &str| {
            format!(
                r#"<m:nary><m:naryPr><m:chr m:val="{chr}"/>{lim_loc}</m:naryPr><m:e>{}</m:e></m:nary>"#,
                run("x")
            )
        };
        let limits_in = |display, chr, lim_loc, pr| {
            let json = with_settings(&nary(chr, lim_loc), pr, display);
            // An empty value stays off the wire.
            json.split(r#""limLoc":""#)
                .nth(1)
                .map(|rest| rest.split('"').next().unwrap().to_string())
                .unwrap_or_default()
        };
        let limits = |chr, lim_loc, pr| limits_in(true, chr, lim_loc, pr);
        let swapped = r#"<m:intLim m:val="undOvr"/><m:naryLim m:val="subSup"/>"#;
        assert_eq!([limits("∑", "", ""), limits("∮", "", "")], ["", ""]);
        assert_eq!(limits("∑", "", swapped), "subSup");
        assert_eq!(limits("∮", "", swapped), "undOvr");
        let authored = r#"<m:limLoc m:val="undOvr"/>"#;
        assert_eq!(limits("∑", authored, swapped), "undOvr");
        assert_eq!(limits("∫", authored, ""), "undOvr");
        // In a line of text an integral has them beside it.
        assert_eq!(limits_in(false, "∫", authored, swapped), "subSup");
        assert_eq!(limits_in(false, "∑", authored, ""), "undOvr");
    }

    #[test]
    fn nested_fractions_of_a_display_keep_the_text_size() {
        let f = |num: &str| format!("<m:f><m:num>{num}</m:num><m:den>{}</m:den></m:f>", run("b"));
        let levels = |body: &str, pr: &str, display| {
            let json = with_settings(body, pr, display);
            [r#""__level":0"#, r#""__level":1"#].map(|level| json.matches(level).count())
        };
        let three = f(&f(&f(&run("a"))));
        assert_eq!(levels(&three, "", true), [2, 0]);
        // In text and with m:smallFrac the parts have script size, and those of
        // the inner fractions are no smaller.
        assert_eq!(levels(&three, "", false), [0, 2]);
        assert_eq!(levels(&three, "<m:smallFrac/>", true), [0, 1]);
        // A fraction in a script has the size of the script.
        let script = format!(
            "<m:sSup><m:e>{}</m:e><m:sup>{}</m:sup></m:sSup>",
            run("x"),
            f(&run("a"))
        );
        assert_eq!(levels(&script, "", true), [0, 1]);
        // The cells of an array have the style of the equation around it.
        for array in [
            "<m:m><m:mr><m:e>F</m:e></m:mr></m:m>",
            "<m:eqArr><m:e>F</m:e></m:eqArr>",
        ] {
            let array = array.replace('F', &f(&f(&run("a"))));
            assert_eq!(levels(&array, "", true), [1, 0]);
            let display = r#""display":true"#;
            assert!(with_settings(&array, "", true).contains(display));
            assert!(!with_settings(&array, "", false).contains(display));
            assert!(!with_settings(&f(&array), "", true).contains(display));
        }
    }

    #[test]
    fn matrix_properties_reach_the_wire() {
        let m = |pr: &str| {
            let cell = format!("<m:e>{}</m:e>", run("1"));
            with_settings(
                &format!("<m:m><m:mPr>{pr}</m:mPr><m:mr>{cell}{cell}</m:mr></m:m>"),
                "",
                true,
            )
        };
        let plain = m("");
        assert!(
            plain.ends_with(r#""align":"center","__format":{"gap":1.0,"display":true}}]"#),
            "{plain}"
        );
        let columns = m(
            r#"<m:mcs><m:mc><m:mcPr><m:count m:val="2"/><m:mcJc m:val="right"/></m:mcPr></m:mc><m:mc/></m:mcs>"#,
        );
        assert!(
            columns.contains(r#""columns":"right right center""#),
            "{columns}"
        );
        // cGpRule 3 counts twips (12 pt font), 4 half ems.
        assert!(m(r#"<m:cGpRule m:val="2"/>"#).contains(r#""gap":2.0"#));
        assert!(m(r#"<m:cGpRule m:val="3"/><m:cGp m:val="720"/>"#).contains(r#""gap":3.0"#));
        assert!(m(r#"<m:cGpRule m:val="4"/><m:cGp m:val="3"/>"#).contains(r#""gap":1.5"#));
        // Wider than any page: ignored.
        for wide in [
            r#"<m:cGpRule m:val="3"/><m:cGp m:val="31680"/>"#,
            r#"<m:cGpRule m:val="4"/><m:cGp m:val="4294967295"/>"#,
        ] {
            assert!(m(wide).contains(r#""gap":1.0"#));
        }
        assert!(m(r#"<m:baseJc m:val="top"/>"#).contains(r#""line":1"#));
        assert!(m(r#"<m:baseJc m:val="bottom"/>"#).contains(r#""line":-1"#));
    }

    #[test]
    fn a_line_break_parts_the_runs() {
        let nodes = parse(&format!(
            r#"<m:oMath xmlns:m="{M}" xmlns:w="w"><m:r><m:t>x</m:t><w:br/></m:r><m:r><m:t>y</m:t></m:r></m:oMath>"#
        ));
        let json = serde_json::to_string(&nodes).unwrap();
        assert!(
            json.contains(r#""text":"x""#) && json.contains("\u{2028}"),
            "{json}"
        );
        assert_eq!(nodes_to_text(&nodes), "x y");
    }

    #[test]
    fn a_plain_matrix_keeps_only_its_place_on_the_line() {
        let xml = format!(
            r#"<m:oMath xmlns:m="{M}"><m:m><m:mPr><m:baseJc m:val="top"/><m:cGpRule m:val="2"/><m:mcs><m:mc><m:mcPr><m:mcJc m:val="left"/></m:mcPr></m:mc></m:mcs></m:mPr></m:m></m:oMath>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let settings = MathSettings {
            plain_matrices: true,
            ..Default::default()
        };
        let math = parse_styled_omath(doc.root_element(), settings, &|_| MathLook::default());
        let json = serde_json::to_string(&math.nodes).unwrap();
        assert!(
            json.ends_with(r#""__format":{"gap":1.0,"line":1}}]"#),
            "{json}"
        );
    }

    #[test]
    fn manual_breaks_reach_the_wire() {
        let wire = |math: &str, box_breaks: bool| {
            let xml = format!(r#"<m:oMath xmlns:m="{M}">{math}</m:oMath>"#);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let settings = MathSettings {
                box_breaks,
                ..Default::default()
            };
            let math = parse_styled_omath(doc.root_element(), settings, &|_| MathLook::default());
            serde_json::to_string(&math.nodes).unwrap()
        };
        let r = |brk: &str| {
            let run = format!("<m:r><m:rPr>{brk}</m:rPr><m:t>+b</m:t></m:r>");
            wire(&run, false)
        };
        assert!(r("<m:brk/>").contains(r#""__break":0"#));
        assert!(r(r#"<m:brk m:alnAt="2"/>"#).contains(r#""__break":2"#));
        let boxed = "<m:box><m:boxPr><m:opEmu/><m:brk/></m:boxPr><m:e/></m:box>";
        assert!(wire(boxed, true).contains(r#""__break":0"#));
        assert!(!wire(boxed, false).contains("__break"));
    }

    #[test]
    fn a_word_document_breaks_to_its_wrap_indent() {
        let read = |indent: &str| {
            let xml = format!(
                r#"<s xmlns:m="{M}"><m:mathPr>{indent}</m:mathPr><m:oMath><m:r><m:rPr>
                  <m:brk m:alnAt="2"/></m:rPr><m:t>+b</m:t></m:r></m:oMath></s>"#
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let settings = MathSettings::read(doc.root_element());
            let math = parse_styled_omath(
                doc.root_element().last_element_child().unwrap(),
                settings,
                &|_| MathLook::default(),
            );
            serde_json::to_string(&math.nodes).unwrap()
        };
        assert!(read(r#"<m:wrapIndent m:val="720"/>"#).contains(r#""__break":720"#));
        assert!(read(r#"<m:wrapIndent m:val="0"/>"#).contains(r#""__break":0"#));
    }

    #[test]
    fn operator_emulators_reach_the_wire() {
        let boxed = |pr: &str| {
            json(&format!(
                "<m:box><m:boxPr>{pr}</m:boxPr><m:e>{}</m:e></m:box>",
                run("==")
            ))
        };
        assert!(boxed("<m:opEmu/><m:brk/>").ends_with(r#""__operator":true}]"#));
        assert!(!boxed("<m:brk/>").contains("__"));
    }

    #[test]
    fn parses_fraction_to_matching_json() {
        let xml = format!(
            r#"<m:oMath xmlns:m="{M}"><m:f>
              <m:num><m:r><m:t>1</m:t></m:r></m:num>
              <m:den><m:r><m:t>x</m:t></m:r></m:den>
            </m:f></m:oMath>"#
        );
        let nodes = parse(&xml);
        let json = serde_json::to_string(&nodes).unwrap();
        // Discriminator + field names must match core/src/types/math.ts.
        assert!(json.contains(r#""kind":"fraction""#), "json: {json}");
        assert!(json.contains(r#""kind":"run""#));
        assert!(json.contains(r#""text":"1""#));
        assert!(json.contains(r#""text":"x""#));
    }

    #[test]
    fn parses_nary_sum_with_limits() {
        let xml = format!(
            r#"<m:oMath xmlns:m="{M}"><m:nary>
              <m:naryPr><m:chr m:val="∑"/></m:naryPr>
              <m:sub><m:r><m:t>i</m:t></m:r></m:sub>
              <m:sup><m:r><m:t>n</m:t></m:r></m:sup>
              <m:e><m:r><m:t>i</m:t></m:r></m:e>
            </m:nary></m:oMath>"#
        );
        let nodes = parse(&xml);
        let json = serde_json::to_string(&nodes).unwrap();
        assert!(json.contains(r#""kind":"nary""#), "json: {json}");
        assert!(
            json.contains(r#""op":"∑""#) || json.contains("∑"),
            "json: {json}"
        );
    }

    // ISO/IEC 29500 Strict: OMML under the Strict math namespace
    // (`http://purl.oclc.org/ooxml/officeDocument/math`) parses identically —
    // notably `m:chr/@m:val` reaches the nary op via the `math::STRICT` branch
    // of `mval`. (Element matching is by local name and was already Strict-safe;
    // this covers the `m:val` attribute read.)
    #[test]
    fn strict_math_ns_nary_val_reaches_op() {
        let m_strict = crate::ns::math::STRICT;
        let xml = format!(
            r#"<m:oMath xmlns:m="{m_strict}"><m:nary>
              <m:naryPr><m:chr m:val="∑"/></m:naryPr>
              <m:e><m:r><m:t>i</m:t></m:r></m:e>
            </m:nary></m:oMath>"#
        );
        let nodes = parse(&xml);
        let json = serde_json::to_string(&nodes).unwrap();
        assert!(json.contains(r#""kind":"nary""#), "json: {json}");
        assert!(
            json.contains(r#""op":"∑""#),
            "Strict m:val must set op; json: {json}"
        );
    }

    #[test]
    fn eqarr_splits_rows_into_aligned_cells() {
        let xml = format!(
            r#"<m:oMath xmlns:m="{M}"><m:eqArr>
              <m:e><m:r><m:t>x&amp;=1+2+3</m:t></m:r></m:e>
              <m:e><m:r><m:t>&amp;=6</m:t></m:r></m:e>
            </m:eqArr></m:oMath>"#
        );
        let nodes = parse(&xml);
        match &nodes[0] {
            MathNode::Array { rows, align, .. } => {
                assert_eq!(align, "eq");
                assert_eq!(rows.len(), 2);
                assert_eq!(rows[0].len(), 2); // "x" | "=1+2+3"
                assert_eq!(rows[1].len(), 2); // ""  | "=6"
                assert!(rows[1][0].is_empty());
            }
            other => panic!("expected array, got {other:?}"),
        }
        // no stray '&' leaks into text
        let json = serde_json::to_string(&nodes).unwrap();
        assert!(!json.contains('&') || !json.contains("\\u0026"));
    }

    #[test]
    fn parses_limlow() {
        let xml = format!(
            r#"<m:oMath xmlns:m="{M}"><m:limLow>
              <m:e><m:r><m:t>lim</m:t></m:r></m:e>
              <m:lim><m:r><m:t>n</m:t></m:r></m:lim>
            </m:limLow></m:oMath>"#
        );
        let nodes = parse(&xml);
        match &nodes[0] {
            MathNode::Limit { lower, upper, .. } => {
                assert!(!lower.is_empty());
                assert!(upper.is_empty());
            }
            other => panic!("expected limit, got {other:?}"),
        }
    }

    #[test]
    fn run_style_defaults_to_italic_and_honors_nor() {
        let xml = format!(
            r#"<m:oMath xmlns:m="{M}">
              <m:r><m:t>a</m:t></m:r>
              <m:r><m:rPr><m:nor/></m:rPr><m:t>b</m:t></m:r>
            </m:oMath>"#
        );
        let nodes = parse(&xml);
        match (&nodes[0], &nodes[1]) {
            (MathNode::Run { style: s0, .. }, MathNode::Run { style: s1, .. }) => {
                assert_eq!(s0, "italic");
                assert_eq!(s1, "roman");
            }
            _ => panic!("expected two runs, got {nodes:?}"),
        }
    }

    #[test]
    fn run_script_preserves_omml_script_variants() {
        let xml = r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
          <m:r><m:rPr><m:scr m:val="script"/><m:sty m:val="p"/></m:rPr><m:t>A</m:t></m:r>
          <m:r><m:rPr><m:scr m:val="fraktur"/><m:sty m:val="p"/></m:rPr><m:t>B</m:t></m:r>
          <m:r><m:rPr><m:scr m:val="double-struck"/><m:sty m:val="p"/></m:rPr><m:t>C</m:t></m:r>
        </m:oMath>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let nodes = parse_omath_nodes(doc.root_element());

        let scripts: Vec<_> = nodes
            .iter()
            .map(|node| match node {
                MathNode::Run { script, .. } => script.as_deref(),
                _ => panic!("expected math run"),
            })
            .collect();
        assert_eq!(
            scripts,
            [Some("script"), Some("fraktur"), Some("double-struck")]
        );
        let json = serde_json::to_string(&nodes).unwrap();
        assert!(json.contains(r#""__script":"script""#), "json: {json}");
        assert!(json.contains(r#""__script":"fraktur""#), "json: {json}");
        assert!(
            json.contains(r#""__script":"double-struck""#),
            "json: {json}"
        );
    }

    // ── §22.1.2.81 m:phant — previously flattened, leaking the base ─────────────
    #[test]
    fn phant_show_false_hides_base_but_wraps_it() {
        let xml = format!(
            r#"<m:oMath xmlns:m="{M}"><m:phant>
              <m:phantPr><m:show m:val="0"/><m:zeroDesc m:val="1"/></m:phantPr>
              <m:e><m:r><m:t>y</m:t></m:r></m:e>
            </m:phant></m:oMath>"#
        );
        let nodes = parse(&xml);
        match &nodes[0] {
            MathNode::Phant {
                show,
                zero_desc,
                base,
                ..
            } => {
                assert!(!*show, "show=0 hides the base");
                assert!(*zero_desc, "zeroDesc surfaced");
                // The base is retained INSIDE the phant (not flattened out).
                assert_eq!(base.len(), 1);
                assert!(matches!(&base[0], MathNode::Run { text, .. } if text == "y"));
            }
            other => panic!("expected phant, got {other:?}"),
        }
        // The hidden base does not leak into the plain-text projection.
        assert_eq!(nodes_to_text(&nodes), "");
    }

    #[test]
    fn phant_defaults_show_true_when_pr_absent() {
        let xml = format!(
            r#"<m:oMath xmlns:m="{M}"><m:phant>
              <m:e><m:r><m:t>x</m:t></m:r></m:e>
            </m:phant></m:oMath>"#
        );
        let nodes = parse(&xml);
        match &nodes[0] {
            MathNode::Phant { show, .. } => assert!(*show, "absent phantPr ⇒ show=true"),
            other => panic!("expected phant, got {other:?}"),
        }
        // A shown phant projects its base.
        assert_eq!(nodes_to_text(&nodes), "x");
    }

    // ── §22.1.2.99 m:sPre — pre-sub-superscript ────────────────────────────────
    #[test]
    fn parses_spre_prescripts() {
        let xml = format!(
            r#"<m:oMath xmlns:m="{M}"><m:sPre>
              <m:sub><m:r><m:t>1</m:t></m:r></m:sub>
              <m:sup><m:r><m:t>2</m:t></m:r></m:sup>
              <m:e><m:r><m:t>A</m:t></m:r></m:e>
            </m:sPre></m:oMath>"#
        );
        let nodes = parse(&xml);
        match &nodes[0] {
            MathNode::SPre { sub, sup, base } => {
                assert!(matches!(&sub[0], MathNode::Run { text, .. } if text == "1"));
                assert!(matches!(&sup[0], MathNode::Run { text, .. } if text == "2"));
                assert!(matches!(&base[0], MathNode::Run { text, .. } if text == "A"));
            }
            other => panic!("expected sPre, got {other:?}"),
        }
    }

    // ── §22.1.2.13 m:box — logical grouping (no border) ────────────────────────
    #[test]
    fn parses_box_as_grouping() {
        let xml = format!(
            r#"<m:oMath xmlns:m="{M}"><m:box>
              <m:e><m:r><m:t>=</m:t></m:r></m:e>
            </m:box></m:oMath>"#
        );
        let nodes = parse(&xml);
        match &nodes[0] {
            MathNode::Box { base, .. } => {
                assert!(matches!(&base[0], MathNode::Run { text, .. } if text == "="));
            }
            other => panic!("expected box, got {other:?}"),
        }
    }

    // ── §22.1.2.11 m:borderBox — border around math ────────────────────────────
    #[test]
    fn border_box_default_is_full_box() {
        let xml = format!(
            r#"<m:oMath xmlns:m="{M}"><m:borderBox>
              <m:e><m:r><m:t>abc</m:t></m:r></m:e>
            </m:borderBox></m:oMath>"#
        );
        let nodes = parse(&xml);
        match &nodes[0] {
            MathNode::BorderBox {
                hide_top,
                hide_bot,
                hide_left,
                hide_right,
                base,
                ..
            } => {
                // Absent borderBoxPr ⇒ full box: no edge hidden.
                assert!(!hide_top && !hide_bot && !hide_left && !hide_right);
                assert!(matches!(&base[0], MathNode::Run { text, .. } if text == "abc"));
            }
            other => panic!("expected borderBox, got {other:?}"),
        }
    }

    #[test]
    fn border_box_hides_edges_and_reads_strikes() {
        // §22.1.2 example: left+bottom edges only ⇒ hideTop + hideRight; plus a
        // top-left→bottom-right diagonal strike.
        let xml = format!(
            r#"<m:oMath xmlns:m="{M}"><m:borderBox>
              <m:borderBoxPr>
                <m:hideTop m:val="1"/><m:hideRight m:val="1"/>
                <m:strikeTLBR m:val="1"/>
              </m:borderBoxPr>
              <m:e><m:r><m:t>x</m:t></m:r></m:e>
            </m:borderBox></m:oMath>"#
        );
        let nodes = parse(&xml);
        match &nodes[0] {
            MathNode::BorderBox {
                hide_top,
                hide_bot,
                hide_left,
                hide_right,
                strike_tlbr,
                strike_bltr,
                ..
            } => {
                assert!(*hide_top && *hide_right, "top/right hidden");
                assert!(!*hide_bot && !*hide_left, "bottom/left drawn");
                assert!(*strike_tlbr && !*strike_bltr);
            }
            other => panic!("expected borderBox, got {other:?}"),
        }
    }

    // ── Recursion depth guard (RB2) ─────────────────────────────────────────
    //
    // OMML nests without limit, and `parse_omath_nodes` recurses per level. A
    // hand-crafted, thousands-deep math tree must NOT overflow the (small, fixed)
    // WASM stack and trap the whole parse — the depth guard bounds the descent
    // and drops the over-deep subtree instead.

    /// Build `depth` nested `<m:f><m:num>…</m:num></m:f>` fractions with a single
    /// run at the very bottom. Each `<m:f>` adds one real recursion level.
    fn nested_fractions(depth: usize) -> String {
        let mut s = String::new();
        for _ in 0..depth {
            s.push_str("<m:f><m:num>");
        }
        s.push_str("<m:r><m:t>x</m:t></m:r>");
        for _ in 0..depth {
            s.push_str("</m:num></m:f>");
        }
        format!(r#"<m:oMath xmlns:m="{M}">{s}</m:oMath>"#)
    }

    /// Run `f` on a thread with a generous stack so that `roxmltree::Document::parse`
    /// itself — which recurses proportionally to XML nesting depth — has room for
    /// the deep inputs below. That keeps these tests focused on OUR depth guard:
    /// the roxmltree/parser layer is bounded separately by the raw-XML depth
    /// pre-check in `crate::depth` (see its own tests). Without the big stack a
    /// debug build overflows inside roxmltree before our code even runs.
    fn on_deep_stack<T: Send + 'static>(f: impl FnOnce() -> T + Send + 'static) -> T {
        std::thread::Builder::new()
            .stack_size(256 * 1024 * 1024)
            .spawn(f)
            .expect("spawn")
            .join()
            .expect("join")
    }

    #[test]
    fn deeply_nested_omml_does_not_trap() {
        // A math tree far deeper than MAX_PARSE_DEPTH must not overflow OUR
        // recursion. 2 000 levels is ~30× the guard: pre-guard `parse_omath_nodes`
        // would recurse 2 000 frames and trap on the small WASM stack; the guard
        // caps the descent, so `parse` RETURNS a value instead of aborting.
        let nodes = on_deep_stack(|| {
            let xml = nested_fractions(2_000);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            parse_omath_nodes(doc.root_element())
        });
        // A fraction chain always yields exactly one top-level node.
        assert_eq!(nodes.len(), 1);
        assert!(matches!(nodes[0], MathNode::Fraction { .. }));
    }

    #[test]
    fn depth_guard_truncates_at_the_limit_but_keeps_shallow_content() {
        // A chain deeper than MAX_PARSE_DEPTH is accepted (no trap) but the bottom
        // is dropped: walking down the numerators, every level up to the limit is a
        // Fraction, and beyond it the numerator is empty (the guard refused to
        // descend). Content ABOVE the limit is fully preserved.
        use crate::depth::MAX_PARSE_DEPTH;
        let mut nodes = on_deep_stack(|| {
            let xml = nested_fractions(MAX_PARSE_DEPTH as usize + 50);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            parse_omath_nodes(doc.root_element())
        });

        let mut levels = 0u32;
        // Follow the numerator chain down. Each level should be one Fraction whose
        // `num` is the next level, until the guard stops producing children.
        while let Some(MathNode::Fraction { num, .. }) = nodes.first() {
            levels += 1;
            nodes = num.clone();
        }
        // The top-level `parse_omath_nodes` call spends one descent budget, so the
        // deepest surviving fraction sits at MAX_PARSE_DEPTH - 1 levels below it.
        // The exact count is an implementation detail; what matters for the guard
        // is that it is BOUNDED near the limit, never the full input depth.
        assert!(
            (MAX_PARSE_DEPTH - 2..=MAX_PARSE_DEPTH).contains(&levels),
            "expected truncation near the {MAX_PARSE_DEPTH}-level limit, got {levels}"
        );
    }
}
