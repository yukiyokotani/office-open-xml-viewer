//! MS-DOC 2.6.2 paragraph frame (positioned paragraph) properties.
//!
//! The raw SPRM facts are retained exactly as decoded so the direct projection
//! can decide, once the complete style/direct/list cascade is known, whether
//! they form an ECMA-376 17.3.1.11 `framePr` the DOCX model can represent.
//! Only sub-cases with a documented meaning are projected; the rest stay
//! fail-closed (see [`Frame::direct`]).

use super::super::{u16_at, unsupported};
use crate::rejection;

mod provenance;
pub(in crate::doc) use provenance::{FrameOrigin, FrameOrigins, FrameProperty, NativeFrameFacts};

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub(super) struct Frame {
    /// True once any frame SPRM was applied anywhere in the cascade.
    applied: bool,
    /// sprmPDxaAbs XAS_plusOne raw value (MS-DOC 2.9.351). Default 0 = left.
    dxa_abs: i16,
    /// sprmPDyaAbs YAS_plusOne raw value (MS-DOC 2.9.357). Default 0 = inline.
    dya_abs: i16,
    /// sprmPDxaWidth XAS_nonNeg; 0 = automatic width.
    width: u16,
    /// sprmPWHeightAbs WHeightAbs (MS-DOC 2.9.345) raw bits.
    height: u16,
    /// sprmPPc PositionCodeOperand (MS-DOC 2.9.208) raw byte. MS-DOC states
    /// no default anchor, so its absence is retained rather than assumed.
    position_code: Option<u8>,
    /// sprmPWr; MS-DOC 2.6.2 default 0 (ST_Wrap auto).
    wrap: u8,
    /// sprmPDxaFromText / sprmPDyaFromText XAS_nonNeg/YAS_nonNeg twips.
    dxa_from_text: u16,
    dya_from_text: u16,
    /// sprmPFLocked (ECMA-376 framePr@anchorLock).
    locked: bool,
    /// sprmPFNoAllowOverlap. The DOCX frame model has no counterpart.
    no_allow_overlap: bool,
    /// sprmPDcs DCS (MS-DOC 2.9.51) raw value.
    drop_cap: u16,
    /// sprmPFrameTextFlow. The DOCX frame model has no counterpart.
    text_flow: Option<u16>,
    /// Bit `FrameProperty as u16` is set once that property's SPRM was
    /// applied anywhere in the cascade, whatever its value. Presence, not
    /// value, tells an authored frame from bare offsets: an explicit
    /// sprmPWr or a zero width is still an authored frame property.
    written: u16,
}

fn nonnegative_twips(operand: &[u8]) -> Result<u16, String> {
    let value = u16_at(operand, 0)?;
    // MS-DOC 2.9.350 XAS_nonNeg and 2.9.358 YAS_nonNeg: at most 31680.
    if value > 31680 {
        return Err(unsupported("invalid Word frame distance"));
    }
    Ok(value)
}

fn plus_one(operand: &[u8]) -> Result<i16, String> {
    let value = u16_at(operand, 0)? as i16;
    // MS-DOC 2.9.351/357: -31679..=31681. The special relative-position
    // codes (0 and small negative multiples of 4) lie inside this range.
    if !(-31679..=31681).contains(&value) {
        return Err(unsupported("invalid Word frame position"));
    }
    Ok(value)
}

fn bool8(operand: &[u8]) -> Result<bool, String> {
    match operand.first() {
        Some(0) => Ok(false),
        Some(1) => Ok(true),
        _ => Err(unsupported("invalid Word frame boolean")),
    }
}

impl Frame {
    pub(super) fn native_facts(&self, origins: FrameOrigins) -> Option<NativeFrameFacts> {
        (self.applied && !self.is_reset()).then_some(NativeFrameFacts::new(*self, origins))
    }
    /// Apply one frame SPRM. Returns `Ok(false)` for codes outside this set.
    pub(super) fn apply(&mut self, code: u16, operand: &[u8]) -> Result<bool, String> {
        match code {
            0x8418 => self.dxa_abs = plus_one(operand)?,
            0x8419 => self.dya_abs = plus_one(operand)?,
            0x841a => self.width = nonnegative_twips(operand)?,
            0x442b => {
                let raw = u16_at(operand, 0)?;
                let height = raw & 0x7fff;
                // MS-DOC 2.9.345: YAS_nonNeg height; fMinHeight requires a
                // nonzero height.
                if height > 31680 || (raw & 0x8000 != 0 && height == 0) {
                    return Err(unsupported("invalid Word frame height"));
                }
                self.height = raw;
            }
            0x261b => {
                // MS-DOC 2.9.208: the four padding bits MUST be ignored.
                self.position_code = Some(
                    *operand
                        .first()
                        .ok_or_else(|| unsupported("truncated Word frame anchor"))?,
                );
            }
            0x2423 => {
                let value = *operand
                    .first()
                    .ok_or_else(|| rejection::corrupt("truncated Word frame wrap"))?;
                if value > 5 {
                    return Err(unsupported("invalid Word frame wrap"));
                }
                self.wrap = value;
            }
            0x842f => self.dxa_from_text = nonnegative_twips(operand)?,
            0x842e => self.dya_from_text = nonnegative_twips(operand)?,
            0x2430 => self.locked = bool8(operand)?,
            0x2462 => self.no_allow_overlap = bool8(operand)?,
            0x442c => {
                let raw = u16_at(operand, 0)?;
                let kind = raw & 7;
                let lines = (raw >> 3) & 31;
                // MS-DOC 2.9.51: fdct 1 or 2 with cl 1..=10. A zero DCS is
                // the documented default (no drop cap); its reserved byte
                // MUST be ignored.
                if kind > 2 || (kind != 0 && !(1..=10).contains(&lines)) {
                    return Err(unsupported("invalid Word drop cap"));
                }
                self.drop_cap = raw & 0xff;
            }
            0x443a => {
                // Retain the operand, while every authored flow operand keeps
                // the existing unsupported shared-model gate.
                self.text_flow = Some(u16_at(operand, 0)?);
            }
            _ => return Ok(false),
        }
        if let Some(property) = FrameProperty::from_code(code) {
            self.written |= 1 << property as u16;
        }
        self.applied = true;
        Ok(true)
    }
}

impl Frame {
    #[cfg(feature = "direct-doc")]
    pub(in crate::doc) fn from_row_key(key: crate::doc::table_structure::FrameKey) -> Self {
        Self {
            applied: key.anchors.is_some(),
            dxa_abs: key.x,
            dya_abs: key.y,
            width: key.width,
            height: key.height,
            position_code: key.anchors,
            wrap: key.wrap,
            dxa_from_text: key.horizontal_space,
            dya_from_text: key.vertical_space,
            locked: key.locked,
            no_allow_overlap: key.no_overlap,
            drop_cap: key.drop_cap,
            text_flow: (key.text_flow != 0).then_some(key.text_flow),
            // A row key is compared by value; only its anchor presence is
            // known, and an anchored frame is never anchor-less.
            written: 0,
        }
    }
    /// The effective [MS-DOC] 2.4.3 row-identity frame operands. A paragraph
    /// without frame SPRMs has every documented default, so a default-valued
    /// write is equal to omission (except sprmPPc, which has no default).
    /// Ignored bits are dropped: PositionCodeOperand padding (2.9.208), the
    /// DCS reserved byte (already discarded on apply, 2.9.51) and the
    /// FrameTextFlowOperand reserved bits (2.9.95, whose absence is the
    /// documented horizontal default 0).
    pub(in crate::doc) fn table_row_key(&self) -> crate::doc::table_structure::FrameKey {
        crate::doc::table_structure::FrameKey {
            anchors: self.position_code.map(|code| code & 0xf0),
            x: self.dxa_abs,
            y: self.dya_abs,
            width: self.width,
            height: self.height,
            drop_cap: self.drop_cap,
            wrap: self.wrap,
            horizontal_space: self.dxa_from_text,
            vertical_space: self.dya_from_text,
            locked: self.locked,
            no_overlap: self.no_allow_overlap,
            text_flow: self.text_flow.map_or(0, |flow| flow & 7),
        }
    }
}

/// Raw frame facts of a table paragraph, compared against the table's own
/// position by `table::Position::matches_cell_frame`.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(in crate::doc) struct TableParagraphFrame {
    pub(in crate::doc) position_code: Option<u8>,
    pub(in crate::doc) dxa_abs: i16,
    pub(in crate::doc) dya_abs: i16,
    pub(in crate::doc) auto_size: bool,
    pub(in crate::doc) wrap: u8,
    pub(in crate::doc) dxa_from_text: u16,
    pub(in crate::doc) dya_from_text: u16,
    pub(in crate::doc) no_allow_overlap: bool,
    pub(in crate::doc) drop_cap_or_text_flow: bool,
}

impl Frame {
    /// Every frame value is the MS-DOC 2.6.2 default, sprmPPc the 0 that
    /// `direct` takes for its absence: SPRMs that undo the frame of a style.
    /// Word lays the paragraph out as unframed (observed in its PDF output,
    /// in table cells whose marks restate every default; elsewhere it follows
    /// from the values being the ones an unframed paragraph has).
    fn is_reset(&self) -> bool {
        *self
            == Self {
                applied: self.applied,
                position_code: self.position_code.filter(|code| code & 0xf0 == 0),
                drop_cap: self.drop_cap & !7,
                written: self.written,
                ..Self::default()
            }
    }

    /// Each written sprmPDxaAbs / sprmPDyaAbs operand is a positive numeric
    /// position, the class the Word controls measured; none of the special
    /// alignment or inline codes (0 and negative multiples of 4).
    fn offsets_are_numeric(&self) -> bool {
        let written = |property: FrameProperty| self.written & (1 << property as u16) != 0;
        (!written(FrameProperty::X) || self.dxa_abs > 0)
            && (!written(FrameProperty::Y) || self.dya_abs > 0)
    }

    /// Only sprmPDxaAbs and/or sprmPDyaAbs were applied, each with a numeric
    /// position: no sprmPPc, sprmPWr, size, distance, lock, overlap, drop cap
    /// or text flow SPRM, whatever their values.
    pub(in crate::doc) fn is_anchorless_offset_only(&self) -> bool {
        let offsets = (1 << FrameProperty::X as u16) | (1 << FrameProperty::Y as u16);
        self.applied && self.written & !offsets == 0 && self.offsets_are_numeric()
    }

    /// A frame without sprmPPc in the class the body controls cover:
    /// numeric offsets, optionally sprmPDxaWidth and sprmPWr around (2).
    /// The controls set width and wrap with X offsets only; with a Y offset
    /// they are extrapolated.
    fn is_measured_anchorless_shape(&self) -> bool {
        let measured = [
            FrameProperty::X,
            FrameProperty::Y,
            FrameProperty::Width,
            FrameProperty::Wrap,
        ]
        .iter()
        .fold(0u16, |mask, property| mask | (1 << *property as u16));
        let wrap_written = self.written & (1 << FrameProperty::Wrap as u16) != 0;
        self.written & !measured == 0
            && (!wrap_written || self.wrap == 2)
            && self.offsets_are_numeric()
    }

    /// The class of the Word control for an inline Y: pcVert margin, pcHorz
    /// page, position Left, wrap around, a stated width and no height.
    pub(in crate::doc) fn is_left_of_text(&self) -> bool {
        self.position_code.is_some_and(|code| code >> 4 == 8)
            && self.dxa_abs == 0
            && self.dya_abs == 0
            && self.wrap == 2
            && self.width != 0
            && self.height == 0
            && self.drop_cap & 7 == 0
    }

    /// A frame SPRM was applied but sprmPPc was not.
    pub(in crate::doc) fn lacks_anchor(&self) -> bool {
        self.applied && self.position_code.is_none()
    }

    pub(in crate::doc) fn table_paragraph_facts(&self) -> Option<TableParagraphFrame> {
        self.applied.then_some(TableParagraphFrame {
            position_code: self.position_code,
            dxa_abs: self.dxa_abs,
            dya_abs: self.dya_abs,
            auto_size: self.width == 0 && self.height == 0,
            wrap: self.wrap,
            dxa_from_text: self.dxa_from_text,
            dya_from_text: self.dya_from_text,
            no_allow_overlap: self.no_allow_overlap,
            drop_cap_or_text_flow: self.drop_cap & 7 != 0 || self.text_flow.is_some(),
        })
    }
}

/// Why a frame cannot be projected. Every variant keeps the file fail-closed.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(in crate::doc) enum FrameGap {
    /// MS-DOC 2.6.2 gives sprmPPc no default, and the frame lies outside the
    /// class whose placement without it the Word controls show (frames with
    /// sprmPFNoAllowOverlap or sprmPFrameTextFlow keep
    /// `UnrepresentableProperty` first).
    MissingAnchor,
    /// PositionCodeOperand value 3: "not absolutely positioned".
    UnpositionedAnchor,
    /// The position of a frame left of the text (`Frame::is_left_of_text`)
    /// with a size, wrap or drop cap outside that class.
    LeftOfText,
    /// sprmPFNoAllowOverlap = 1 or sprmPFrameTextFlow: no DOCX model field.
    UnrepresentableProperty,
}

/// A frame left of the text (`Frame::is_left_of_text`) that would pass the
/// left page edge stands at it, and the text keeps clear of it there.
/// `text_start` is the distance from that edge to the text; without one the
/// section is outside the class of the Word control. Returns false when it
/// holds such a frame.
pub(in crate::doc) fn keep_left_frames_on_page(
    section: &mut [docx_model::BodyElement],
    text_start: Option<f64>,
) -> bool {
    for element in section {
        let docx_model::BodyElement::Paragraph(paragraph) = element else {
            continue;
        };
        if let Some(frame) = paragraph.frame_pr.as_deref_mut() {
            // No other projected frame without a drop cap lacks a Y.
            if frame.drop_cap == "none" && frame.y.is_none() && frame.y_align.is_none() {
                let Some(text_start) = text_start else {
                    return false;
                };
                frame.x = frame.x.map(|x| x.max(-text_start));
            }
        }
    }
    true
}

impl Frame {
    /// Project the resolved frame facts onto ECMA-376 17.3.1.11 `framePr`
    /// semantics carried by `docx_model::FramePr`.
    ///
    /// Presence: ECMA-376 makes `framePr` presence the frame criterion. The
    /// binary format has no presence bit, so any applied frame SPRM marks the
    /// paragraph as framed, unless its values are all defaults (`is_reset`).
    pub(in crate::doc) fn direct(&self) -> Result<Option<docx_model::FramePr>, FrameGap> {
        if !self.applied || self.is_reset() {
            return Ok(None);
        }
        if self.no_allow_overlap || self.text_flow.is_some() {
            return Err(FrameGap::UnrepresentableProperty);
        }
        // MS-DOC 2.6.2 states no default for sprmPPc. Word places a body
        // frame without it as pcVert 0 (margin) and pcHorz 0 (column), the
        // values 2.6.3 gives sprmTPc by default. Separate controls show each
        // part: a sprmPDyaAbs-only frame sits 1440 twips below the top
        // margin at the column edge, and sprmPDxaAbs frames (alone, with
        // sprmPWr around or with sprmPDxaWidth) match an explicit sprmPPc
        // 0x00 or 0x20 horizontally. A Y offset combined with width or wrap
        // is extrapolated from those controls, not measured as a
        // combination. Only this class is projected; the story records the
        // approximation where it keeps the frame.
        if self.position_code.is_none() && !self.is_measured_anchorless_shape() {
            return Err(FrameGap::MissingAnchor);
        }
        let code = self.position_code.unwrap_or(0);
        // MS-DOC 2.9.208: bits 4-5 pcVert, bits 6-7 pcHorz.
        let vertical = (code >> 4) & 3;
        let horizontal = (code >> 6) & 3;
        let mut v_anchor = match vertical {
            // 0: relative to the top page margin; 1: the page top edge;
            // 2: the bottom of the preceding paragraph, i.e. the frame
            // paragraph's own flow position (ST_VAnchor text).
            0 => "margin",
            1 => "page",
            2 => "text",
            _ => return Err(FrameGap::UnpositionedAnchor),
        };
        let h_anchor = match horizontal {
            // 0: the current column (ST_HAnchor text); 1: the left page
            // margin; 2: the left page edge.
            0 => "text",
            1 => "margin",
            2 => "page",
            _ => return Err(FrameGap::UnpositionedAnchor),
        };
        let kind = self.drop_cap & 7;
        let drop_cap = match kind {
            1 => "drop",
            2 => "margin",
            _ => "none",
        };
        let lines = if kind == 0 {
            1
        } else {
            u32::from((self.drop_cap >> 3) & 31)
        };
        if self.is_left_of_text() {
            // Word control (widths 60, 100 and 180 pt, distances 0, 12 and
            // 30 pt, page margins 144 and 288 pt): pcHorz page with the
            // position Left and an inline Y does not stand at the page edge.
            // The frame ends at the text minus sprmPDxaFromText and starts at
            // the top of the next paragraph. `keep_left_frames_on_page` holds
            // it on the page. Word lets a border end there and moves the text
            // left by it (2 pt for a 0.5 pt border), which is not modeled.
            crate::rejection::approximated("Word frame left of the text", ());
            return Ok(Some(docx_model::FramePr {
                anchor_lock: self.locked,
                drop_cap: "none".into(),
                lines: 1,
                wrap: "around".into(),
                h_anchor: "text".into(),
                v_anchor: "text".into(),
                h_rule: "auto".into(),
                h_space: f64::from(self.dxa_from_text) / 20.0,
                v_space: f64::from(self.dya_from_text) / 20.0,
                w: Some(f64::from(self.width) / 20.0),
                w_automatic: false,
                h: None,
                x: Some(-(f64::from(self.width) + f64::from(self.dxa_from_text)) / 20.0),
                y: None,
                x_align: None,
                y_align: None,
            }));
        }
        // MS-DOC 2.6.2 sprmPDxaAbs special values mirror ST_XAlign; the
        // documented default (0) is Left.
        let (x, x_align) = match self.dxa_abs {
            0 => (None, Some("left")),
            -4 => (None, Some("center")),
            -8 => (None, Some("right")),
            -12 => (None, Some("inside")),
            -16 => (None, Some("outside")),
            value => (Some(f64::from(i32::from(value) - 1) / 20.0), None),
        };
        // ECMA-376 17.3.1.11 ignores y/yAlign for a drop cap; only then is
        // the undocumented inline placement irrelevant.
        let (y, y_align) = match self.dya_abs {
            0 if kind != 0 => (None, None),
            // Inline: the frame starts where its paragraph stands in the
            // text, as a Word PDF of frames anchored to the text shows; the
            // other anchors follow from the meaning of the value.
            0 if horizontal == 2 && self.dxa_abs == 0 => return Err(FrameGap::LeftOfText),
            0 => {
                v_anchor = "text";
                (Some(0.0), None)
            }
            -4 => (None, Some("top")),
            -8 => (None, Some("center")),
            -12 => (None, Some("bottom")),
            -16 => (None, Some("inside")),
            -20 => (None, Some("outside")),
            value => (Some(f64::from(i32::from(value) - 1) / 20.0), None),
        };
        let height = self.height & 0x7fff;
        let (h, h_rule) = if height == 0 {
            (None, "auto")
        } else if self.height & 0x8000 != 0 {
            (Some(f64::from(height) / 20.0), "atLeast")
        } else {
            (Some(f64::from(height) / 20.0), "exact")
        };
        Ok(Some(docx_model::FramePr {
            anchor_lock: self.locked,
            drop_cap: drop_cap.into(),
            lines,
            // MS-DOC 2.6.2 sprmPWr values correspond to ST_Wrap.
            wrap: ["auto", "notBeside", "around", "none", "tight", "through"]
                [usize::from(self.wrap)]
            .into(),
            h_anchor: h_anchor.into(),
            v_anchor: v_anchor.into(),
            h_rule: h_rule.into(),
            h_space: f64::from(self.dxa_from_text) / 20.0,
            v_space: f64::from(self.dya_from_text) / 20.0,
            w: (self.width != 0).then(|| f64::from(self.width) / 20.0),
            w_automatic: false,
            h,
            x,
            y,
            x_align: x_align.map(str::to_string),
            y_align: y_align.map(str::to_string),
        }))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn frame(entries: &[(u16, &[u8])]) -> Frame {
        let mut frame = Frame::default();
        for (code, operand) in entries {
            assert!(frame.apply(*code, operand).unwrap(), "{code:04x}");
        }
        frame
    }

    /// Direct SPRMs that restate every default undo the frame of a style.
    #[test]
    fn a_frame_with_only_default_values_is_no_frame() {
        let zero = &[0u8, 0][..];
        let mut value = frame(&[(0x8418, &[9, 1]), (0x8419, &[9, 1]), (0x261b, &[0x90])]);
        assert!(value.direct().unwrap().is_some());
        for (code, operand) in [(0x8418, zero), (0x8419, zero), (0x261b, &[0x0f])] {
            // Each value that still differs keeps the frame.
            assert!(value.native_facts(Default::default()).is_some());
            assert!(value.apply(code, operand).unwrap());
        }
        assert!(value.direct().unwrap().is_none());
        assert!(value.native_facts(Default::default()).is_none());
    }

    #[test]
    fn frame_operands_are_validated() {
        let mut value = Frame::default();
        assert!(!value.apply(0x2403, &[0]).unwrap());
        assert!(!value.applied);
        for (code, operand) in [
            (0x8418, (-31680i16).to_le_bytes().to_vec()),
            (0x8419, 31682i16.to_le_bytes().to_vec()),
            (0x841a, 31681u16.to_le_bytes().to_vec()),
            (0x842f, 31681u16.to_le_bytes().to_vec()),
            (0x842e, 31681u16.to_le_bytes().to_vec()),
            (0x442b, 0x8000u16.to_le_bytes().to_vec()),
            (0x442b, 31681u16.to_le_bytes().to_vec()),
            (0x2423, vec![6]),
            (0x2430, vec![2]),
            (0x2462, vec![2]),
            (0x442c, vec![3, 0]),
            (0x442c, vec![1 | (11 << 3), 0]),
            (0x442c, vec![1, 0]),
            (0x261b, vec![]),
            (0x2423, vec![]),
            (0x8418, vec![1]),
        ] {
            assert!(
                Frame::default().apply(code, &operand).is_err(),
                "{code:04x}"
            );
        }
        // A zero DCS is the documented no-drop-cap default; reserved bits in
        // the second byte are ignored.
        assert!(Frame::default().apply(0x442c, &[0, 0xff]).unwrap());
    }

    #[test]
    fn positioned_frame_projects_documented_anchor_position_and_size_facts() {
        // pcVert=2 (paragraph -> text), pcHorz=1 (margin).
        let value = frame(&[
            (0x261b, &[0x60]),
            (0x2423, &[2]),
            (0x8418, &(-8i16).to_le_bytes()),
            (0x8419, &2971i16.to_le_bytes()),
            (0x841a, &2880u16.to_le_bytes()),
            (0x442b, &(0x8000u16 | 400).to_le_bytes()),
            (0x842f, &180u16.to_le_bytes()),
            (0x842e, &40u16.to_le_bytes()),
            (0x2430, &[1]),
        ])
        .direct()
        .unwrap()
        .unwrap();
        assert_eq!(
            (value.h_anchor.as_str(), value.v_anchor.as_str()),
            ("margin", "text")
        );
        assert_eq!(value.wrap, "around");
        assert_eq!((value.x, value.x_align.as_deref()), (None, Some("right")));
        assert_eq!((value.y, value.y_align.as_deref()), (Some(148.5), None));
        assert_eq!(
            (value.w, value.h, value.h_rule.as_str()),
            (Some(144.0), Some(20.0), "atLeast")
        );
        assert_eq!((value.h_space, value.v_space), (9.0, 2.0));
        assert!(value.anchor_lock);
        assert_eq!((value.drop_cap.as_str(), value.lines), ("none", 1));

        // pcVert=1 (page), pcHorz=2 (page); absolute signed positions are
        // decremented by one twip (MS-DOC 2.9.351/357).
        let value = frame(&[
            (0x261b, &[0x90]),
            (0x8418, &(-284i16).to_le_bytes()),
            (0x8419, &1i16.to_le_bytes()),
            (0x442b, &200u16.to_le_bytes()),
        ])
        .direct()
        .unwrap()
        .unwrap();
        assert_eq!(
            (value.h_anchor.as_str(), value.v_anchor.as_str()),
            ("page", "page")
        );
        assert_eq!(value.wrap, "auto");
        assert_eq!((value.x, value.y), (Some(-14.25), Some(0.0)));
        assert_eq!(
            (value.h, value.h_rule.as_str(), value.w),
            (Some(10.0), "exact", None)
        );
        for (raw, align) in [
            (0, "left"),
            (-4, "center"),
            (-12, "inside"),
            (-16, "outside"),
        ] {
            let value = frame(&[
                (0x261b, &[0x00]),
                (0x8418, &(raw as i16).to_le_bytes()),
                (0x8419, &(-20i16).to_le_bytes()),
            ])
            .direct()
            .unwrap()
            .unwrap();
            assert_eq!(value.x_align.as_deref(), Some(align));
            assert_eq!(value.y_align.as_deref(), Some("outside"));
            assert_eq!(
                (value.h_anchor.as_str(), value.v_anchor.as_str()),
                ("text", "margin")
            );
        }
        for (raw, align) in [
            (-4i16, "top"),
            (-8, "center"),
            (-12, "bottom"),
            (-16, "inside"),
        ] {
            let value = frame(&[(0x261b, &[0x50]), (0x8419, &raw.to_le_bytes())])
                .direct()
                .unwrap()
                .unwrap();
            assert_eq!(value.y_align.as_deref(), Some(align));
        }
    }

    #[test]
    fn drop_cap_ignores_vertical_position_and_records_lines() {
        let value = frame(&[(0x261b, &[0x20]), (0x2423, &[2]), (0x442c, &[0x19, 0])])
            .direct()
            .unwrap()
            .unwrap();
        assert_eq!((value.drop_cap.as_str(), value.lines), ("drop", 3));
        assert_eq!((value.y, value.y_align), (None, None));
        let value = frame(&[(0x261b, &[0x20]), (0x442c, &[2 | (10 << 3), 0])])
            .direct()
            .unwrap()
            .unwrap();
        assert_eq!((value.drop_cap.as_str(), value.lines), ("margin", 10));
    }

    #[test]
    fn only_offset_writes_are_anchorless_offset_only() {
        assert!(!Frame::default().is_anchorless_offset_only());
        let x = (0x8418, &36i16.to_le_bytes()[..]);
        let y = (0x8419, &1441i16.to_le_bytes()[..]);
        assert!(frame(&[x]).is_anchorless_offset_only());
        assert!(frame(&[y]).is_anchorless_offset_only());
        assert!(frame(&[x, y]).is_anchorless_offset_only());
        // Presence, not value: a default-valued wrap, width or anchor is
        // still an authored frame property.
        for other in [
            (0x2423, &[0u8][..]),
            (0x2423, &[2u8][..]),
            (0x841a, &0u16.to_le_bytes()[..]),
            (0x261b, &[0u8][..]),
            (0x2430, &[0u8][..]),
            (0x842f, &0u16.to_le_bytes()[..]),
        ] {
            assert!(!frame(&[x, other]).is_anchorless_offset_only(), "{other:?}");
        }
        // Special alignment and inline codes are not measured offsets.
        for special in [0i16, -4, -8, -12, -16] {
            let operand = special.to_le_bytes();
            assert!(!frame(&[(0x8418, &operand[..])]).is_anchorless_offset_only());
            assert!(!frame(&[(0x8419, &operand[..])]).is_anchorless_offset_only());
        }
    }

    #[test]
    fn a_left_frame_of_the_page_with_an_inline_y_stands_left_of_the_text() {
        let left = |width: u16, distance: u16| {
            frame(&[
                (0x261b, &[0x80]),
                (0x2423, &[2]),
                (0x841a, &width.to_le_bytes()),
                (0x842f, &distance.to_le_bytes()),
            ])
        };
        let placed = |value: Frame, margin: f64| {
            let mut paragraph = crate::doc::paragraph::Properties::default().direct_paragraph();
            paragraph.frame_pr = value.direct().unwrap().map(Box::new);
            let mut section = vec![docx_model::BodyElement::Paragraph(Box::new(paragraph))];
            assert!(keep_left_frames_on_page(&mut section, Some(margin)));
            let docx_model::BodyElement::Paragraph(paragraph) = section.remove(0) else {
                unreachable!()
            };
            let frame = paragraph.frame_pr.unwrap();
            assert_eq!(
                (frame.h_anchor.as_str(), frame.v_anchor.as_str()),
                ("text", "text")
            );
            frame.x
        };
        assert_eq!(placed(left(1200, 0), 144.0), Some(-60.0));
        assert_eq!(placed(left(2000, 600), 144.0), Some(-130.0));
        // It would start 48 pt left of the page.
        assert_eq!(placed(left(3600, 240), 144.0), Some(-144.0));
        assert_eq!(placed(left(3600, 240), 288.0), Some(-192.0));
        // Unmeasured: a section without a text start, and an automatic width.
        let mut paragraph = crate::doc::paragraph::Properties::default().direct_paragraph();
        paragraph.frame_pr = left(1200, 0).direct().unwrap().map(Box::new);
        let mut section = vec![docx_model::BodyElement::Paragraph(Box::new(paragraph))];
        assert!(!keep_left_frames_on_page(&mut section, None));
        assert_eq!(left(0, 240).direct().unwrap_err(), FrameGap::LeftOfText);
    }

    #[test]
    fn an_inline_frame_starts_at_its_paragraph() {
        // pcVert margin and text, and no sprmPPc at all.
        for code in [Some([0x40u8]), Some([0x60]), None] {
            let mut entries = vec![(0x8418u16, &[37u8, 0][..]), (0x841a, &[0xb7, 0x11])];
            if let Some(code) = &code {
                entries.push((0x261b, code));
            }
            let value = frame(&entries).direct().unwrap().unwrap();
            assert_eq!(
                (value.v_anchor.as_str(), value.y, value.x),
                ("text", Some(0.0), Some(1.8)),
                "{code:?}"
            );
        }
    }

    #[test]
    fn implicit_or_unrepresentable_frames_stay_fail_closed() {
        assert!(Frame::default().direct().unwrap().is_none());
        // Without sprmPPc Word places the frame from the top margin and the
        // column; the story records the approximation.
        crate::rejection::take_best_effort();
        let value = frame(&[(0x8419, &1441i16.to_le_bytes())])
            .direct()
            .unwrap()
            .unwrap();
        assert_eq!(
            (value.h_anchor.as_str(), value.v_anchor.as_str()),
            ("text", "margin")
        );
        assert_eq!(
            (value.x_align.as_deref(), value.y),
            (Some("left"), Some(72.0))
        );
        assert!(crate::rejection::take_best_effort().is_empty());
        let x = (0x8418, &2881i16.to_le_bytes()[..]);
        let y = (0x8419, &1441i16.to_le_bytes()[..]);
        for measured in [
            vec![y],
            vec![y, (0x2423, &[2u8][..])],
            vec![y, (0x841a, &2880u16.to_le_bytes()[..])],
            vec![x, y],
        ] {
            assert!(frame(&measured).direct().unwrap().is_some(), "{measured:?}");
        }
        // Unmeasured shapes without sprmPPc stay refused: other wraps,
        // special alignment codes, and size, distance or lock operands.
        for unmeasured in [
            vec![y, (0x2423, &[0u8][..])],
            vec![y, (0x2423, &[5u8][..])],
            vec![y, (0x8418, &(-8i16).to_le_bytes()[..])],
            vec![(0x8419, &(-4i16).to_le_bytes()[..])],
            vec![y, (0x442b, &400u16.to_le_bytes()[..])],
            vec![y, (0x842f, &180u16.to_le_bytes()[..])],
            vec![y, (0x2430, &[1u8][..])],
        ] {
            assert_eq!(
                frame(&unmeasured).direct().err(),
                Some(FrameGap::MissingAnchor),
                "{unmeasured:?}"
            );
        }
        for code in [0x30u8, 0xc0] {
            assert_eq!(
                frame(&[(0x261b, &[code]), (0x8419, &2i16.to_le_bytes())])
                    .direct()
                    .err(),
                Some(FrameGap::UnpositionedAnchor)
            );
        }
        assert_eq!(
            frame(&[
                (0x261b, &[0x20]),
                (0x8419, &2i16.to_le_bytes()),
                (0x2462, &[1])
            ])
            .direct()
            .err(),
            Some(FrameGap::UnrepresentableProperty)
        );
        assert!(frame(&[
            (0x261b, &[0x20]),
            (0x8419, &2i16.to_le_bytes()),
            (0x2462, &[0])
        ])
        .direct()
        .unwrap()
        .is_some());
        assert_eq!(
            frame(&[
                (0x261b, &[0x20]),
                (0x8419, &2i16.to_le_bytes()),
                (0x443a, &[0, 0])
            ])
            .direct()
            .err(),
            Some(FrameGap::UnrepresentableProperty)
        );
    }
}
