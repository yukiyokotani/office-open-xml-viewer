// Helpers for specimens about anchored drawings inside stories (text boxes,
// notes) and about VML shapes. Lengths: twips in, points / EMU out as named.

import { COLOR, DOCX } from './grid.mjs';
import { wpsShape } from './drawing.mjs';

export const pt = (twips) => twips / 20;

/** An accent square anchored with wrapSquare. h / v: { from, offset } (EMU). */
export const accentSquare = ({ id, h, v, size }) => wpsShape({
  id, h, v, cx: size, cy: size, fill: COLOR.accent, wrap: '<wp:wrapSquare wrapText="bothSides"/>',
});

const RECT_TYPE = '<v:shapetype id="_x0000_t1" coordsize="21600,21600" o:spt="1" path="m,l,21600r21600,l21600,xe">'
  + '<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>';

/** The standard picture-frame shape type Word writes before a VML picture. */
export const PICTURE_TYPE = '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">'
  + '<v:stroke joinstyle="miter"/><v:formulas><v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/><v:f eqn="sum 0 0 @1"/>'
  + '<v:f eqn="prod @2 1 2"/><v:f eqn="prod @3 21600 pixelWidth"/><v:f eqn="prod @3 21600 pixelHeight"/><v:f eqn="sum @0 0 1"/>'
  + '<v:f eqn="prod @6 1 2"/><v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/><v:f eqn="prod @7 21600 pixelHeight"/>'
  + '<v:f eqn="sum @10 21600 0"/></v:formulas><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>'
  + '<o:lock v:ext="edit" aspectratio="t"/></v:shapetype>';

const TEXT_BOX_TYPE = '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">'
  + '<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>';

/** A VML accent square with absolute margin offsets (twips), relative to the
 * paragraph's text. */
export const vmlSquare = ({ id, x, y, size, rel = "text" }) => '<w:r><w:pict>' + RECT_TYPE
  + `<v:shape id="_x0000_s${id}" type="#_x0000_t1" style="position:absolute;margin-left:${pt(x)}pt;margin-top:${pt(y)}pt;`
  + `width:${pt(size)}pt;height:${pt(size)}pt;z-index:${id - 1000};mso-position-horizontal-relative:${rel};mso-position-vertical-relative:${rel}" `
  + `fillcolor="#${COLOR.accent}" stroked="f"/></w:pict></w:r>`;

/** A VML picture (v:imagedata) sized in twips, written in the text flow. */
export const vmlPicture = ({ id, rId, size }) => `<w:r><w:pict>${PICTURE_TYPE}`
  + `<v:shape id="_x0000_s${id}" type="#_x0000_t75" style="width:${pt(size)}pt;height:${pt(size)}pt">`
  + `<v:imagedata r:id="${rId}" o:title="Frame"/></v:shape></w:pict></w:r>`;

/** A VML text box (v:shape type 202 with v:textbox) at margin offsets (twips). */
export const vmlTextBox = ({ id, x, y, w, h, story }) => '<w:r><w:pict>' + TEXT_BOX_TYPE
  + `<v:shape id="_x0000_s${id}" type="#_x0000_t202" style="position:absolute;margin-left:${pt(x)}pt;margin-top:${pt(y)}pt;`
  + `width:${pt(w)}pt;height:${pt(h)}pt;z-index:${id - 1000};mso-position-horizontal-relative:margin;mso-position-vertical-relative:margin" `
  + `filled="f" stroked="f"><v:textbox inset="0,0,0,0">${story}</v:textbox></v:shape></w:pict></w:r>`;

/** A DrawingML text box (wps:wsp with txBox) anchored to the margin, wrapNone,
 * zero insets; story: a w:txbxContent element. */
export function textBoxRun({ id, name, x, y, w, h, story }) {
  const { emu } = DOCX;
  return '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>'
    + '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
    + `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>${emu(x)}</wp:posOffset></wp:positionH>`
    + `<wp:positionV relativeFrom="margin"><wp:posOffset>${emu(y)}</wp:posOffset></wp:positionV>`
    + `<wp:extent cx="${emu(w)}" cy="${emu(h)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>`
    + `<wp:docPr id="${id}" name="${name}"/><wp:cNvGraphicFramePr/>`
    + '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/>'
    + `<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>`
    + `<wps:txbx>${story}</wps:txbx>`
    + '<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t" anchorCtr="0"><a:noAutofit/></wps:bodyPr>'
    + '</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice></mc:AlternateContent></w:r>';
}
