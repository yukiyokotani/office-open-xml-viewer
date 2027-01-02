import { EMU_PER_PT, type BlipEffect, type SrcRect } from '@silurus/ooxml-core';
import type { HeaderFooter } from '../../types.js';
import { imageCacheKey, imagePixelTransform } from '../../render/picture.js';

/** A picture of a `&G` code, as `header_footer_pictures` of the parser gives it. */
export interface HeaderFooterPicture {
  readonly imagePath: string;
  readonly mimeType: string;
  readonly widthPt: number;
  readonly heightPt: number;
  readonly srcRect?: SrcRect;
  readonly blipEffects?: readonly BlipEffect[];
}

/** What the parser adds to the public model for the codes of the texts. */
export interface HeaderFooterResources {
  readonly __themeColors?: { readonly [code: string]: string };
  /** The part whose pictures are read when a page is printed. */
  readonly __picturesPart?: string;
}

/** By the id of the shape, such as `LH` or `CFEVEN`. */
export type HeaderFooterPictures = ReadonlyMap<string, HeaderFooterPicture>;

export const headerFooterResources = (settings: HeaderFooter): HeaderFooterResources =>
  settings as HeaderFooterResources;

/** The frame that the effects of a picture are measured on. */
export const headerFooterPictureFrame = ({ widthPt, heightPt, srcRect }: HeaderFooterPicture) => ({
  cx: widthPt * EMU_PER_PT, cy: heightPt * EMU_PER_PT, srcRect: srcRect ?? null,
});

/** The key under which the decoded picture is looked up, as for pictures of a sheet. */
export function headerFooterPictureKey(picture: HeaderFooterPicture): string {
  const frame = headerFooterPictureFrame(picture);
  return imageCacheKey(picture.imagePath, imagePixelTransform(picture, frame), frame);
}
