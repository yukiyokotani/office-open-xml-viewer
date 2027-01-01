import { DOCX } from '../lib/grid.mjs';
import { R_NS, WML, docxPackage, header } from '../lib/docx.mjs';
import { THEME_CT, themePart } from '../lib/draw-theme.mjs';

// A page background given as a theme colour with a tint: w:background carries
// w:themeColor="accent1" and w:themeTint="80" (50 %), and a fallback w:color
// of white. The theme part defines accent1 as the corpus cyan, so the page
// is a light cyan; a reader that ignores the theme attributes shows white.
// w:displayBackgroundShape makes Word show the background.
const at = DOCX.rowLine;
const THEME_REL = 'theme';

export default {
  id: 'docx-091',
  slug: 'background-theme-tint',
  format: 'docx',
  title: 'Page background from a theme colour',
  covers: [
    'word/document.xml|w:document>w:background',
    'word/document.xml|w:background@w:themeColor',
    'word/document.xml|w:background@w:themeTint',
    'word/settings.xml|w:settings>w:displayBackgroundShape',
    'word/theme/theme1.xml|a:clrScheme>a:accent1',
  ],
  parts: () => {
    const pkg = docxPackage([
      ...header({
        id: 'docx-091',
        title: 'Page background from a theme colour',
        verify: [
          'Verify: the whole page is a light cyan (accent1 at a',
          '50 % tint), not white; the text stays black on it.',
        ],
      }),
      {
        kind: 'p', at: at(2), style: 'caption', cols: [1, 2], height: 5,
        lines: [
          'w:background w:color="FFFFFF" w:themeColor="accent1"',
          'w:themeTint="80". The theme part word/theme/theme1.xml',
          'defines accent1 as 12BFD8. The fallback colour is',
          'white, so a white page means the theme attributes',
          'were ignored.',
        ],
      },
    ], {
      settings: '<w:displayBackgroundShape/>',
      settingsAfter: '<w:clrSchemeMapping w:bg1="light1" w:t1="dark1" w:bg2="light2" w:t2="dark2" w:accent1="accent1" w:accent2="accent2" w:accent3="accent3" w:accent4="accent4" w:accent5="accent5" w:accent6="accent6" w:hyperlink="hyperlink" w:followedHyperlink="followedHyperlink"/>',
      parts: { 'word/theme/theme1.xml': themePart() },
      rels: [['rId3', THEME_REL, 'theme/theme1.xml']],
      overrides: { 'word/theme/theme1.xml': THEME_CT },
      ns: [R_NS],
    });
    pkg['word/document.xml'] = pkg['word/document.xml']
      .replace('<w:body>', '<w:background w:color="FFFFFF" w:themeColor="accent1" w:themeTint="80"/><w:body>');
    return pkg;
  },
};
