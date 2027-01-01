import { DOCX } from '../lib/grid.mjs';
import { COLOR } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { VML_NS } from '../lib/wml.mjs';

// A page background written as VML: w:background holds a v:background whose
// v:fill is a gradient from white to the accent. w:displayBackgroundShape
// makes Word show it.
const at = DOCX.rowLine;

export default {
  id: 'docx-092',
  slug: 'background-vml-gradient',
  format: 'docx',
  title: 'Page background as a VML gradient',
  covers: [
    'word/document.xml|w:document>w:background',
    'word/document.xml|w:background>v:background',
    'word/document.xml|v:background>v:fill',
    'word/document.xml|v:fill@type=gradient',
    'word/settings.xml|w:settings>w:displayBackgroundShape',
  ],
  parts: () => {
    const pkg = docxPackage([
      ...header({
        id: 'docx-092',
        title: 'Page background as a VML gradient',
        verify: [
          'Verify: the page background is a gradient between white',
          'and cyan, not one flat colour; the text stays readable.',
        ],
      }),
      {
        kind: 'p', at: at(2), style: 'caption', cols: [1, 2], height: 4,
        lines: [
          'w:background holds a v:background with',
          'v:fill type="gradient", color 2 12BFD8, angle 180,',
          'focus 100 %. The fallback w:color is white. The',
          'direction is the one Word draws for that angle.',
        ],
      },
    ], { settings: '<w:displayBackgroundShape/>', ns: VML_NS });
    pkg['word/document.xml'] = pkg['word/document.xml'].replace(
      '<w:body>',
      '<w:background w:color="FFFFFF"><v:background id="_x0000_s1025" o:bwmode="white" fillcolor="white">'
      + `<v:fill color2="#${COLOR.accent}" angle="180" focus="100%" type="gradient"/></v:background></w:background><w:body>`,
    );
    return pkg;
  },
};
