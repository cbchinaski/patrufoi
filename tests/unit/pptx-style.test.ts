import { describe, expect, it } from 'vitest';
import {
  mergeStyles,
  parseClrMap,
  parseLevelStyles,
  parseTheme,
  readRunProps,
  resolveColor,
  resolveFont,
  type PptxStyleContext,
} from '../../src/main/pptx-style';

const THEME_XML = `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements>
<a:clrScheme name="T">
<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
<a:dk2><a:srgbClr val="1F497D"/></a:dk2>
<a:lt2><a:srgbClr val="EEECE1"/></a:lt2>
<a:accent1><a:srgbClr val="FF0000"/></a:accent1>
<a:accent2><a:srgbClr val="DC5C2B"/></a:accent2>
</a:clrScheme>
<a:fontScheme name="F"><a:majorFont><a:latin typeface="Cambria"/></a:majorFont><a:minorFont><a:latin typeface="Verdana"/></a:minorFont></a:fontScheme>
</a:themeElements></a:theme>`;

const CTX: PptxStyleContext = {
  theme: parseTheme(THEME_XML),
  clrMap: parseClrMap('<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2"/>'),
};

describe('parseTheme / parseClrMap', () => {
  it('T1: reads the major and minor fonts', () => {
    expect(CTX.theme.majorFont).toBe('Cambria');
    expect(CTX.theme.minorFont).toBe('Verdana');
  });

  it('T2: reads srgbClr and sysClr (lastClr) colors, lower case', () => {
    expect(CTX.theme.colors.dk1).toBe('000000');
    expect(CTX.theme.colors.lt1).toBe('ffffff');
    expect(CTX.theme.colors.dk2).toBe('1f497d');
    expect(CTX.theme.colors.accent2).toBe('dc5c2b');
  });

  it('T3: without <p:clrMap>, tx1→dk1 and bg1→lt1 (the PowerPoint default)', () => {
    const map = parseClrMap(undefined);
    expect(map.tx1).toBe('dk1');
    expect(map.bg1).toBe('lt1');
    expect(map.tx2).toBe('dk2');
  });
});

describe('resolveColor', () => {
  it('C1: srgbClr as is', () => {
    expect(resolveColor('<a:srgbClr val="AA0B19"/>', CTX)).toBe('aa0b19');
  });

  it('C2: schemeClr tx1 goes through the color map to dk1', () => {
    expect(resolveColor('<a:schemeClr val="tx1"/>', CTX)).toBe('000000');
    expect(resolveColor('<a:schemeClr val="tx2"/>', CTX)).toBe('1f497d');
  });

  it('C3: lumMod 50% halves the lightness (pure red → dark red)', () => {
    expect(resolveColor('<a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr>', CTX)).toBe('800000');
  });

  it('C3b: hueOff and satOff turn the hue, as in SmartArt colours', () => {
    const c = (inner: string) => resolveColor(`<a:srgbClr val="FF0000">${inner}</a:srgbClr>`, CTX);
    expect(c('<a:hueOff val="7200000"/>')).toBe('00ff00');
    expect(c('<a:hueOff val="-7200000"/><a:satOff val="0"/><a:lumOff val="0"/>')).toBe('0000ff');
    expect(c('<a:satOff val="-100000"/>')).toBe('808080');
    expect(c('<a:hueOff val="0"/><a:satOff val="0"/>')).toBe('ff0000');
  });

  it('C4: lumMod 60% + lumOff 40% on black gives lightness 40%', () => {
    expect(
      resolveColor('<a:srgbClr val="000000"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:srgbClr>', CTX),
    ).toBe('666666');
  });

  it('C5: tint 50% on black and shade 50% on white are computed in linear light, as PowerPoint does', () => {
    expect(resolveColor('<a:srgbClr val="000000"><a:tint val="50000"/></a:srgbClr>', CTX)).toBe('bcbcbc');
    expect(resolveColor('<a:srgbClr val="FFFFFF"><a:shade val="50000"/></a:srgbClr>', CTX)).toBe('bcbcbc');
  });

  it('C6: prstClr and an unknown scheme name', () => {
    expect(resolveColor('<a:prstClr val="black"/>', CTX)).toBe('000000');
    expect(resolveColor('<a:schemeClr val="accent6"/>', CTX)).toBeUndefined();
    expect(resolveColor('', CTX)).toBeUndefined();
  });
});

describe('resolveFont / readRunProps', () => {
  it('F1: +mj-lt and +mn-lt come from the theme, a named font stays', () => {
    expect(resolveFont('+mj-lt', CTX.theme)).toBe('Cambria');
    expect(resolveFont('+mn-lt', CTX.theme)).toBe('Verdana');
    expect(resolveFont('Arial', CTX.theme)).toBe('Arial');
    expect(resolveFont(undefined, CTX.theme)).toBeUndefined();
  });

  it('F2: reads size, bold, italic, color and font of a run', () => {
    const style = readRunProps(
      '<a:rPr lang="ro-RO" sz="2800" b="1" i="0"><a:solidFill><a:schemeClr val="accent2"/></a:solidFill><a:latin typeface="+mn-lt"/></a:rPr>',
      CTX,
    );
    expect(style).toEqual({ sz: 2800, bold: true, italic: false, color: 'dc5c2b', font: 'Verdana' });
  });

  it('F3: the outline color (<a:ln>) is not the text color', () => {
    const style = readRunProps(
      '<a:rPr><a:ln w="9525"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:ln></a:rPr>',
      CTX,
    );
    expect(style.color).toBeUndefined();
  });

  it('F4: an empty or missing rPr gives no properties', () => {
    expect(readRunProps('<a:rPr lang="en-US" dirty="0"/>', CTX)).toEqual({});
    expect(readRunProps(undefined, CTX)).toEqual({});
  });
});

describe('parseLevelStyles / mergeStyles', () => {
  it('L1: reads alignment and defRPr per level', () => {
    const levels = parseLevelStyles(
      '<a:lvl1pPr algn="r"><a:defRPr sz="3600" b="1"><a:solidFill><a:srgbClr val="AA0B19"/></a:solidFill></a:defRPr></a:lvl1pPr>' +
        '<a:lvl2pPr marL="342900" algn="ctr"><a:defRPr sz="1500"/></a:lvl2pPr>',
      CTX,
    );
    expect(levels.get(1)).toEqual({ sz: 3600, bold: true, color: 'aa0b19', algn: 'r' });
    expect(levels.get(2)).toEqual({ sz: 1500, algn: 'ctr', marL: 342900 });
    expect(levels.get(3)).toBeUndefined();
  });

  it('L2: the most specific style wins, property by property', () => {
    const merged = mergeStyles([
      { color: '00ff00' },
      undefined,
      { color: 'aa0b19', sz: 3600, algn: 'r' },
      { sz: 1800, font: 'Calibri', bold: false },
    ]);
    expect(merged).toEqual({ color: '00ff00', sz: 3600, algn: 'r', font: 'Calibri', bold: false });
  });
});
