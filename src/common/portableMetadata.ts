import { createHash } from 'crypto';

// The portable writer creates a new workbook. Accept only the metadata shape
// it can regenerate, never arbitrary XML just because the part name is known.
// The theme is a static 7.9 KB asset in the locked @cweijan/exceljs writer.
const OFFICE_THEME_SHA256 = 'f857ef82e4c0e273a16e5efcf5cb12ff7a9943851cbdbd992cd2722616b271ed';
const XML_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

// Match only at the current position. Never expand entities, search past
// unknown markup or allocate a DOM based on a workbook-supplied count.
class MetadataCursor {
    private offset = 0;
    constructor(private readonly xml: string) {}

    take(literal: string): boolean {
        if (!this.xml.startsWith(literal, this.offset)) return false;
        this.offset += literal.length;
        return true;
    }

    match(pattern: RegExp): RegExpExecArray | null {
        pattern.lastIndex = this.offset;
        const found = pattern.exec(this.xml);
        if (found) this.offset = pattern.lastIndex;
        return found;
    }

    get done(): boolean { return this.offset === this.xml.length; }
}

function defaultCoreProperties(input: MetadataCursor): boolean {
    return input.take('<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"'
        + ' xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/"'
        + ' xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        + '<dc:creator>Unknown</dc:creator><dc:title></dc:title><dc:subject></dc:subject>'
        + '<dc:description></dc:description><cp:keywords></cp:keywords><cp:category></cp:category>'
        + '<cp:lastModifiedBy>Unknown</cp:lastModifiedBy>')
        && !!input.match(/<dcterms:created xsi:type="dcterms:W3CDTF">\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ<\/dcterms:created>/y)
        && !!input.match(/<dcterms:modified xsi:type="dcterms:W3CDTF">\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ<\/dcterms:modified>/y)
        && input.take('</cp:coreProperties>');
}

function defaultAppProperties(input: MetadataCursor): boolean {
    if (!input.take('<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"'
        + ' xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
        + '<Application>Microsoft Excel</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop>'
        + '<HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant>'
        + '<vt:variant><vt:i4>')) return false;
    const count = input.match(/[1-9]\d{0,4}/y)?.[0];
    if (!count || !input.take('</vt:i4></vt:variant></vt:vector></HeadingPairs>'
        + `<TitlesOfParts><vt:vector size="${count}" baseType="lpstr">`)) return false;
    // This derived list is rebuilt from the workbook's worksheet names.
    for (let i = 0; i < Number(count); i++) {
        if (!input.match(/<vt:lpstr>(?:[^<&]|&(?:amp|lt|gt|quot|apos);){1,31}<\/vt:lpstr>/y)) return false;
    }
    return input.take('</vt:vector></TitlesOfParts><Company></Company><Manager></Manager>'
        + '<LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc>'
        + '<HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0300</AppVersion></Properties>');
}

const PORTABLE_NUMBER_FORMATS = new Set([
    '¥#,##0.00', '$#,##0.00', '€#,##0.00', 'yyyy/m/d', 'yyyy/m/d h:mm',
    'yyyy-mm-dd', 'yyyy-mm-dd hh:mm',
]);
const BUILTIN_FORMATS = new Set([0, 2, 4, 10, 14, 21, 46, 49]);
const DEFAULT_FONT = '<font><color theme="1"/><family val="2"/><scheme val="minor"/><sz val="11"/><name val="Calibri"/></font>';
const DEFAULT_BORDER = '<border><left/><right/><top/><bottom/><diagonal/></border>';
const SOLID_FILL = /<fill><patternFill patternType="solid"><fgColor rgb="(?:FF)?[a-fA-F0-9]{6}"\/><\/patternFill><\/fill>/y;
// ExcelJS always includes these two defaults, even on a newly created sheet.
const DEFAULT_EXTENSIONS = '<extLst><ext uri="{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}"'
    + ' xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
    + '<x14:slicerStyles defaultSlicerStyle="SlicerStyleLight1"/></ext>'
    + '<ext uri="{9260A510-F301-46a8-8635-F512D64BE5F5}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main">'
    + '<x15:timelineStyles defaultTimelineStyle="TimeSlicerStyleLight1"/></ext></extLst>';

function portableFont(input: MetadataCursor): boolean {
    if (!input.take('<font>')) return false;
    input.take('<b/>');
    input.take('<i/>');
    input.take('<u/>');
    input.match(/<color rgb="(?:FF)?[a-fA-F0-9]{6}"\/>/y);
    input.take('<strike/>');
    input.match(/<sz val="[1-9]\d{0,2}"\/>/y);
    input.match(/<name val="(?:[^"<&]|&(?:amp|lt|gt|quot|apos);){1,255}"\/>/y);
    return input.take('</font>');
}

function portableBorder(input: MetadataCursor): boolean {
    if (!input.take('<border>')) return false;
    for (const side of ['left', 'right', 'top', 'bottom']) {
        if (input.take(`<${side}/>`)) continue;
        if (!input.take(`<${side} `) || !input.match(/style="(?:thin|medium|thick|dashed|dotted|double)"/y)) return false;
        if (input.take('/>')) continue;
        if (!input.match(/><color rgb="(?:FF)?[a-fA-F0-9]{6}"\/>/y) || !input.take(`</${side}>`)) return false;
    }
    return input.take('<diagonal/></border>');
}

function portableConditionalStyles(input: MetadataCursor): boolean {
    if (input.take('<dxfs count="0"/>')) return true;
    const count = Number(input.match(/<dxfs count="([1-9]\d{0,4})">/y)?.[1]);
    if (!count) return false;
    // The ribbon's cell and text rules generate a font and solid fill pair.
    for (let i = 0; i < count; i++) {
        if (!input.take('<dxf>') || !portableFont(input)
            || !input.match(SOLID_FILL) || !input.take('</dxf>')) return false;
    }
    return input.take('</dxfs>');
}

function portableStyles(input: MetadataCursor): boolean {
    if (!input.take('<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        + ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x14ac x16r2"'
        + ' xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"'
        + ' xmlns:x16r2="http://schemas.microsoft.com/office/spreadsheetml/2015/02/main">')) return false;

    const custom = Number(input.match(/<numFmts count="([1-9]\d{0,4})">/y)?.[1] ?? 0);
    for (let i = 0; i < custom; i++) {
        if (!input.take(`<numFmt numFmtId="${164 + i}" `)) return false;
        const code = input.match(/formatCode="([^"<&]{1,32})"\/>/y)?.[1];
        if (!code || !PORTABLE_NUMBER_FORMATS.has(code)) return false;
    }
    if (custom && !input.take('</numFmts>')) return false;

    const fonts = Number(input.match(/<fonts count="([1-9]\d{0,4})" x14ac:knownFonts="1">/y)?.[1]);
    if (!fonts || !input.take(DEFAULT_FONT)) return false;
    for (let i = 1; i < fonts; i++) if (!portableFont(input)) return false;
    if (!input.take('</fonts>')) return false;

    const fills = Number(input.match(/<fills count="([1-9]\d{0,4})">/y)?.[1]);
    if (!fills || fills < 2 || !input.take('<fill><patternFill patternType="none"/></fill>'
        + '<fill><patternFill patternType="gray125"/></fill>')) return false;
    for (let i = 2; i < fills; i++) if (!input.match(SOLID_FILL)) return false;
    if (!input.take('</fills>')) return false;

    const borders = Number(input.match(/<borders count="([1-9]\d{0,4})">/y)?.[1]);
    if (!borders || !input.take(DEFAULT_BORDER)) return false;
    for (let i = 1; i < borders; i++) if (!portableBorder(input)) return false;
    if (!input.take('</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>')) return false;

    const formats = Number(input.match(/<cellXfs count="([1-9]\d{0,4})">/y)?.[1]);
    if (!formats || !input.take('<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>')) return false;
    for (let i = 1; i < formats; i++) {
        const ids = input.match(/<xf numFmtId="(\d{1,5})" fontId="(\d{1,5})" fillId="(\d{1,5})" borderId="(\d{1,5})" xfId="0"/y);
        if (!ids) return false;
        const [, number, font, fill, border] = ids.map(Number);
        if (!BUILTIN_FORMATS.has(number) && (number < 164 || number >= 164 + custom)) return false;
        if (font >= fonts || fill >= fills || fill === 1 || border >= borders) return false;
        if (number && !input.take(' applyNumberFormat="1"')) return false;
        if (font && !input.take(' applyFont="1"')) return false;
        if (fill && !input.take(' applyFill="1"')) return false;
        if (border && !input.take(' applyBorder="1"')) return false;
        const aligned = input.take(' applyAlignment="1"');
        const protectedCell = input.take(' applyProtection="1"');
        if (!aligned && input.take('/>')) continue;
        if (!input.take('>')) return false;
        if (aligned && !input.match(/<alignment(?: horizontal="(?:left|center|right)")?(?: vertical="(?:top|center|bottom)")?(?: wrapText="1")?\/>/y)) return false;
        if (protectedCell) input.take('<protection locked="0"/>');
        if (!input.take('</xf>')) return false;
    }
    if (!input.take('</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>')
        || !portableConditionalStyles(input)
        || !input.take('<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>')) return false;
    input.take(DEFAULT_EXTENSIONS);
    return input.take('</styleSheet>');
}

export function portableMetadataPreservationIssue(partName: string, xml: string): string | undefined {
    const input = new MetadataCursor(xml);
    input.take(XML_HEADER);
    switch (partName) {
        case '/xl/styles.xml':
            if (portableStyles(input) && input.done) return undefined;
            break;
        case '/xl/theme/theme1.xml':
            if (createHash('sha256').update(xml).digest('hex') === OFFICE_THEME_SHA256) return undefined;
            break;
        case '/docprops/core.xml':
            if (defaultCoreProperties(input) && input.done) return undefined;
            break;
        case '/docprops/app.xml':
            if (defaultAppProperties(input) && input.done) return undefined;
            break;
        // The writer does not emit a calculation chain or any other metadata.
    }
    return `Requires native preservation: ${partName}`;
}
