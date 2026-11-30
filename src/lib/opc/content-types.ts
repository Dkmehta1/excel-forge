/** `[Content_Types].xml` builder. */
import { XML_DECLARATION, formatAttrs } from '../xml/writer';

export const ContentType = {
  workbook: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
  worksheet: 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
  styles: 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml',
  sharedStrings: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml',
  coreProperties: 'application/vnd.openxmlformats-package.core-properties+xml',
  extendedProperties: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
  relationships: 'application/vnd.openxmlformats-package.relationships+xml',
} as const;

export class ContentTypes {
  private readonly defaults = new Map<string, string>([
    ['rels', ContentType.relationships],
    ['xml', 'application/xml'],
  ]);
  private readonly overrides = new Map<string, string>();

  addDefault(extension: string, type: string): void {
    this.defaults.set(extension.toLowerCase(), type);
  }

  addOverride(partName: string, type: string): void {
    this.overrides.set(partName.startsWith('/') ? partName : `/${partName}`, type);
  }

  toXml(): string {
    let xml = `${XML_DECLARATION}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`;
    for (const [ext, type] of this.defaults) xml += `<Default${formatAttrs({ Extension: ext, ContentType: type })}/>`;
    for (const [part, type] of this.overrides) xml += `<Override${formatAttrs({ PartName: part, ContentType: type })}/>`;
    return `${xml}</Types>`;
  }
}
