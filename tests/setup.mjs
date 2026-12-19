// Installs @xmldom/xmldom as the DOMParser/XMLSerializer globals the engine expects
// (browsers provide them natively). The parser is strict: any XML error throws.
import { DOMParser as XmldomParser, XMLSerializer } from "@xmldom/xmldom";

class StrictDOMParser {
  parseFromString(source, mimeType) {
    const parser = new XmldomParser({
      onError(level, message) {
        if (level !== "warning") throw new Error(`XML ${level}: ${message}`);
      },
    });
    return parser.parseFromString(source, mimeType);
  }
}

if (typeof globalThis.DOMParser === "undefined") globalThis.DOMParser = StrictDOMParser;
if (typeof globalThis.XMLSerializer === "undefined") globalThis.XMLSerializer = XMLSerializer;
