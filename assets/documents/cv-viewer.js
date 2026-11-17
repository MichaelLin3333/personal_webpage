// Read only the main document part of the site's own Word file.
async function readDocumentXml(buffer) {
  const zip = new DataView(buffer);
  const decoder = new TextDecoder();
  const uint16 = offset => zip.getUint16(offset, true);
  const uint32 = offset => zip.getUint32(offset, true);

  // ZIP's end-of-central-directory record follows the entries and precedes an optional comment.
  const lastRecord = buffer.byteLength - 22;
  let end = lastRecord;
  const earliest = Math.max(0, lastRecord - 65535);
  while (end >= earliest) {
    if (uint32(end) === 0x06054b50 && end + 22 + uint16(end + 20) === buffer.byteLength) break;
    end--;
  }
  if (end < earliest) throw new Error("Invalid Word file");

  let entry = uint32(end + 16);
  const count = uint16(end + 10);
  for (let i = 0; i < count; i++) {
    if (uint32(entry) !== 0x02014b50) throw new Error("Invalid ZIP entry");
    const nameLength = uint16(entry + 28);
    const name = decoder.decode(new Uint8Array(buffer, entry + 46, nameLength));
    if (name === "word/document.xml") {
      const local = uint32(entry + 42);
      if (uint32(local) !== 0x04034b50) throw new Error("Invalid ZIP header");
      const start = local + 30 + uint16(local + 26) + uint16(local + 28);
      const bytes = new Uint8Array(buffer, start, uint32(entry + 20));
      const method = uint16(entry + 10);
      if (method === 0) return decoder.decode(bytes);
      if (method !== 8) throw new Error("Unsupported Word compression");
      const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
      return new Response(stream).text();
    }
    entry += 46 + nameLength + uint16(entry + 30) + uint16(entry + 32);
  }
  throw new Error("Missing Word document");
}

const wordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
function elements(parent, name) {
  return Array.from(parent.getElementsByTagNameNS(wordNamespace, name));
}

function renderCv(xml) {
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  if (!elements(doc, "body").length) throw new Error("Invalid document");
  const result = document.createDocumentFragment();
  let list = null;
  let paragraphCount = 0;
  for (const paragraph of elements(doc, "p")) {
    const runs = document.createDocumentFragment();
    for (const run of elements(paragraph, "r")) {
      const text = Array.from(run.children, child => {
        if (child.localName === "t") return child.textContent;
        if (child.localName === "tab" || child.localName === "br") return " ";
        return "";
      }).join("");
      if (!text) continue;
      let inline = document.createTextNode(text);
      for (const [property, tag] of [["b", "strong"], ["i", "em"]]) {
        const format = elements(run, property)[0];
        if (format && !["0", "false", "off"].includes(format.getAttributeNS(wordNamespace, "val"))) {
          const wrapper = document.createElement(tag);
          wrapper.append(inline);
          inline = wrapper;
        }
      }
      runs.append(inline);
    }
    const text = runs.textContent.trim();
    if (!text) continue;
    let tag = "h3";
    if (elements(paragraph, "numPr").length) {
      if (!list) {
        list = document.createElement("ul");
        result.append(list);
      }
      tag = "li";
    } else {
      list = null;
      if (paragraphCount === 0) tag = "h1";
      else if (paragraphCount === 1) tag = "p";
      else if (text === text.toUpperCase()) tag = "h2";
    }
    const item = document.createElement(tag);
    item.append(runs);
    (list || result).append(item);
    paragraphCount++;
  }
  if (!paragraphCount) throw new Error("Empty CV");
  return result;
}

async function loadCv() {
  try {
    const response = await fetch(document.getElementById("source").href);
    if (!response.ok) throw new Error("Unable to load CV");
    const xml = await readDocumentXml(await response.arrayBuffer());
    document.getElementById("cv").replaceChildren(renderCv(xml));
  } catch {
    document.getElementById("status").textContent = "The CV preview could not load. You can open the original below.";
  }
}

loadCv();
