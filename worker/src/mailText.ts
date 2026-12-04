const SAFELINK = /https?:\/\/[a-z0-9.-]+\.safelinks\.protection\.outlook\.com\/?\?[^\s<>"')\]]+/gi;
const LINK_TARGET = /<(?:https?:|mailto:)[^<>\s]*>/gi;
const PREVIEW_LENGTH = 500;
const ENTITIES: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'", nbsp: " " };

/** Replaces Outlook's safelinks wrappers with the addresses they wrap. */
export function unwrapSafelinks(text: string): string {
  return text.replace(SAFELINK, (wrapped) => {
    const target = /[?&](?:amp;)?url=([^&]+)/i.exec(wrapped)?.[1];
    if (!target) return wrapped;
    try {
      return decodeURIComponent(target);
    } catch {
      return wrapped;
    }
  });
}

function decodeEntities(text: string): string {
  return text.replace(/&(#x[0-9a-f]+|#[0-9]+|[a-z]+);/gi, (entity, name: string) => {
    if (!name.startsWith("#")) return ENTITIES[name.toLowerCase()] ?? entity;
    const code = /^#x/i.test(name) ? parseInt(name.slice(2), 16) : parseInt(name.slice(1), 10);
    return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : entity;
  });
}

/** Reduces HTML to text, writing a link as Graph's own text bodies do: `label<address>`. */
function htmlToText(html: string): string {
  const text = html
    .replace(/<!--[\s\S]*?-->/g, "")
    .replace(/<(head|style|script)\b[\s\S]*?<\/\1>/gi, "")
    .replace(/<a\b[^>]*\bhref\s*=\s*["']([^"']*)["'][^>]*>([\s\S]*?)<\/a>/gi, "$2\u0001$1\u0002")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/(p|div|li|tr|h[1-6]|table|ul|ol|blockquote)>/gi, "\n")
    .replace(/<[^>]+>/g, "")
    .replaceAll("\u0001", "<")
    .replaceAll("\u0002", ">");
  return decodeEntities(text)
    .replace(/[^\S\n]+/g, " ")
    .replace(/ ?\n ?/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

/** A mail body as plain text whose links point at their real addresses. */
export function plainText(content: string, contentType: unknown): string {
  const isHtml = typeof contentType === "string" && contentType.toLowerCase() === "html";
  return unwrapSafelinks(isHtml ? htmlToText(content) : content);
}

/** The start of what a body says, on one line and without link addresses. */
export function preview(text: string): string {
  const readable = text.replace(LINK_TARGET, "").replace(/\s+/g, " ").trim();
  if (readable.length <= PREVIEW_LENGTH) return readable;
  const cut = readable.slice(0, PREVIEW_LENGTH);
  const lastSpace = cut.lastIndexOf(" ");
  return `${lastSpace > PREVIEW_LENGTH - 40 ? cut.slice(0, lastSpace) : cut}…`;
}
