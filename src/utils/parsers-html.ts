/**
 * HTML parsing and escaping utilities.
 */

import type { ExtractedLink } from '../types/teams.js';

// Re-export ExtractedLink so existing imports from parsers.ts continue to work
export type { ExtractedLink };

/**
 * Extracts links from HTML content before stripping.
 * Returns an array of { url, text, contentType? } objects.
 *
 * Parses both:
 * - <a href="...">text</a> - standard HTML links
 * - <item type="..." uri="..."> - Teams recording/transcript URIs (amsTranscript, onedriveForBusinessVideo, etc.)
 *   Handles type and uri in either order.
 */
export function extractLinks(html: string): ExtractedLink[] {
  const links: ExtractedLink[] = [];

  // <a href="...">text</a> - standard HTML links
  for (const m of html.matchAll(/<a\s+[^>]*href=["'](?<url>[^"']+)["'][^>]*>(?<text>[\s\S]*?)<\/a>/gi)) {
    const { url, text } = m.groups!;
    if (url && !url.startsWith('javascript:')) {
      links.push({ url, text: stripHtml(text) || url });
    }
  }

  // <item type="..." uri="..."> - Teams recording/transcript URIs (attribute order may vary)
  const itemTypeFirst = /<item\s+[^>]*type=["'](?<type>[^"']+)["'][^>]*uri=["'](?<uri>[^"']+)["'][^>]*>/gi;
  const itemUriFirst = /<item\s+[^>]*uri=["'](?<uri>[^"']+)["'][^>]*type=["'](?<type>[^"']+)["'][^>]*>/gi;
  const seen = new Set<string>();
  for (const re of [itemTypeFirst, itemUriFirst]) {
    for (const m of html.matchAll(re)) {
      const { type, uri } = m.groups!;
      if (uri && !seen.has(uri)) {
        seen.add(uri);
        links.push({ url: uri, text: type, contentType: type });
      }
    }
  }

  return links;
}

/**
 * Strips HTML tags from content for display.
 */
export function stripHtml(html: string): string {
  return html
    .replace(/<[^>]*>/g, ' ')
    .replace(/&nbsp;/g, ' ')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&apos;/g, "'")
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Converts Teams RichText/Html content into readable plain text.
 *
 * Unlike stripHtml, this keeps paragraph and list structure, quoted replies,
 * and the shortcode representation used by custom emoji.
 */
export function htmlToText(html: string): string {
  // Teams sometimes includes source newlines between tags. Treat them as HTML
  // whitespace before inserting structural newlines of our own.
  return convertRichText(html.replace(/\r?\n/g, ' '));
}

/**
 * Converts Outlook HTML email bodies into readable plain text.
 * Removes non-content blocks (<head>, <style>, <script>, HTML comments)
 * before delegating to htmlToText so inline CSS/metadata never leaks.
 */
export function emailHtmlToText(html: string): string {
  const cleaned = html
    .replace(/<!--[\s\S]*?-->/g, '')
    .replace(/<head\b[^>]*>[\s\S]*?<\/head\s*>/gi, '')
    .replace(/<style\b[^>]*>[\s\S]*?<\/style\s*>/gi, '')
    .replace(/<script\b[^>]*>[\s\S]*?<\/script\s*>/gi, '');
  return htmlToText(cleaned);
}

function convertRichText(html: string): string {
  let text = replaceBlockquotes(html);
  text = replaceImages(text);
  text = text
    .replace(/<br\b[^>]*>/gi, '\n')
    .replace(/<li\b[^>]*>/gi, '- ')
    .replace(/<\/li\s*>/gi, '\n')
    .replace(/<\/(?:ul|ol)\s*>/gi, '\n')
    .replace(/<\/(?:p|div|h[1-6]|tr)\s*>/gi, '\n\n')
    .replace(/<\/(?:td|th)\s*>/gi, ' ')
    .replace(/<[^>]*>/g, '');

  return normalizeHtmlWhitespace(decodeHtmlEntities(text));
}

function replaceBlockquotes(html: string): string {
  return html.replace(
    /<blockquote\b([^>]*)>([\s\S]*?)<\/blockquote\s*>/gi,
    (_match, attributes: string, inner: string) => {
      const itemType = getHtmlAttribute(attributes, 'itemtype');
      const isReply = itemType?.toLowerCase() === 'http://schema.skype.com/reply';

      if (isReply) {
        const authorMarkup = getElementContentByItemprop(inner, 'strong', 'mri');
        const previewMarkup = getElementContentByItemprop(inner, 'p', 'preview');
        const author = authorMarkup === undefined
          ? undefined
          : collapseToOneLine(convertRichText(authorMarkup));
        const preview = previewMarkup === undefined
          ? undefined
          : collapseToOneLine(convertRichText(previewMarkup));

        if (author && preview) {
          return `> ${author}: ${preview}\n\n`;
        }

        return `> ${convertRichText(inner)}\n\n`;
      }

      const innerText = convertRichText(inner);
      return `${innerText.split('\n').map(line => `> ${line}`).join('\n')}\n\n`;
    },
  );
}

function replaceImages(html: string): string {
  return html.replace(/<img\b[^>]*>/gi, tag => {
    const alt = getHtmlAttribute(tag, 'alt');
    const itemType = getHtmlAttribute(tag, 'itemtype');

    if (itemType?.toLowerCase() === 'http://schema.skype.com/customemoji') {
      const itemId = getHtmlAttribute(tag, 'itemid');
      const fallback = itemId?.split(';')[0] ?? '';
      return `[${alt ?? fallback}]`;
    }

    return alt ?? '';
  });
}

function getElementContentByItemprop(
  html: string,
  element: string,
  itemprop: string,
): string | undefined {
  const pattern = new RegExp(
    `<${element}\\b([^>]*)>([\\s\\S]*?)<\\/${element}\\s*>`,
    'gi',
  );

  for (const match of html.matchAll(pattern)) {
    if (getHtmlAttribute(match[1], 'itemprop')?.toLowerCase() === itemprop.toLowerCase()) {
      return match[2];
    }
  }

  return undefined;
}

function getHtmlAttribute(tag: string, attribute: string): string | undefined {
  const escapedAttribute = attribute.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const pattern = new RegExp(
    `(?:^|\\s)${escapedAttribute}\\s*=\\s*(?:"([^"]*)"|'([^']*)'|([^\\s>]+))`,
    'i',
  );
  const match = pattern.exec(tag);
  return match?.[1] ?? match?.[2] ?? match?.[3];
}

function decodeHtmlEntities(text: string): string {
  return text
    .replace(/&nbsp;/gi, ' ')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;/g, "'")
    .replace(/&apos;/gi, "'")
    .replace(/&#x([0-9a-f]+);/gi, (_match, value: string) => decodeNumericEntity(value, 16))
    .replace(/&#([0-9]+);/g, (_match, value: string) => decodeNumericEntity(value, 10))
    .replace(/&amp;/gi, '&');
}

function decodeNumericEntity(value: string, radix: number): string {
  const codePoint = parseInt(value, radix);
  if (!Number.isFinite(codePoint) || codePoint < 0 || codePoint > 0x10ffff) {
    return `&#${radix === 16 ? 'x' : ''}${value};`;
  }
  return String.fromCodePoint(codePoint);
}

function normalizeHtmlWhitespace(text: string): string {
  return text
    .split('\n')
    .map(line => line.replace(/[ \t]+/g, ' ').trim())
    .join('\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

function collapseToOneLine(text: string): string {
  return text
    .replace(/\n+/g, ' ')
    .replace(/[ \t]+/g, ' ')
    .trim();
}

/**
 * Escapes HTML special characters in text.
 */
export function escapeHtmlChars(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * Extracts the lowercased URI scheme from a URL, or undefined if the URL is
 * relative (RFC 3986 §3.1).
 *
 * A scheme is the run of letters/digits/`+`/`-`/`.` that starts with a letter
 * and precedes the first `:` — but only when that `:` comes before any `/`, `?`
 * or `#`, so `path/to:thing`, `foo?a=b:c` and `#a:b` are correctly treated as
 * scheme-less relative URLs.
 */
function urlScheme(url: string): string | undefined {
  const colon = url.indexOf(':');
  if (colon <= 0) return undefined;
  const scheme = url.slice(0, colon);
  if (!/^[a-zA-Z][a-zA-Z0-9+.-]*$/.test(scheme)) return undefined;
  // A `/`, `?` or `#` before the colon means the colon is inside a relative URL.
  if (/[/?#]/.test(url.slice(0, colon))) return undefined;
  return scheme.toLowerCase();
}

/**
 * Neutralises a link destination whose URL scheme is not on the allowlist.
 *
 * Only `http`, `https` and `mailto` (case-insensitive) are kept; any other
 * scheme (`javascript:`, `data:`, `vbscript:`, `file:`, …) is rewritten to `#`
 * so a link can never carry an executable scheme into a Teams-rendered message.
 * Scheme-less URLs — relative paths and fragment-only links — carry no
 * executable scheme and pass through unchanged.
 */
export function sanitizeLinkUrl(url: string): string {
  const scheme = urlScheme(url);
  if (scheme !== undefined && !['http', 'https', 'mailto'].includes(scheme)) {
    return '#';
  }
  return url;
}
