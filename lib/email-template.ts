/**
 * One look for every email BoostAid sends: a branded header, a clear heading, tidy tables for the numbers, one obvious button,
 * and a quiet footer. Built the way email needs it (nested tables, inline styles, no scripts, no images) so it holds up in
 * Gmail, Outlook and phones. Every value put in is escaped.
 */
export const esc = (s: unknown) =>
  String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

const FONT = "-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,'Helvetica Neue',Arial,sans-serif"
const C = { brand: '#4C1D95', ink: '#17152B', text: '#2F2B45', muted: '#6B6785', line: '#E7E4F0', soft: '#F6F4FB', page: '#EFEDF6', white: '#FFFFFF', good: '#0F5A30', goodSoft: '#E7F6EC' }

export const para = (html: string, opts: { muted?: boolean; small?: boolean } = {}) =>
  `<p style="margin:0 0 16px;font-family:${FONT};font-size:${opts.small ? 13 : 16}px;line-height:${opts.small ? 1.5 : 1.6};color:${opts.muted ? C.muted : C.text}">${html}</p>`

/** A small table of label / value lines in a soft panel. `strong` makes a row stand out (the total, the amount due). */
export function facts(rows: { label: string; value: string; strong?: boolean }[]): string {
  const tr = rows
    .map(
      (r, i) =>
        `<tr><td style="padding:10px 0;${i ? `border-top:1px solid ${C.line};` : ''}font-family:${FONT};font-size:15px;color:${C.muted};vertical-align:top">${esc(r.label)}</td>` +
        `<td align="right" style="padding:10px 0 10px 16px;${i ? `border-top:1px solid ${C.line};` : ''}font-family:${FONT};font-size:${r.strong ? 18 : 15}px;font-weight:${r.strong ? 700 : 600};color:${C.ink};vertical-align:top;overflow-wrap:anywhere;word-break:break-word">${esc(r.value)}</td></tr>`
    )
    .join('')
  return `<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin:0 0 20px;background:${C.soft};border-radius:12px"><tr><td style="padding:6px 20px"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">${tr}</table></td></tr></table>`
}

/** A highlighted line such as a temporary password: big, monospace, easy to copy. */
export const codeBox = (label: string, value: string) =>
  `<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin:0 0 20px"><tr><td style="background:${C.soft};border:1px solid ${C.line};border-radius:12px;padding:16px 20px">` +
  `<div style="font-family:${FONT};font-size:12px;letter-spacing:.06em;text-transform:uppercase;color:${C.muted};margin-bottom:6px">${esc(label)}</div>` +
  `<div style="font-family:'SFMono-Regular',Menlo,Consolas,'Liberation Mono',monospace;font-size:22px;font-weight:700;color:${C.ink};letter-spacing:.04em">${esc(value)}</div></td></tr></table>`

/** The one call-to-action: a button that is really a link, with the plain address underneath for anyone whose email hides buttons. */
export function button(label: string, url: string): string {
  return (
    `<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="margin:8px 0 14px"><tr><td align="center" bgcolor="${C.brand}" style="border-radius:999px">` +
    `<a href="${esc(url)}" target="_blank" style="display:inline-block;padding:15px 32px;font-family:${FONT};font-size:16px;font-weight:700;line-height:1;color:#FFFFFF;text-decoration:none;border-radius:999px">${esc(label)}</a></td></tr></table>` +
    `<p style="margin:0 0 20px;font-family:${FONT};font-size:12px;line-height:1.5;color:${C.muted}">Button not working? Copy this address into your browser:<br><a href="${esc(url)}" style="color:${C.brand};overflow-wrap:anywhere;word-break:break-all">${esc(url)}</a></p>`
  )
}

export interface EmailParts {
  /** Shown in the coloured bar at the top: the charity for donor emails, "BoostAid" for the rest. */
  brand: string
  /** The grey preview line some inboxes show next to the subject. */
  preheader: string
  heading: string
  /** The body: a sequence of para(), facts(), codeBox(), button() blocks. */
  body: string
  /** Small print under the card (already escaped HTML). */
  footer: string
}

/**
 * `document: false` gives just the card, for showing a preview inside the app. The default is a complete HTML document,
 * which is what is sent.
 */
export function renderEmail(p: EmailParts, opts: { document?: boolean } = {}): string {
  const card =
    `<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" bgcolor="${C.page}" style="background:${C.page}"><tr><td align="center" style="padding:28px 12px">` +
    `<div style="display:none;max-height:0;overflow:hidden;opacity:0;color:${C.page}">${esc(p.preheader)}</div>` +
    `<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="max-width:560px;width:100%">` +
    // header bar
    `<tr><td bgcolor="${C.brand}" style="background:${C.brand};border-radius:16px 16px 0 0;padding:22px 32px">` +
    `<span style="font-family:${FONT};font-size:19px;font-weight:700;color:#FFFFFF;letter-spacing:-.01em">${esc(p.brand)}</span></td></tr>` +
    // body
    `<tr><td bgcolor="${C.white}" style="background:${C.white};padding:32px 32px 12px;border-left:1px solid ${C.line};border-right:1px solid ${C.line}">` +
    `<h1 style="margin:0 0 18px;font-family:${FONT};font-size:24px;line-height:1.25;font-weight:700;color:${C.ink};letter-spacing:-.01em">${esc(p.heading)}</h1>${p.body}</td></tr>` +
    // footer
    `<tr><td bgcolor="${C.white}" style="background:${C.white};padding:4px 32px 28px;border:1px solid ${C.line};border-top:0;border-radius:0 0 16px 16px">` +
    `<div style="border-top:1px solid ${C.line};padding-top:16px;font-family:${FONT};font-size:12px;line-height:1.6;color:${C.muted}">${p.footer}</div></td></tr>` +
    `</table></td></tr></table>`
  if (opts.document === false) return card
  return (
    `<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="color-scheme" content="light"><title>${esc(p.heading)}</title></head>` +
    `<body style="margin:0;padding:0;background:${C.page}">${card}</body></html>`
  )
}
