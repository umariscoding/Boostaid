import { readFile } from 'node:fs/promises'
import path from 'node:path'
import fontkit from '@pdf-lib/fontkit'
import { PDFDocument, rgb, type PDFFont, type PDFPage } from 'pdf-lib'

const gbp = (n: number) => '£' + n.toLocaleString('en-GB', { minimumFractionDigits: 2, maximumFractionDigits: 2 })
const ukDate = (d: Date | string | null) => {
  if (!d) return ''
  const x = typeof d === 'string' ? new Date(d + 'T12:00:00Z') : d
  return x.toLocaleDateString('en-GB', { day: 'numeric', month: 'long', year: 'numeric', timeZone: 'Europe/London' })
}
const monthYear = (d: Date) => d.toLocaleDateString('en-GB', { month: 'long', year: 'numeric', timeZone: 'Europe/London' })
// Inter covers Latin, Greek and Cyrillic; anything else (e.g. Arabic names) is shown as ?
const safe = (s: string) => s.replace(/[^\x20-\x7E\u00A0-\u024F\u0370-\u03FF\u0400-\u04FF£€–—’‘“”·]/g, '?')

export interface InvoiceData {
  number: string
  sentAt: Date
  dueAt: Date
  charity: string
  /** The charity's postal address, one entry per line (may be empty) */
  charityAddress: string[]
  claimRef: string
  hmrcRef: string | null
  expected: number
  received: number | null
  recoveredGiftAid: number
  recoveredPaid: number
  fee: number
  donations: { date: string | null; donor: string; amount: number }[]
}

/** BoostAid's own details, as printed on invoices and in the invoice email. */
export const business = () => {
  const legalName = 'BOOST AID LTD'
  const sortCode = '04-06-05'
  const accountNumber = '34785567'
  return {
    name: 'BoostAid',
    legalName,
    companyNumber: '16406621',
    sortCode,
    accountNumber,
    email: 'info@boostaid.co.uk',
    web: 'boostaid.co.uk',
    // Optional: only printed when set
    address: process.env.INVOICE_BUSINESS_ADDRESS || '',
    vat: process.env.INVOICE_VAT_NUMBER || '',
    bank: `${legalName}, sort code ${sortCode}, account number ${accountNumber}`,
  }
}

const NAVY = rgb(0.11, 0.106, 0.31) // #1C1B4F
const ORANGE = rgb(0.91, 0.384, 0.27) // #E86245
const INK = NAVY
const MUTED = rgb(0.37, 0.36, 0.47)
const RULE = rgb(0.88, 0.88, 0.91)
const CREAM = rgb(0.98, 0.96, 0.915)

const W = 595
const H = 842
const M = 48 // left and right margin

/**
 * The invoice, laid out like BoostAid's design: a navy header, who it is for and the invoice details, the fee line,
 * a "Total due" band, bank transfer details, then (below) the donations the fee is on. `top(n)` turns a distance from
 * the top of the page into a PDF y coordinate.
 */
export async function buildInvoicePdf(d: InvoiceData): Promise<Uint8Array> {
  const pdf = await PDFDocument.create()
  pdf.registerFontkit(fontkit)
  // Inter, the typeface of BoostAid's invoice design (bundled in assets/fonts)
  const fontFile = (f: string) => readFile(path.join(process.cwd(), 'assets', 'fonts', f))
  const font = await pdf.embedFont(await fontFile('Inter_400Regular.ttf'))
  const bold = await pdf.embedFont(await fontFile('Inter_600SemiBold.ttf'))
  const b = business()
  const top = (n: number) => H - n
  let page: PDFPage = pdf.addPage([W, H])

  type Style = { size?: number; f?: PDFFont; color?: ReturnType<typeof rgb> }
  const text = (t: string, x: number, yTop: number, o: Style = {}) =>
    page.drawText(safe(t), { x, y: top(yTop), size: o.size ?? 10, font: o.f ?? font, color: o.color ?? INK })
  const right = (t: string, xr: number, yTop: number, o: Style = {}) => text(t, xr - (o.f ?? font).widthOfTextAtSize(safe(t), o.size ?? 10), yTop, o)
  const rule = (yTop: number) => page.drawLine({ start: { x: M, y: top(yTop) }, end: { x: W - M, y: top(yTop) }, thickness: 0.7, color: RULE })

  const header = () => {
    page.drawRectangle({ x: 0, y: top(76), width: W, height: 76, color: NAVY })
    page.drawRectangle({ x: 0, y: top(78.5), width: W, height: 2.5, color: ORANGE })
    const size = 26
    const boostW = bold.widthOfTextAtSize('Boost', size)
    text('Boost', M, 47, { size, f: bold, color: rgb(1, 1, 1) })
    text('Aid', M + boostW, 47, { size, f: bold, color: ORANGE })
    right('Invoice', W - M, 47, { size, f: bold, color: rgb(1, 1, 1) })
  }
  const footer = () => {
    rule(765)
    text('Thank you for using BoostAid', M, 787, { size: 10.5, f: bold })
    right(`${b.email}  ·  ${b.web}`, W - M, 787, { size: 10.5 })
    const company = `${b.legalName}, company number ${b.companyNumber}${b.vat ? `, VAT no. ${b.vat}` : ''}${b.address ? `, ${b.address}` : ''}`
    text(company, M, 803, { size: 9, color: MUTED })
  }

  header()
  footer()

  // Billed to (left) and the invoice details (right)
  text('Billed to', M, 121, { size: 9.5, color: MUTED })
  text(d.charity, M, 139, { size: 11.5, f: bold })
  d.charityAddress.slice(0, 4).forEach((l, i) => text(l, M, 155 + i * 15, { size: 9.5 }))
  const details: [string, string][] = [
    ['Invoice number', d.number],
    ['Invoice date', ukDate(d.sentAt)],
    ['Due date', ukDate(d.dueAt)],
    ['Claim reference', d.claimRef],
  ]
  details.forEach(([k, v], i) => {
    text(k, 330, 121 + i * 18, { size: 9.5, color: MUTED })
    right(v, W - M, 121 + i * 18, { size: 9.5, f: bold })
  })
  rule(208)

  // The fee
  const n = d.donations.length
  text('Gift Aid recovery fee (5%)', M, 244, { size: 12, f: bold })
  right(gbp(d.fee), W - M, 244, { size: 12, f: bold })
  let sub = `${gbp(d.recoveredPaid)} Gift Aid recovered from ${n.toLocaleString('en-GB')} donation${n === 1 ? '' : 's'}, ${monthYear(d.sentAt)}`
  text(sub, M, 260, { size: 9.5, color: MUTED })
  if (d.received != null && d.received < d.expected) {
    sub = `HMRC paid ${gbp(d.received)} against ${gbp(d.expected)} claimed, so the fee is on the recovered part that was paid.`
    text(sub, M, 273, { size: 8.5, color: MUTED })
  }

  // Total due
  const bw = W - 2 * M, bh = 56, r = 8
  page.drawSvgPath(`M ${r} 0 H ${bw - r} Q ${bw} 0 ${bw} ${r} V ${bh - r} Q ${bw} ${bh} ${bw - r} ${bh} H ${r} Q 0 ${bh} 0 ${bh - r} V ${r} Q 0 0 ${r} 0 Z`, { x: M, y: top(282), color: CREAM })
  text('Total due', M + 20, 315, { size: 15, f: bold })
  right(gbp(d.fee), W - M - 20, 318, { size: 27, f: bold })

  // Bank details
  text('Pay by bank transfer', M, 377, { size: 12, f: bold })
  const cols: [string, string, number][] = [
    ['Account name', b.legalName, M],
    ['Sort code', b.sortCode, 183],
    ['Account number', b.accountNumber, 308],
    ['Reference', d.number, 433],
  ]
  for (const [k, v, x] of cols) {
    text(k, x, 401, { size: 9.5, color: MUTED })
    text(v, x, 417, { size: 11, f: bold })
  }

  // The donations the fee is on, so the charity can see exactly what it covers (continues on new pages if long)
  let y = 462
  const LIMIT = 752
  const listHead = () => {
    text('Recovered donations', M, y, { size: 11, f: bold }); y += 17
    text('Date', M, y, { size: 9, f: bold, color: MUTED }); text('Donor', 150, y, { size: 9, f: bold, color: MUTED })
    right('Donation', 440, y, { size: 9, f: bold, color: MUTED }); right('Gift Aid', W - M, y, { size: 9, f: bold, color: MUTED })
    y += 6; rule(y); y += 14
  }
  if (n) {
    listHead()
    for (const r of d.donations) {
      if (y > LIMIT) {
        page = pdf.addPage([W, H]); header(); footer(); y = 112; listHead()
      }
      text(ukDate(r.date), M, y, { size: 9 }); text(r.donor.slice(0, 40), 150, y, { size: 9 })
      right(gbp(r.amount), 440, y, { size: 9 }); right(gbp(Math.round(r.amount * 25) / 100), W - M, y, { size: 9 })
      y += 14
    }
  }
  return pdf.save()
}
