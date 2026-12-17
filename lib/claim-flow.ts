import type { Table } from '@/lib/giftaid/read'
import { buildClaim, type ClaimResult } from '@/lib/giftaid'
import { sha256Hex } from '@/lib/giftaid/read'

export interface Upload {
  name: string
  data: Uint8Array
}

export const tableKey = (t: Pick<Table, 'fileName' | 'sheetName'>) => `${t.fileName}:${t.sheetName}`

const text = (v: unknown) => (v === null || v === undefined ? '' : String(v).trim())
const isEmptyRow = (r: unknown[]) => !r.some((v) => v !== null && v !== undefined && v !== '')

/** A sheet as header -> value records (what the column-mapping screen shows). */
export function tableRecords(t: Table): Record<string, unknown>[] {
  const headings = (t.rows[0] ?? []).map(text)
  return t.rows.slice(1).filter((r) => !isEmptyRow(r)).map((r) => Object.fromEntries(headings.map((h, i) => [h || `Column ${i + 1}`, r[i] ?? null])))
}

/**
 * Takes donations out of a claim without moving anything: the row is emptied, so every other row keeps its
 * original row number (which the review workbook quotes as the "source").
 * `sources` look like "file.xlsx:Sheet1!57".
 */
export function blankSources(tables: Table[], sources: string[]): Table[] {
  const byTable = new Map<string, Set<number>>()
  for (const src of sources) {
    const bang = src.lastIndexOf('!')
    const key = src.slice(0, bang)
    const set = byTable.get(key) ?? new Set<number>()
    set.add(Number(src.slice(bang + 1)) - 1) // "Sheet!57" is the 57th spreadsheet row = rows[56]
    byTable.set(key, set)
  }
  return tables.map((t) => {
    const drop = byTable.get(tableKey(t))
    if (!drop) return t
    return { ...t, rows: t.rows.map((r, i) => (drop.has(i) ? r.map(() => null) : r)) }
  })
}

export const CASH_BOOK_HEADINGS = ['Title', 'First name', 'Last name', 'House name or number', 'Postcode', 'Donation date', 'Amount']
/** A matched sheet is laid out like the cash book, plus the donor's email (kept so held-back donors can be emailed). */
const MAPPED_HEADINGS = [...CASH_BOOK_HEADINGS, 'Email']

export interface MappingLike {
  [target: string]: string | string[] | null
}

/** Which values of a column to keep: Gift Aid "Yes", payment status "Succeeded"... */
export interface KeepValues {
  column: string | null
  valuesToKeep: string[]
}

/** Payment statuses that mean the money arrived. Everything else (failed, refunded, pending, cancelled...) is left out. */
const PAID = /^(succeed|success|paid|complete|charged|captured|settled|received|confirmed|approved|processed|ok$|accepted|cleared|valid)/i
export const looksPaid = (v: string) => PAID.test(v.trim())

/** The column that holds payment status, if any: "Status", "Payment status", "Donation status"... (never a Gift Aid status). */
export function guessStatusColumn(headings: string[]): string | null {
  const h = headings.find((x) => {
    const k = x.toLowerCase().replace(/[^a-z]/g, '')
    return /status|paymentstate|state$/.test(k) && !/giftaid|tax|marketing|consent/.test(k)
  })
  return h ?? null
}

/** A key for "this layout of columns", so a charity's matching can be remembered for next time. */
export async function layoutSignature(headings: string[]): Promise<string> {
  const norm = headings.map((h) => text(h).toLowerCase()).filter(Boolean).sort().join('|')
  return sha256Hex(new TextEncoder().encode(norm))
}

/** True if every column a saved matching points at is still in this file. */
export function mappingFits(headings: string[], mapping: MappingLike, ...extra: (KeepValues | null | undefined)[]): boolean {
  const have = new Set(headings.map(text))
  const cols = Object.values(mapping).flatMap((v) => (Array.isArray(v) ? v : v ? [v] : []))
  for (const e of extra) if (e?.column) cols.push(e.column)
  return cols.every((c) => have.has(c))
}

/**
 * A sheet the engine did not recognise, re-laid-out with HMRC's own cash-book headings so the normal cleaning
 * rules apply to it. Only rows whose Gift Aid value was ticked, and whose payment completed, are kept; positions are preserved.
 */
export function mapToCashBook(t: Table, mapping: MappingLike, giftAid: KeepValues, status?: KeepValues | null): Table {
  const headings = (t.rows[0] ?? []).map(text)
  const idx = (name: string | string[] | null | undefined): number[] =>
    (Array.isArray(name) ? name : name ? [name] : []).map((n) => headings.indexOf(n)).filter((i) => i >= 0)
  const one = (key: string) => idx(mapping[key])[0] ?? -1
  const iTitle = one('Title'), iFirst = one('First Name'), iLast = one('Last Name'), iPost = one('Postcode'), iDate = one('Date'), iAmt = one('Amount'), iEmail = one('Email')
  const iAddr = idx(mapping['Address'])
  const iGift = giftAid.column ? headings.indexOf(giftAid.column) : -1
  const keep = new Set(giftAid.valuesToKeep)
  const iStatus = status?.column ? headings.indexOf(status.column) : -1
  const keepStatus = new Set(status?.valuesToKeep ?? [])

  const rows: unknown[][] = [MAPPED_HEADINGS]
  for (const r of t.rows.slice(1)) {
    const keepRow = !isEmptyRow(r) && (iGift < 0 || keep.has(text(r[iGift]))) && (iStatus < 0 || keepStatus.has(text(r[iStatus])))
    if (!keepRow) {
      rows.push(MAPPED_HEADINGS.map(() => null))
      continue
    }
    const get = (i: number) => (i >= 0 ? r[i] ?? null : null)
    rows.push([
      get(iTitle),
      get(iFirst),
      get(iLast),
      iAddr.map((i) => text(r[i])).filter(Boolean).join(', ') || null,
      get(iPost),
      get(iDate),
      get(iAmt),
      get(iEmail),
    ])
  }
  return { fileName: t.fileName, sheetName: `${t.sheetName} (mapped)`, rows }
}

export interface AlreadyClaimed {
  platform: string
  donationId: string
  claimRef: string
}

/** Asks the server which of these (platform, donation ID) pairs are already in a claim for the charity. */
export type ClaimedLookup = (items: { platform: string; donationId: string }[]) => Promise<AlreadyClaimed[]>

/**
 * Cleans the tables and takes out every donation that is already claimed.
 *
 * Taking a row out can bring back a copy of it: some exports (e.g. LaunchGood's "Sheet1") repeat rows, and the
 * engine skips a repeat only while the original is still there. So this keeps checking and taking out until the
 * claim holds nothing already claimed. Each donation ID is asked about once.
 */
export async function withoutAlreadyClaimed(
  tables: Table[],
  lookup: ClaimedLookup,
  maxPasses = 10
): Promise<{ result: ClaimResult; blocked: (AlreadyClaimed & { name: string; amount: number })[] }> {
  const key = (platform: string, id: unknown) => `${platform}\u0000${String(id)}`
  const hasId = (r: { donationId: unknown }) => r.donationId !== null && r.donationId !== undefined && String(r.donationId) !== ''
  const asked = new Set<string>()
  const claimedRef = new Map<string, string>()
  const blocked = new Map<string, AlreadyClaimed & { name: string; amount: number }>()

  let current = tables
  let result = buildClaim(current)
  for (let pass = 0; pass < maxPasses; pass++) {
    const withIds = [...result.ready, ...result.overseas].filter(hasId)
    const toAsk = withIds.filter((r) => !asked.has(key(r.platform, r.donationId)))
    for (let i = 0; i < toAsk.length; i += 20000) {
      const chunk = toAsk.slice(i, i + 20000).map((r) => ({ platform: r.platform, donationId: String(r.donationId) }))
      chunk.forEach((c) => asked.add(key(c.platform, c.donationId)))
      for (const c of await lookup(chunk)) claimedRef.set(key(c.platform, c.donationId), c.claimRef)
    }
    const hit = withIds.filter((r) => claimedRef.has(key(r.platform, r.donationId)))
    if (!hit.length) break
    for (const r of hit) {
      const k = key(r.platform, r.donationId)
      if (!blocked.has(k)) {
        blocked.set(k, { name: `${r.firstName} ${r.lastName}`.trim(), amount: r.amount, platform: r.platform, donationId: String(r.donationId), claimRef: claimedRef.get(k) ?? '' })
      }
    }
    current = blankSources(current, hit.map((r) => r.source))
    result = buildClaim(current)
  }
  return { result, blocked: [...blocked.values()] }
}
