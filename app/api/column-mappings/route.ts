import { NextResponse } from 'next/server'
import { and, eq } from 'drizzle-orm'
import { columnMappings, getDb } from '@/lib/db'
import { withAuth } from '@/lib/api'
import { requireCharity } from '@/lib/gasds-db'

const SIG = /^[0-9a-f]{64}$/

const isKeep = (v: unknown): v is { column: string | null; valuesToKeep: string[] } =>
  !!v && typeof v === 'object' && (typeof (v as { column: unknown }).column === 'string' || (v as { column: unknown }).column === null) && Array.isArray((v as { valuesToKeep: unknown }).valuesToKeep) && (v as { valuesToKeep: unknown[] }).valuesToKeep.every((x) => typeof x === 'string')

/** The matching this charity saved for a file layout, or null. */
export const GET = withAuth(async (req) => {
  const charityId = await requireCharity(req.nextUrl.searchParams.get('charity'), req)
  const signature = req.nextUrl.searchParams.get('signature') ?? ''
  if (!SIG.test(signature)) throw new RangeError('Invalid layout')
  const [row] = await getDb().select().from(columnMappings).where(and(eq(columnMappings.charityId, charityId), eq(columnMappings.signature, signature)))
  return NextResponse.json({ saved: row ? { mapping: row.mapping, giftAid: row.giftAid, paymentStatus: row.paymentStatus } : null })
})

/** Remember (or update) the matching for a layout. */
export const PUT = withAuth(async (req) => {
  const body = await req.json().catch(() => null)
  if (!body) throw new RangeError('Invalid body')
  const charityId = await requireCharity(body.charityId, req)
  if (typeof body.signature !== 'string' || !SIG.test(body.signature)) throw new RangeError('Invalid layout')
  const m = body.mapping
  const mappingOk =
    !!m && typeof m === 'object' && Object.entries(m).length <= 30 &&
    Object.values(m).every((v) => v === null || typeof v === 'string' || (Array.isArray(v) && v.every((x) => typeof x === 'string')))
  if (!mappingOk || !isKeep(body.giftAid) || (body.paymentStatus != null && !isKeep(body.paymentStatus))) throw new RangeError('Invalid matching')
  const values = { charityId, signature: body.signature, mapping: m, giftAid: body.giftAid, paymentStatus: body.paymentStatus ?? null, updatedAt: new Date() }
  await getDb()
    .insert(columnMappings)
    .values(values)
    .onConflictDoUpdate({ target: [columnMappings.charityId, columnMappings.signature], set: { mapping: values.mapping, giftAid: values.giftAid, paymentStatus: values.paymentStatus, updatedAt: values.updatedAt } })
  return NextResponse.json({ success: true })
})
