import { NextResponse } from 'next/server'
import { and, eq } from 'drizzle-orm'
import { getDb, recoveryLog, reviewRows } from '@/lib/db'
import { UUID_RE, withAuth } from '@/lib/api'
import { requireCharity } from '@/lib/gasds-db'

/** Undo a removal: the row goes back to the status it had, and the removal stays in the log. */
export const POST = withAuth(async (req) => {
  const body = await req.json().catch(() => null)
  if (!body || typeof body.rowId !== 'string' || !UUID_RE.test(body.rowId)) throw new RangeError('Invalid body')
  const charityId = await requireCharity(body.charityId, req)
  const db = getDb()
  await db.transaction(async (tx) => {
    const [row] = await tx.select().from(reviewRows).where(and(eq(reviewRows.id, body.rowId), eq(reviewRows.charityId, charityId))).for('update')
    if (!row || row.status !== 'removed') throw new RangeError('That donation is not in the removed list')
    await tx
      .update(reviewRows)
      .set({ status: row.statusBeforeRemoval || 'none', statusBeforeRemoval: null, removedReason: null, removedAt: null, removedBy: null })
      .where(eq(reviewRows.id, row.id))
    await tx.insert(recoveryLog).values({ charityId, requestId: row.requestId, type: 'restored', detail: 'Removal undone' })
  })
  return NextResponse.json({ success: true })
})
