import { NextResponse } from 'next/server'
import { and, eq, inArray } from 'drizzle-orm'
import { getDb, recoveryLog, reviewRows, users } from '@/lib/db'
import { UUID_RE, currentUserId, withAuth } from '@/lib/api'
import { requireCharity } from '@/lib/gasds-db'

/** Rows that can still be given up on: not fixed, and not already in a claim. */
const REMOVABLE = ['none', 'sent', 'reminded', 'no_response']

/**
 * "Can't claim - remove": takes held-back rows out of the working list with a reason. They are NOT deleted: they stay in the
 * Removed list (who, when, why) for the audit trail and can be restored.
 */
export const POST = withAuth(async (req) => {
  const body = await req.json().catch(() => null)
  if (!body || !Array.isArray(body.rowIds)) throw new RangeError('Invalid body')
  const charityId = await requireCharity(body.charityId, req)
  const reason = typeof body.reason === 'string' ? body.reason.trim().slice(0, 300) : ''
  if (!reason) throw new RangeError('Give a reason for removing it (for the audit list)')
  const ids = body.rowIds.filter((x: unknown): x is string => typeof x === 'string' && UUID_RE.test(x)).slice(0, 5000)
  if (!ids.length) throw new RangeError('Choose at least one donation')

  const db = getDb()
  const uid = currentUserId(req)
  const [user] = uid ? await db.select().from(users).where(eq(users.id, uid)) : []
  const by = user ? user.name || user.email : ''
  const now = new Date()

  const removed = await db.transaction(async (tx) => {
    const rows = await tx
      .select()
      .from(reviewRows)
      .where(and(eq(reviewRows.charityId, charityId), inArray(reviewRows.id, ids), inArray(reviewRows.status, REMOVABLE)))
      .for('update')
    for (const r of rows) {
      await tx.update(reviewRows).set({ status: 'removed', statusBeforeRemoval: r.status, removedReason: reason, removedAt: now, removedBy: by }).where(eq(reviewRows.id, r.id))
    }
    if (rows.length) {
      await tx.insert(recoveryLog).values(rows.map((r) => ({ charityId, requestId: r.requestId, type: 'removed', detail: `Can't claim: ${reason}${by ? ` (${by})` : ''}` })))
    }
    return rows.length
  })
  if (!removed) throw new RangeError('Those donations can no longer be removed (they may already be fixed or in a claim)')
  return NextResponse.json({ removed })
})
