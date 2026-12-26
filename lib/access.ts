/**
 * Who may see what. BoostAid's admin (Faiz) can see every charity. A charity login belongs to ONE charity and can only
 * ever reach that charity's data: this is checked on the server for every request, never just by hiding things in the menu.
 */
import type { NextRequest } from 'next/server'
import { eq } from 'drizzle-orm'
import { batches, claims, gasdsClaims, gasdsReceipts, getDb, users } from '@/lib/db'
import { ForbiddenError, UUID_RE, currentUserId } from '@/lib/api'

export interface Me {
  id: string
  email: string
  name: string
  role: string
  charityId: string | null
  mustChangePassword: boolean
}

export const isAdmin = (me: Me) => me.role === 'admin'

export async function getMe(req: NextRequest): Promise<Me> {
  const id = currentUserId(req)
  const [u] = id ? await getDb().select().from(users).where(eq(users.id, id)) : []
  if (!u) throw new ForbiddenError('Please sign in again')
  return { id: u.id, email: u.email, name: u.name, role: u.role, charityId: u.charityId, mustChangePassword: u.mustChangePassword }
}

/** Throws unless this login may work with that charity. */
export function assertCharity(me: Me, charityId: string) {
  if (isAdmin(me)) return
  if (me.charityId && me.charityId === charityId) return
  throw new ForbiddenError('You don’t have access to that charity')
}

export async function requireCharityAccess(req: NextRequest, charityId: string): Promise<Me> {
  const me = await getMe(req)
  assertCharity(me, charityId)
  return me
}

/**
 * `?charity=` for list pages: the admin may pick one charity or "all"; a charity login is always its own charity,
 * and asking for any other one is refused.
 */
export async function scopeCharity(req: NextRequest, raw: string | null): Promise<string | null> {
  const me = await getMe(req)
  if (isAdmin(me)) {
    if (!raw || raw === 'all') return null
    if (!UUID_RE.test(raw)) throw new RangeError('Invalid charity')
    return raw
  }
  if (!me.charityId) throw new ForbiddenError('This login isn’t linked to a charity yet. Ask BoostAid to finish setting it up.')
  if (raw && raw !== 'all' && raw !== me.charityId) throw new ForbiddenError('You don’t have access to that charity')
  return me.charityId
}

// ---- which charity does a record belong to? (so a request by id can be checked)
export async function charityOfClaim(claimId: string): Promise<string | null> {
  if (!UUID_RE.test(claimId)) return null
  const [r] = await getDb().select({ c: batches.charityId }).from(claims).innerJoin(batches, eq(batches.id, claims.batchId)).where(eq(claims.id, claimId))
  return r?.c ?? null
}
export async function charityOfGasdsClaim(id: string): Promise<string | null> {
  if (!UUID_RE.test(id)) return null
  const [r] = await getDb().select({ c: gasdsClaims.charityId }).from(gasdsClaims).where(eq(gasdsClaims.id, id))
  return r?.c ?? null
}
export async function charityOfGasdsReceipt(id: string): Promise<string | null> {
  if (!UUID_RE.test(id)) return null
  const [r] = await getDb().select({ c: gasdsReceipts.charityId }).from(gasdsReceipts).where(eq(gasdsReceipts.id, id))
  return r?.c ?? null
}

/** For routes that take a record id: 404 if it doesn't exist, 403 if it belongs to another charity. Returns the charity id. */
export async function requireRecordAccess(req: NextRequest, find: Promise<string | null>): Promise<string> {
  const charityId = await find
  if (!charityId) throw new NotFoundError()
  await requireCharityAccess(req, charityId)
  return charityId
}

export class NotFoundError extends Error {
  constructor() {
    super('Not found')
    this.name = 'NotFoundError'
  }
}
