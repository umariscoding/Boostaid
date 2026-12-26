import { NextResponse } from 'next/server'
import { eq } from 'drizzle-orm'
import { charities, getDb } from '@/lib/db'
import { UUID_RE, requireAdmin, withAuth } from '@/lib/api'
import { createOrResetCharityLogin, emailLogin } from '@/lib/onboarding'

/**
 * Admin only: create this charity's login, or reset it (new temporary password, unlocked, must choose their own password
 * at next sign-in). Body (all optional): { email, password, emailLogin }. The new password is returned once.
 */
export const POST = withAuth<{ id: string }>(async (req, { params }) => {
  await requireAdmin(req)
  const { id } = await params
  if (!UUID_RE.test(id)) return NextResponse.json({ error: 'Not found' }, { status: 404 })
  const [charity] = await getDb().select().from(charities).where(eq(charities.id, id))
  if (!charity) return NextResponse.json({ error: 'Not found' }, { status: 404 })
  const body = await req.json().catch(() => ({}))
  const login = await createOrResetCharityLogin(id, typeof body?.email === 'string' ? body.email : null, typeof body?.password === 'string' ? body.password : undefined)
  const emailed = body?.emailLogin === true ? await emailLogin(charity.name, login, req.nextUrl.origin).catch(() => false) : false
  return NextResponse.json({ login: { email: login.email, password: login.password, created: login.created, emailed } })
})
