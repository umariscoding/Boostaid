import { NextResponse } from 'next/server'
import { sql } from 'drizzle-orm'
import { charities, getDb, users } from '@/lib/db'
import { withAuth, requireAdmin } from '@/lib/api'
import { getMe, isAdmin } from '@/lib/access'
import { createOrResetCharityLogin, emailLogin } from '@/lib/onboarding'

/** All charities with how many records each one holds (shown in the delete warning). */
export const GET = withAuth(async (req) => {
  const me = await getMe(req)
  if (!isAdmin(me) && !me.charityId) return NextResponse.json({ charities: [] })
  const rows = await getDb().execute<{
    id: string
    name: string
    contact_email: string | null
    address: string | null
    created_at: Date
    claims: number
    donations: number
    donated: string
  }>(sql`
    select c.id, c.name, c.contact_email, c.address, c.created_at,
      (select count(*)::int from claims cl join batches b on b.id = cl.batch_id where b.charity_id = c.id) as claims,
      (select count(*)::int from donations d join claims cl on cl.id = d.claim_id join batches b on b.id = cl.batch_id
        where b.charity_id = c.id) as donations,
      (select coalesce(sum(cl.total_amount), 0)::text from claims cl join batches b on b.id = cl.batch_id
        where b.charity_id = c.id) as donated
    from charities c
    ${isAdmin(me) ? sql`` : sql`where c.id = ${me.charityId}`}
    order by lower(c.name)
  `)

  // The admin also sees each charity's login (who it is, and whether they have signed in yet)
  const logins = isAdmin(me) ? await getDb().select().from(users).where(sql`${users.charityId} is not null`) : []
  return NextResponse.json({
    charities: rows.rows.map((r) => ({
      login: (() => {
        const u = logins.find((x) => x.charityId === r.id)
        return u ? { email: u.email, lastLoginAt: u.lastLoginAt?.toISOString() ?? null, mustChangePassword: u.mustChangePassword } : null
      })(),
      id: r.id,
      name: r.name,
      contactEmail: r.contact_email ?? '',
      address: r.address ?? '',
      createdAt: new Date(r.created_at).toISOString(),
      claimCount: r.claims,
      donationCount: r.donations,
      donated: Number(r.donated),
    })),
  })
})

/**
 * Admin only: add a charity, and (optionally) its login. The login gets a temporary password, shown to the admin once, and
 * can be emailed to the charity. The charity must choose its own password at first sign-in.
 */
export const POST = withAuth(async (req) => {
  await requireAdmin(req)
  const body = await req.json().catch(() => null)
  const name = String(body?.name ?? '').replace(/\s+/g, ' ').trim()
  if (!name) throw new RangeError('Enter the charity name')
  if (name.length > 100) throw new RangeError('Charity names can be up to 100 characters')
  const contactEmail = String(body?.contactEmail ?? '').trim().toLowerCase()
  if (contactEmail && !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(contactEmail)) throw new RangeError('Enter a valid contact email')
  const loginEmail = String(body?.loginEmail ?? '').trim().toLowerCase()

  const db = getDb()
  const [existing] = await db
    .select({ id: charities.id })
    .from(charities)
    .where(sql`lower(${charities.name}) = lower(${name})`)
  if (existing) return NextResponse.json({ error: `"${name}" already exists` }, { status: 409 })
  if (loginEmail) {
    const [clash] = await db.select({ id: users.id }).from(users).where(sql`lower(${users.email}) = ${loginEmail}`)
    if (clash) return NextResponse.json({ error: 'That email already has a login' }, { status: 409 })
  }

  const [created] = await db.insert(charities).values({ name, contactEmail: contactEmail || null }).returning()
  let login: { email: string; password: string; emailed: boolean } | null = null
  if (loginEmail) {
    try {
      const l = await createOrResetCharityLogin(created.id, loginEmail, typeof body?.password === 'string' ? body.password : undefined)
      const emailed = body?.emailLogin === true ? await emailLogin(created.name, l, req.nextUrl.origin).catch(() => false) : false
      login = { email: l.email, password: l.password, emailed }
    } catch (e) {
      await db.delete(charities).where(sql`${charities.id} = ${created.id}`) // no half-made charity
      throw e
    }
  }
  return NextResponse.json(
    {
      charity: { id: created.id, name: created.name, contactEmail, address: '', createdAt: created.createdAt.toISOString(), claimCount: 0, donationCount: 0, donated: 0, login: login ? { email: login.email, lastLoginAt: null, mustChangePassword: true } : null },
      login,
    },
    { status: 201 }
  )
})
