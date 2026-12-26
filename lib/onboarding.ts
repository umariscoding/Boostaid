import { eq, sql } from 'drizzle-orm'
import { getDb, users } from '@/lib/db'
import { generateTempPassword, hashPassword, passwordProblem } from '@/lib/password'
import { appBase, sendMail } from '@/lib/email'
import { button, codeBox, esc, facts, para, renderEmail } from '@/lib/email-template'

export interface LoginResult {
  email: string
  /** Shown to the admin once. Only a hash is stored. */
  password: string
  created: boolean
}

/**
 * Creates the login for a charity, or resets it if it already has one. The password is temporary: the person must
 * choose their own the first time they sign in.
 */
export async function createOrResetCharityLogin(charityId: string, wantedEmail: string | null, wantedPassword?: string): Promise<LoginResult> {
  const db = getDb()
  const [existing] = await db.select().from(users).where(eq(users.charityId, charityId)).limit(1)
  const email = (wantedEmail || existing?.email || '').trim().toLowerCase()
  if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) throw new RangeError('Enter a valid email address for the login')
  const password = wantedPassword?.trim() || generateTempPassword()
  const problem = passwordProblem(password, email)
  if (problem) throw new RangeError(problem)
  const passwordHash = await hashPassword(password)

  if (existing) {
    // Changing the login email must not take over another account's email
    if (email !== existing.email.toLowerCase()) {
      const [clash] = await db.select({ id: users.id }).from(users).where(sql`lower(${users.email}) = ${email}`)
      if (clash && clash.id !== existing.id) throw new RangeError('That email already has a login')
    }
    await db.update(users).set({ email, passwordHash, mustChangePassword: true, failedAttempts: 0, lockedUntil: null }).where(eq(users.id, existing.id))
    return { email, password, created: false }
  }
  const [clash] = await db.select({ id: users.id }).from(users).where(sql`lower(${users.email}) = ${email}`)
  if (clash) throw new RangeError('That email already has a login')
  await db.insert(users).values({ email, passwordHash, role: 'user', charityId, mustChangePassword: true })
  return { email, password, created: true }
}

/** Emails the new login to the charity. Returns false if no email service is connected. */
export async function emailLogin(charityName: string, login: LoginResult, requestOrigin: string): Promise<boolean> {
  const url = `${appBase(requestOrigin)}/login`
  const text =
    `Hello,\n\nYour BoostAid login for ${charityName} is ready.\n\nSign in: ${url}\nEmail: ${login.email}\nTemporary password: ${login.password}\n\n` +
    `You will be asked to choose your own password the first time you sign in.`
  const html = renderEmail({
    brand: 'BoostAid',
    preheader: `Your login for ${charityName} is ready.`,
    heading: 'Your BoostAid login is ready',
    body:
      para('Hello,') +
      para(`Your BoostAid account for <b>${esc(charityName)}</b> is set up. Use these details to sign in:`) +
      facts([{ label: 'Email', value: login.email }]) +
      codeBox('Temporary password', login.password) +
      button('Sign in to BoostAid', url) +
      para('You’ll be asked to choose your own password the first time you sign in.', { muted: true, small: true }),
    footer: 'If you weren’t expecting this email, you can safely ignore it.',
  })
  return (await sendMail({ to: login.email, fromName: 'BoostAid', subject: `Your BoostAid login for ${charityName}`, text, html })).delivered
}
