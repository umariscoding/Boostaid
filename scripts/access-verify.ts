/* eslint-disable @typescript-eslint/no-explicit-any -- this test script pokes at arbitrary JSON from the API */
/**
 * Proves a charity login can only reach its own charity, on every route. Needs the app running locally
 * (npm run dev) and refuses to run against anything but a local database. It creates two charities with logins, tries
 * to reach one from the other, and cleans up after itself.
 *
 *   npm run access:verify
 */
import { eq, inArray, like } from 'drizzle-orm'
import { batches, charities, claims, donations, gasdsClaims, gasdsReceipts, getDb, reviewRows, users } from '../lib/db'
import { hashPassword } from '../lib/password'

try { process.loadEnvFile('.env.local') } catch { /* env already set */ }
if (!/localhost|127\.0\.0\.1/.test(process.env.DATABASE_URL ?? '')) { console.error('Refusing to run: DATABASE_URL is not a local database.'); process.exit(2) }
const BASE = process.env.BASE_URL ?? 'http://localhost:3000'

let failures = 0
const ok = (label: string, good: boolean, detail = '') => { if (!good) failures++; console.log(`  ${good ? '✓' : '✗'} ${label}${good ? '' : `  ${detail}`}`) }

class Client {
  cookie = ''
  async req(method: string, url: string, body?: unknown) {
    const r = await fetch(BASE + url, { method, headers: { cookie: this.cookie, ...(body ? { 'content-type': 'application/json' } : {}) }, body: body ? JSON.stringify(body) : undefined, redirect: 'manual' })
    const sc = r.headers.get('set-cookie'); if (sc) this.cookie = sc.split(';')[0]
    const text = await r.text()
    let json: any = null; try { json = JSON.parse(text) } catch { /* not json */ }
    return { status: r.status, json }
  }
  login = async (email: string, password: string) => (await this.req('POST', '/api/auth/login', { email, password })).status
}

async function main() {
  const db = getDb()
  const tag = 'zz-access-' + Date.now()
  const pw = 'Test-Access-12345'
  const hash = await hashPassword(pw)
  const [A] = await db.insert(charities).values({ name: `${tag} A` }).returning()
  const [B] = await db.insert(charities).values({ name: `${tag} B` }).returning()
  await db.insert(users).values([
    { email: `${tag}-admin@example.com`, passwordHash: hash, role: 'admin' },
    { email: `${tag}-a@example.com`, passwordHash: hash, role: 'user', charityId: A.id },
    { email: `${tag}-nolink@example.com`, passwordHash: hash, role: 'user' },
  ])
  // Charity B has real-looking data: an upload with a claim and a donation, a held-back row, and small donations
  const [bb] = await db.insert(batches).values({ charityId: B.id, filename: 'b.csv' }).returning()
  const [bc] = await db.insert(claims).values({ ref: `${tag}-B1`, batchId: bb.id, chunkIndex: 1, donationCount: 1, totalAmount: '100.00', kind: 'UK' }).returning()
  await db.insert(donations).values({ claimId: bc.id, firstName: 'Secret', lastName: 'Donor', amount: '100.00', postcodeNorm: 'AB12CD', platform: 'x', platformDonationId: tag })
  const [br] = await db.insert(reviewRows).values({ charityId: B.id, platform: 'x', donationId: tag, amount: '10.00', status: 'none', email: 'b@example.com' }).returning()
  const [gr] = await db.insert(gasdsReceipts).values({ charityId: B.id, receiptNo: tag, receiptDate: '2026-05-01', taxYear: 2026, amount: '10.00' }).returning()
  const [gc] = await db.insert(gasdsClaims).values({ charityId: B.id, taxYear: 2026, amount: '10.00', hmrcRef: 'X' }).returning()
  const ba = await db.insert(batches).values({ charityId: A.id, filename: 'a.csv' }).returning()
  await db.insert(claims).values({ ref: `${tag}-A1`, batchId: ba[0].id, chunkIndex: 1, donationCount: 1, totalAmount: '50.00', kind: 'UK' })

  try {
    const a = new Client(), admin = new Client(), nolink = new Client(), anon = new Client()
    ok('the charity login signs in', (await a.login(`${tag}-a@example.com`, pw)) === 200)
    ok('the admin signs in', (await admin.login(`${tag}-admin@example.com`, pw)) === 200)
    await nolink.login(`${tag}-nolink@example.com`, pw)

    console.log('\nA charity login can reach its own charity')
    const own = await a.req('GET', `/api/claims?view=all&charity=${A.id}`)
    ok('its own claims', own.status === 200 && own.json.claims.length === 1, JSON.stringify(own.json))
    ok('asking for "all" gives only its own', (await a.req('GET', '/api/claims?view=all&charity=all')).json.claims.every((c: any) => c.charityId === A.id))
    ok('its charity list is just itself', (await a.req('GET', '/api/charities')).json.charities.map((c: any) => c.id).join() === A.id)
    ok('its own recovery list', (await a.req('GET', `/api/recovery?charity=${A.id}`)).status === 200)
    ok('its own small donations page', (await a.req('GET', `/api/gasds?charity=${A.id}`)).status === 200)
    ok('it can edit its own contact email', (await a.req('PATCH', `/api/charities/${A.id}`, { contactEmail: 'me@example.com' })).status === 200)

    console.log('\n...but not another charity (every one of these must be refused)')
    const refused = async (label: string, r: Promise<{ status: number }>) => { const x = await r; ok(label, x.status === 403 || x.status === 404, `got ${x.status}`) }
    await refused('claims list for B', a.req('GET', `/api/claims?charity=${B.id}`))
    await refused('claims summary for B', a.req('GET', `/api/claims?summary=1&charity=${B.id}`))
    await refused('B claim page', a.req('GET', `/api/claims/${bc.id}`))
    await refused('change B claim status', a.req('PATCH', `/api/claims/${bc.id}`, { status: 'submitted', hmrcRef: 'x' }))
    await refused('delete B claim', a.req('DELETE', `/api/claims/${bc.id}`))
    await refused('B claim audit export', a.req('GET', `/api/claims/${bc.id}/export`))
    await refused('B claim donations export', a.req('GET', `/api/claims/${bc.id}/donations-export`))
    await refused('B audit export', a.req('GET', `/api/export?charity=${B.id}`))
    await refused('donor search in B', a.req('GET', `/api/donors?charity=${B.id}`))
    await refused('upload into B', a.req('POST', '/api/batches', { charityId: B.id, filename: 'x', claims: [{ donations: [{ amount: 1 }] }] }))
    await refused('already-claimed check for B', a.req('POST', '/api/batches/check', { charityId: B.id, items: [] }))
    await refused('B held-back donations', a.req('GET', `/api/recovery?charity=${B.id}`))
    await refused('email B donors', a.req('POST', '/api/recovery/send', { charityId: B.id, rowIds: [br.id], preview: true }))
    await refused('remove B row', a.req('POST', '/api/recovery/remove', { charityId: B.id, rowIds: [br.id], reason: 'x' }))
    await refused('restore B row', a.req('POST', '/api/recovery/restore', { charityId: B.id, rowId: br.id }))
    await refused('fix B row', a.req('POST', '/api/recovery/fix', { charityId: B.id, rowId: br.id, first: 'a', last: 'b', house: '1', postcode: 'LS8 2HP' }))
    await refused('B small donations page', a.req('GET', `/api/gasds?charity=${B.id}`))
    await refused('upload receipts into B', a.req('POST', '/api/gasds/receipts', { charityId: B.id, receipts: [] }))
    await refused('save a small donations claim for B', a.req('POST', '/api/gasds/claims', { charityId: B.id, taxYear: 2026, hmrcRef: 'x', amount: 1 }))
    await refused('set B Gift Aid figure', a.req('PUT', '/api/gasds/years', { charityId: B.id, taxYear: 2026, giftAidElsewhere: 1 }))
    await refused('B small donations claim', a.req('GET', `/api/gasds/claims/${gc.id}`))
    await refused('mark B small donations claim received', a.req('PATCH', `/api/gasds/claims/${gc.id}`, { status: 'received', receivedAmount: 1 }))
    await refused('B evidence download', a.req('GET', `/api/gasds/claims/${gc.id}/evidence`))
    await refused('edit a B receipt', a.req('PATCH', `/api/gasds/receipts/${gr.id}`, { slip: 'x' }))
    await refused('B receipt photo', a.req('GET', `/api/gasds/receipts/${gr.id}/photo`))
    await refused('B column matching', a.req('GET', `/api/column-mappings?charity=${B.id}&signature=${'0'.repeat(64)}`))
    await refused('change B contact email', a.req('PATCH', `/api/charities/${B.id}`, { contactEmail: 'evil@example.com' }))

    console.log('\nOnly the admin can add, delete or give logins')
    await refused('add a charity', a.req('POST', '/api/charities', { name: 'Sneaky' }))
    await refused('delete its own charity', a.req('DELETE', `/api/charities/${A.id}`))
    await refused('delete another charity', a.req('DELETE', `/api/charities/${B.id}`))
    await refused('reset B login', a.req('POST', `/api/charities/${B.id}/login`, {}))
    await refused('admin page data', a.req('GET', '/api/admin/overview'))
    await refused('send an invoice', a.req('POST', '/api/admin/invoices', { claimId: bc.id }))
    await refused('paid invoices export', a.req('GET', '/api/admin/export'))

    console.log('\nA login that is not linked to a charity sees nothing')
    await refused('claims', nolink.req('GET', '/api/claims?view=all'))
    ok('no charities listed', (await nolink.req('GET', '/api/charities')).json.charities.length === 0)

    console.log('\nNot signed in at all')
    ok('claims refused', (await anon.req('GET', '/api/claims')).status === 401)

    console.log('\nThe admin can see everything')
    ok('all claims across charities', (await admin.req('GET', '/api/claims?view=all&charity=all&pageSize=100')).json.claims.filter((c: any) => c.ref.startsWith(tag)).length === 2)
    ok('both charities listed', (await admin.req('GET', '/api/charities')).json.charities.filter((c: any) => c.name.startsWith(tag)).length === 2)
    ok("B's claim", (await admin.req('GET', `/api/claims/${bc.id}`)).status === 200)
    ok('admin page data', (await admin.req('GET', '/api/admin/overview')).status === 200)

    console.log('\nOnboarding: the admin creates a charity and its login')
    const made = await admin.req('POST', '/api/charities', { name: `${tag} C`, contactEmail: `${tag}-c@example.com`, loginEmail: `${tag}-c@example.com` })
    ok('charity and login created', made.status === 201 && !!made.json.login?.password, JSON.stringify(made.json))
    const c = new Client()
    ok('the new charity signs in with the temporary password', (await c.login(`${tag}-c@example.com`, made.json.login.password)) === 200)
    const me = await c.req('GET', '/api/auth/me')
    ok('and is told to choose its own password', me.json.mustChangePassword === true && me.json.role === 'user')
    ok('it sees only itself', (await c.req('GET', '/api/charities')).json.charities.length === 1)
    ok('a short password is refused', (await c.req('POST', '/api/account/password', { current: made.json.login.password, next: 'short' })).status === 400)
    ok('it can set its own password', (await c.req('POST', '/api/account/password', { current: made.json.login.password, next: 'My-Own-Password-1' })).status === 200)
    ok('...which clears the "must change" flag', (await c.req('GET', '/api/auth/me')).json.mustChangePassword === false)
    ok('an email that already has a login is refused', (await admin.req('POST', '/api/charities', { name: `${tag} D`, loginEmail: `${tag}-c@example.com` })).status === 409)
    const reset = await admin.req('POST', `/api/charities/${made.json.charity.id}/login`, {})
    ok('the admin can reset a login', reset.status === 200 && !!reset.json.login.password)
    const c2 = new Client()
    ok('the old password stops working', (await c2.login(`${tag}-c@example.com`, 'My-Own-Password-1')) === 401)
    ok('the new temporary one works', (await c2.login(`${tag}-c@example.com`, reset.json.login.password)) === 200)
    ok('and must be changed again', (await c2.req('GET', '/api/auth/me')).json.mustChangePassword === true)
  } finally {
    const mine = await db.select({ id: charities.id }).from(charities).where(like(charities.name, `${tag}%`))
    const ids = mine.map((m) => m.id)
    await db.delete(gasdsReceipts).where(inArray(gasdsReceipts.charityId, ids))
    await db.delete(gasdsClaims).where(inArray(gasdsClaims.charityId, ids))
    await db.delete(charities).where(inArray(charities.id, ids))
    await db.delete(users).where(like(users.email, `${tag}%`))
    void eq
  }
  console.log(failures ? `\n${failures} check(s) FAILED` : '\nAll access checks passed ✓')
  process.exit(failures ? 1 : 0)
}
main().catch((e) => { console.error(e); process.exit(1) })
