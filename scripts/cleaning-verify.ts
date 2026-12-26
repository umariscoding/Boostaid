/**
 * Acceptance test for the cleaning changes, using the client's test files (samples/real-layouts, all made up):
 * Donations Manager Yes/No, the LaunchGood donor report, the same donation in two files, payment status,
 * refunds/payouts, exact copies, "check this file" warnings, possible duplicates, and column matching.
 *
 *   npm run cleaning:verify
 */
import fs from 'node:fs'
import path from 'node:path'
import { buildClaim, readTables, type ClaimResult } from '../lib/giftaid'
import type { Table } from '../lib/giftaid/read'
import { guessStatusColumn, looksPaid, mapToCashBook } from '../lib/claim-flow'
import { emailForSource } from '../lib/recovery'

const DIR = path.join(__dirname, '../samples/real-layouts')
let failures = 0
const ok = (label: string, got: unknown, want: unknown) => {
  const same = typeof want === 'number' ? Math.abs(Number(got) - want) < 0.005 : got === want
  if (!same) failures++
  console.log(`  ${same ? '✓' : '✗'} ${label}: ${got}${same ? '' : `  (expected ${want})`}`)
}
const load = (...files: string[]): Table[] => files.flatMap((f) => readTables(f, new Uint8Array(fs.readFileSync(path.join(DIR, f)))))
const claimed = (r: ClaimResult) => [...r.ready, ...r.overseas]
const names = (r: ClaimResult) => claimed(r).map((x) => `${x.firstName} ${x.lastName}`)

console.log('\n1. Donations Manager: Yes / No Gift Aid column')
{
  const r = buildClaim(load('DonationsManager_TEST.csv'))
  ok('ready', r.ready.length, 6); ok('ready total', r.totals.ukDonations, 190)
  ok('overseas', r.overseas.length, 1); ok('overseas total', r.totals.overseasDonations, 20)
  ok('Gift Aid', r.totals.giftAid, 52.5)
  ok('Gift Aid = No is not claimed', names(r).includes('Daniel Hughes'), false)
  ok('company gift is not claimed', names(r).includes('Tariq Aziz'), false)
  ok('6. the repeated Hamza Rashid line counts once', names(r).filter((n) => n === 'Hamza Rashid').length, 1)
  ok('...and is reported as an exact copy', r.sheets[0].copiesSkipped, 1)
  ok('"Records cleaned" is not every row', r.totals.cleanedRows < claimed(r).length, true)
  ok('a tidy row is not counted as cleaned', claimed(r).find((x) => x.lastName === 'Khan' && x.amount === 25)?.cleaned, false)
  ok('a row with a title in the first name is counted', claimed(r).find((x) => x.lastName === 'Iqbal')?.cleaned, true)
  ok('no warnings for a normal file', r.warnings.length, 0)
  ok('USD donation goes straight to Not eligible', r.ineligible.find((x) => x.name === 'Sarah Ahmed')?.reason, 'Not in GBP – not claimed')
  ok('...and is NOT held back for review (so never emailed)', r.review.some((x) => x.lastName === 'Ahmed'), false)
  ok('held back for review is now 5 (was 6)', r.review.length, 5)
}

console.log('\n2 and 4. LaunchGood donor report: Status = Charged counts, chargebacks do not')
{
  const r = buildClaim(load('LaunchGood_DonorReport_TEST.xlsx'))
  ok('ready', r.ready.length, 7); ok('ready total', r.totals.ukDonations, 212)
  ok('overseas total', r.totals.overseasDonations, 20); ok('Gift Aid', r.totals.giftAid, 58)
  ok('the chargeback row is NOT claimed', names(r).includes('Adam Patel'), false)
  ok('...and says why', r.ineligible.find((x) => x.name === 'Adam Patel')?.reason, 'Status Chargeback')
  ok('surname taken from the billing name (Layla)', names(r).some((n) => n.startsWith('Layla ')), true)
}

console.log('\n5. LaunchGood payout report: refunds, payouts, reserve lines')
{
  const r = buildClaim(load('LaunchGood_Payout_TEST.xlsx'))
  ok('ready', r.ready.length, 6); ok('ready total', r.totals.ukDonations, 150)
  ok('refunded donation is not claimed', names(r).includes('Faisal Karim'), false)
  ok('refund line, payout and reserve are not claimed', r.ineligible.length, 4)
}

console.log('\n3. The same donation in two files is counted once')
for (const order of [['LaunchGood_DonorReport_TEST.xlsx', 'LaunchGood_Payout_TEST.xlsx'], ['LaunchGood_Payout_TEST.xlsx', 'LaunchGood_DonorReport_TEST.xlsx']]) {
  const r = buildClaim(load(...order))
  console.log(`  (${order[0].replace('LaunchGood_', '').replace('_TEST.xlsx', '')} first)`)
  ok('ready', r.ready.length, 8); ok('ready total (not £427 twice)', r.totals.ukDonations, 232)
  ok('overseas total', r.totals.overseasDonations, 20); ok('Gift Aid (not £95.50)', r.totals.giftAid, 63)
  ok('the 5 shared donations are reported', r.sheets.reduce((a, x) => a + x.sameInOtherFile, 0), 5)
  ok('Amina Khan (25 and 30) still both there once each', names(r).filter((n) => n === 'Amina Khan').length, 2)
  ok('the charged-back donation stays out', names(r).includes('Adam Patel'), false)
}

console.log('\n4. A wrong or odd file gets a clear "check this file" message')
{
  const t = load('DonationsManager_TEST.csv')
  const gi = t[0].rows[0].findIndex((h) => String(h).startsWith('Gift Aid Amount'))
  const noGiftAid: Table[] = [{ ...t[0], rows: t[0].rows.map((r, i) => (i === 0 ? r : r.map((v, c) => (c === gi ? 'No' : v)))) }]
  const r = buildClaim(noGiftAid)
  ok('no Gift Aid anywhere: a warning shows', r.warnings.length, 1)
  ok('...and names the cause', /15 of its 16 rows have no Gift Aid declaration.*Gift Aid column/.test(r.warnings[0]?.message ?? ''), true)
  const header = buildClaim([{ ...t[0], rows: [t[0].rows[0]] }])
  ok('a file with no rows: a warning shows', header.warnings.length, 1)
  const payoutOnly = buildClaim([{ ...load('LaunchGood_Payout_TEST.xlsx')[0], rows: load('LaunchGood_Payout_TEST.xlsx')[0].rows.filter((row, i) => i === 0 || /refund|payout|reserve|^$/i.test(String(row[6] ?? '')) || row[6] === null) }])
  ok('every row left out: a warning shows', payoutOnly.warnings.length, 1)
}

console.log('\n3b. No donation number: same name + date + amount is flagged, never removed')
{
  const heads = ['Title', 'First name', 'Last name', 'House name or number', 'Postcode', 'Donation date', 'Amount', 'Receipt note']
  const row = (n: string) => ['Mr', 'Adam', 'Hussain', '12', 'LS8 2HP', '2026-05-01', 25, n]
  const r = buildClaim([{ fileName: 'cash.csv', sheetName: 'CSV', rows: [heads, row('a'), row('b'), ['Ms', 'Sara', 'Ali', '5', 'LS8 2HP', '2026-05-02', 25, 'c']] }])
  ok('flagged as a possible duplicate', r.possibleDuplicates.length, 1)
  ok('...it says how many times', r.possibleDuplicates[0]?.count, 2)
  ok('...and nothing is removed', r.ready.length, 3)
  const withIds = buildClaim(load('LaunchGood_DonorReport_TEST.xlsx'))
  ok('rows that have donation numbers are never flagged this way', withIds.possibleDuplicates.length, 0)
}

console.log('\n5b and 6. Columns we do not recognise: payment status, email, remembered matching')
{
  const heads = ['Ref', 'Forename', 'Surname', 'Email', 'Street', 'Postcode', 'Paid on', 'Value', 'Gift Aid?', 'Payment status']
  const rows = [
    ['1', 'Amina', 'Khan', 'amina@x.example', '14 Cedar Road', 'E7 9AB', '2026-05-01', 25, 'Yes', 'Succeeded'],
    ['2', 'Omar', 'Farooq', 'omar@x.example', '22 Elm Street', 'B11 2QT', '2026-05-02', 10, 'Yes', 'Failed'],
    ['3', 'Sana', 'Iqbal', 'sana@x.example', '7 Park Avenue', 'LS8 2HP', '2026-05-03', 50, 'Yes', 'Refunded'],
    ['4', 'Zainab', 'Choudhury', 'zainab@x.example', '18 Mill Lane', 'BD7 1HD', '2026-05-04', 15, 'Yes', 'Pending'],
    ['5', 'Hana', 'Qureshi', 'hana@x.example', '95 Victoria Street', 'LS2 7HU', '2026-05-05', 30, 'No', 'Succeeded'],
  ]
  const t: Table = { fileName: 'new-platform.csv', sheetName: 'CSV', rows: [heads, ...rows] }
  ok('the layout is not recognised', buildClaim([t]).sheets[0].platform.startsWith('Unknown layout'), true)
  ok('the status column is found', guessStatusColumn(heads), 'Payment status')
  ok('a Gift Aid status column is never taken for payment status', guessStatusColumn(['Gift Aid Status', 'Amount']), null)
  ok('"Succeeded", "Paid", "Charged" count as paid', ['Succeeded', 'Paid', 'Charged', 'Completed'].every(looksPaid), true)
  ok('"Failed", "Refunded", "Pending", "Chargeback" do not', ['Failed', 'Refunded', 'Pending', 'Chargeback', 'Cancelled'].some(looksPaid), false)
  const mapping = { 'First Name': 'Forename', 'Last Name': 'Surname', Email: 'Email', Address: ['Street'], Postcode: 'Postcode', Date: 'Paid on', Amount: 'Value', 'Gift Aid': 'Gift Aid?' }
  const mapped = mapToCashBook(t, mapping, { column: 'Gift Aid?', valuesToKeep: ['Yes'] }, { column: 'Payment status', valuesToKeep: ['Succeeded'] })
  const r = buildClaim([mapped])
  ok('only the completed payment is claimed (not failed, refunded, pending, no Gift Aid)', names(r).join(','), 'Amina Khan')
  const noStatus = buildClaim([mapToCashBook(t, mapping, { column: 'Gift Aid?', valuesToKeep: ['Yes'] })])
  ok('without the status step, failed and refunded would be claimed', claimed(noStatus).length, 4)
  ok("the donor's email is kept for recovery emails", emailForSource([mapped], 'new-platform.csv:CSV (mapped)!2'), 'amina@x.example')
}

console.log(failures ? `\n${failures} check(s) FAILED` : '\nAll cleaning checks passed ✓')
process.exit(failures ? 1 : 0)
