'use client'

import { useEffect, useState } from 'react'
import { AlertTriangle, Loader2, Plus, Trash2 } from 'lucide-react'
import { Button } from '@/components/ui/button'
import { Card, PageHeader, inputClass, labelClass, th, thr, td, tdr } from '@/components/ui/primitives'
import { Dialog } from '@/components/ui/dialog'
import { PasswordChecks, PasswordInput } from '@/components/ui/password-input'
import { TableSkeleton } from '@/components/ui/skeleton'
import { apiJson, fmtDay, gbp } from '@/components/claims/shared'
import { useCharity, type CharityInfo } from '@/lib/store/charity'
import { useAccountStore } from '@/lib/store/account'

function AccountCard() {
  const email = useAccountStore((s) => s.email)
  const [current, setCurrent] = useState('')
  const [next, setNext] = useState('')
  const [again, setAgain] = useState('')
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState<string | null>(null)
  const [done, setDone] = useState(false)

  const submit = async (e: React.FormEvent) => {
    e.preventDefault()
    setError(null)
    setDone(false)
    if (next !== again) {
      setError('The two new passwords do not match.')
      return
    }
    setBusy(true)
    try {
      await apiJson('/api/account/password', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ current, next }),
      })
      setCurrent('')
      setNext('')
      setAgain('')
      setDone(true)
    } catch (err) {
      setError((err as Error).message)
    } finally {
      setBusy(false)
    }
  }

  return (
    <Card className="overflow-hidden">
      <div className="p-6">
        <h2 className="font-display text-2xl font-semibold text-ink">Account</h2>
        <p className="mt-1 text-muted">
          Signed in as <span className="text-ink">{email ?? '...'}</span>. Change your password here.
        </p>
        <form onSubmit={submit} className="mt-5 grid max-w-xl gap-4">
          <div>
            <label className={labelClass} htmlFor="pw-current">Current password</label>
            <PasswordInput id="pw-current" autoComplete="current-password" value={current} onChange={(e) => setCurrent(e.target.value)} />
          </div>
          <div>
            <label className={labelClass} htmlFor="pw-new">New password</label>
            <PasswordInput id="pw-new" autoComplete="new-password" value={next} onChange={(e) => setNext(e.target.value)} />
          </div>
          <div>
            <label className={labelClass} htmlFor="pw-again">New password again</label>
            <PasswordInput id="pw-again" autoComplete="new-password" value={again} onChange={(e) => setAgain(e.target.value)} />
          </div>
          {(next || again) && <PasswordChecks password={next} confirm={again} />}
          {error && <div role="alert" className="rounded-xl border border-bad/20 bg-bad-soft px-4 py-3 text-sm text-bad">{error}</div>}
          {done && <div role="status" className="rounded-xl border border-good/20 bg-good-soft px-4 py-3 text-sm text-good">Password changed.</div>}
          <div>
            <Button type="submit" disabled={busy || !current || next.length < 10 || next !== again}>
              {busy && <Loader2 className="h-4 w-4 animate-spin" />} Change password
            </Button>
          </div>
        </form>
      </div>
    </Card>
  )
}

export default function SettingsPage() {
  const { charities, loaded, selectedId, select, refresh } = useCharity()
  const [name, setName] = useState('')
  const admin = useAccountStore((st) => st.role) === 'admin'
  const [contact, setContact] = useState('')
  const [loginEmail, setLoginEmail] = useState('')
  const [emailThem, setEmailThem] = useState(true)
  const [creds, setCreds] = useState<Creds | null>(null) // a temporary password, shown once
  const [loginBusy, setLoginBusy] = useState<string | null>(null)
  const [adding, setAdding] = useState(false)
  const [error, setError] = useState<string | null>(null)
  const [notice, setNotice] = useState<string | null>(null)
  const [toDelete, setToDelete] = useState<CharityInfo | null>(null)
  const [understood, setUnderstood] = useState(false)
  const [deleting, setDeleting] = useState(false)

  // Counts can be stale (uploads happen on another page), so refresh when this page opens
  useEffect(() => {
    refresh().catch(() => {})
  }, [refresh])

  // Keep the dialog's numbers current if the list refreshes while it is open
  const target = toDelete ? charities.find((c) => c.id === toDelete.id) ?? toDelete : null
  const hasRecords = !!target && (target.claimCount > 0 || target.donationCount > 0)

  const add = async (e: React.FormEvent) => {
    e.preventDefault()
    setError(null)
    setNotice(null)
    setAdding(true)
    try {
      const { charity, login } = await apiJson<{ charity: CharityInfo; login: { email: string; password: string; emailed: boolean } | null }>('/api/charities', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ name, contactEmail: contact, loginEmail: loginEmail || contact, emailLogin: emailThem }),
      })
      await refresh()
      // The first charity (or any new one) becomes the one you're working in
      select(charity.id)
      setName('')
      setContact('')
      setLoginEmail('')
      if (login) setCreds({ charity: charity.name, ...login })
      setNotice(`Added ${charity.name}. It's now selected in the sidebar.`)
    } catch (err) {
      setError((err as Error).message)
    } finally {
      setAdding(false)
    }
  }

  const resetLogin = async (c: CharityInfo) => {
    setError(null)
    setLoginBusy(c.id)
    try {
      const { login } = await apiJson<{ login: { email: string; password: string; emailed: boolean } }>(`/api/charities/${c.id}/login`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ email: c.login?.email ?? (c.contactEmail || undefined), emailLogin: emailThem }),
      })
      await refresh()
      setCreds({ charity: c.name, ...login })
    } catch (err) {
      setError((err as Error).message)
    } finally {
      setLoginBusy(null)
    }
  }

  const openDelete = (c: CharityInfo) => {
    setError(null)
    setNotice(null)
    setUnderstood(false)
    setToDelete(c)
    refresh().catch(() => {})
  }

  const confirmDelete = async () => {
    if (!target) return
    setDeleting(true)
    try {
      const res = await apiJson<{ deleted: { name: string; claims: number; donations: number } }>(`/api/charities/${target.id}`, { method: 'DELETE' })
      if (selectedId === target.id) select('all')
      await refresh()
      setToDelete(null)
      const { name: n, claims, donations } = res.deleted
      setNotice(
        claims || donations
          ? `Deleted ${n} along with ${claims.toLocaleString()} claim${claims === 1 ? '' : 's'} and ${donations.toLocaleString()} donation${donations === 1 ? '' : 's'}.`
          : `Deleted ${n}.`
      )
    } catch (err) {
      setError((err as Error).message)
      setToDelete(null)
    } finally {
      setDeleting(false)
    }
  }

  return (
    <>
      <PageHeader title="Settings" subtitle={admin ? 'Add charities and their logins, and see how each one is getting on.' : 'Your charity and your account.'} />

      <Card className="overflow-hidden">
        <div className="p-6 border-b border-line">
          <h2 className="font-display text-2xl font-semibold text-ink">{admin ? 'Charities and their logins' : 'Your charity'}</h2>
          <p className="text-muted mt-1">
            Each upload, claim and donor belongs to one charity. Use the sidebar to switch between them or view all together.
          </p>

          {admin && (
            <form onSubmit={add} className="mt-5 space-y-4">
              <div className="grid gap-3 md:grid-cols-3">
                <div>
                  <label className={labelClass} htmlFor="charity-name">Charity name</label>
                  <input id="charity-name" className={inputClass} value={name} onChange={(e) => setName(e.target.value)} placeholder="e.g. Example Community Trust" maxLength={100} autoComplete="off" />
                </div>
                <div>
                  <label className={labelClass} htmlFor="charity-contact">Charity email</label>
                  <input id="charity-contact" type="email" className={inputClass} value={contact} onChange={(e) => setContact(e.target.value)} placeholder="info@charity.org" maxLength={200} autoComplete="off" />
                </div>
                <div>
                  <label className={labelClass} htmlFor="charity-login">Login email <span className="font-normal text-muted">(if different)</span></label>
                  <input id="charity-login" type="email" className={inputClass} value={loginEmail} onChange={(e) => setLoginEmail(e.target.value)} placeholder={contact || 'same as the charity email'} maxLength={200} autoComplete="off" />
                </div>
              </div>
              <div className="flex flex-wrap items-center gap-4">
                <Button type="submit" disabled={adding || !name.trim()}>
                  {adding ? <Loader2 className="w-4 h-4 animate-spin" /> : <Plus className="w-4 h-4" />}
                  Add charity{contact || loginEmail ? ' and create login' : ''}
                </Button>
                <label className="flex cursor-pointer items-center gap-2 text-sm text-ink">
                  <input type="checkbox" className="h-4 w-4" checked={emailThem} onChange={(e) => setEmailThem(e.target.checked)} /> Email them their login
                </label>
              </div>
              <p className="text-sm text-muted">The login gets a temporary password. You’ll see it once, and they must choose their own when they first sign in. Each charity login only ever sees its own charity.</p>
            </form>
          )}

          {error && <div className="mt-4 rounded-xl border border-bad/20 bg-bad-soft px-4 py-3 text-sm text-bad">{error}</div>}
          {notice && <div className="mt-4 rounded-xl border border-good/20 bg-good-soft px-4 py-3 text-sm text-good">{notice}</div>}
          {creds && <CredentialsPanel creds={creds} onClose={() => setCreds(null)} />}
        </div>

        {!loaded ? (
          <TableSkeleton
            columns={[
              { label: 'Charity' },
              { label: 'Claims', right: true },
              { label: 'Donations', right: true },
              { label: 'Donated', right: true },
              { label: 'Added' },
              { label: '', skeleton: true },
            ]}
            rows={3}
          />
        ) : charities.length === 0 ? (
          <div className="px-6 py-14 text-center">
            <div className="font-display text-xl font-semibold text-ink">No charities yet</div>
            <p className="text-muted mt-1">Add your first charity above to start uploading donations.</p>
          </div>
        ) : (
          <div role="region" aria-label="Charities" tabIndex={0} className="overflow-x-auto">
            <table className="w-full text-base">
              <thead>
                <tr className="border-b border-line">
                  <th className={th}>Charity</th>
                  <th className={th}>Contact email</th>
                  <th className={th}>Address for invoices</th>
                  {admin && <th className={th}>Login</th>}
                  <th className={thr}>Claims</th>
                  <th className={thr}>Donations</th>
                  <th className={thr}>Donated</th>
                  <th className={th}>Added</th>
                  <th className={th} />
                </tr>
              </thead>
              <tbody>
                {charities.map((c) => (
                  <tr key={c.id} className="border-b border-line-soft last:border-0">
                    <td className={`${td} min-w-[150px] font-medium text-ink`}>{c.name}</td>
                    <td className={td}><ContactEmail charity={c} onSaved={refresh} /></td>
                    <td className={td}><ContactAddress charity={c} onSaved={refresh} /></td>
                    {admin && (
                      <td className={td}>
                        {c.login ? (
                          <div className="text-sm">
                            <div className="text-ink">{c.login.email}</div>
                            <div className={c.login.lastLoginAt ? 'text-muted' : 'text-warn'}>{c.login.lastLoginAt ? `Last signed in ${fmtDay(c.login.lastLoginAt)}` : 'Not signed in yet'}{c.login.mustChangePassword && c.login.lastLoginAt ? ' · still on the temporary password' : ''}</div>
                          </div>
                        ) : (
                          <span className="text-sm text-muted">No login yet</span>
                        )}
                        <Button size="sm" variant="outline" className="mt-1.5" disabled={loginBusy === c.id || (!c.login && !c.contactEmail)} title={!c.login && !c.contactEmail ? 'Add the charity email first' : undefined} onClick={() => resetLogin(c)}>
                          {loginBusy === c.id && <Loader2 className="h-3.5 w-3.5 animate-spin" />} {c.login ? 'Reset login' : 'Create login'}
                        </Button>
                      </td>
                    )}
                    <td className={`${tdr} text-ink`}>{c.claimCount.toLocaleString()}</td>
                    <td className={`${tdr} text-ink`}>{c.donationCount.toLocaleString()}</td>
                    <td className={`${tdr} text-ink`}>{gbp(c.donated)}</td>
                    <td className={`${td} text-ink whitespace-nowrap`}>{fmtDay(c.createdAt)}</td>
                    <td className={`${td} text-right`}>
                      {admin && (
                        <Button variant="danger" size="sm" onClick={() => openDelete(c)}>
                          <Trash2 className="w-4 h-4" /> Delete
                        </Button>
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </Card>

      <AccountCard />

      <Dialog open={!!target} onClose={() => !deleting && setToDelete(null)}>
        {target && (
          <>
            <div className="flex items-start gap-4">
              <div className="flex h-11 w-11 shrink-0 items-center justify-center rounded-full bg-bad-soft">
                <AlertTriangle className="h-5 w-5 text-bad" />
              </div>
              <div>
                <h2 className="font-display text-xl font-semibold text-ink">Delete {target.name}?</h2>
                {hasRecords ? (
                  <>
                    <p className="mt-2 text-ink">
                      This charity has <strong className="font-medium">{target.claimCount.toLocaleString()} claim{target.claimCount === 1 ? '' : 's'}</strong>{' '}
                      and <strong className="font-medium">{target.donationCount.toLocaleString()} donation{target.donationCount === 1 ? '' : 's'}</strong>{' '}
                      ({gbp(target.donated)} donated).
                    </p>
                    <p className="mt-2 rounded-xl bg-bad-soft px-4 py-3 text-bad">
                      If you delete this charity, all of its records will also be deleted: its uploads, claims, donors and status history.
                      This can&apos;t be undone.
                    </p>
                    <label className="mt-4 flex cursor-pointer items-start gap-3 text-ink">
                      <input
                        type="checkbox"
                        checked={understood}
                        onChange={(e) => setUnderstood(e.target.checked)}
                        className="mt-1 h-4 w-4 accent-[#9a2b1d]"
                      />
                      <span>I understand these records will be permanently deleted.</span>
                    </label>
                  </>
                ) : (
                  <p className="mt-2 text-muted">This charity has no records, so nothing else will be removed.</p>
                )}
              </div>
            </div>
            <div className="mt-6 flex justify-end gap-3">
              <Button variant="outline" onClick={() => setToDelete(null)} disabled={deleting}>
                Cancel
              </Button>
              <Button
                onClick={confirmDelete}
                disabled={deleting || (hasRecords && !understood)}
                className="bg-bad text-white hover:bg-[#832316]"
              >
                {deleting && <Loader2 className="w-4 h-4 animate-spin" />}
                {hasRecords ? 'Delete charity and records' : 'Delete charity'}
              </Button>
            </div>
          </>
        )}
      </Dialog>
    </>
  )
}

/** The charity's own email. Donors' replies go here, and BoostAid's invoices are sent here. Saves when you leave the box. */
function ContactEmail({ charity, onSaved }: { charity: CharityInfo; onSaved: () => Promise<unknown> }) {
  const [value, setValue] = useState(charity.contactEmail)
  const [state, setState] = useState<'idle' | 'saving' | 'saved' | string>('idle')
  const save = async () => {
    const v = value.trim()
    if (v === charity.contactEmail) return
    setState('saving')
    try {
      await apiJson(`/api/charities/${charity.id}`, { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ contactEmail: v }) })
      await onSaved()
      setState('saved')
      setTimeout(() => setState('idle'), 2000)
    } catch (e) {
      setState((e as Error).message)
    }
  }
  return (
    <div>
      <input
        aria-label={`Contact email for ${charity.name}`}
        className={`${inputClass} h-10 min-w-[190px]`}
        type="email"
        value={value}
        placeholder="e.g. info@charity.org"
        onChange={(e) => setValue(e.target.value)}
        onBlur={save}
        maxLength={200}
      />
      {state !== 'idle' && <div className={`mt-1 text-xs ${state === 'saved' || state === 'saving' ? 'text-muted' : 'text-bad'}`}>{state === 'saving' ? 'Saving…' : state === 'saved' ? 'Saved' : state}</div>}
    </div>
  )
}

/** The charity's postal address, as printed under its name on BoostAid's invoices. Saves when you leave the box. */
function ContactAddress({ charity, onSaved }: { charity: CharityInfo; onSaved: () => Promise<unknown> }) {
  const [value, setValue] = useState(charity.address)
  const [state, setState] = useState<'idle' | 'saving' | 'saved' | string>('idle')
  const save = async () => {
    if (value.trim() === charity.address.trim()) return
    setState('saving')
    try {
      await apiJson(`/api/charities/${charity.id}`, { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ address: value }) })
      await onSaved()
      setState('saved')
      setTimeout(() => setState('idle'), 2000)
    } catch (e) {
      setState((e as Error).message)
    }
  }
  return (
    <div>
      <textarea
        aria-label={`Address for invoices: ${charity.name}`}
        className={`${inputClass.replace('h-11', '').replace('w-full', 'w-44')} py-2 leading-snug`}
        rows={2}
        value={value}
        placeholder={'Street\nTown, postcode'}
        onChange={(e) => setValue(e.target.value)}
        onBlur={save}
        maxLength={320}
      />
      {state !== 'idle' && <div className={`mt-1 text-xs ${state === 'saved' || state === 'saving' ? 'text-muted' : 'text-bad'}`}>{state === 'saving' ? 'Saving…' : state === 'saved' ? 'Saved' : state}</div>}
    </div>
  )
}

interface Creds { charity: string; email: string; password: string; emailed: boolean }

/** A new or reset login. The temporary password is shown once, here: only a hash is kept. */
function CredentialsPanel({ creds, onClose }: { creds: Creds; onClose: () => void }) {
  const [copied, setCopied] = useState(false)
  const text = `BoostAid login for ${creds.charity}\nEmail: ${creds.email}\nTemporary password: ${creds.password}\nSign in at ${typeof window !== 'undefined' ? window.location.origin : ''}/login`
  return (
    <div className="mt-4 rounded-2xl border border-brand/30 bg-brand-soft/50 p-5">
      <div className="font-display text-lg font-semibold text-ink">Login for {creds.charity}</div>
      <dl className="mt-3 grid max-w-lg grid-cols-[auto_1fr] gap-x-6 gap-y-1.5 text-base">
        <dt className="text-muted">Email</dt><dd className="font-semibold text-ink">{creds.email}</dd>
        <dt className="text-muted">Temporary password</dt><dd className="font-mono font-semibold tracking-wide text-ink">{creds.password}</dd>
      </dl>
      <p className="mt-3 text-sm text-ink">
        {creds.emailed ? 'We emailed these details to them. ' : 'It has not been emailed (no email service connected, or you chose not to). '}
        This is the only time you’ll see the password. They’ll be asked to choose their own when they first sign in.
      </p>
      <div className="mt-3 flex gap-3">
        <Button size="sm" variant="dark" onClick={() => navigator.clipboard.writeText(text).then(() => { setCopied(true); setTimeout(() => setCopied(false), 2000) }, () => {})}>{copied ? 'Copied' : 'Copy login details'}</Button>
        <Button size="sm" variant="outline" onClick={onClose}>Done</Button>
      </div>
    </div>
  )
}
