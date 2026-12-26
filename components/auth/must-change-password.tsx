'use client'

import { useState } from 'react'
import { Loader2 } from 'lucide-react'
import { Button } from '@/components/ui/button'
import { labelClass } from '@/components/ui/primitives'
import { PasswordChecks, PasswordInput } from '@/components/ui/password-input'
import { apiJson } from '@/components/claims/shared'
import { useAccountStore } from '@/lib/store/account'

/**
 * Shown over the whole app on a first sign-in with a temporary password (a new charity login, or one the admin reset).
 * The person must choose their own password before they can use anything.
 */
export default function MustChangePassword() {
  const must = useAccountStore((s) => s.mustChangePassword)
  const email = useAccountStore((s) => s.email)
  const done = useAccountStore((s) => s.passwordChanged)
  const [current, setCurrent] = useState('')
  const [next, setNext] = useState('')
  const [again, setAgain] = useState('')
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState<string | null>(null)
  if (!must) return null

  const submit = async (e: React.FormEvent) => {
    e.preventDefault()
    setError(null)
    if (next !== again) return setError('The two new passwords do not match.')
    setBusy(true)
    try {
      await apiJson('/api/account/password', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ current, next }) })
      done()
    } catch (err) {
      setError((err as Error).message)
    } finally {
      setBusy(false)
    }
  }

  return (
    <div className="fixed inset-0 z-[60] flex items-center justify-center overflow-y-auto bg-canvas p-4">
      <form onSubmit={submit} className="w-full max-w-md space-y-4 rounded-2xl border border-line bg-white p-6 shadow-xl sm:p-8">
        <h1 className="font-display text-2xl font-semibold text-ink">Choose your own password</h1>
        <p className="text-muted">You signed in with a temporary password{email ? ` (${email})` : ''}. Pick a new one to carry on. At least 10 characters.</p>
        <div>
          <label className={labelClass} htmlFor="mc-current">Temporary password</label>
          <PasswordInput id="mc-current" autoComplete="current-password" value={current} onChange={(e) => setCurrent(e.target.value)} required autoFocus />
        </div>
        <div>
          <label className={labelClass} htmlFor="mc-next">New password</label>
          <PasswordInput id="mc-next" autoComplete="new-password" value={next} onChange={(e) => setNext(e.target.value)} required />
        </div>
        <div>
          <label className={labelClass} htmlFor="mc-again">New password again</label>
          <PasswordInput id="mc-again" autoComplete="new-password" value={again} onChange={(e) => setAgain(e.target.value)} required />
        </div>
        <PasswordChecks password={next} confirm={again} />
        {error && <div role="alert" className="rounded-xl border border-bad-line bg-bad-soft px-4 py-3 text-sm font-medium text-bad">{error}</div>}
        <Button type="submit" variant="dark" size="lg" className="w-full" disabled={busy || !current || next.length < 10 || next !== again}>
          {busy && <Loader2 className="h-4 w-4 animate-spin" />} Save and continue
        </Button>
      </form>
    </div>
  )
}
