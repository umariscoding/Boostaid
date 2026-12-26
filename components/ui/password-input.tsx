'use client'

import { useId, useState } from 'react'
import { Check, Circle, Eye, EyeOff } from 'lucide-react'
import { cn } from '@/lib/utils'
import { inputClass } from '@/components/ui/primitives'

interface Props extends Omit<React.InputHTMLAttributes<HTMLInputElement>, 'type' | 'className'> {
  className?: string
}

/**
 * A password field people can actually use: a show/hide eye (so a typo doesn't mean starting again), a caps-lock warning, and the
 * right autocomplete hint so password managers fill or suggest the correct thing.
 */
export function PasswordInput({ className, onKeyUp, onKeyDown, onBlur, ...props }: Props) {
  const [shown, setShown] = useState(false)
  const [caps, setCaps] = useState(false)
  const warnId = useId()
  const track = (e: React.KeyboardEvent<HTMLInputElement>) => setCaps(e.getModifierState?.('CapsLock') ?? false)
  return (
    <div>
      <div className="relative">
        <input
          {...props}
          type={shown ? 'text' : 'password'}
          autoCapitalize="none"
          autoCorrect="off"
          spellCheck={false}
          aria-describedby={cn(caps && warnId, props['aria-describedby']) || undefined}
          className={cn(inputClass, 'pr-12', className)}
          onKeyDown={(e) => { track(e); onKeyDown?.(e) }}
          onKeyUp={(e) => { track(e); onKeyUp?.(e) }}
          onBlur={(e) => { setCaps(false); onBlur?.(e) }}
        />
        <button
          type="button"
          onClick={() => setShown((v) => !v)}
          aria-pressed={shown}
          aria-label={shown ? 'Hide password' : 'Show password'}
          className="absolute right-1.5 top-1/2 grid h-9 w-9 -translate-y-1/2 cursor-pointer place-items-center rounded-full text-muted hover:bg-wash hover:text-ink"
        >
          {shown ? <EyeOff className="h-4 w-4" aria-hidden /> : <Eye className="h-4 w-4" aria-hidden />}
        </button>
      </div>
      {caps && (
        <p id={warnId} role="status" className="mt-1.5 text-sm text-warn">
          Caps Lock is on
        </p>
      )}
    </div>
  )
}

/** The rules for a new password, ticked off as they are met (so there is no guessing, and no error after pressing the button). */
export function PasswordChecks({ password, confirm }: { password: string; confirm?: string }) {
  const items: { ok: boolean; text: string }[] = [{ ok: password.length >= 10, text: 'At least 10 characters' }]
  if (confirm !== undefined) items.push({ ok: confirm.length > 0 && confirm === password, text: 'Both passwords match' })
  return (
    <ul className="space-y-1 text-sm" aria-live="polite">
      {items.map((i) => (
        <li key={i.text} className={cn('flex items-center gap-2', i.ok ? 'text-good' : 'text-muted')}>
          {i.ok ? <Check className="h-4 w-4" aria-hidden /> : <Circle className="h-3 w-3 ml-0.5 mr-0.5" aria-hidden />}
          {i.text}
        </li>
      ))}
    </ul>
  )
}
