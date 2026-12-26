import { CheckCircle2, Clock, XCircle } from 'lucide-react'
import { cn } from '@/lib/utils'

export type StatusGroup = 'in' | 'wait' | 'out'

const ICON = { in: CheckCircle2, wait: Clock, out: XCircle } as const
const COLOUR = { in: 'text-good', wait: 'text-warn', out: 'text-muted' } as const

/** Included / waiting / not included, as a real icon (never an emoji, which looks different on every device). */
export function StatusIcon({ group, className }: { group: StatusGroup; className?: string }) {
  const Icon = ICON[group]
  return <Icon aria-hidden className={cn('h-4 w-4 shrink-0', COLOUR[group], className)} />
}
