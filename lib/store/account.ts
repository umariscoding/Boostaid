'use client'

import { create } from 'zustand'
import { apiJson } from '@/components/claims/shared'

interface AccountStore {
  email: string | null
  name: string
  /** 'admin' = BoostAid's owner (sees the Admin page). */
  role: string
  /** The charity this login belongs to (null for the admin). */
  charityId: string | null
  /** First sign-in with a temporary password: must choose their own before using the app. */
  mustChangePassword: boolean
  loaded: boolean
  passwordChanged: () => void
  init: () => Promise<void>
}

let started = false

/** The signed-in person (shown in the sidebar and under Settings -> Account). */
export const useAccountStore = create<AccountStore>((set) => ({
  email: null,
  name: '',
  role: 'user',
  charityId: null,
  mustChangePassword: false,
  loaded: false,
  passwordChanged: () => set({ mustChangePassword: false }),
  init: async () => {
    if (started) return
    started = true
    try {
      const me = await apiJson<{ email: string; name: string; role: string; charityId: string | null; mustChangePassword: boolean }>('/api/auth/me')
      set({ email: me.email, name: me.name, role: me.role, charityId: me.charityId, mustChangePassword: me.mustChangePassword, loaded: true })
    } catch {
      // apiJson already redirects to /login when the session is no longer valid
    }
  },
}))
