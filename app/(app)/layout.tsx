import Sidebar from '@/components/shell/sidebar'
import CharityBootstrap from '@/components/charity/charity-bootstrap'
import MustChangePassword from '@/components/auth/must-change-password'

export default function AppLayout({ children }: { children: React.ReactNode }) {
  return (
    <>
      <CharityBootstrap />
      <MustChangePassword />
      <div className="min-h-screen bg-canvas md:flex">
        <Sidebar />
        <main className="flex-1 min-w-0 px-5 py-8 md:px-12 md:py-10">
          <div className="max-w-[1240px]">{children}</div>
        </main>
      </div>
    </>
  )
}
