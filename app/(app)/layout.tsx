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
        <main className="flex-1 min-w-0 px-4 py-6 sm:px-6 md:px-10 md:py-10 xl:px-14">
          {/* Centred, and it grows with the screen. One gap between every block on every page (pages add no margins of their own). */}
          <div className="mx-auto flex w-full max-w-[92rem] flex-col gap-6 [&>*]:min-w-0">{children}</div>
        </main>
      </div>
    </>
  )
}
