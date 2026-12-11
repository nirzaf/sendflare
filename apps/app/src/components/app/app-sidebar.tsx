import { cn, Kbd } from '@mailysend/ui'
import { Link, useRouterState } from '@tanstack/react-router'
import { NAV } from './nav.ts'

/**
 * The primary navigation landmark. Rendered as `nav > ul > li > a` so a screen
 * reader can list it and skip it; the active item carries `aria-current`
 * rather than only a background colour.
 */
export const AppSidebar = ({ onNavigate }: { onNavigate?: () => void }) => {
  const { pathname, search } = useRouterState({ select: (state) => state.location })

  const isActive = (item: (typeof NAV)[number]['items'][number]): boolean => {
    const { to } = item
    if (to === '/app/settings') {
      return (
        pathname === to &&
        (item.search ? search.section === 'provider' : search.section !== 'provider')
      )
    }
    if (to === '/app/logs' && pathname.startsWith('/app/emails/')) return true
    return to === '/app'
      ? pathname === '/app' || pathname === '/app/'
      : pathname === to || pathname.startsWith(`${to}/`)
  }

  return (
    <nav
      aria-label="Dashboard"
      className="flex min-h-0 flex-1 flex-col gap-3 overflow-y-auto px-3 py-4"
    >
      {NAV.map((group) => {
        const list = (
          <ul key={group.label} className="m-0 flex list-none flex-col gap-0.5 p-0">
            {group.items.map((item) => {
              const active = isActive(item)
              return (
                <li key={item.label}>
                  <Link
                    to={item.to}
                    search={item.search}
                    activeOptions={
                      item.to === '/app' || (item.to === '/app/settings' && !item.search)
                        ? { exact: true }
                        : undefined
                    }
                    onClick={onNavigate}
                    aria-current={active ? 'page' : undefined}
                    className={cn(
                      'group flex items-center gap-2.5 rounded-md px-2.5 py-2 text-[14px]',
                      'transition-colors duration-[0.18s]',
                      active
                        ? 'bg-tint font-semibold text-ink'
                        : 'text-muted hover:bg-tint hover:text-ink',
                    )}
                  >
                    <item.icon
                      className={cn('size-4 shrink-0', active ? 'text-accent' : 'text-muted-2')}
                    />
                    <span className="min-w-0 flex-1 truncate">{item.label}</span>
                    {item.chord ? (
                      <Kbd
                        aria-hidden="true"
                        keys={['G', item.chord.toUpperCase()]}
                        className="opacity-0 transition-opacity duration-[0.18s] group-hover:opacity-100 group-focus-visible:opacity-100"
                      />
                    ) : null}
                  </Link>
                </li>
              )
            })}
          </ul>
        )
        return group.collapsed ? (
          <details key={group.label} open={group.items.some(isActive) || undefined}>
            <summary className="cursor-pointer px-2.5 py-2 text-sm font-medium text-muted">
              {group.label}
            </summary>
            {list}
          </details>
        ) : (
          <div key={group.label}>{list}</div>
        )
      })}
    </nav>
  )
}
