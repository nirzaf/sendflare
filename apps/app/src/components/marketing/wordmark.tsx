import { cn } from '@mailysend/ui'
import { SITE_NAME } from '../../seo/site.ts'

export interface WordmarkProps {
  size?: 'sm' | 'md'
  tone?: 'paper' | 'dark'
  className?: string
}

/**
 * The logo lockup. The initial is a real character rather than an image so it
 * inherits the mono face and needs no dimensions, no second request and no
 * decorative `alt` that a screen reader has to skip.
 */
export const Wordmark = ({ size = 'md', tone = 'paper', className }: WordmarkProps) => (
  <a
    href="/"
    aria-label={`${SITE_NAME} home`}
    className={cn('flex items-center gap-2.5 no-underline', className)}
  >
    <span
      aria-hidden="true"
      className={cn(
        'grid place-items-center rounded-sm bg-accent font-mono font-bold text-white shadow-accent',
        size === 'sm' ? 'size-[26px] text-[13px]' : 'size-[27px] text-[13px]',
      )}
    >
      {SITE_NAME[0]}
    </span>
    <span
      className={cn(
        'font-display font-semibold -tracking-[0.03em]',
        size === 'sm' ? 'text-[18px]' : 'text-[17px]',
        tone === 'dark' ? 'text-paper' : 'text-ink',
      )}
    >
      {SITE_NAME}
    </span>
  </a>
)
