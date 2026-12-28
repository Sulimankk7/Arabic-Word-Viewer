import type { Locale } from '../types/ui'

export function formatFileSize(bytes: number, locale: Locale): string {
  const megabytes = new Intl.NumberFormat(locale, { maximumFractionDigits: 2 })
    .format(bytes / (1024 * 1024))
  return `${megabytes} MB`
}
