export const trackChangeMarkerPattern = /AWVTCREV(START|END)(\d+)END/g

export function trackChangeStartMarker(order: number): string {
  return `AWVTCREVSTART${order}END`
}

export function trackChangeEndMarker(order: number): string {
  return `AWVTCREVEND${order}END`
}
