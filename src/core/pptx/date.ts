/**
 * Automatic dates on slides (`a:fld` of type datetime1 to datetime13). The file holds the text its last program left;
 * the slide shows the date it is shown on. So what is saved, and what the copies of a shared presentation compare,
 * does not depend on when or where a file is opened.
 */

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']

/** a date in one of PowerPoint's 13 date / time formats (US English) */
export function dateText(format: number, d: Date): string {
  const M = d.getMonth() + 1
  const D = d.getDate()
  const Y = d.getFullYear()
  const yy = String(Y).slice(2)
  const p2 = (n: number) => String(n).padStart(2, '0')
  const H = d.getHours()
  const h = H % 12 || 12
  const ap = H < 12 ? 'AM' : 'PM'
  const mm = p2(d.getMinutes())
  const ss = p2(d.getSeconds())
  const month = MONTHS[M - 1]
  switch (format) {
    case 1:
      return `${DAYS[d.getDay()]}, ${month} ${p2(D)}, ${Y}`
    case 2:
      return `${D} ${month} ${Y}`
    case 3:
      return `${month} ${D}, ${Y}`
    case 4:
      return `${D}-${month.slice(0, 3)}-${yy}`
    case 5:
      return `${month} ${yy}`
    case 6:
      return `${month.slice(0, 3)}-${yy}`
    case 7:
      return `${M}/${D}/${Y} ${h}:${mm} ${ap}`
    case 8:
      return `${M}/${D}/${Y} ${h}:${mm}:${ss} ${ap}`
    case 9:
      return `${H}:${mm}`
    case 10:
      return `${H}:${mm}:${ss}`
    case 11:
      return `${h}:${mm} ${ap}`
    case 12:
      return `${h}:${mm}:${ss} ${ap}`
    default:
      return `${M}/${D}/${Y}`
  }
}

/**
 * What an automatic date field shows at `now`, in the language its run names; undefined for another field, a run
 * that names none, and a format whose words are not known in that language (the text in the file is shown then).
 */
export function dateFieldText(type: string | undefined, lang: string | undefined, now: Date): string | undefined {
  const format = Number(/^datetime(\d{1,2})$/.exec(type ?? '')?.[1] ?? 0) - 1
  if (format < 0 || format > 12 || !lang) return undefined
  if (/^en(-US)?$/i.test(lang)) return dateText(format, now)
  if (format) return undefined
  try {
    // (`Intl` writes a language it does not know in the machine's own)
    if (!Intl.DateTimeFormat.supportedLocalesOf(lang).length) return undefined
    // (by its parts: `now` may be read in a time zone of its own, see `inTimeZone`)
    return new Intl.DateTimeFormat(lang, { year: 'numeric', month: '2-digit', day: '2-digit', timeZone: 'UTC' }).format(Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()))
  } catch {
    return undefined
  }
}
