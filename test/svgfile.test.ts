import { describe, expect, test } from 'bun:test'
import { isSvg, svgImage } from '../src/core/svgfile'

describe('the root element of an SVG file', () => {
  test('a prolog comment that holds <svg> does not hide the root', () => {
    const comment = '<?xml version="1.0"?>\n<!-- old: <svg xmlns="http://www.w3.org/2000/svg" width="24" height="24"></svg> -->\n'
    const withViewBox = svgImage(comment + '<svg viewBox="0 0 100 50"></svg>')
    expect([withViewBox.w, withViewBox.h]).toEqual([100, 50])
    expect(withViewBox.svg).toBe(comment + '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 50"></svg>')
    const withSize = svgImage(comment + '<svg width="10" height="10"></svg>')
    expect([withSize.w, withSize.h]).toEqual([10, 10])
    expect(withSize.svg).toBe(comment + '<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"></svg>')
  })

  test('the root is found after every prolog that XML allows', () => {
    const old = '<!-- old: <svg width="24" height="24"></svg> -->\n'
    const illustrator = `<?xml version="1.0" encoding="utf-8"?>
<!-- Generator: Adobe Illustrator 16.0.0 -->
<!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "http://www.w3.org/Graphics/SVG/1.1/DTD/svg11.dtd" [
  <!-- it's > ] -->
  <?note it's > ] ?>
  <!ENTITY ns_extend "http://ns.adobe.com/Extensibility/1.0/">
  <!ENTITY gt "]>">
]>
`
    const style = '<?xml-stylesheet type="text/css" href="style.css"?>\n'
    for (const prolog of [illustrator, '\uFEFF<?xml version="1.0"?>\n' + style, '<!DOCTYPE svg>\n' + style, '<!doctype svg []>']) {
      for (const before of [prolog, prolog + old]) {
        const text = before + '<svg width="64px" height="32px" viewBox="0 0 6 3"></svg>'
        expect(isSvg(text)).toBe(true)
        const img = svgImage(text)
        expect([img.w, img.h]).toEqual([64, 32])
      }
    }
  })

  test('an .svg file with something else before the root still draws', () => {
    for (const before of ['junk ', '<!DOCTYPE html>', '<!-- not closed ', '<!DOCTYPE svg [ ']) {
      const text = before + '<svg width="8" height="4"></svg>'
      expect(isSvg(text)).toBe(false)
      const img = svgImage(text)
      expect([img.w, img.h]).toEqual([8, 4])
    }
  })

  test('a doctype that does not name svg does not hide the root', () => {
    const before = '<!DOCTYPE html><!-- <svg width="24" height="24"></svg> -->'
    const text = before + '<svg width="64" height="32"></svg>'
    expect(isSvg(text)).toBe(false)
    const img = svgImage(text)
    expect([img.w, img.h]).toEqual([64, 32])
    expect(img.svg).toBe(before + '<svg xmlns="http://www.w3.org/2000/svg" width="64" height="32"></svg>')
  })

  test('the alt text is not read from a prolog comment', () => {
    const old = '<!-- <svg><title>Old</title></svg> -->'
    expect(svgImage(old + '<svg><title>New</title></svg>').alt).toBe('New')
    expect(svgImage(old + '<svg></svg>').alt).toBe('SVG picture')
  })

  test('comments before another root are read once', () => {
    const t = performance.now()
    expect(isSvg('<!-- a -->'.repeat(100) + '<x/>')).toBe(false)
    expect(performance.now() - t).toBeLessThan(500)
    expect(isSvg('<!-- a -->'.repeat(100) + '<svg/>')).toBe(true)
  })
})
