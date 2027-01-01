/** the look of the editor of a cell (#1929; on the page: e2e/xlsx-editor-look.spec.ts) */
import { describe, expect, test } from 'bun:test'
import { contrast } from '../src/core/xlsx/chart-labels'
import { editorLook } from '../src/react/xlsx/editbox'

const BASE = { fontFamily: 'Calibri', fontSize: '11pt', color: '#000000' }

describe('the editor of a cell', () => {
  test('has the font, color, indent and fill of the cell, over those of the workbook', () => {
    expect(editorLook(undefined, BASE)).toMatchObject({ text: BASE, fill: undefined, above: 1 })
    const css = { fontSize: '20pt', fontWeight: 700, color: '#ff0000', textDecoration: 'underline', background: '#ffff00', paddingLeft: '20px', textAlign: 'center', alignItems: 'center', borderTop: '1px solid #000', whiteSpace: 'pre-wrap' }
    const { text, fill, align, above } = editorLook(css, BASE)
    expect(text).toEqual({ fontFamily: 'Calibri', fontSize: '20pt', fontWeight: 700, color: '#ff0000', textDecoration: 'underline', paddingLeft: '20px' })
    expect([fill, align, above]).toEqual([{ background: '#ffff00' }, 'center', 0.5])
  })

  test('has no fill that would let the cells under it through, nor one that loads something', () => {
    expect(editorLook({ background: 'transparent' }, BASE).fill).toBeUndefined()
    expect(editorLook({ background: 'url(https://example.com/x.png)' }, BASE).fill).toBeUndefined()
  })

  test('shows a text that is hidden by its color, and no other in another color', () => {
    const color = (css: Record<string, string>) => editorLook(css, BASE).text.color
    expect(color({ color: '#ffffff', background: '#1f3864' })).toBe('#ffffff')
    expect(color({ color: '#ffffff' })).toBe('#000000')
    expect(color({ color: '#1f3864', background: '#1f3864' })).toBe('#ffffff')
    expect(color({ background: '#000000' })).toBe('#ffffff')
  })

  test('keeps the colors of references apart from a fill they cannot be read on', () => {
    const blue = '#1a73e8'
    expect(editorLook(undefined, BASE).reference(blue)).toBe(blue)
    expect(editorLook({ background: '#ffffff' }, BASE).reference(blue)).toBe(blue)
    expect(contrast(blue, '#4472c4')).toBeLessThan(3)
    expect(editorLook({ background: '#4472c4', color: '#ffffff' }, BASE).reference(blue)).toBe('color-mix(in srgb, #1a73e8 40%, #ffffff)')
  })
})
