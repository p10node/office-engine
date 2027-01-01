/** The outlines of shapes (#225): every preset from the standard's own definitions, by one evaluator with custom shapes. */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import type { DrawItem } from '../src/core/draw/types'
import { parsePath } from '../src/core/draw/path'
import { slidePage } from '../src/core/pptx/draw'
import * as geometry from '../src/core/pptx/geometry'
import type { SlideEl, SlideModel } from '../src/core/pptx/types'
import { Engine } from '../src/core/worker/engine'
import { FontBook } from '../src/core/font'
import { parseXml } from '../src/core/xml'
import { en } from '../src/react/strings/en'

const { shapeParts, pictureOutline } = geometry

// the names of ST_ShapeType (ECMA-376 Part 1, 20.1.10.55)
const NAMES = (
  'accentBorderCallout1 accentBorderCallout2 accentBorderCallout3 accentCallout1 accentCallout2 accentCallout3 actionButtonBackPrevious ' +
  'actionButtonBeginning actionButtonBlank actionButtonDocument actionButtonEnd actionButtonForwardNext actionButtonHelp actionButtonHome ' +
  'actionButtonInformation actionButtonMovie actionButtonReturn actionButtonSound arc bentArrow bentConnector2 bentConnector3 bentConnector4 ' +
  'bentConnector5 bentUpArrow bevel blockArc borderCallout1 borderCallout2 borderCallout3 bracePair bracketPair callout1 callout2 callout3 can ' +
  'chartPlus chartStar chartX chevron chord circularArrow cloud cloudCallout corner cornerTabs cube curvedConnector2 curvedConnector3 ' +
  'curvedConnector4 curvedConnector5 curvedDownArrow curvedLeftArrow curvedRightArrow curvedUpArrow decagon diagStripe diamond dodecagon donut ' +
  'doubleWave downArrow downArrowCallout ellipse ellipseRibbon ellipseRibbon2 flowChartAlternateProcess flowChartCollate flowChartConnector ' +
  'flowChartDecision flowChartDelay flowChartDisplay flowChartDocument flowChartExtract flowChartInputOutput flowChartInternalStorage ' +
  'flowChartMagneticDisk flowChartMagneticDrum flowChartMagneticTape flowChartManualInput flowChartManualOperation flowChartMerge ' +
  'flowChartMultidocument flowChartOfflineStorage flowChartOffpageConnector flowChartOnlineStorage flowChartOr flowChartPredefinedProcess ' +
  'flowChartPreparation flowChartProcess flowChartPunchedCard flowChartPunchedTape flowChartSort flowChartSummingJunction flowChartTerminator ' +
  'foldedCorner frame funnel gear6 gear9 halfFrame heart heptagon hexagon homePlate horizontalScroll irregularSeal1 irregularSeal2 leftArrow ' +
  'leftArrowCallout leftBrace leftBracket leftCircularArrow leftRightArrow leftRightArrowCallout leftRightCircularArrow leftRightRibbon ' +
  'leftRightUpArrow leftUpArrow lightningBolt line lineInv mathDivide mathEqual mathMinus mathMultiply mathNotEqual mathPlus moon ' +
  'nonIsoscelesTrapezoid noSmoking notchedRightArrow octagon parallelogram pentagon pie pieWedge plaque plaqueTabs plus quadArrow ' +
  'quadArrowCallout rect ribbon ribbon2 rightArrow rightArrowCallout rightBrace rightBracket round1Rect round2DiagRect round2SameRect roundRect ' +
  'rtTriangle smileyFace snip1Rect snip2DiagRect snip2SameRect snipRoundRect squareTabs star10 star12 star16 star24 star32 star4 star5 star6 ' +
  'star7 star8 straightConnector1 stripedRightArrow sun swooshArrow teardrop trapezoid triangle upArrow upArrowCallout upDownArrow ' +
  'upDownArrowCallout uturnArrow verticalScroll wave wedgeEllipseCallout wedgeRectCallout wedgeRoundRectCallout'
).split(' ')

const outline = (geom: string, w: number, h: number, adj?: Record<string, number>) => shapeParts({ geom, adj }, w, h).map((p) => p.d).join(' ')
/** the points a path passes through: where each of its segments ends */
const points = (d: string): [number, number][] => parsePath(d).flatMap((s) => (s.k === 'Z' ? [] : [[+s.x.toFixed(1), +s.y.toFixed(1)] as [number, number]]))
const has = (d: string, x: number, y: number) => points(d).some(([a, b]) => Math.abs(a - x) < 0.11 && Math.abs(b - y) < 0.11)
const expectPoints = (d: string, list: [number, number][]) => expect(list.filter(([x, y]) => !has(d, x, y))).toEqual([])
/** every number of the path data is one, and the drawing commands read it to its end */
const sound = (d: string) => !/NaN|Infinity|undefined/.test(d) && /^M/.test(d) && parsePath(d).filter((s) => s.k === 'Z').length === (d.match(/Z/g)?.length ?? 0)

describe('preset shapes (#225)', () => {
  test('every shape of the standard is defined, and the twelve of the issue are twelve outlines', () => {
    expect(geometry.presetNames?.().sort()).toEqual([...NAMES].sort())
    const issue = ['flowChartDocument', 'flowChartPredefinedProcess', 'wedgeEllipseCallout', 'cloudCallout', 'upDownArrow', 'uturnArrow', 'bentArrow', 'notchedRightArrow', 'cube', 'sun', 'lightningBolt', 'cloud']
    const drawn = issue.map((g) => outline(g, 160, 100))
    expect(new Set([...drawn, outline('rect', 160, 100), outline('ellipse', 160, 100)]).size).toBe(14)
  })

  test('each is finite at any size, and at its defaults stays about its box', () => {
    for (const [w, h] of [[200, 100], [100, 100], [30, 400], [1, 1], [4000, 3]]) {
      for (const g of NAMES) {
        const parts = shapeParts({ geom: g }, w, h)
        expect([g, parts.length > 0 && parts.every((p) => sound(p.d))]).toEqual([g, true])
        if (w > 4 * h || h > 4 * w || w < 10) continue
        // (callouts point outside, an arc's control points lie outside it)
        const out = parts.flatMap((p) => points(p.d)).filter(([x, y]) => x < -0.6 * w || x > 1.6 * w || y < -0.6 * h || y > 1.6 * h)
        expect([g, w, h, out]).toEqual([g, w, h, []])
      }
    }
  })

  test('no size and no adjust value makes a path of what is not a number', () => {
    const adjNames = ['adj', 'adj1', 'adj2', 'adj3', 'adj4', 'adj5', 'adj6', 'adj7', 'adj8', 'hf', 'vf']
    const all = (v: number) => Object.fromEntries(adjNames.map((n) => [n, v]))
    const values = [undefined, {}, all(0), all(1), all(-1), all(-5_000_000), all(2147483647), all(1e300), all(-1e300), all(Infinity), all(NaN)]
    const bad: string[] = []
    const t = performance.now()
    for (const g of NAMES) for (const adj of values) for (const [w, h] of [[0, 0], [0, 100], [100, 0], [100, 60]]) if (!shapeParts({ geom: g, adj }, w, h).every((p) => sound(p.d))) bad.push(`${g} ${w}x${h} ${JSON.stringify(adj)}`)
    expect(bad).toEqual([])
    expect(performance.now() - t).toBeLessThan(20_000)
  })

  test('outlines are those of the standard\'s formulas, worked out by hand', () => {
    // hexagon: x1 = ss × 25000 / 100000 = 25; dy1 = hd2 × 115470 / 100000 × sin 60° = 50, so it reaches top and bottom
    expectPoints(outline('hexagon', 200, 100), [[0, 50], [25, 0], [175, 0], [200, 50], [175, 100], [25, 100]])
    // rightArrow: head ss × 50000 / 100000 = 50 long, shaft h × 50000 / 200000 = 25 each way
    expectPoints(outline('rightArrow', 200, 100), [[0, 25], [150, 25], [150, 0], [200, 50], [150, 100], [150, 75], [0, 75]])
    // star5: the outer radius is the box's × 105146 (across) and 110557 (down), so its arms reach x = 0 and 200
    expectPoints(outline('star5', 200, 200), [[100, 0], [0, 76.39], [200, 76.39]])
    // mathPlus: x1, x4 = hc ∓ w × 73490 / 200000; x2, x3 = hc ∓ ss × 23520 / 200000
    expectPoints(outline('mathPlus', 200, 100), [[26.51, 38.24], [88.24, 38.24], [88.24, 13.25], [111.76, 13.25], [173.49, 61.76]])
    // wedgeRectCallout: its point at w × (50000 − 20833) / 100000, h × (50000 + 62500) / 100000
    expectPoints(outline('wedgeRectCallout', 200, 100), [[58.33, 112.5]])
    // flowChartTerminator: the ends are 3475 of the path's 21600 wide
    expectPoints(outline('flowChartTerminator', 216, 100), [[34.75, 0], [181.25, 0], [181.25, 100], [34.75, 100]])
    // adj of the file over the default, held within the definition's limits
    expectPoints(outline('roundRect', 200, 100, { adj: 50000 }), [[50, 0], [150, 0]])
    expect(outline('roundRect', 200, 100, { adj: 90000 })).toBe(outline('roundRect', 200, 100, { adj: 50000 }))
    // upArrow, which the standard's table lacks: its downArrow upside down
    const flipped = points(outline('downArrow', 60, 100, { adj2: 30000 })).map(([x, y]) => `${x} ${+(100 - y).toFixed(1)}`)
    expect(points(outline('upArrow', 60, 100, { adj2: 30000 })).map(([x, y]) => `${x} ${y}`).sort()).toEqual(flipped.sort())
  })

  test('the faces of a shape are lighter and darker, and the lines of the chart shapes are over their box', () => {
    expect(shapeParts({ geom: 'cube' }, 100, 100).map((p) => [p.fill, p.stroke])).toEqual([[undefined, false], ['darkenLess', false], ['lightenLess', false], ['none', undefined]])
    for (const g of ['chartPlus', 'chartStar', 'chartX']) expect(shapeParts({ geom: g }, 100, 100).map((p) => p.fill)).toEqual([undefined, 'none'])
  })

  test('connectors are never filled, and bend where their adjust values say', () => {
    for (const g of geometry.LINE_GEOMS) expect([g, shapeParts({ geom: g }, 100, 50).every((p) => p.fill === 'none')]).toEqual([g, true])
    expectPoints(outline('bentConnector4', 200, 100, { adj1: 25000, adj2: 20000 }), [[0, 0], [50, 0], [50, 20], [200, 20], [200, 100]])
  })

  test('a name the standard does not have is an outline of its box, filled with nothing and cutting no picture', () => {
    for (const geom of ['noSuchShape', 'constructor', '__proto__']) {
      expect(shapeParts({ geom }, 100, 50)).toEqual([{ d: 'M0 0 L100 0 L100 50 L0 50 Z', fill: 'none' }])
      expect(pictureOutline({ geom }, 100, 50)).toBeNull()
    }
  })

  test('a custom geometry of no path is its box, filled', () => {
    for (const geom of ['custom']) expect(shapeParts({ geom }, 100, 50)).toEqual([{ d: 'M0 0 L100 0 L100 50 L0 50 Z' }])
  })

  test('arcs are written finely enough to be within 0.1 px of the shape, at any proportions', () => {
    /** each command of path data as points along the line it draws (`steps` to a curve), at 1/k of its size */
    const drawn = (d: string, k: number, steps: number) => {
      let from = [0, 0]
      return d.match(/[MLQCA][^MLQCAZ]*/g)!.map((cmd) => {
        const segs = parsePath(cmd[0] === 'M' ? cmd : `M${from.join(' ')} ${cmd}`).filter((s) => s.k !== 'Z')
        from = cmd.trim().split(/[ A-Z]+/).filter(Boolean).slice(-2).map(Number)
        return segs.slice(1).flatMap((s, j) => {
          const { x, y } = segs[j]
          return Array.from({ length: steps + 1 }, (_, i): [number, number] => {
            const t = i / steps
            const u = 1 - t
            if (s.k === 'C') return [(u ** 3 * x + 3 * u * u * t * s.x1 + 3 * u * t * t * s.x2 + t ** 3 * s.x) / k, (u ** 3 * y + 3 * u * u * t * s.y1 + 3 * u * t * t * s.y2 + t ** 3 * s.y) / k]
            return [(x + (s.x - x) * t) / k, (y + (s.y - y) * t) / k]
          })
        })
      })
    }
    const toLine = ([px, py]: [number, number], line: [number, number][]) =>
      Math.min(...line.slice(1).map(([x, y], i) => {
        const [x0, y0] = line[i]
        const [dx, dy] = [x - x0, y - y0]
        const t = Math.max(0, Math.min(1, ((px - x0) * dx + (py - y0) * dy) / (dx * dx + dy * dy || 1)))
        return Math.hypot(px - x0 - t * dx, py - y0 - t * dy)
      }))
    const off: string[] = []
    // (the same shape a thousand times as large, scaled back, is the shape with a thousandth of the rounding)
    for (const g of NAMES) {
      for (const [w, h] of [[40, 700], [700, 40], [333, 17], [200, 100], [961, 543]]) {
        const [a, b] = [drawn(outline(g, w, h), 1, 6), drawn(outline(g, w * 1000, h * 1000), 1000, 96)]
        const worst = a.length === b.length ? Math.max(0, ...a.flatMap((points, i) => (b[i].length > 1 ? points.map((p) => toLine(p, b[i])) : []))) : Infinity
        if (worst > 0.1) off.push(`${g} ${w}x${h} ${worst.toFixed(2)}`)
      }
    }
    expect(off).toEqual([])
  }, 60_000)

  test('each shape the editor inserts is one of them', () => {
    const inserted = Object.keys(en.pptx.shapes).filter((k) => !['text', 'image', 'line'].includes(k))
    expect(inserted.filter((k) => !NAMES.includes(k))).toEqual([])
    expect(inserted.length).toBeGreaterThan(25)
  })

  test('the standard\'s text rectangle and connection sites are read', () => {
    // ellipse: the square inscribed at 45°; its eight sites
    const e = geometry.presetFrame('ellipse', 200, 100)!
    expect(e.text).toEqual({ x: 29.29, y: 14.64, w: 141.42, h: 70.72 })
    expect(e.sites).toHaveLength(8)
    expect(e.sites[0]).toEqual({ x: 100, y: 0, ang: 270 })
    // a pie's is that of the ellipse it is cut from
    expect(geometry.presetFrame('pie', 200, 100)!.text).toEqual(e.text)
    // each has room for a text
    const none = NAMES.filter((g) => [[200, 100], [100, 200]].some(([w, h]) => !(({ text }) => text.w > 0 && text.h > 0)(geometry.presetFrame(g, w, h)!)))
    expect(none).toEqual([])
    expect(geometry.presetFrame('noSuchShape', 1, 1)).toBeNull()
  })

  test('line ends go on the line a preset draws last, and on none whose outline is closed', () => {
    const ended = NAMES.filter((g) => {
      const sizes = [[200, 100], [40, 700], [700, 40]].map(([w, h]) => geometry.lineEnds(shapeParts({ geom: g }, w, h), { geom: g }))
      expect([g, new Set(sizes.map((e) => !!e.tail)).size]).toEqual([g, 1])
      return !!sizes[0].tail
    })
    // (not a cloud's wrinkles, a smiley's mouth, a cube's edges, nor the outline of a can or a curved arrow that
    // comes back to itself)
    expect(ended.join(' ')).toBe(
      'accentBorderCallout1 accentBorderCallout2 accentBorderCallout3 accentCallout1 accentCallout2 accentCallout3 arc bentConnector2 bentConnector3 ' +
        'bentConnector4 bentConnector5 borderCallout1 borderCallout2 borderCallout3 bracePair bracketPair callout1 callout2 callout3 chartPlus chartStar ' +
        'chartX curvedConnector2 curvedConnector3 curvedConnector4 curvedConnector5 leftBrace leftBracket line lineInv rightBrace rightBracket straightConnector1',
    )
    // both of a callout's ends are its leader's, not the accent bar's before it
    for (const geom of ['accentCallout1', 'accentBorderCallout1', 'borderCallout1']) {
      const parts = shapeParts({ geom }, 200, 100)
      expect(geometry.lineEnds(parts, { geom })).toEqual({ head: parts[parts.length - 1], tail: parts[parts.length - 1] })
    }
    // (also when its elbow is dragged onto its end)
    const adj = { adj3: 112500, adj4: -46667, adj5: 112500, adj6: -46667 }
    expect(Object.keys(geometry.lineEnds(shapeParts({ geom: 'callout2', adj }, 200, 100), { geom: 'callout2' }))).toEqual(['head', 'tail'])
  })

  test('a custom shape\'s ends go where its first subpath and its last are open', () => {
    const of = (...ds: string[]) => {
      const paths = ds.map((d) => ({ d }))
      const e = geometry.lineEnds(paths, { geom: 'custom', paths })
      return [e.head ? paths.indexOf(e.head) : null, e.tail ? paths.indexOf(e.tail) : null]
    }
    expect(of('M0 0 L50 0 L50 50 Z M50 25 L100 25')).toEqual([null, 0])
    expect(of('M0 0 L9 9 M50 0 L50 50 L60 50 Z')).toEqual([0, null])
    expect(of('M0 0 L9 9', 'M0 0 L1 0 L1 1 Z', 'M5 5 L9 9')).toEqual([0, 2])
    expect(of('M0 0 L1 0 L1 1 Z')).toEqual([null, null])
    // (what follows a Z starts where the closed subpath did)
    expect(geometry.subpaths(parsePath('M5 5 L9 5 Z L5 9')).map((x) => [x.closed, x.segs[0]])).toEqual([[true, { k: 'M', x: 5, y: 5 }], [false, { k: 'M', x: 5, y: 5 }]])
  })

  test('a PDF draws a custom shape\'s ends by the same rule', async () => {
    const arrows = async (path: string) => {
      const el = { t: 'shape', box: { x: 0, y: 0, w: 100, h: 50 }, geom: 'custom', path, stroke: { c: '#000000', w: 1, head: 'triangle', tail: 'triangle' } } as const
      const page = await slidePage({ w: 200, h: 100, els: [el] } as unknown as SlideModel, { fonts: new FontBook([]), part: async () => null })
      const flat = (items: DrawItem[]): DrawItem[] => items.flatMap((i) => (i.t === 'group' ? flat(i.items) : [i]))
      // the heads: the filled paths, each at its tip
      return flat(page.items).flatMap((i) => (i.t === 'path' && i.fill && !i.stroke && i.d.length < 5 ? [`${(i.d[0] as { x: number }).x} ${(i.d[0] as { y: number }).y}`] : []))
    }
    expect(await arrows('M0 0 L50 0 L50 50 Z M50 25 L100 25')).toEqual(['100 25'])
    expect(await arrows('M10 10 L40 10 M50 0 L90 0 L90 40 Z')).toEqual(['10 10'])
    expect(await arrows('M10 10 L40 10 Z L40 40')).toEqual(['40 40'])
  })
})

// ------------------------------------------------------------------ custom geometry, by the same evaluator

/** the paths of an `a:custGeom` of these guides and path commands, in a shape of w × h px */
const custom = (guides: string, cmds: string, w = 100, h = 100, av = '') =>
  geometry
    .geomPaths(geometry.geomDef(parseXml(`<custGeom><avLst>${av}</avLst><gdLst>${guides}</gdLst><pathLst><path>${cmds}</path></pathLst></custGeom>`)), w, h)
    .map((p) => p.d)
    .join(' ')
const gd = (name: string, fmla: string) => `<gd name="${name}" fmla="${fmla}"/>`
const pt = (x: string | number, y: string | number) => `<pt x="${x}" y="${y}"/>`

describe('the guides of a geometry', () => {
  test('the seventeen formulas', () => {
    const cases: [string, number][] = [
      ['val 7', 7], ['*/ 6 4 3', 8], ['+- 6 4 3', 7], ['+/ 6 4 5', 2], ['?: 1 2 3', 2], ['?: 0 2 3', 3], ['abs -5', 5], ['sqrt 81', 9],
      ['max 3 9', 9], ['min 3 9', 3], ['pin 2 1 5', 2], ['pin 2 9 5', 5], ['pin 2 4 5', 4], ['mod 2 3 6', 7], ['at2 1 1', 2700000],
      ['sin 10 1800000', 5], ['cos 10 3600000', 5], ['tan 10 2700000', 10], ['cat2 10 3 4', 6], ['sat2 10 3 4', 8],
      ['*/ 1 1 0', 0], ['sqrt -1', 0], ['nonsense 1', 0], ['val missing', 0],
    ]
    const EMU = 9525
    for (const [fmla, want] of cases) {
      // the value as a point of a path in EMU, scaled to px: × 9525
      const d = custom(gd('v', fmla) + gd('x', `*/ v ${EMU} 1`), `<moveTo>${pt('x', 0)}</moveTo>`)
      expect([fmla, points(d)[0][0]]).toEqual([fmla, want])
    }
  })

  test('the built-in guides of the size and the angles', () => {
    const d = custom('', `<moveTo>${pt('wd2', 'hd4')}</moveTo><lnTo>${pt('ssd8', 'ls')}</lnTo><lnTo>${pt('hc', 'b')}</lnTo>`, 160, 80)
    expectPoints(d, [[80, 20], [10, 160], [80, 80]])
    const angles = custom(gd('a', '+- 3cd4 cd8 cd4') + gd('x', '*/ a 9525 100000'), `<moveTo>${pt('x', 0)}</moveTo>`)
    expect(points(angles)[0][0]).toBe(135)
  })

  test('adjust values and guides reach the path, and an arc\'s angles are in the shape\'s proportions', () => {
    const d = custom(gd('x', '*/ w adj 100000'), `<moveTo>${pt('x', 0)}</moveTo><lnTo>${pt('r', 'b')}</lnTo>`, 100, 100, gd('adj', 'val 25000'))
    expect(d).toBe('M25 0 L100 100')
    // 45° on an ellipse of radii 100 × 50 is the point on the diagonal: (44.72, 44.72) from its centre
    const radius = (n: number) => n * 9525
    const arc = custom('', `<moveTo>${pt(radius(200), radius(50))}</moveTo><arcTo wR="${radius(100)}" hR="${radius(50)}" stAng="0" swAng="2700000"/>`, 200, 100)
    expectPoints(arc, [[144.72, 94.72]])
    // a whole turn is drawn (two halves), and more than a turn is one
    const turn = (sw: number) => custom('', `<moveTo>${pt(radius(100), radius(50))}</moveTo><arcTo wR="${radius(50)}" hR="${radius(50)}" stAng="0" swAng="${sw}"/>`)
    expect(turn(21600000)).toBe('M100 50 A50 50 0 0 1 0 50 A50 50 0 0 1 100 50')
    expect(turn(99_000_000)).toBe(turn(21600000))
  })

  test('a slide\'s custom shape with guides is drawn by them, and its preset shapes by name alone', async () => {
    const z = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
    const sp = (id: number, geom: string, ln = '') =>
      `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm>${geom}<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>${ln}</p:spPr></p:sp>`
    const guided = `<a:custGeom><a:avLst><a:gd name="adj" fmla="val 10000"/></a:avLst><a:gdLst><a:gd name="x1" fmla="*/ w adj 100000"/></a:gdLst><a:pathLst><a:path><a:moveTo><a:pt x="x1" y="t"/></a:moveTo><a:lnTo><a:pt x="r" y="vc"/></a:lnTo><a:lnTo><a:pt x="x1" y="b"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>`
    const prst = (name: string) => `<a:prstGeom prst="${name}"><a:avLst/></a:prstGeom>`
    const head = '<a:ln w="12700"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill><a:tailEnd type="triangle"/></a:ln>'
    const s = 'ppt/slides/slide1.xml'
    z[s] = strToU8(strFromU8(z[s]).replace(/(<p:grpSpPr\/>).*<\/p:spTree>/s, `$1${sp(90, guided)}${sp(91, prst('cube'))}${sp(92, prst('noSuchShape'))}${sp(93, prst('flowChartProcess'), head)}</p:spTree>`))
    const engine = new Engine(() => {})
    await engine.open(new Blob([zipSync(z) as BlobPart]), { name: 'deck.pptx' })
    const model = (await engine.call('pptx.slide', [0])) as SlideModel
    const [a, cube, unknown, closed] = model.els as Extract<SlideEl, { t: 'shape' }>[]
    expect(a.path).toBe('M20 0 L200 50 L20 100 Z')
    // nothing of a preset's outline is in the model, which rooms share: each copy works it out
    expect([cube.geom, cube.path, cube.paths]).toEqual(['cube', undefined, undefined])
    expect(unknown.geom).toBe('noSuchShape')
    type Path = Extract<DrawItem, { t: 'path' }>
    const flat = (items: DrawItem[]): Path[] => items.flatMap((i) => (i.t === 'group' ? flat(i.items) : i.t === 'path' ? [i] : []))
    const page = async (el: SlideEl) => flat((await slidePage({ ...model, bg: undefined, els: [el] } as SlideModel, { fonts: new FontBook([]), part: async () => null })).items).filter((p) => !(p.fill?.t === 'color' && p.fill.color.g === 255))
    const fills = async (el: SlideEl) => (await page(el)).flatMap((p) => (p.fill?.t === 'color' ? [`${p.fill.color.r},${p.fill.color.g},${p.fill.color.b}`] : []))
    expect(await fills(cube)).toEqual(['255,0,0', '204,0,0', '255,51,51'])
    expect(await fills(unknown)).toEqual([])
    // no arrowhead on a closed outline
    expect((await page(closed)).filter((p) => p.fill?.t === 'color' && p.fill.color.b === 255)).toHaveLength(0)
  })
})
