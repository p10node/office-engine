/** Function registry (upper-case names, `_xlfn.` prefixes already stripped by the lexer). */
import { AGGREGATES } from './fn-aggregate'
import { ARRAY } from './fn-array'
import { DATABASE } from './fn-database'
import { DATE } from './fn-date'
import { DESCRIBE } from './fn-describe'
import { DIST } from './fn-dist'
import { ENGINEERING } from './fn-engineering'
import { FINANCIAL } from './fn-financial'
import { FORECAST } from './fn-forecast'
import { GOOGLE } from './fn-google'
import { INFO } from './fn-info'
import { LOGIC } from './fn-logic'
import { LOOKUP } from './fn-lookup'
import { MATH } from './fn-math'
import { STATS } from './fn-stats'
import { TEXT } from './fn-text'
import { WEB } from './fn-web'
import { lift, type Ev, type FnDef } from './fn'
import { ERR, type Value } from './types'
import { ArrayV, RangeV, type Val } from './values'

/**
 * The functions of what was the Analysis ToolPak. Where they take one value, TRUE and FALSE are #VALUE!, in a range and in
 * an array too, which they work through as all others do (Excel does so with an array only, `+E2:F2`, #1677). After a name:
 * the arguments that are a range or a list, and those that are TRUE or FALSE (`!`); `*` is all of them (those look at
 * their cells themselves).
 */
const TOOLPAK =
  'ACCRINT:7! ACCRINTM AMORDEGRC AMORLINC BESSELI BESSELJ BESSELK BESSELY BIN2DEC BIN2HEX BIN2OCT COMPLEX CONVERT COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD CUMIPMT CUMPRINC ' +
  'DEC2BIN DEC2HEX DEC2OCT DELTA DISC DOLLARDE DOLLARFR DURATION EDATE EFFECT EOMONTH ERF ERFC FACTDOUBLE FVSCHEDULE:1 GCD:* GESTEP HEX2BIN HEX2DEC HEX2OCT IMABS IMAGINARY IMARGUMENT IMCONJUGATE IMCOS IMDIV IMEXP IMLN IMLOG10 IMLOG2 IMPOWER ' +
  'IMPRODUCT:* IMREAL IMSIN IMSQRT IMSUB IMSUM:* INTRATE ISEVEN ISODD LCM:* MDURATION MROUND MULTINOMIAL:* NETWORKDAYS:2 NOMINAL OCT2BIN OCT2DEC OCT2HEX ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD PRICE PRICEDISC PRICEMAT QUOTIENT RANDBETWEEN RECEIVED ' +
  'SERIESSUM:3 SQRTPI TBILLEQ TBILLPRICE TBILLYIELD WEEKNUM WORKDAY:2 XIRR:0,1 XNPV:1,2 YEARFRAC YIELD YIELDDISC YIELDMAT'

function toolpak(def: FnDef, but: string): FnDef {
  if (def.kind !== 'eager' || but === '*') return def
  const free = new Set(but.split(',').filter((x) => x && !x.endsWith('!')).map(Number))
  const logical = new Set(but.split(',').filter((x) => x.endsWith('!')).map((x) => Number(x.slice(0, -1))))
  const value = (v: Value): Value => (typeof v === 'boolean' ? ERR.VALUE : v)
  // (those that take a range too, the holidays of NETWORKDAYS, are not given its other arguments one by one)
  const one = (i: number) => !free.has(i) && !logical.has(i)
  const each = def.scalarArgs ? def.fn : lift(one, def.fn)
  return {
    ...def,
    ...(def.scalarArgs ? {} : { single: one }),
    fn: (args: Val[], ev: Ev, top: boolean): Val =>
      each(
        args.map((a, i): Val => {
          if (free.has(i)) return a
          if (logical.has(i)) return a
          if (a instanceof RangeV) {
            if (a.h * a.w === 1) return value(ev.cell(a.sheet, a.r0, a.c0))
            // (one cell of it, where the formula takes the one of its own row or column)
            if (top || ev.intersects()) return value(ev.scalar(a))
            return new ArrayV(ev.toArray(a).map((row) => row.map(value)))
          }
          if (a instanceof ArrayV) return a.data.some((row) => row.some((v) => typeof v === 'boolean')) ? new ArrayV(a.data.map((row) => row.map(value))) : a
          return typeof a === 'boolean' ? ERR.VALUE : a
        }),
        ev,
        top,
      ),
  }
}

const ALL: Readonly<Record<string, FnDef>> = {
  ...MATH,
  ...STATS,
  ...LOGIC,
  ...TEXT,
  ...DATE,
  ...LOOKUP,
  ...DIST,
  ...DESCRIBE,
  ...DATABASE,
  ...FINANCIAL,
  ...ENGINEERING,
  ...ARRAY,
  ...AGGREGATES,
  ...INFO,
  ...FORECAST,
  ...WEB,
  ...GOOGLE,
  SINGLE: { kind: 'eager', min: 1, max: 1, scalarArgs: false, fn: ([v], ev) => ev.scalar(v) },
}

export const FUNCTIONS: Readonly<Record<string, FnDef>> = {
  ...ALL,
  ...Object.fromEntries(
    TOOLPAK.split(' ').map((entry) => {
      const [name, but = ''] = entry.split(':')
      return [name, toolpak(ALL[name], but)]
    }),
  ),
}

/** Names of all supported functions (not the operators kept as functions: the space of an intersection). */
export function supportedFunctions(): string[] {
  return Object.keys(FUNCTIONS)
    .filter((n) => /^[A-Z]/.test(n))
    .sort()
}
