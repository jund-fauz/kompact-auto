// Manipulasi untuk spreadsheet tahunan

class MLDate extends Date {
  constructor(...values) {
    if (values.length)
      super(...values)
    else
      super()
  }

  get date() {
    return super.getDate()
  }

  /**
   * @deprecated - Use date getter instead
   * @return {number}
   */
  getDate() {
    return super.getDate()
  }

  get lastDate() {
    return new Date(this.year, this.month, 0).getDate()
  }

  get month() {
    return super.getMonth() + 1
  }

  /**
   * @deprecated - Use month getter instead
   * @return {number}
   */
  getMonth() {
    return super.getMonth()
  }

  get shortMonth() {
    return initString(shortMonths.get(this.month))
  }

  get longMonth() {
    return initString(longMonths.get(this.month))
  }

  get year() {
    return super.getFullYear()
  }

  set date(date) {
    super.setDate(date)
  }

  set month(month) {
    let param
    if (typeof month === 'string')
      param = month.length === 3
        ? shortMonths.position(month)
        : longMonths.position(month)
    else
      param = month
    super.setMonth(param - 1)
  }

  set year(year) {
    super.setFullYear(year)
  }

  /**
   * @param date
   * @return {MLDate}
   */
  setDate(date) {
    this.date = date
    return this
  }

  /**
   * @param month
   * @return {MLDate}
   */
  setMonth(month) {
    this.month = month
    return this
  }

  /**
   * @return {MLDate}
   */
  lastMonth() {
    return new MLDate(this.getTime()).setDate(1).setMonth(this.month - 1)
  }

  /**
   * @return {MLDate}
   */
  nextMonth() {
    return new MLDate(this.getTime()).setDate(1).setMonth(this.month + 1)
  }

  format(format) {
    return Utilities.formatDate(this, 'Asia/Jakarta', format)
  }

  /**
   * Menghitung selisih bulan dengan tanggal lainnya
   * @param {MLDate|Date} another
   * @return {number}
   */
  diffMonthWith(another) {
    if (!(another instanceof MLDate))
      another = initDate(another)
    log(another.month, this.month)
    let diff = ((another.year - this.year) * 12) + another.month - this.month
    if (another.date < this.date) diff--
    return diff
  }

  /**
   * @param {MLDate} until
   * @param {string} type
   * @return {MLArray<MLDate>}
   */
  createDatesUntil(until, type = Monthly) {
    const array = initArray()
    let from = this.setDate(1)
    switch (type) {
      case Monthly:
        while (from.year < until.year || (from.year === until.year && from.month <= until.month)) {
          array.push(from)
          from = from.nextMonth()
        }
        break
    }
    return array
  }
}

/**
 * @param {number|string|Date|MLDate|{year?: number, month?: number|string, date?: number}} value
 * @return {MLDate}
 */
function initDate(...value) {
  switch (true) {
    case isObject(value[0]) && !(value[0] instanceof Date):
      let today = new MLDate(),
        { date = today.date, month = today.month, year = today.year } = value[0]
      if (typeof month === 'string') {
        month = month.toUpperCase()
        if (month.length === 3)
          month = shortMonths.position(month)
        else
          month = longMonths.position(month)
      }
      return new MLDate(year, month - 1, date)
    case typeof value[1] === 'string':
      if (isNaN(Number(value[1]))) {
        value[1] = value[1].toUpperCase()
        if (value[1].length === 3)
          value[1] = shortMonths.position(value[1])
        else
          value[1] = longMonths.position(value[1])
      }
    case !!value.length:
      if (!isNaN(Number(value[1])))
        value[1]--
      return new MLDate(...value)
    default:
      return new MLDate()
  }
}

/** @type {MLArray<string>} */
var shortMonths = MLArray.init([
  'JAN', 'FEB', 'MAR', 'APR', 'MEI', 'JUN',
  'JUL', 'AGS', 'SEP', 'OKT', 'NOV', 'DES'
])

/** @type {MLArray<string>} */
var longMonths = MLArray.init([
  'JANUARI', 'FEBRUARI', 'MARET', 'APRIL', 'MEI', 'JUNI',
  'JULI', 'AGUSTUS', 'SEPTEMBER', 'OKTOBER', 'NOVEMBER', 'DESEMBER'
])

/**
 * Convert tanggal dalam bentuk angka dari spreadsheet ke objek MLDate
 * @param {number} value
 * @return {MLDate}
 */
function toMLDate(value) {
  const date = initDate(Math.round((value - 25569) * 86400000))
  if (!isDate(date)) throw Error(`${value} bukanlah angka tanggal yang valid`)
  return date
}

/**
 * Cek apakah string / objek Date adalah tanggal yang valid
 * @param {string|Date} value
 * @return {boolean}
 */
function isDate(value) {
  if (value instanceof Date) return !isNaN(value.getTime())
  if (typeof value !== 'string' || Regex.Invoice.test(value)) return false
  const date = new Date(value)
  return !isNaN(date.getTime()) && between(1999, date.getFullYear(), 2099)
}

/**
 * Cek apakah nilai yang diberikan merupakan tahun yang valid (1999 - 2099)
 * @param {*} value
 * @return {boolean}
 */
function isYear(value) {
  value = Number(value)
  return !isNaN(value) && between(1999, value, 2099)
}