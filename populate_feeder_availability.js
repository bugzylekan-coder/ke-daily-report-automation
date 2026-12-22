#!/usr/bin/env node
/*
 * Generate the monthly Hours of Supply workbook from the Feeder Map / HoS
 * template. Usage: node populate_feeder_availability.js [day MONTH year]
 */
const fs = require('node:fs/promises');
const path = require('node:path');
const { randomUUID } = require('node:crypto');
const ExcelJS = require('exceljs');

const TEMPLATE = path.join(__dirname, 'template', 'FEEDER_AVAILABILITY_HOS_TEMPLATE.xlsx');
const SOURCE_DIR = path.join(__dirname, 'sources');
const OUTPUT_DIR = path.join(__dirname, 'output');
const MONTHS = ['JANUARY', 'FEBRUARY', 'MARCH', 'APRIL', 'MAY', 'JUNE',
  'JULY', 'AUGUST', 'SEPTEMBER', 'OCTOBER', 'NOVEMBER', 'DECEMBER'];
const FIRST_DAY_COLUMN = 3;
const TOTAL_HEADER = 'MONTH TOTAL';
const SOURCE_33_ALIASES = new Map([
  ['33KV NASCO/YELWA', '33KV YAWURI'],
  ['33KV YAWURI', '33KV NASCO/YELWA'],
]);
const SOURCE_11_ALIASES = new Map([
  ['11KV NTA', '11KV NTA SOK'],
  ['STARTIMES', '11KV STARTIMES SOK'],
  ['11KV STARTIMES', '11KV STARTIMES SOK'],
  ['L', '11KV MAKARFI ROAD'],
]);

function normalize(value) {
  return String(value ?? '').trim().replace(/-+$/, '').trim().replace(/\s+/g, ' ').toUpperCase();
}

function feederKey(area, name) {
  return JSON.stringify([area, name]);
}

function reportPeriod(day, month, year) {
  if (day == null && month == null && year == null) {
    const yesterday = new Date(Date.now() - 24 * 60 * 60 * 1000);
    const formatter = new Intl.DateTimeFormat('en-GB', {
      timeZone: 'Africa/Lagos', day: 'numeric', month: 'long', year: 'numeric',
    });
    const parts = Object.fromEntries(formatter.formatToParts(yesterday).map(({ type, value }) => [type, value]));
    ({ day, month, year } = parts);
  }
  day = Number(day);
  month = normalize(month);
  year = Number(year);
  const monthIndex = MONTHS.indexOf(month);
  const daysInMonth = new Date(Date.UTC(year, monthIndex + 1, 0)).getUTCDate();
  if (monthIndex < 0 || !Number.isInteger(year) || year < 1900 || year > 9999 ||
      !Number.isInteger(day) || day < 1 || day > daysInMonth) {
    throw new Error('Specify a valid reporting date as day MONTH year.');
  }
  return { day, month, year, daysInMonth };
}

function hourlySupply(sheet, row, firstHour) {
  let hours = 0;
  let hasReading = false;
  for (let col = firstHour; col < firstHour + 24; col++) {
    const cell = sheet.getCell(row, col);
    const value = cell.formula ? cell.result : cell.value;
    if (typeof value === 'number' && Number.isFinite(value)) {
      hasReading = true;
      if (value > 0) hours++;
    } else if (typeof value === 'string' && value.trim() && !value.trim().startsWith('#')) {
      // Interruption codes are recorded hours with no supply.
      hasReading = true;
      const reading = Number(value.trim());
      if (Number.isFinite(reading) && reading > 0) hours++;
    }
  }
  return hasReading ? hours : undefined;
}

function dailyReadings(source, throughDay, isParent) {
  const days = [];
  const missingDays = [];
  for (let day = 1; day <= throughDay; day++) {
    const sheet = source.getWorksheet('Day' + day) || source.getWorksheet('Day' + String(day).padStart(2, '0'));
    const readings = new Map();
    const aliases = new Map();
    if (!sheet) {
      missingDays.push(day);
    } else {
      for (let row = isParent ? 3 : 2; row <= sheet.rowCount; row++) {
        const name = normalize(sheet.getCell(row, isParent ? 2 : 3).text);
        if (!name || name.startsWith('TOTAL')) continue;
        const area = isParent ? '' : normalize(sheet.getCell(row, 2).text);
        const hours = hourlySupply(sheet, row, isParent ? 3 : 5);
        if (hours === undefined) continue;

        readings.set(feederKey(area, name), hours);
        if (!isParent && SOURCE_11_ALIASES.has(name)) {
          aliases.set(feederKey(area, SOURCE_11_ALIASES.get(name)), hours);
        }
      }
    }
    days.push({ readings, aliases });
  }
  return { days, missingDays };
}

function resizeDays(sheet, daysInMonth) {
  const header = sheet.getRow(1);
  const totalCol = header.values.indexOf(TOTAL_HEADER);
  if (totalCol <= FIRST_DAY_COLUMN) throw new Error('The HoS template is missing its monthly summary columns.');
  const templateDays = totalCol - FIRST_DAY_COLUMN;
  const lastDayCol = FIRST_DAY_COLUMN + daysInMonth - 1;
  const metricColumns = Array.from({ length: 4 }, (_, index) => {
    const column = sheet.getColumn(totalCol + index);
    return { width: column.width, label: header.getCell(column.number).value };
  });
  const lastDayWidth = sheet.getColumn(totalCol - 1).width;
  const rowStyles = sheet.getRows(1, sheet.rowCount).map(row => ({
    daily: row.getCell(totalCol - 1).style,
    metrics: metricColumns.map((_, index) => row.getCell(totalCol + index).style),
  }));

  if (daysInMonth > templateDays) {
    sheet.spliceColumns(totalCol, 0, ...Array.from({ length: daysInMonth - templateDays }, () => []));
  } else if (daysInMonth < templateDays) {
    sheet.spliceColumns(lastDayCol + 1, templateDays - daysInMonth);
  }

  if (daysInMonth > templateDays) {
    for (let col = totalCol; col <= lastDayCol; col++) {
      sheet.getColumn(col).width = lastDayWidth;
      rowStyles.forEach(({ daily }, index) => { sheet.getCell(index + 1, col).style = daily; });
    }
  }
  for (let day = 1; day <= daysInMonth; day++) {
    header.getCell(FIRST_DAY_COLUMN + day - 1).value = 'Day' + String(day).padStart(2, '0');
  }
  metricColumns.forEach(({ width, label }, index) => {
    const col = lastDayCol + 1 + index;
    sheet.getColumn(col).width = width;
    header.getCell(col).value = label;
    rowStyles.forEach(({ metrics }, row) => { sheet.getCell(row + 1, col).style = metrics[index]; });
  });
  sheet.autoFilter = 'A1:' + sheet.getColumn(lastDayCol + metricColumns.length).letter + sheet.rowCount;
  return lastDayCol;
}

function writeMonthlySummary(sheet, row, lastDayCol, values) {
  const observed = values.filter(value => value !== undefined);
  const supplyDays = observed.filter(value => value > 0).length;
  const total = observed.reduce((sum, hours) => sum + hours, 0);
  const dailyRange = 'C' + row + ':' + sheet.getColumn(lastDayCol).letter + row;
  const totalCell = sheet.getCell(row, lastDayCol + 1);
  const supplyDaysCell = sheet.getCell(row, lastDayCol + 2);
  totalCell.value = {
    formula: 'IF(COUNT(' + dailyRange + ')=0,"",ROUND(SUM(' + dailyRange + '),2))',
    result: observed.length ? total : '',
  };
  supplyDaysCell.value = { formula: 'COUNTIF(' + dailyRange + ',">0")', result: supplyDays };
  sheet.getCell(row, lastDayCol + 3).value = {
    formula: 'IFERROR(ROUND(' + totalCell.address + '/' + supplyDaysCell.address + ',2),"")',
    result: supplyDays ? Math.round(total / supplyDays * 100) / 100 : '',
  };
  sheet.getCell(row, lastDayCol + 4).value = {
    formula: 'IF(COUNT(' + dailyRange + ')=0,"",MAX(' + dailyRange + '))',
    result: observed.length ? Math.max(...observed) : '',
  };
}

async function runFeederAvailability(targetDay, targetMonth, targetYear) {
  const { day, month, year, daysInMonth } = reportPeriod(targetDay, targetMonth, targetYear);
  const [workbook, source33, source11] = await Promise.all([
    new ExcelJS.Workbook().xlsx.readFile(TEMPLATE),
    new ExcelJS.Workbook().xlsx.readFile(path.join(SOURCE_DIR, '33kV.xlsx')),
    new ExcelJS.Workbook().xlsx.readFile(path.join(SOURCE_DIR, '11kV.xlsx')),
  ]);
  const map = workbook.getWorksheet('Feeder Map');
  const hos = workbook.getWorksheet('HoS');
  if (!map || !hos || map.rowCount !== hos.rowCount) {
    throw new Error('The availability template must contain matching Feeder Map and HoS rows.');
  }

  const parents = dailyReadings(source33, day, true);
  const children = dailyReadings(source11, day, false);
  const lastDayCol = resizeDays(hos, daysInMonth);
  const noReadings = [];
  const partialReadings = [];
  for (let row = 2; row <= hos.rowCount; row++) {
    const name = normalize(hos.getCell(row, 2).text);
    const level = normalize(map.getCell(row, 3).text);
    if (!name || name !== normalize(map.getCell(row, 2).text) || !['PARENT', 'CHILD'].includes(level)) {
      throw new Error('Feeder Map and HoS do not match at row ' + row + '.');
    }
    const isParent = level === 'PARENT';
    const area = isParent ? '' : normalize(hos.getCell(row, 1).text);
    const mappedName = isParent ? normalize(map.getCell(row, 4).text) : '';
    const sourceName = mappedName && mappedName !== 'NOT IN 33KV FILE' ? mappedName : name;
    const key = feederKey(area, sourceName);
    const alternate33 = SOURCE_33_ALIASES.get(sourceName);
    const values = (isParent ? parents : children).days.map(({ readings, aliases }) => {
      const direct = readings.get(key);
      if (direct !== undefined) return direct;
      return isParent ? readings.get(feederKey(area, alternate33)) : aliases.get(key);
    });

    values.forEach((hours, index) => { hos.getCell(row, FIRST_DAY_COLUMN + index).value = hours ?? null; });
    writeMonthlySummary(hos, row, lastDayCol, values);
    const missingDays = values.flatMap((hours, index) => hours === undefined ? [index + 1] : []);
    if (missingDays.length === day) noReadings.push(name);
    else if (missingDays.length) partialReadings.push(name + ' (days ' + missingDays.join(', ') + ')');
  }

  workbook.calcProperties.fullCalcOnLoad = true;
  const outPath = path.join(OUTPUT_DIR, 'FEEDER_AVAILABILITY_HOS_' + month + '_' + year + '.xlsx');
  const stagedPath = path.join(OUTPUT_DIR, '.availability-' + randomUUID() + '.xlsx');
  await fs.mkdir(OUTPUT_DIR, { recursive: true });
  try {
    await workbook.xlsx.writeFile(stagedPath);
    await fs.rename(stagedPath, outPath);
  } finally {
    await fs.rm(stagedPath, { force: true });
  }

  console.log('Feeder availability saved through ' + day + ' ' + month + ' ' + year +
    ' for ' + (hos.rowCount - 1) + ' mapped feeders.');
  if (parents.missingDays.length) console.warn('33kV source day tabs missing: ' + parents.missingDays.join(', '));
  if (children.missingDays.length) console.warn('11kV source day tabs missing: ' + children.missingDays.join(', '));
  if (noReadings.length) console.warn('No readings for ' + noReadings.length + ' feeders: ' + noReadings.join(', '));
  if (partialReadings.length) {
    console.warn('Some days missing for ' + partialReadings.length + ' feeders: ' + partialReadings.join(', '));
  }
  console.log(outPath);
  return outPath;
}

if (require.main === module) {
  const args = process.argv.slice(2).filter(arg => !arg.startsWith('--'));
  runFeederAvailability(...args).catch(error => {
    console.error('Error generating feeder availability report:', error);
    process.exitCode = 1;
  });
}

module.exports = { runFeederAvailability };
