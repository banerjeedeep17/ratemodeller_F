async function buildExcel(rateData) {
  var workbook  = new ExcelJS.Workbook();
  var sheetName = (rateData.scheduleTitle || 'Rate Model').substring(0, 31);
  var ws        = workbook.addWorksheet(sheetName);

  var COLORS = {
    green:  { dark: 'FF70AD47', mid1: 'FFB6D7A8', mid2: 'FFD9EAD3' },
    blue:   { dark: 'FF6FA8DC', mid1: 'FF9FC5E8', mid2: 'FFCFE2F3' },
    orange: { dark: 'FFED7D31', mid1: 'FFFFE599', mid2: 'FFFFF2CC' }
  };

  var FIELDS = [
    ['planNumber',      'The numeric identifier of the Rate Plan.',               'numeric'],
    ['rateBandId',      'The Id for the specific rate component',                 'numeric'],
    ['chargeType',      'The type of charge for the Rate component',              'CONSUMPTION_BASED / MONTHLY_FIXED / DAILY_FIXED / DEMAND_BASED'],
    ['validLow',        'The period of validity of the Rate component',           'Date values'],
    ['validHigh',       '',  ''],
    ['monthLow',        'Months for which the rate is applicable',                '1-12'],
    ['monthHigh',       '',  ''],
    ['dayLow',          'Days of the month for which the rate is applicable',     '1-31'],
    ['dayHigh',         '',  ''],
    ['weekLow',         'Days of the week for which the rate is applicable',      '1-7 (1=Mon, 7=Sun)'],
    ['weekHigh',        '',  ''],
    ['timeOfDayLow',    'Hours of the day where the rate is applicable',          '0-23'],
    ['timeOfDayHigh',   '',  ''],
    ['consumptionLow',  'Min Wh value for tiered rate',                           'Double (Wh)'],
    ['consumptionHigh', 'Max Wh value for tiered rate',                           'Double (Wh). Use 999999999 for no upper bound'],
    ['isHoliday',       'Apply to regional holidays?',                            'true / false'],
    ['rate',            'The actual rate value',                                   'Double (currency/kWh, $/kW, or $/month)'],
    ['touName',         'Name for the TimeOfUse component',                       'String'],
    ['tierName',        'Name of the tier',                                       'String'],
    ['groupName',       'Name of the group',                                      'String']
  ];

  function styleCell(cell, hexFill, bold, hAlign) {
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: hexFill }, bgColor: { argb: hexFill } };
    cell.font = { name: 'Arial', size: 10, bold: !!bold, color: { argb: 'FF000000' } };
    cell.alignment = { horizontal: hAlign || 'center', vertical: 'middle', wrapText: true };
    cell.border = {
      top:    { style: 'thin', color: { argb: 'FF000000' } },
      bottom: { style: 'thin', color: { argb: 'FF000000' } },
      left:   { style: 'thin', color: { argb: 'FF000000' } },
      right:  { style: 'thin', color: { argb: 'FF000000' } }
    };
  }

  ws.getColumn(1).width = 20;
  ws.getColumn(2).width = 46;
  ws.getColumn(3).width = 42;
  ws.getRow(1).height = 30;
  ws.getRow(2).height = 45;
  ws.getRow(3).height = 90;

  [1,2,3].forEach(function(c) {
    var labels = ['Rate component field','Description','Allowed values'];
    var c1 = ws.getCell(1, c);
    c1.value = labels[c-1];
    styleCell(c1, 'FFFFFFFF', true, 'center');
    var c2 = ws.getCell(2, c);
    styleCell(c2, 'FFFFFFFF', false, 'center');
    ws.mergeCells(1, c, 2, c);
  });

  var plans   = rateData.plans || [];
  var dataCol = 4;

  plans.forEach(function(plan) {
    var pal      = COLORS[plan.colorFamily] || COLORS.green;
    var comps    = plan.components || [];
    var planStart = dataCol;

    comps.forEach(function(comp) {
      var fg = pal.dark;
      if (comp.chargeType !== 'MONTHLY_FIXED') {
        fg = (comp.touName === 'On-Peak' || comp.groupName === 'Summer') ? pal.mid1 : pal.mid2;
      }
      ws.getColumn(dataCol).width = 22;

      var r1 = ws.getCell(1, dataCol); r1.value = plan.planName || ('Plan ' + plan.planNumber); styleCell(r1, pal.dark, true, 'center');
      var r2 = ws.getCell(2, dataCol); r2.value = comp.subGroupLabel || ''; styleCell(r2, fg, true, 'center');
      var r3 = ws.getCell(3, dataCol); r3.value = comp.columnLabel   || ''; styleCell(r3, fg, true, 'center');

      var effDate = rateData.effectiveDate || '2024-01-01';
      var vals = [
        plan.planNumber, comp.rateBandId, comp.chargeType || '',
        effDate, '2099-12-31',
        comp.monthLow      !== undefined ? comp.monthLow      : 1,
        comp.monthHigh     !== undefined ? comp.monthHigh     : 12,
        1, 31,
        comp.weekLow       !== undefined ? comp.weekLow       : 1,
        comp.weekHigh      !== undefined ? comp.weekHigh      : 7,
        comp.timeOfDayLow  !== undefined ? comp.timeOfDayLow  : 0,
        comp.timeOfDayHigh !== undefined ? comp.timeOfDayHigh : 23,
        comp.consumptionLow  !== undefined ? comp.consumptionLow  : 0,
        comp.consumptionHigh !== undefined ? comp.consumptionHigh : 999999999,
        comp.isHoliday ? 'true' : 'false',
        comp.rate !== undefined ? comp.rate : 0,
        comp.touName || '', comp.tierName || '', comp.groupName || ''
      ];
      vals.forEach(function(v, i) { var cell = ws.getCell(4+i, dataCol); cell.value = v; styleCell(cell, fg, false, 'center'); });
      dataCol++;
    });

    if (comps.length > 1) ws.mergeCells(1, planStart, 1, dataCol-1);
  });

  FIELDS.forEach(function(f, i) {
    var r = 4 + i;
    var cA = ws.getCell(r,1); cA.value=f[0]; styleCell(cA,'FFFFFFFF',true,'left');
    var cB = ws.getCell(r,2); cB.value=f[1]; styleCell(cB,'FFFFFFFF',false,'left');
    var cC = ws.getCell(r,3); cC.value=f[2]; styleCell(cC,'FFFFFFFF',false,'left');
  });

  ws.views = [{ state:'frozen', xSplit:3, ySplit:3 }];
  var buffer = await workbook.xlsx.writeBuffer();
  return new Blob([buffer], { type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}