import { NextResponse } from 'next/server';
import { generateDoctyExcel } from '../../../../src/lib/excelGeneratorDocty';
import { generateUnitEconExcel } from '../../../../src/lib/excelGeneratorUnitEcon';

export async function POST(req) {
  try {
    const data = await req.json();
    const { modelType, ...modelData } = data;

    if (!modelType) {
      return NextResponse.json({ success: false, error: 'modelType is required' }, { status: 400 });
    }

    let fileName;
    let buffer;

    if (modelType === 'docty') {
      fileName = `docty_model_${Date.now()}.xlsx`;
      buffer = await generateDoctyExcel(modelData);
    } else if (modelType === 'unit-economics') {
      fileName = `unit_economics_${Date.now()}.xlsx`;
      buffer = await generateUnitEconExcel(modelData);
    } else {
      return NextResponse.json({ success: false, error: 'Invalid modelType. Must be "docty" or "unit-economics"' }, { status: 400 });
    }

    return new NextResponse(buffer, {
      status: 200,
      headers: {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition': `attachment; filename="${fileName}"`,
      },
    });
  } catch (error) {
    console.error('Error generating Excel:', error);
    return NextResponse.json({ success: false, error: error.message || 'Internal server error' }, { status: 500 });
  }
}
