'use client';

import { useState, useRef } from 'react';
import * as XLSX from 'xlsx';
import Papa from 'papaparse';

interface SheetData {
  headers: string[];
  rows: (string | number | null)[][];
  file: File;
}

interface Step {
  id: number;
  title: string;
  column: string;
  columnIndex: string;
  placeholder: string;
  description: string;
}

const INDIAN_STATES: Record<string, string> = {
  'Andaman and Nicobar Islands': 'AN',
  'Andhra Pradesh': 'AP',
  'Arunachal Pradesh': 'AR',
  'Assam': 'AS',
  'Bihar': 'BR',
  'Chandigarh': 'CH',
  'Chhattisgarh': 'CG',
  'Dadra and Nagar Haveli and Daman and Diu': 'DD',
  'Delhi': 'DL',
  'Goa': 'GA',
  'Gujarat': 'GJ',
  'Haryana': 'HR',
  'Himachal Pradesh': 'HP',
  'Jammu and Kashmir': 'JK',
  'Jharkhand': 'JH',
  'Karnataka': 'KA',
  'Kerala': 'KL',
  'Ladakh': 'LA',
  'Lakshadweep': 'LD',
  'Madhya Pradesh': 'MP',
  'Maharashtra': 'MH',
  'Manipur': 'MN',
  'Meghalaya': 'ML',
  'Mizoram': 'MZ',
  'Nagaland': 'NL',
  'Odisha': 'OD',
  'Puducherry': 'PY',
  'Punjab': 'PB',
  'Rajasthan': 'RJ',
  'Sikkim': 'SK',
  'Tamil Nadu': 'TN',
  'Telangana': 'TG',
  'Tripura': 'TR',
  'Uttar Pradesh': 'UP',
  'Uttarakhand': 'UT',
  'West Bengal': 'WB',
};

const STEPS: Step[] = [
  {
    id: 1,
    title: 'Entry Dates',
    column: 'entryDate, importDate, arrivalDate',
    columnIndex: 'F, G, H',
    placeholder: 'YYYYMMDD (e.g., 20260604)',
    description: 'Update entry, import, and arrival dates across all rows (except rows 2-4)',
  },
  {
    id: 2,
    title: 'Port of Entry',
    column: 'portOfEntry',
    columnIndex: 'J',
    placeholder: 'e.g., 4701 (JFK), 2720 (LAX), 3901 (ORD)',
    description: 'Update port of entry across all rows (except rows 2-4)',
  },
  {
    id: 3,
    title: 'IOR Details',
    column: 'iorNumber, iorCompanyName',
    columnIndex: 'M, N',
    placeholder: 'Edit unique companies and IOR numbers',
    description: 'Manage unique company names and their IOR numbers',
  },
  {
    id: 4,
    title: 'Preliminary Statement Date',
    column: 'preliminaryStatementDate',
    columnIndex: 'S',
    placeholder: 'YYYYMMDD (e.g., 20260604)',
    description: 'Update preliminary statement date across all rows (except rows 2-4)',
  },
  {
    id: 5,
    title: 'Firms',
    column: 'firms',
    columnIndex: 'U',
    placeholder: 'e.g., Company Name',
    description: 'Update firms across all rows (except rows 2-4)',
  },
  {
    id: 6,
    title: 'mBOL',
    column: 'mBOL',
    columnIndex: 'AB',
    placeholder: 'e.g., 932-77945803',
    description: 'Update mBOL across all rows (except rows 2-4)',
  },
  {
    id: 7,
    title: 'Export Date',
    column: 'exportDate',
    columnIndex: 'AK',
    placeholder: 'YYYYMMDD (e.g., 20260604)',
    description: 'Update export date across all rows (except rows 2-4)',
  },
  {
    id: 8,
    title: 'Item Description',
    column: 'itemDescription',
    columnIndex: 'AV',
    placeholder: 'Enter replacement text',
    description: 'Replace AUTO PARTS with item description across all rows (except rows 2-4)',
  },
  {
    id: 9,
    title: 'Item Gross Weight',
    column: 'itemGrossWeight',
    columnIndex: 'BI',
    placeholder: '',
    description: 'Truncate item gross weight to 2 decimal places across entire column',
  },
  {
    id: 10,
    title: 'Seller State Code',
    column: 'itemSellerState',
    columnIndex: 'CX',
    placeholder: 'State code',
    description: 'Replace state names with 2-digit state codes across all rows (except rows 2-4)',
  },
];

export default function ACASFiling() {
  const [sheetData, setSheetData] = useState<SheetData | null>(null);
  const [currentStep, setCurrentStep] = useState(1);
  const [fieldValues, setFieldValues] = useState<Record<number, Record<string, string>>>({
    1: { entryDate: '', importDate: '', arrivalDate: '' },
    2: { portOfEntry: '' },
    3: {},
    4: { preliminaryStatementDate: '' },
    5: { firms: '' },
    6: { mBOL: '' },
    7: { exportDate: '' },
    8: { itemDescription: '' },
    9: {},
  });
  const [findReplaceRows, setFindReplaceRows] = useState<Array<{
    oldCompanyName: string;
    newCompanyName: string;
    newIorNumber: string;
  }>>([]);
  const [stateReplacements, setStateReplacements] = useState<Array<{
    stateName: string;
    stateCode: string;
  }>>([]);
  const [blankRowFill, setBlankRowFill] = useState<{ iorCompanyName: string; iorNumber: string }>({ iorCompanyName: '', iorNumber: '' });
  const [updatedRows, setUpdatedRows] = useState<(string | number | null)[][] | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [isCompleted, setIsCompleted] = useState(false);
  const [pivotData, setPivotData] = useState<Array<{
    fileNumber: string | number | null;
    totalValue: number;
    uniqueParcelCount: number;
    mawbNumber: string | number | null;
  }>>([]);
  const [totalUniqueBags, setTotalUniqueBags] = useState(0);
  const [totalGrossWeight, setTotalGrossWeight] = useState(0);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const currentStepData = STEPS.find(s => s.id === currentStep);
  const currentValues = fieldValues[currentStep] || {};

  const extractUniqueCompanies = (data: SheetData) => {
    const iorNumberIdx = data.headers.findIndex(h => h.toLowerCase() === 'iornumber');
    const iorCompanyNameIdx = data.headers.findIndex(h => h.toLowerCase() === 'iorcompanyname');

    if (iorNumberIdx < 0 || iorCompanyNameIdx < 0) {
      setFindReplaceRows([]);
      return;
    }

    const seen = new Set<string>();
    const rows = [];
    let hasBlank = false;

    // Only process rows 5+ (indices 3+), ignore rows 2-4
    data.rows.forEach((row, idx) => {
      if (idx >= 3) {
        const companyName = String(row[iorCompanyNameIdx] || '').trim();

        if (!companyName) {
          hasBlank = true;
        } else if (!seen.has(companyName)) {
          // Extract unique company names (show each company once)
          seen.add(companyName);
          rows.push({
            oldCompanyName: companyName,
            newCompanyName: companyName,
            newIorNumber: String(row[iorNumberIdx] || '').trim(),
          });
        }
      }
    });

    // Add blank row if there are blanks
    if (hasBlank) {
      rows.push({
        oldCompanyName: 'Blank',
        newCompanyName: '',
        newIorNumber: '',
      });
    }

    setFindReplaceRows(rows);
    setBlankRowFill({ iorCompanyName: '', iorNumber: '' });
  };

  const extractUniqueStates = (data: SheetData) => {
    const itemSellerStateIdx = data.headers.findIndex(h =>
      h.toLowerCase().replace(/[_\s]/g, '') === 'itemsellerstate'
    );

    if (itemSellerStateIdx < 0) {
      setStateReplacements([]);
      return;
    }

    const seen = new Set<string>();
    const rows: any[] = [];

    // Process all rows to find unique states
    data.rows.forEach((row) => {
      let stateName = String(row[itemSellerStateIdx] || '').trim();

      if (stateName && !seen.has(stateName)) {
        seen.add(stateName);
        // Look up state code - try exact match first, then normalize
        let stateCode = INDIAN_STATES[stateName];
        if (!stateCode) {
          // Try finding with case-insensitive match
          const key = Object.keys(INDIAN_STATES).find(k => k.toLowerCase() === stateName.toLowerCase());
          stateCode = key ? INDIAN_STATES[key] : '';
        }
        rows.push({
          stateName,
          stateCode: stateCode || '',
        });
      }
    });

    setStateReplacements(rows);
  };

  const processFile = (file: File) => {
    if (!file.name.endsWith('.xlsx') && !file.name.endsWith('.csv')) {
      alert('Please upload an .xlsx or .csv file');
      return;
    }

    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        let data: SheetData | null = null;

        if (file.name.endsWith('.xlsx')) {
          const workbook = XLSX.read(e.target?.result, { type: 'binary' });
          const sheet = workbook.Sheets[workbook.SheetNames[0]];
          const json = XLSX.utils.sheet_to_json(sheet, { header: 1 });

          if (json.length > 0) {
            const headers = json[0] as string[];
            const rows = json.slice(1) as (string | number | null)[][];
            data = { headers, rows, file };
            setSheetData(data);
            setUpdatedRows(null);
            setCurrentStep(1);
            setFieldValues({
              1: { entryDate: '', importDate: '', arrivalDate: '' },
              2: { portOfEntry: '' },
              3: {},
              4: { preliminaryStatementDate: '' },
            });
            extractUniqueCompanies(data);
            extractUniqueStates(data);
            return;
          }
        } else if (file.name.endsWith('.csv')) {
          Papa.parse(file, {
            header: false,
            skipEmptyLines: true,
            complete: (results) => {
              if (results.data.length > 0) {
                const headers = (results.data[0] as string[]).map(h => String(h).trim());
                const rows = (results.data.slice(1) as (string | number | null)[][]).map(row =>
                  row.map(cell => (cell === '' || cell === null ? null : cell))
                );
                const sheetData = { headers, rows, file };
                setSheetData(sheetData);
                setUpdatedRows(null);
                setCurrentStep(1);
                setFieldValues({
                  1: { entryDate: '', importDate: '', arrivalDate: '' },
                  2: { portOfEntry: '' },
                  3: {},
                });
                extractUniqueCompanies(sheetData);
              }
            },
          });
          return;
        }

      } catch (error) {
        alert('Error parsing file: ' + (error instanceof Error ? error.message : String(error)));
      }
    };

    if (file.name.endsWith('.xlsx')) {
      reader.readAsBinaryString(file);
    } else if (file.name.endsWith('.csv')) {
      reader.readAsText(file);
    }
  };

  const handleFileUpload = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (file) {
      processFile(file);
    }
  };

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(true);
  };

  const handleDragLeave = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);

    const file = e.dataTransfer.files?.[0];
    if (file) {
      processFile(file);
    }
  };

  const handleFieldChange = (key: string, value: string) => {
    setFieldValues(prev => ({
      ...prev,
      [currentStep]: {
        ...prev[currentStep],
        [key]: value,
      },
    }));
  };

  const handleFindReplaceChange = (index: number, field: 'newCompanyName' | 'newIorNumber', value: string) => {
    setFindReplaceRows(prev => {
      const updated = [...prev];
      updated[index] = { ...updated[index], [field]: value };
      return updated;
    });
  };

  const handleStateCodeChange = (index: number, value: string) => {
    setStateReplacements(prev => {
      const updated = [...prev];
      updated[index] = { ...updated[index], stateCode: value };
      return updated;
    });
  };

  const generatePivotTable = () => {
    if (!sheetData) return;

    // Find columns with flexible matching (case-insensitive, handles spaces/underscores)
    const normalizeHeader = (h: string) => h.toLowerCase().replace(/[_\s]/g, '');

    const fileNumberIdx = sheetData.headers.findIndex(h => normalizeHeader(h) === 'filenumber');
    const itemTotalValueIdx = sheetData.headers.findIndex(h => normalizeHeader(h) === 'itemtotalvalueofgoods');
    const packageMarksIdx = sheetData.headers.findIndex(h => normalizeHeader(h) === 'packagemarksandnumbers');
    const hBolIdx = sheetData.headers.findIndex(h => normalizeHeader(h) === 'hbol');
    const mBolIdx = sheetData.headers.findIndex(h => normalizeHeader(h) === 'mbol');
    const itemGrossWeightIdx = sheetData.headers.findIndex(h => normalizeHeader(h) === 'itemgrossweight');

    if (fileNumberIdx < 0 || itemTotalValueIdx < 0 || packageMarksIdx < 0 || hBolIdx < 0 || mBolIdx < 0) {
      const missing = [];
      if (fileNumberIdx < 0) missing.push('fileNumber');
      if (itemTotalValueIdx < 0) missing.push('itemTotalValueOfGoods');
      if (packageMarksIdx < 0) missing.push('packageMarksAndNumbers');
      if (hBolIdx < 0) missing.push('hBOL');
      if (mBolIdx < 0) missing.push('mBOL');
      alert(`Could not find columns: ${missing.join(', ')}`);
      return [];
    }

    const allDataRows = updatedRows || sheetData.rows;
    const dataRowsToProcess = allDataRows.slice(3);

    const lotMap = new Map<string | number | null, {
      totalValue: number;
      hBols: Set<string>;
      mBol: string | number | null;
    }>();

    const globalPackageMarks = new Set<string>();
    let totalWeight = 0;

    dataRowsToProcess.forEach((row) => {
      const fileNumber = row[fileNumberIdx];
      const valueStr = String(row[itemTotalValueIdx] || '0').trim();
      const value = valueStr ? parseFloat(valueStr) : 0;
      const numValue = isNaN(value) ? 0 : value;

      const key = fileNumber;

      if (!lotMap.has(key)) {
        lotMap.set(key, {
          totalValue: 0,
          hBols: new Set(),
          mBol: mBolIdx >= 0 ? row[mBolIdx] : null,
        });
      }

      const lotData = lotMap.get(key)!;
      lotData.totalValue += numValue;

      if (packageMarksIdx >= 0) {
        const marks = String(row[packageMarksIdx] || '').trim();
        // Count each unique bag number globally
        if (marks && marks.length > 0 && marks !== '-' && marks !== '') {
          globalPackageMarks.add(marks);
        }
      }

      if (hBolIdx >= 0) {
        const hbol = String(row[hBolIdx] || '').trim();
        if (hbol) lotData.hBols.add(hbol);
      }

      if (mBolIdx >= 0 && !lotData.mBol) {
        lotData.mBol = row[mBolIdx];
      }

      if (itemGrossWeightIdx >= 0) {
        const weightStr = String(row[itemGrossWeightIdx] || '0').trim();
        const weight = weightStr ? parseFloat(weightStr) : 0;
        const numWeight = isNaN(weight) ? 0 : weight;
        totalWeight += numWeight;
      }
    });

    setTotalUniqueBags(globalPackageMarks.size);
    setTotalGrossWeight(parseFloat(totalWeight.toFixed(2)));

    const pivot = Array.from(lotMap, ([fileNumber, data]) => ({
      fileNumber,
      totalValue: parseFloat(data.totalValue.toFixed(2)),
      uniqueParcelCount: data.hBols.size,
      mawbNumber: data.mBol,
    })).sort((a, b) => {
      const aStr = String(a.fileNumber).toLowerCase();
      const bStr = String(b.fileNumber).toLowerCase();
      return aStr.localeCompare(bStr);
    });

    return pivot;
  };

  const downloadManifest = () => {
    if (!sheetData || !updatedRows || pivotData.length === 0) return;

    const mawbNumber = pivotData[0]?.mawbNumber || 'MANIFEST';
    const filename = `MANIFEST_${mawbNumber}.xlsx`;

    const dataRows = updatedRows.slice(3);
    const ws = XLSX.utils.aoa_to_sheet([sheetData.headers, ...dataRows]);

    for (let i = 0; i < sheetData.headers.length; i++) {
      const cellRef = XLSX.utils.encode_cell({ r: 0, c: i });
      ws[cellRef].s = {
        font: { bold: true, color: { rgb: 'FFFFFF' } },
        fill: { patternType: 'solid', fgColor: { rgb: '0F9ED5' } },
        alignment: { horizontal: 'center', vertical: 'center' }
      };
    }

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Data');
    XLSX.writeFile(wb, filename);
  };

  const handleUpdate = () => {
    if (currentStep === 3) {
      const iorNumberIdx = sheetData!.headers.findIndex(h => h.toLowerCase() === 'iornumber');
      const iorCompanyNameIdx = sheetData!.headers.findIndex(h => h.toLowerCase() === 'iorcompanyname');

      if (iorNumberIdx < 0 || iorCompanyNameIdx < 0) {
        alert('Could not find IOR columns');
        return;
      }

      const hasUpdates = findReplaceRows.some(row => row.newCompanyName || row.newIorNumber);
      if (findReplaceRows.length === 0 || !hasUpdates) {
        alert('No updates to apply');
        return;
      }

      let newRows = updatedRows || sheetData!.rows;

      // Find and replace: iterate through each find-replace row
      findReplaceRows.forEach(frRow => {
        if (frRow.oldCompanyName === 'Blank') {
          // Handle blank rows - find all rows with blank company name
          newRows = newRows.map((row, idx) => {
            const newRow = [...row];
            if (idx >= 3) {
              const currentCompanyName = String(row[iorCompanyNameIdx] || '').trim();
              if (!currentCompanyName) {
                // This is a blank row, update it
                if (frRow.newCompanyName) newRow[iorCompanyNameIdx] = frRow.newCompanyName;
                if (frRow.newIorNumber) newRow[iorNumberIdx] = frRow.newIorNumber;
              }
            }
            return newRow;
          });
        } else {
          // Handle named companies - find all rows with this company name and replace
          newRows = newRows.map((row, idx) => {
            const newRow = [...row];
            if (idx >= 3) {
              const currentCompanyName = String(row[iorCompanyNameIdx] || '').trim();
              if (currentCompanyName === frRow.oldCompanyName) {
                // Find and replace: update both name and IOR
                if (frRow.newCompanyName) newRow[iorCompanyNameIdx] = frRow.newCompanyName;
                if (frRow.newIorNumber) newRow[iorNumberIdx] = frRow.newIorNumber;
              }
            }
            return newRow;
          });
        }
      });

      setUpdatedRows(newRows);
      return;
    }

    const values = fieldValues[currentStep] || {};
    const hasAnyValue = Object.values(values).some(v => typeof v === 'string' && v.trim() !== '');

    if (!sheetData || (!hasAnyValue && currentStep !== 9 && currentStep !== 10)) {
      alert('Please fill at least one field');
      return;
    }

    let newRows = updatedRows || sheetData.rows;

    if (currentStep === 1) {
      const entryDateIdx = sheetData.headers.findIndex(h => h.toLowerCase() === 'entrydate');
      const importDateIdx = sheetData.headers.findIndex(h => h.toLowerCase() === 'importdate');
      const arrivalDateIdx = sheetData.headers.findIndex(h => h.toLowerCase() === 'arrivaldate');

      newRows = newRows.map((row, idx) => {
        const newRow = [...row];
        if (idx >= 3) {
          if (values.entryDate && entryDateIdx >= 0) newRow[entryDateIdx] = values.entryDate;
          if (values.importDate && importDateIdx >= 0) newRow[importDateIdx] = values.importDate;
          if (values.arrivalDate && arrivalDateIdx >= 0) newRow[arrivalDateIdx] = values.arrivalDate;
        }
        return newRow;
      });
    } else if (currentStep === 2) {
      const normalizeHeader = (h: string) => h.toLowerCase().replace(/[_\s]/g, '');
      const portOfEntryIdx = sheetData.headers.findIndex(h => normalizeHeader(h) === 'portofentry');
      const portOfUnladingIdx = sheetData.headers.findIndex(h => normalizeHeader(h) === 'portofunlading');
      newRows = newRows.map((row, idx) => {
        const newRow = [...row];
        if (idx >= 3 && values.portOfEntry) {
          if (portOfEntryIdx >= 0) newRow[portOfEntryIdx] = values.portOfEntry;
          if (portOfUnladingIdx >= 0) newRow[portOfUnladingIdx] = values.portOfEntry;
        }
        return newRow;
      });
    } else if (currentStep === 4) {
      const preliminaryStatementDateIdx = sheetData.headers.findIndex(h => h.toLowerCase() === 'preliminarystatementdate');
      newRows = newRows.map((row, idx) => {
        const newRow = [...row];
        if (idx >= 3 && values.preliminaryStatementDate && preliminaryStatementDateIdx >= 0) {
          newRow[preliminaryStatementDateIdx] = values.preliminaryStatementDate;
        }
        return newRow;
      });
    } else if (currentStep === 5) {
      const firmsIdx = sheetData.headers.findIndex(h => h.toLowerCase() === 'firms');
      newRows = newRows.map((row, idx) => {
        const newRow = [...row];
        if (idx >= 3 && values.firms && firmsIdx >= 0) {
          newRow[firmsIdx] = values.firms;
        }
        return newRow;
      });
    } else if (currentStep === 6) {
      const mBOLIdx = sheetData.headers.findIndex(h => h.toLowerCase() === 'mbol');
      newRows = newRows.map((row, idx) => {
        const newRow = [...row];
        if (idx >= 3 && values.mBOL && mBOLIdx >= 0) {
          newRow[mBOLIdx] = values.mBOL;
        }
        return newRow;
      });
    } else if (currentStep === 7) {
      const exportDateIdx = sheetData.headers.findIndex(h => h.toLowerCase() === 'exportdate');
      newRows = newRows.map((row, idx) => {
        const newRow = [...row];
        if (idx >= 3 && values.exportDate && exportDateIdx >= 0) {
          newRow[exportDateIdx] = values.exportDate;
        }
        return newRow;
      });
    } else if (currentStep === 8) {
      const itemDescriptionIdx = sheetData.headers.findIndex(h =>
        h.toLowerCase().replace(/[_\s]/g, '') === 'itemdescription'
      );
      newRows = newRows.map((row, idx) => {
        const newRow = [...row];
        if (idx >= 3 && values.itemDescription && itemDescriptionIdx >= 0) {
          const currentValue = String(row[itemDescriptionIdx] || '').trim();
          if (currentValue === 'AUTO PARTS') {
            newRow[itemDescriptionIdx] = values.itemDescription;
          }
        }
        return newRow;
      });
    } else if (currentStep === 9) {
      // Find itemGrossWeight column - try exact match first, then partial match
      let itemGrossWeightIdx = sheetData.headers.findIndex(h =>
        h.toLowerCase().replace(/[_\s]/g, '') === 'itemgrossweight'
      );

      // If not found, try to find column containing 'weight' and 'gross'
      if (itemGrossWeightIdx < 0) {
        itemGrossWeightIdx = sheetData.headers.findIndex(h => {
          const normalized = h.toLowerCase().replace(/[_\s]/g, '');
          return (normalized.includes('gross') && normalized.includes('weight')) ||
                 (normalized.includes('weight') && h.toLowerCase().includes('item'));
        });
      }

      newRows = newRows.map((row, idx) => {
        const newRow = [...row];
        if (idx >= 3 && itemGrossWeightIdx >= 0) {
          const value = row[itemGrossWeightIdx];
          if (value !== null && value !== undefined && value !== '') {
            const num = parseFloat(String(value));
            if (!isNaN(num)) {
              // Truncate to 2 decimal places and format to always show 2 decimal places
              const truncated = Math.trunc(num * 100) / 100;
              newRow[itemGrossWeightIdx] = truncated.toFixed(2);
            }
          }
        }
        return newRow;
      });
    } else if (currentStep === 10) {
      const itemSellerStateIdx = sheetData.headers.findIndex(h =>
        h.toLowerCase().replace(/[_\s]/g, '') === 'itemsellerstate'
      );
      newRows = newRows.map((row, idx) => {
        const newRow = [...row];
        if (idx >= 3 && itemSellerStateIdx >= 0) {
          const stateName = String(row[itemSellerStateIdx] || '').trim();
          const stateReplacement = stateReplacements.find(s => s.stateName === stateName);
          if (stateReplacement && stateReplacement.stateCode) {
            newRow[itemSellerStateIdx] = stateReplacement.stateCode;
          }
        }
        return newRow;
      });
    }

    setUpdatedRows(newRows);
  };

  const handleNextStep = () => {
    if (currentStep < STEPS.length) {
      setCurrentStep(currentStep + 1);
    }
  };

  const handlePreviousStep = () => {
    if (currentStep > 1) {
      setCurrentStep(currentStep - 1);
    }
  };

  const allRows = (updatedRows || sheetData?.rows || []) as (string | number | null)[][];
  const displayRows = allRows.slice(3);
  const displayHeaders = sheetData?.headers || [];

  return (
    <div className="space-y-6">
      {!sheetData ? (
        <div
          onDragOver={handleDragOver}
          onDragLeave={handleDragLeave}
          onDrop={handleDrop}
          className={`bg-white rounded-lg shadow-sm border-2 border-dashed p-8 transition-colors ${
            isDragging
              ? 'border-orange-500 bg-orange-50'
              : 'border-orange-200'
          }`}
        >
          <div className="text-center space-y-4">
            <h2 className="text-2xl font-semibold text-gray-900">Upload Manifest File</h2>
            <p className="text-gray-600">Drag and drop your file here or click to browse</p>

            <div className="mt-6">
              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx,.csv"
                onChange={handleFileUpload}
                className="hidden"
              />
              <button
                onClick={() => fileInputRef.current?.click()}
                className="inline-flex items-center px-6 py-3 bg-orange-500 text-white font-medium rounded-lg hover:bg-orange-600 transition-colors"
              >
                <span className="mr-2">📁</span> Choose File
              </button>
            </div>
            <p className="text-xs text-gray-500 mt-4">Supported formats: .xlsx, .csv</p>
          </div>
        </div>
      ) : (
        <div className="space-y-4">
          <div className="flex items-center justify-between bg-white rounded-lg shadow-sm border border-orange-200 p-4">
            <div>
              <p className="text-sm text-gray-600">File loaded: <span className="font-semibold text-gray-900">{sheetData.file.name}</span></p>
              <p className="text-xs text-gray-500 mt-1">{sheetData.rows.length} rows</p>
            </div>
            <button
              onClick={() => {
                setSheetData(null);
                setUpdatedRows(null);
                setCurrentStep(1);
                if (fileInputRef.current) fileInputRef.current.value = '';
              }}
              className="px-4 py-2 text-orange-600 font-medium hover:bg-orange-50 rounded-lg transition-colors"
            >
              Upload Different File
            </button>
          </div>

          {/* Step Indicator */}
          <div className="bg-white rounded-lg shadow-sm border border-orange-200 p-4">
            <div className="flex items-center justify-between">
              <div>
                <p className="text-sm font-semibold text-gray-900">
                  Step {currentStep} of {STEPS.length}
                </p>
                <p className="text-lg font-bold text-orange-600 mt-1">{currentStepData?.title}</p>
              </div>
              <div className="flex gap-2">
                {STEPS.map((step) => (
                  <div
                    key={step.id}
                    className={`w-10 h-10 rounded-full flex items-center justify-center font-semibold transition-colors ${
                      step.id === currentStep
                        ? 'bg-orange-500 text-white'
                        : step.id < currentStep
                        ? 'bg-green-500 text-white'
                        : 'bg-gray-300 text-gray-700'
                    }`}
                  >
                    {step.id < currentStep ? '✓' : step.id}
                  </div>
                ))}
              </div>
            </div>
          </div>

          {/* Step Content */}
          {!isCompleted && (
          <div className="bg-white rounded-lg shadow-sm border border-orange-200 p-6 space-y-4">
            <div>
              <p className="text-sm text-gray-600 mb-4">{currentStepData?.description}</p>
            </div>

            {currentStep === 1 && (
              <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-2">
                    Entry Date (Column F)
                  </label>
                  <input
                    type="text"
                    placeholder={currentStepData?.placeholder}
                    value={currentValues.entryDate || ''}
                    onChange={(e) => handleFieldChange('entryDate', e.target.value.replace(/\D/g, '').slice(0, 8))}
                    maxLength={8}
                    className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-orange-500 focus:border-transparent"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-2">
                    Import Date (Column G)
                  </label>
                  <input
                    type="text"
                    placeholder={currentStepData?.placeholder}
                    value={currentValues.importDate || ''}
                    onChange={(e) => handleFieldChange('importDate', e.target.value.replace(/\D/g, '').slice(0, 8))}
                    maxLength={8}
                    className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-orange-500 focus:border-transparent"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-2">
                    Arrival Date (Column H)
                  </label>
                  <input
                    type="text"
                    placeholder={currentStepData?.placeholder}
                    value={currentValues.arrivalDate || ''}
                    onChange={(e) => handleFieldChange('arrivalDate', e.target.value.replace(/\D/g, '').slice(0, 8))}
                    maxLength={8}
                    className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-orange-500 focus:border-transparent"
                  />
                </div>
              </div>
            )}

            {currentStep === 2 && (
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-2">
                  Port of Entry (Column J)
                </label>
                <input
                  type="text"
                  placeholder={currentStepData?.placeholder}
                  value={currentValues.portOfEntry || ''}
                  onChange={(e) => handleFieldChange('portOfEntry', e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-orange-500 focus:border-transparent"
                />
              </div>
            )}

            {currentStep === 3 && (
              <div className="space-y-2">
                <h4 className="text-sm font-semibold text-gray-700">Find and Replace - Update Company Names and IOR Numbers</h4>
                <div className="border border-gray-300 rounded-lg overflow-hidden">
                  <div className="bg-gray-100 grid grid-cols-3 gap-0">
                    <div className="px-4 py-2 font-semibold text-sm text-gray-700 border-r">
                      Old Company Name
                    </div>
                    <div className="px-4 py-2 font-semibold text-sm text-gray-700 border-r">
                      New Company Name
                    </div>
                    <div className="px-4 py-2 font-semibold text-sm text-gray-700">
                      New IOR Number
                    </div>
                  </div>
                  <div className="max-h-80 overflow-y-auto">
                    {findReplaceRows.length > 0 ? (
                      findReplaceRows.map((row, idx) => (
                        <div key={idx} className="grid grid-cols-3 gap-0 border-t border-gray-200 hover:bg-orange-50">
                          <div className="px-3 py-2 text-sm border-r border-gray-200 bg-gray-50 flex items-center">
                            {row.oldCompanyName}
                          </div>
                          <input
                            type="text"
                            placeholder="Enter new company name"
                            value={row.newCompanyName}
                            onChange={(e) => handleFindReplaceChange(idx, 'newCompanyName', e.target.value)}
                            className="px-3 py-2 text-sm border-r border-gray-200 focus:outline-none focus:bg-white focus:ring-2 focus:ring-orange-500"
                          />
                          <input
                            type="text"
                            placeholder="Enter new IOR"
                            value={row.newIorNumber}
                            onChange={(e) => handleFindReplaceChange(idx, 'newIorNumber', e.target.value)}
                            className="px-3 py-2 text-sm focus:outline-none focus:bg-white focus:ring-2 focus:ring-orange-500"
                          />
                        </div>
                      ))
                    ) : (
                      <div className="px-4 py-3 text-sm text-gray-500">No companies found</div>
                    )}
                  </div>
                </div>
                <p className="text-xs text-gray-500">
                  {findReplaceRows.length} entries (including blanks if present)
                </p>
              </div>
            )}

            {currentStep === 4 && (
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-2">
                  Preliminary Statement Date (Column S)
                </label>
                <input
                  type="text"
                  placeholder={currentStepData?.placeholder}
                  value={currentValues.preliminaryStatementDate || ''}
                  onChange={(e) => handleFieldChange('preliminaryStatementDate', e.target.value.replace(/\D/g, '').slice(0, 8))}
                  maxLength={8}
                  className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-orange-500 focus:border-transparent"
                />
              </div>
            )}

            {currentStep === 5 && (
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-2">
                  Firms (Column U)
                </label>
                <input
                  type="text"
                  placeholder={currentStepData?.placeholder}
                  value={currentValues.firms || ''}
                  onChange={(e) => handleFieldChange('firms', e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-orange-500 focus:border-transparent"
                />
              </div>
            )}

            {currentStep === 6 && (
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-2">
                  mBOL (Column AB)
                </label>
                <input
                  type="text"
                  placeholder={currentStepData?.placeholder}
                  value={currentValues.mBOL || ''}
                  onChange={(e) => handleFieldChange('mBOL', e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-orange-500 focus:border-transparent"
                />
              </div>
            )}

            {currentStep === 7 && (
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-2">
                  Export Date (Column AK)
                </label>
                <input
                  type="text"
                  placeholder={currentStepData?.placeholder}
                  value={currentValues.exportDate || ''}
                  onChange={(e) => handleFieldChange('exportDate', e.target.value.replace(/\D/g, '').slice(0, 8))}
                  maxLength={8}
                  className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-orange-500 focus:border-transparent"
                />
              </div>
            )}

            {currentStep === 8 && (
              <div className="space-y-4">
                <div className="bg-blue-50 border border-blue-200 rounded-lg p-4">
                  <p className="text-sm text-blue-900">
                    <span className="font-semibold">Find:</span> AUTO PARTS
                  </p>
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-2">
                    Replace with
                  </label>
                  <input
                    type="text"
                    placeholder={currentStepData?.placeholder}
                    value={currentValues.itemDescription || ''}
                    onChange={(e) => handleFieldChange('itemDescription', e.target.value)}
                    className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-orange-500 focus:border-transparent"
                  />
                </div>
              </div>
            )}

            {currentStep === 9 && (
              <div className="bg-green-50 border border-green-200 rounded-lg p-4">
                <p className="text-sm text-green-900">
                  All values in <span className="font-semibold">Item Gross Weight (Column BI)</span> will be truncated to 2 decimal places across the entire column.
                </p>
                <p className="text-xs text-green-700 mt-2">
                  Example: 123.456 → 123.45, 99.999 → 99.99
                </p>
              </div>
            )}

            {currentStep === 10 && (
              <div className="space-y-2">
                <h4 className="text-sm font-semibold text-gray-700">State Name to Code Conversion</h4>
                <div className="border border-gray-300 rounded-lg overflow-hidden">
                  <div className="bg-gray-100 grid grid-cols-2 gap-0">
                    <div className="px-4 py-2 font-semibold text-sm text-gray-700 border-r">
                      State Name
                    </div>
                    <div className="px-4 py-2 font-semibold text-sm text-gray-700">
                      State Code
                    </div>
                  </div>
                  <div className="max-h-80 overflow-y-auto">
                    {stateReplacements.length > 0 ? (
                      stateReplacements.map((state, idx) => (
                        <div key={idx} className="grid grid-cols-2 gap-0 border-t border-gray-200 hover:bg-orange-50">
                          <div className="px-3 py-2 text-sm border-r border-gray-200 bg-gray-50 flex items-center">
                            {state.stateName}
                          </div>
                          <input
                            type="text"
                            placeholder="Enter state code"
                            value={state.stateCode}
                            onChange={(e) => handleStateCodeChange(idx, e.target.value)}
                            maxLength={2}
                            className="px-3 py-2 text-sm font-semibold text-blue-600 focus:outline-none focus:bg-white focus:ring-2 focus:ring-orange-500"
                          />
                        </div>
                      ))
                    ) : (
                      <div className="px-4 py-3 text-sm text-gray-500">No states found</div>
                    )}
                  </div>
                </div>
                <p className="text-xs text-gray-500">
                  {stateReplacements.length} states will be converted to their 2-digit codes
                </p>
              </div>
            )}

            <button
              onClick={handleUpdate}
              className="w-full px-6 py-3 bg-orange-500 text-white font-medium rounded-lg hover:bg-orange-600 transition-colors"
            >
              Update All Rows
            </button>

            {updatedRows && (
              <div className="space-y-3">
                <p className="text-sm text-green-600 font-medium">✓ Data updated successfully</p>
                <div className="flex gap-3">
                  {currentStep > 1 && (
                    <button
                      onClick={handlePreviousStep}
                      className="flex-1 px-4 py-2 border border-gray-300 text-gray-700 font-medium rounded-lg hover:bg-gray-50 transition-colors"
                    >
                      ← Previous Step
                    </button>
                  )}
                  {currentStep < STEPS.length && (
                    <button
                      onClick={handleNextStep}
                      className="flex-1 px-4 py-2 bg-orange-500 text-white font-medium rounded-lg hover:bg-orange-600 transition-colors"
                    >
                      Next Step →
                    </button>
                  )}
                  {currentStep === STEPS.length && (
                    <button
                      onClick={() => {
                        const pivot = generatePivotTable();
                        if (pivot) {
                          setPivotData(pivot);
                          setIsCompleted(true);
                        }
                      }}
                      className="flex-1 px-4 py-2 bg-green-600 text-white font-medium rounded-lg hover:bg-green-700 transition-colors"
                    >
                      ✓ Complete
                    </button>
                  )}
                </div>
              </div>
            )}
          </div>
          )}

          {/* Pivot Table */}
          {isCompleted && pivotData.length > 0 && (
            <div className="bg-white rounded-lg shadow-sm border border-orange-200 overflow-hidden">
              <div className="px-4 py-3 bg-orange-100 border-b border-orange-200">
                <div className="flex items-center justify-between">
                  <h3 className="text-sm font-semibold text-gray-900">Lot-wise Total Item Value</h3>
                  <div className="flex gap-2">
                    <button
                      onClick={downloadManifest}
                      className="text-sm bg-green-600 hover:bg-green-700 text-white font-medium px-4 py-2 rounded"
                    >
                      ↓ Download MANIFEST
                    </button>
                    <button
                      onClick={() => setIsCompleted(false)}
                      className="text-sm text-orange-600 hover:text-orange-700 font-medium"
                    >
                      ← Back to Edit
                    </button>
                  </div>
                </div>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full">
                  <thead>
                    <tr className="bg-orange-50 border-b border-orange-200">
                      <th className="px-4 py-3 text-left text-sm font-semibold text-gray-900">
                        Lot (FileNumber)
                      </th>
                      <th className="px-4 py-3 text-left text-sm font-semibold text-gray-900">
                        Total Item Value
                      </th>
                      <th className="px-4 py-3 text-left text-sm font-semibold text-gray-900">
                        UniqueParcelCount
                      </th>
                      <th className="px-4 py-3 text-left text-sm font-semibold text-gray-900">
                        MAWB Number
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    {pivotData.map((item, idx) => (
                      <tr key={idx} className={idx % 2 === 0 ? 'bg-white' : 'bg-orange-50'}>
                        <td className="px-4 py-2 text-sm text-gray-700">{item.fileNumber}</td>
                        <td className="px-4 py-2 text-sm text-gray-900 font-medium">
                          {item.totalValue.toFixed(2)}
                        </td>
                        <td className="px-4 py-2 text-sm text-gray-700">{item.uniqueParcelCount}</td>
                        <td className="px-4 py-2 text-sm text-gray-700">{item.mawbNumber}</td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot>
                    <tr className="bg-orange-100 border-t border-orange-200 font-semibold">
                      <td className="px-4 py-3 text-sm text-gray-900">Total</td>
                      <td className="px-4 py-3 text-sm text-gray-900">
                        {pivotData.reduce((sum, item) => sum + item.totalValue, 0).toFixed(2)}
                      </td>
                      <td className="px-4 py-3 text-sm text-gray-900">
                        {pivotData.reduce((sum, item) => sum + item.uniqueParcelCount, 0)}
                      </td>
                      <td className="px-4 py-3 text-sm text-gray-900">-</td>
                    </tr>
                  </tfoot>
                </table>
              </div>
              <div className="px-4 py-4 bg-white border-t border-orange-200 space-y-3">
                <div className="flex items-center justify-between">
                  <span className="text-sm font-semibold text-gray-900">Total Unique Bag Count:</span>
                  <span className="text-lg font-bold text-orange-600">{totalUniqueBags}</span>
                </div>
                <div className="flex items-center justify-between pt-2 border-t border-orange-100">
                  <span className="text-sm font-semibold text-gray-900">Total Gross Weight:</span>
                  <span className="text-lg font-bold text-orange-600">{totalGrossWeight.toFixed(2)}</span>
                </div>
              </div>
            </div>
          )}

          {/* Data Table */}
          <div className="bg-white rounded-lg shadow-sm border border-orange-200 overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full">
                <thead>
                  <tr className="bg-orange-50 border-b border-orange-200">
                    {displayHeaders.map((header, idx) => (
                      <th
                        key={idx}
                        className="px-4 py-3 text-left text-sm font-semibold text-gray-900 whitespace-nowrap"
                      >
                        {header}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {displayRows.slice(0, 20).map((row, rowIdx) => (
                    <tr
                      key={rowIdx}
                      className={rowIdx % 2 === 0 ? 'bg-white' : 'bg-orange-50'}
                    >
                      {row.map((cell, cellIdx) => (
                        <td
                          key={cellIdx}
                          className="px-4 py-2 text-sm text-gray-700 whitespace-nowrap"
                        >
                          {cell === null || cell === undefined ? '-' : String(cell)}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="bg-orange-50 border-t border-orange-200 px-4 py-3 text-xs text-gray-600">
              Showing {Math.min(20, displayRows.length)} of {displayRows.length} rows
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
