'use client';

import { useState, useRef } from 'react';
import * as XLSX from 'xlsx';
import Papa from 'papaparse';
import ExcelJS from 'exceljs';

interface LookupResult {
  carrier: string;
  bagNumbers: number[];
}

export default function LHRPreAlert() {
  const [isDraggingManifest, setIsDraggingManifest] = useState(false);
  const [isDraggingExcel, setIsDraggingExcel] = useState(false);
  const [manifestFile, setManifestFile] = useState<File | null>(null);
  const [excelFile, setExcelFile] = useState<File | null>(null);
  const [results, setResults] = useState<LookupResult[]>([]);
  const [isProcessing, setIsProcessing] = useState(false);
  const [roundingMessage, setRoundingMessage] = useState('');
  const [isProcessed, setIsProcessed] = useState(false);
  const [hvAwbs, setHvAwbs] = useState<string[]>([]);
  const [hvInvoices, setHvInvoices] = useState<Map<string, File>>(new Map());
  const [draggingAwb, setDraggingAwb] = useState<string | null>(null);
  const [totalUniqueBags, setTotalUniqueBags] = useState(0);
  const [totalParcels, setTotalParcels] = useState(0);
  const [emailData, setEmailData] = useState({
    mawb: '',
    flightInfo: '',
    eta: ''
  });
  const [showEmailModal, setShowEmailModal] = useState(false);
  const [emailFlow, setEmailFlow] = useState<'custom' | 'predefined' | null>(null);
  const [customTo, setCustomTo] = useState('');
  const [customCc, setCustomCc] = useState('');
  const [attachmentFiles, setAttachmentFiles] = useState<Map<string, Blob>>(new Map());

  const predefinedTo = [
    'Syed Yahiya <support@ajww.co.uk>',
    'importexpress@ajww.co.uk <importexpress@ajww.co.uk>'
  ];

  const predefinedCc = [
    'Sen <Sen@ajww.co.uk>',
    'Senthil BOP <senthil@ajww.co.uk>',
    'Mukesh <ukexpress@ajww.co.uk>',
    'ukexpress2@ajwwbo.com <ukexpress2@ajwwbo.com>',
    'ukexpress3@ajwwbo.com <ukexpress3@ajwwbo.com>',
    'Harvinder Parmar <hparmar@ajww.co.uk>',
    'Rakesh Kumar <rakesh.kumar@xindus.net>',
    'Karan Singh <karan@xindus.net>',
    'Last Mile Ops Team <lastmileops@xindus.net>',
    'Operations <Operations@xindus.net>',
    'Jaideep Singh <jaideep.singh@xindus.net>',
    'Anupama Jaiswal <anupama@xindus.net>'
  ];

  const manifestInputRef = useRef<HTMLInputElement>(null);
  const excelInputRef = useRef<HTMLInputElement>(null);

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
  };

  const handleManifestDragLeave = () => {
    setIsDraggingManifest(false);
  };

  const handleExcelDragLeave = () => {
    setIsDraggingExcel(false);
  };

  const handleManifestDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDraggingManifest(false);
    const files = e.dataTransfer.files;
    if (files.length > 0 && files[0].name.startsWith('MANIFEST')) {
      setManifestFile(files[0]);
    }
  };

  const handleExcelDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDraggingExcel(false);
    const files = e.dataTransfer.files;
    if (files.length > 0 && (files[0].name.endsWith('.xlsx') || files[0].name.endsWith('.xls'))) {
      setExcelFile(files[0]);
    }
  };

  const handleManifestClick = () => {
    manifestInputRef.current?.click();
  };

  const handleExcelClick = () => {
    excelInputRef.current?.click();
  };

  const handleManifestFileSelect = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (files && files.length > 0 && files[0].name.startsWith('MANIFEST')) {
      setManifestFile(files[0]);
    }
  };

  const handleExcelFileSelect = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (files && files.length > 0 && (files[0].name.endsWith('.xlsx') || files[0].name.endsWith('.xls'))) {
      setExcelFile(files[0]);
    }
  };

  const handleHvInvoiceDragOver = (e: React.DragEvent, awb: string) => {
    e.preventDefault();
    setDraggingAwb(awb);
  };

  const handleHvInvoiceDragLeave = () => {
    setDraggingAwb(null);
  };

  const handleHvInvoiceDrop = (e: React.DragEvent, awb: string) => {
    e.preventDefault();
    setDraggingAwb(null);
    const files = e.dataTransfer.files;
    if (files.length > 0 && files[0].name.endsWith('.xlsx')) {
      const newInvoices = new Map(hvInvoices);
      newInvoices.set(awb, files[0]);
      setHvInvoices(newInvoices);
    }
  };

  const buildEmailContent = () => {
    // Build shipment details table with borders
    const shipmentData = [
      ['MAWB #', emailData.mawb || '[MAWB]'],
      ['Origin / Dest', 'DEL-LHR'],
      ['Flight Number / Date', emailData.flightInfo || '[Flight Number / Date]'],
      ['ETA / ETD', emailData.eta || '[DATE]'],
      ['Total Bag Quantity', `${totalUniqueBags} Bags`],
      ['Total Weight', '650 KG'],
      ['Total Parcels', totalParcels.toString()]
    ];

    // Calculate widths for shipment table
    const col1Width = Math.max(...shipmentData.map(row => row[0].length), 18);
    const col2Width = Math.max(...shipmentData.map(row => row[1].length), 18);

    // Build shipment table with borders
    const borderLine = `┌─${'-'.repeat(col1Width)}─┬─${'-'.repeat(col2Width)}─┐`;
    const separatorLine = `├─${'-'.repeat(col1Width)}─┼─${'-'.repeat(col2Width)}─┤`;
    const bottomLine = `└─${'-'.repeat(col1Width)}─┴─${'-'.repeat(col2Width)}─┘`;

    const shipmentRows = shipmentData.map(row =>
      `│ ${row[0].padEnd(col1Width)} │ ${row[1].padEnd(col2Width)} │`
    );

    const shipmentTable = [
      borderLine,
      shipmentRows[0],
      separatorLine,
      ...shipmentRows.slice(1),
      bottomLine
    ].join('\n');

    // Build LM Carrier table with borders
    const carrierData = results.map(result => [result.carrier, result.bagNumbers.join(', ')]);
    const carrierCol1Width = Math.max(...carrierData.map(row => row[0].length), 10, 'LM Carrier'.length);
    const carrierCol2Width = Math.max(...carrierData.map(row => row[1].length), 10, 'Bag Number'.length);

    const carrierBorderLine = `┌─${'-'.repeat(carrierCol1Width)}─┬─${'-'.repeat(carrierCol2Width)}─┐`;
    const carrierSeparatorLine = `├─${'-'.repeat(carrierCol1Width)}─┼─${'-'.repeat(carrierCol2Width)}─┤`;
    const carrierBottomLine = `└─${'-'.repeat(carrierCol1Width)}─┴─${'-'.repeat(carrierCol2Width)}─┘`;

    const carrierHeaderRow = `│ ${'LM Carrier'.padEnd(carrierCol1Width)} │ ${'Bag Number'.padEnd(carrierCol2Width)} │`;
    const carrierRows = carrierData.map(row =>
      `│ ${row[0].padEnd(carrierCol1Width)} │ ${row[1].padEnd(carrierCol2Width)} │`
    );

    const carrierTable = [
      carrierBorderLine,
      carrierHeaderRow,
      carrierSeparatorLine,
      ...carrierRows,
      carrierBottomLine
    ].join('\n');

    return `PRE-ALERT – XINDUS to AJWW - ${emailData.mawb || '[MAWB]'} - ${emailData.flightInfo.split('/')[0] || '[AIRLINE]'} - ${emailData.eta || '[DATE]'}

Dear team,

Please find the shipment details below for the flight arriving at LHR on ${emailData.eta || '20th June 2026'}.

${shipmentTable}

Please let us know if anything is required from our end.

${carrierTable}

There are ${hvAwbs.length} high value shipment${hvAwbs.length !== 1 ? 's' : ''} in this MAWB that require special attention.

PFA: final MAWB copy${hvAwbs.length > 1 ? ', invoices' : ''} and Manifests

Regards,
Reyansh`;
  };

  const copyEmailToClipboard = () => {
    const emailContent = buildEmailContent();
    navigator.clipboard.writeText(emailContent);
    alert('Email copied to clipboard!');
  };

  const downloadFile = (blob: Blob, filename: string) => {
    const url = window.URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    window.URL.revokeObjectURL(url);
  };

  const handleDownloadDeliveryManifest = () => {
    const filename = `Delivery_Manifest_${emailData.mawb || 'UNKNOWN'}.xlsx`;
    const blob = attachmentFiles.get(filename);
    if (blob) {
      downloadFile(blob, filename);
    } else {
      alert('Delivery manifest not found. Please process files first.');
    }
  };

  const handleDownloadLHRManifest = () => {
    const filename = `LHR_MANIFEST_${emailData.mawb || 'UNKNOWN'}.xlsx`;
    const blob = attachmentFiles.get(filename);
    if (blob) {
      downloadFile(blob, filename);
    } else {
      alert('LHR manifest not found. Please process files first.');
    }
  };

  const handleDownloadInvoice = (awb: string) => {
    const invoiceFile = hvInvoices.get(awb);
    if (invoiceFile) {
      downloadFile(invoiceFile, `${awb}_INVOICE.xlsx`);
    } else {
      alert('Invoice file not found.');
    }
  };

  const handleDownloadAll = async () => {
    try {
      // Create JSZip instance (using native browser zip if available or download individually)
      const allFiles: Array<{filename: string, blob: Blob}> = [];

      // Add manifest files
      const deliveryFilename = `Delivery_Manifest_${emailData.mawb || 'UNKNOWN'}.xlsx`;
      const lhrFilename = `LHR_MANIFEST_${emailData.mawb || 'UNKNOWN'}.xlsx`;

      const deliveryBlob = attachmentFiles.get(deliveryFilename);
      const lhrBlob = attachmentFiles.get(lhrFilename);

      if (deliveryBlob) allFiles.push({filename: deliveryFilename, blob: deliveryBlob});
      if (lhrBlob) allFiles.push({filename: lhrFilename, blob: lhrBlob});

      // Add invoice files
      hvInvoices.forEach((invoiceFile, awb) => {
        allFiles.push({filename: `${awb}_INVOICE.xlsx`, blob: invoiceFile});
      });

      if (allFiles.length === 0) {
        alert('No files to download. Please process files first.');
        return;
      }

      // Download each file individually
      for (const file of allFiles) {
        await new Promise(resolve => setTimeout(resolve, 200)); // Small delay between downloads
        downloadFile(file.blob, file.filename);
      }

      alert(`✅ Downloaded ${allFiles.length} file(s) successfully!`);
    } catch (error: any) {
      alert(`❌ Error downloading files:\n${error.message}`);
    }
  };

  const processFiles = async () => {
    console.log('Process Files clicked');
    if (!manifestFile || !excelFile) {
      alert('Please upload both files');
      return;
    }

    setIsProcessing(true);
    console.log('Starting to process files...');

    try {
      // Parse LHR Manifest (CSV)
      console.log('Parsing manifest file:', manifestFile.name);
      const manifestData = await new Promise<string>((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = (e) => resolve(e.target?.result as string);
        reader.onerror = () => reject(new Error('Failed to read manifest file'));
        reader.readAsText(manifestFile);
      });

      console.log('Manifest data loaded, parsing CSV...');
      const manifestRows: string[][] = [];
      await new Promise<void>((resolve) => {
        Papa.parse(manifestData, {
          header: false,
          skipEmptyLines: true,
          step: (row) => {
            manifestRows.push(row.data as string[]);
          },
          complete: () => resolve(),
        });
      });

      console.log('Manifest rows parsed:', manifestRows.length);

      // Column letter to index conversion helper
      const columnLetterToIndex = (col: string) => {
        let index = 0;
        for (let i = 0; i < col.length; i++) {
          index = index * 26 + (col.charCodeAt(i) - 64);
        }
        return index - 1;
      };

      const columnAwIdx = columnLetterToIndex('AW');
      const manifestBagNumIdx = columnLetterToIndex('BB');

      // Round column AW to 3 decimal places
      let roundedCount = 0;
      for (let i = 1; i < manifestRows.length; i++) {
        const row = manifestRows[i];
        if (row[columnAwIdx] !== undefined && row[columnAwIdx] !== null && row[columnAwIdx] !== '') {
          const value = parseFloat(String(row[columnAwIdx]));
          if (!isNaN(value)) {
            row[columnAwIdx] = String(parseFloat(value.toFixed(3)));
            roundedCount++;
          }
        }
      }
      console.log(`Rounded ${roundedCount} values in column AW to 3 decimal places`);
      setRoundingMessage(`✓ Rounded ${roundedCount} values in column AW to 3 decimal places`);

      // Parse T86 Excel
      console.log('Parsing Excel file:', excelFile.name);
      const excelData = await new Promise<ArrayBuffer>((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = (e) => resolve(e.target?.result as ArrayBuffer);
        reader.onerror = () => reject(new Error('Failed to read Excel file'));
        reader.readAsArrayBuffer(excelFile);
      });

      console.log('Excel data loaded, parsing workbook...');
      const xlsxWorkbook = XLSX.read(excelData, { type: 'array' });
      const excelRows = XLSX.utils.sheet_to_json(xlsxWorkbook.Sheets[xlsxWorkbook.SheetNames[0]], {
        header: 1,
      }) as (string | number)[][];

      console.log('Excel rows parsed:', excelRows.length);

      // Use direct column indices
      const manifestAwbIdx = columnLetterToIndex('AC');      // Column AC = index 28
      const manifestBagIdx = columnLetterToIndex('BB');      // Column BB = index 53
      const excelAwbIdx = columnLetterToIndex('N');          // Column N = index 13
      const excelLmIdx = columnLetterToIndex('BW');          // Column BW = index 74
      const excelBagIdx = columnLetterToIndex('P');          // Column P = index 15
      const excelForwardingIdx = columnLetterToIndex('AY');  // Column AY = index 50

      console.log('Using direct column indices:');
      console.log('Manifest AWB idx:', manifestAwbIdx, '(AC)');
      console.log('Manifest Bag idx:', manifestBagIdx, '(BB)');
      console.log('Excel AWB idx:', excelAwbIdx, '(N)');
      console.log('Excel LM idx:', excelLmIdx, '(BW)');

      // Build AWB to Bags mapping from manifest (one AWB can have multiple bags)
      console.log('Building AWB to Bags mapping from manifest...');
      const awbToBagsMap = new Map<string, number[]>();
      const sampleAwbs: string[] = [];
      const testAwbRows: string[] = [];

      for (let i = 1; i < manifestRows.length; i++) {
        const row = manifestRows[i];
        const awb = String(row[manifestAwbIdx] || '').trim();
        const bagString = String(row[manifestBagIdx] || '').trim();

        // Parse comma-separated bag numbers
        const bags = bagString
          .split(',')
          .map((b) => parseInt(b.trim(), 10))
          .filter((b) => !isNaN(b));

        // Track X000816698
        if (awb === 'X000816698') {
          testAwbRows.push(`Row ${i}: AWB=${awb}, Bags=${bags.join(',')}`);
        }

        if (awb && bags.length > 0) {
          if (!awbToBagsMap.has(awb)) {
            awbToBagsMap.set(awb, []);
          }
          bags.forEach((bag) => awbToBagsMap.get(awb)!.push(bag));

          if (sampleAwbs.length < 5) {
            sampleAwbs.push(`${awb} -> Bags ${awbToBagsMap.get(awb)!.join(', ')}`);
          }
        }
      }
      console.log('X000816698 rows in manifest:', testAwbRows);
      console.log('AWB to Bags mapping created:', awbToBagsMap.size, 'entries');
      console.log('Sample mappings:', sampleAwbs);

      // Check specific AWB
      const testAwb = 'X000816698';
      console.log(`Bags for AWB ${testAwb}:`, awbToBagsMap.get(testAwb));

      // Show all unique bags found
      const allBags = new Set<number>();
      awbToBagsMap.forEach((bags) => bags.forEach((b) => allBags.add(b)));
      const uniqueBags = Array.from(allBags).sort((a, b) => a - b);
      console.log('All unique bags in manifest:', uniqueBags);
      console.log('Total unique bags:', uniqueBags.length);

      // Process T86 Excel - lookup AWBs and group by Last Mile Service carrier
      console.log('Processing T86 Excel rows...');
      const carrierBagMap = new Map<string, Set<number>>();
      const sampleMatches: string[] = [];
      let matchCount = 0;
      let testAwbFound = false;

      for (let i = 1; i < excelRows.length; i++) {
        const row = excelRows[i];
        const awb = String(row[excelAwbIdx] || '').trim();
        const carrier = String(row[excelLmIdx] || '').trim();

        // Log if we find the test AWB
        if (awb === 'X000816698') {
          console.log(`Found X000816698 in Excel at row ${i}: carrier="${carrier}", has bags in map: ${awbToBagsMap.has(awb)}`);
          testAwbFound = true;
        }

        if (awb && awbToBagsMap.has(awb) && carrier) {
          const bags = awbToBagsMap.get(awb)!;

          if (!carrierBagMap.has(carrier)) {
            carrierBagMap.set(carrier, new Set());
          }

          // Add ALL bags for this AWB
          bags.forEach((bag) => {
            carrierBagMap.get(carrier)!.add(bag);
          });

          matchCount++;
          if (sampleMatches.length < 5) {
            sampleMatches.push(`AWB: ${awb}, Bags: ${bags.join(', ')}, Carrier: ${carrier}`);
          }
        }
      }
      console.log('Test AWB X000816698 found in Excel:', testAwbFound);
      console.log('Carrier bag map created:', carrierBagMap.size, 'carriers');
      console.log('Total matches found:', matchCount);
      console.log('Sample matches:', sampleMatches);

      // Convert to result format
      const finalResults: LookupResult[] = Array.from(carrierBagMap, ([carrier, bags]) => ({
        carrier,
        bagNumbers: Array.from(bags).sort((a, b) => a - b),
      })).sort((a, b) => a.carrier.localeCompare(b.carrier));

      console.log('Final results:', finalResults);
      finalResults.forEach((result) => {
        console.log(`${result.carrier}: ${result.bagNumbers.join(', ')}`);
      });
      setResults(finalResults);

      // Get MAWB number from column D (index 3) - first non-empty value
      const columnDIdx = 3; // Column D
      let mawbNumber = '';
      for (let i = 1; i < manifestRows.length; i++) {
        const columnDValue = String(manifestRows[i][columnDIdx] || '').trim();
        if (columnDValue) {
          mawbNumber = columnDValue;
          break; // Use the first non-empty value
        }
      }
      console.log('MAWB from column D:', mawbNumber);
      setEmailData((prev) => ({ ...prev, mawb: mawbNumber }));

      // Find HV rows in column J
      const columnJIdx = columnLetterToIndex('J');
      const hvAwbList: string[] = [];
      for (let i = 1; i < manifestRows.length; i++) {
        const row = manifestRows[i];
        const columnJValue = String(row[columnJIdx] || '').trim().toLowerCase();
        if (columnJValue.includes('hv')) {
          const awb = String(row[manifestAwbIdx] || '').trim();
          if (awb) {
            hvAwbList.push(awb);
          }
        }
      }
      console.log('HV AWBs found:', hvAwbList);
      setHvAwbs(hvAwbList);

      // Create lookup map from LHR Manifest: AC (AWB) -> AW (WEIGHT)
      const awbToWeightMap = new Map<string, number>();
      const awbToBagNumMap = new Map<string, string | number>();
      for (let i = 1; i < manifestRows.length; i++) {
        const row = manifestRows[i];
        const awb = String(row[manifestAwbIdx] || '').trim();
        const weight = parseFloat(String(row[columnAwIdx] || '0'));
        const bagNum = row[manifestBagNumIdx];

        if (awb && !isNaN(weight)) {
          awbToWeightMap.set(awb, weight);
        }
        if (awb && bagNum) {
          awbToBagNumMap.set(awb, bagNum);
        }
      }
      console.log('AWB to Weight lookup map created:', awbToWeightMap.size, 'entries');
      console.log('AWB to BAG NO lookup map created:', awbToBagNumMap.size, 'entries');

      // Create lookup map from T86 Excel: N (AWB) -> P (BAG#)
      const excelAwbToBagMap = new Map<string, string | number>();
      // Create lookup map from T86 Excel: N (AWB) -> AY (FORWARDING NO)
      const excelAwbToForwardingMap = new Map<string, string | number>();
      for (let i = 1; i < excelRows.length; i++) {
        const row = excelRows[i];
        const awb = String(row[excelAwbIdx] || '').trim();
        const bagNum = row[excelBagIdx];
        const forwarding = row[excelForwardingIdx];
        if (awb) {
          excelAwbToBagMap.set(awb, bagNum || '');
          excelAwbToForwardingMap.set(awb, forwarding || '');
        }
      }
      console.log('T86 AWB to BAG# lookup map created:', excelAwbToBagMap.size, 'entries');
      console.log('T86 AWB to FORWARDING NO lookup map created:', excelAwbToForwardingMap.size, 'entries');

      // Create Delivery Manifest file
      console.log('Creating Delivery Manifest file...');
      const deliveryManifestData: (string | number)[][] = [['HAWB', 'PCS', 'WEIGHT', 'BAG#', 'BAG NO', 'FORWARDING NO']]; // Headers

      for (let i = 1; i < excelRows.length; i++) {
        const row = excelRows[i];
        const awb = String(row[excelAwbIdx] || '').trim();
        const weightValue = awbToWeightMap.get(awb);
        const weight = weightValue !== undefined ? weightValue : ''; // Keep as number

        // Convert BAG# to number (store 0 if empty to avoid #NUM! errors)
        const bagNumValue = excelAwbToBagMap.get(awb);
        const bagNum = bagNumValue ? Number(bagNumValue) : 0;

        // Convert BAG NO to number (store null if empty to avoid #NUM! errors)
        const bagNoValue = awbToBagNumMap.get(awb);
        const bagNo = bagNoValue ? Number(bagNoValue) : 0;

        const forwardingValue = excelAwbToForwardingMap.get(awb) || ''; // Lookup FORWARDING NO from T86 column AY

        deliveryManifestData.push([awb || '', 1, weight, bagNum, bagNo, forwardingValue]);
      }

      console.log('Delivery Manifest data created:', deliveryManifestData.length, 'rows');

      // Count unique HAWB in column A (excluding header)
      const uniqueHawbs = new Set<string>();
      for (let i = 1; i < deliveryManifestData.length; i++) {
        const hawb = String(deliveryManifestData[i][0] || '').trim();
        if (hawb) {
          uniqueHawbs.add(hawb);
        }
      }
      setTotalParcels(uniqueHawbs.size);

      // Calculate total unique bags from bag distribution
      let totalBags = 0;
      carrierBagMap.forEach((bags) => {
        totalBags += bags.size;
      });
      setTotalUniqueBags(totalBags);

      // Create workbook with ExcelJS for better styling support
      const workbook = new ExcelJS.Workbook();
      const worksheet = workbook.addWorksheet('Delivery Manifest');

      // Add data
      worksheet.addRows(deliveryManifestData);

      // Style header row (row 1) yellow from columns A to F
      for (let col = 1; col <= 6; col++) {
        const cell = worksheet.getCell(1, col);
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFFFFF00' }
        };
        cell.font = {
          bold: true,
          color: { argb: 'FF000000' }
        };
      }

      // Format column C (WEIGHT) to 3 decimal places
      for (let i = 2; i <= deliveryManifestData.length; i++) {
        const cell = worksheet.getCell(i, 3); // Column C
        cell.numFmt = '0.000';
      }

      // Format column D (BAG#) as number (only if not empty)
      for (let i = 2; i <= deliveryManifestData.length; i++) {
        const cell = worksheet.getCell(i, 4); // Column D
        if (cell.value !== null && cell.value !== '') {
          cell.numFmt = '0';
        }
      }

      // Format column E (BAG NO) as number (only if not empty)
      for (let i = 2; i <= deliveryManifestData.length; i++) {
        const cell = worksheet.getCell(i, 5); // Column E
        if (cell.value !== null && cell.value !== '') {
          cell.numFmt = '0';
        }
      }

      // Save Delivery Manifest file as attachment
      const deliveryManifestBuffer = await workbook.xlsx.writeBuffer();
      const deliveryManifestBlob = new Blob([deliveryManifestBuffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });

      // Create LHR Manifest as Excel (not CSV) to avoid quote wrapping
      const lhrWorkbook = new ExcelJS.Workbook();
      const lhrWorksheet = lhrWorkbook.addWorksheet('LHR Manifest');

      // Add all manifest rows (including header)
      lhrWorksheet.addRows(manifestRows);

      // Style header row (row 1) with light background
      if (manifestRows.length > 0) {
        for (let col = 1; col <= manifestRows[0].length; col++) {
          const cell = lhrWorksheet.getCell(1, col);
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: 'FFF0F0F0' }
          };
          cell.font = {
            bold: true,
            color: { argb: 'FF000000' }
          };
        }
      }

      // Format column AW (column 49) to 3 decimal places
      const columnAWIndex = 49; // AW is the 49th column
      for (let i = 2; i <= manifestRows.length; i++) {
        const cell = lhrWorksheet.getCell(i, columnAWIndex);
        if (cell.value && typeof cell.value === 'number') {
          cell.numFmt = '0.000';
        }
      }

      // Auto-fit column widths
      lhrWorksheet.columns.forEach(column => {
        let maxLength = 0;
        column.eachCell?.({ includeEmpty: true }, (cell) => {
          const cellLength = String(cell.value || '').length;
          if (cellLength > maxLength) maxLength = cellLength;
        });
        column.width = Math.min(maxLength + 2, 50);
      });

      const lhrManifestBuffer = await lhrWorkbook.xlsx.writeBuffer();
      const lhrManifestBlob = new Blob([lhrManifestBuffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });

      // Store attachment files (mawbNumber is available from earlier in processFiles)
      const newAttachments = new Map(attachmentFiles);
      const mawb = mawbNumber || emailData.mawb || '[MAWB]';
      newAttachments.set(`Delivery_Manifest_${mawb}.xlsx`, deliveryManifestBlob);
      newAttachments.set(`LHR_MANIFEST_${mawb}.xlsx`, lhrManifestBlob);

      // Store only Delivery and LHR manifests (invoices will be added at send time)
      setAttachmentFiles(newAttachments);
      console.log('Total attachments (excluding invoices):', newAttachments.size);
      console.log('Attachment files:', Array.from(newAttachments.keys()));

      // Files are ready (don't download yet)
      console.log('Files ready for next step');
      setIsProcessed(true);
    } catch (error) {
      console.error('Error processing files:', error);
      const errorMsg = error instanceof Error ? error.message : String(error);
      alert(`Error processing files: ${errorMsg}`);
    } finally {
      setIsProcessing(false);
      console.log('Processing complete');
    }
  };

  return (
    <div className="space-y-6">
      <div className="bg-white rounded-lg shadow-sm border border-orange-200 p-8">
        <h2 className="text-2xl font-bold text-gray-900 mb-2">LHR Pre-Alert</h2>
        <p className="text-gray-600 mb-8">Upload both files to get started with LHR Pre-Alert processing.</p>

        <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
          {/* LHR Manifest Upload */}
          <div>
            <label className="block text-sm font-semibold text-gray-900 mb-4">LHR Manifest (CSV)</label>
            <div
              onDragOver={handleDragOver}
              onDragEnter={() => setIsDraggingManifest(true)}
              onDragLeave={handleManifestDragLeave}
              onDrop={handleManifestDrop}
              onClick={handleManifestClick}
              className={`border-2 border-dashed rounded-lg p-8 text-center transition-colors cursor-pointer ${
                isDraggingManifest
                  ? 'border-orange-500 bg-orange-50'
                  : 'border-orange-200 bg-white hover:border-orange-400'
              }`}
            >
              <svg
                className="mx-auto h-12 w-12 text-orange-400 mb-3"
                stroke="currentColor"
                fill="none"
                viewBox="0 0 48 48"
              >
                <path
                  d="M28 8H12a4 4 0 00-4 4v20a4 4 0 004 4h24a4 4 0 004-4V20m-8-12l-4-4m0 0l-4 4m4-4v12"
                  strokeWidth={2}
                  strokeLinecap="round"
                  strokeLinejoin="round"
                />
              </svg>
              {manifestFile ? (
                <div className="text-sm">
                  <p className="font-semibold text-gray-900">{manifestFile.name}</p>
                  <p className="text-gray-500 text-xs mt-1">
                    {(manifestFile.size / 1024 / 1024).toFixed(2)} MB
                  </p>
                </div>
              ) : (
                <div className="text-sm">
                  <p className="text-gray-600">Drag and drop MANIFEST file</p>
                  <p className="text-gray-400 text-xs mt-1">or click to select</p>
                </div>
              )}
              <input
                ref={manifestInputRef}
                type="file"
                accept=".csv"
                onChange={handleManifestFileSelect}
                className="hidden"
              />
            </div>
          </div>

          {/* T86 Excel Upload */}
          <div>
            <label className="block text-sm font-semibold text-gray-900 mb-4">T86 Excel (XLSX)</label>
            <div
              onDragOver={handleDragOver}
              onDragEnter={() => setIsDraggingExcel(true)}
              onDragLeave={handleExcelDragLeave}
              onDrop={handleExcelDrop}
              onClick={handleExcelClick}
              className={`border-2 border-dashed rounded-lg p-8 text-center transition-colors cursor-pointer ${
                isDraggingExcel
                  ? 'border-orange-500 bg-orange-50'
                  : 'border-orange-200 bg-white hover:border-orange-400'
              }`}
            >
              <svg
                className="mx-auto h-12 w-12 text-orange-400 mb-3"
                stroke="currentColor"
                fill="none"
                viewBox="0 0 48 48"
              >
                <path
                  d="M28 8H12a4 4 0 00-4 4v20a4 4 0 004 4h24a4 4 0 004-4V20m-8-12l-4-4m0 0l-4 4m4-4v12"
                  strokeWidth={2}
                  strokeLinecap="round"
                  strokeLinejoin="round"
                />
              </svg>
              {excelFile ? (
                <div className="text-sm">
                  <p className="font-semibold text-gray-900">{excelFile.name}</p>
                  <p className="text-gray-500 text-xs mt-1">
                    {(excelFile.size / 1024 / 1024).toFixed(2)} MB
                  </p>
                </div>
              ) : (
                <div className="text-sm">
                  <p className="text-gray-600">Drag and drop T86 Excel file</p>
                  <p className="text-gray-400 text-xs mt-1">or click to select</p>
                </div>
              )}
              <input
                ref={excelInputRef}
                type="file"
                accept=".xlsx,.xls"
                onChange={handleExcelFileSelect}
                className="hidden"
              />
            </div>
          </div>
        </div>

        {manifestFile && excelFile && (
          <div className="mt-8 space-y-4">
            <div className="p-4 bg-green-50 border border-green-200 rounded-lg">
              <p className="text-sm text-green-800">
                ✓ Both files uploaded and ready for processing
              </p>
            </div>
            <button
              onClick={processFiles}
              disabled={isProcessing}
              className="w-full bg-orange-600 hover:bg-orange-700 disabled:bg-gray-400 text-white font-medium py-2 px-4 rounded-lg transition-colors"
            >
              {isProcessing ? 'Processing...' : 'Process Files'}
            </button>
          </div>
        )}
      </div>

      {/* Success Message and Next Step */}
      {isProcessed && (
        <div className="space-y-6">
          <div className="bg-white rounded-lg shadow-sm border border-green-200 p-8">
            <div className="text-center space-y-4">
              <div className="inline-flex items-center justify-center w-12 h-12 rounded-full bg-green-100">
                <svg className="w-6 h-6 text-green-600" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                  <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M5 13l4 4L19 7" />
                </svg>
              </div>
              <h3 className="text-lg font-semibold text-gray-900">Files Ready!</h3>
              <p className="text-sm text-gray-600">Delivery Manifest and LHR Manifest files are prepared</p>
            </div>
          </div>

          {/* HV Invoice Upload Section */}
          {hvAwbs.length > 0 && (
            <div className="bg-white rounded-lg shadow-sm border border-orange-200 p-8">
              <h3 className="text-lg font-bold text-gray-900 mb-6">Invoice Upload - HV Shipments</h3>
              <p className="text-sm text-gray-600 mb-6">Found {hvAwbs.length} HV shipment(s). Upload invoices below:</p>

              <div className="space-y-4">
                {hvAwbs.map((awb, idx) => (
                  <div key={idx} className="space-y-2">
                    <p className="text-sm font-semibold text-gray-900">AWB: {awb}</p>
                    <div
                      onDragOver={(e) => handleHvInvoiceDragOver(e, awb)}
                      onDragLeave={handleHvInvoiceDragLeave}
                      onDrop={(e) => handleHvInvoiceDrop(e, awb)}
                      className={`border-2 border-dashed rounded-lg p-6 text-center transition-colors ${
                        draggingAwb === awb
                          ? 'border-orange-500 bg-orange-50'
                          : 'border-orange-200 bg-white hover:border-orange-400'
                      }`}
                    >
                      {hvInvoices.get(awb) ? (
                        <div className="text-sm">
                          <p className="font-semibold text-green-600">✓ {awb}_INVOICE.xlsx</p>
                          <p className="text-gray-500 text-xs mt-1">
                            {(hvInvoices.get(awb)!.size / 1024 / 1024).toFixed(2)} MB
                          </p>
                        </div>
                      ) : (
                        <div className="text-sm">
                          <svg
                            className="mx-auto h-8 w-8 text-orange-400 mb-2"
                            stroke="currentColor"
                            fill="none"
                            viewBox="0 0 48 48"
                          >
                            <path
                              d="M28 8H12a4 4 0 00-4 4v20a4 4 0 004 4h24a4 4 0 004-4V20m-8-12l-4-4m0 0l-4 4m4-4v12"
                              strokeWidth={2}
                              strokeLinecap="round"
                              strokeLinejoin="round"
                            />
                          </svg>
                          <p className="text-gray-600">Drag and drop XLSX file</p>
                          <p className="text-gray-400 text-xs mt-1">or click to select</p>
                        </div>
                      )}
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {hvAwbs.length === 0 && (
            <div className="bg-white rounded-lg shadow-sm border border-orange-200 p-8">
              <p className="text-sm text-gray-600 text-center">No HV shipments found</p>
            </div>
          )}

          {/* Step 3: Email Draft */}
          <div className="bg-white rounded-lg shadow-sm border border-orange-200 p-8">
            <div className="flex items-center justify-between mb-6">
              <h3 className="text-lg font-bold text-gray-900">Step 3: Email Draft</h3>
              <div className="flex gap-2">
                <button
                  onClick={copyEmailToClipboard}
                  className="px-3 py-2 bg-blue-600 hover:bg-blue-700 text-white text-sm font-medium rounded-lg transition-colors"
                >
                  📋 Copy
                </button>
                <button
                  onClick={() => setShowEmailModal(true)}
                  className="px-3 py-2 bg-green-600 hover:bg-green-700 text-white text-sm font-medium rounded-lg transition-colors"
                >
                  ✉️ Send
                </button>
              </div>
            </div>

            {/* Email Draft */}
            <div className="bg-white rounded-lg p-6 space-y-6 border border-gray-200">
              {/* Subject Line */}
              <div className="bg-blue-50 border border-blue-200 rounded-lg p-4">
                <p className="text-sm font-bold text-gray-900">
                  Subject: PRE-ALERT – XINDUS to AJWW - {emailData.mawb || '[MAWB]'} – {emailData.flightInfo.split('/')[0] || '[AIRLINE]'} - {totalUniqueBags}Bags – {emailData.eta || '[DATE]'}
                </p>
              </div>

              <div className="space-y-3">
                <p
                  className="text-sm text-gray-900 cursor-text hover:bg-yellow-50 p-2 rounded"
                  contentEditable
                  suppressContentEditableWarning
                  onBlur={(e) => {
                    // Just for tracking, can be stored in state if needed
                  }}
                >
                  Dear team,
                </p>
                <p
                  className="text-sm text-gray-900 cursor-text hover:bg-yellow-50 p-2 rounded"
                  contentEditable
                  suppressContentEditableWarning
                  onBlur={(e) => {
                    // Just for tracking, can be stored in state if needed
                  }}
                >
                  Please find the shipment details below for the flight arriving at LHR on {emailData.eta || '20th June 2026'}.
                </p>
              </div>

              {/* Shipment Details Table */}
              <table className="w-full border-separate border-spacing-0 border-2 border-gray-400 text-sm">
                <tbody>
                  <tr>
                    <td className="border-2 border-gray-400 px-4 py-2 font-semibold bg-gray-100">MAWB #</td>
                    <td
                      className="border-2 border-gray-400 px-4 py-2 cursor-text hover:bg-yellow-50"
                      contentEditable
                      onBlur={(e) => setEmailData({ ...emailData, mawb: e.currentTarget.textContent || '' })}
                      suppressContentEditableWarning
                    >
                      {emailData.mawb || '[MAWB Number]'}
                    </td>
                  </tr>
                  <tr>
                    <td className="border-2 border-gray-400 px-4 py-2 font-semibold bg-gray-100">Origin / Dest</td>
                    <td className="border-2 border-gray-400 px-4 py-2">DEL-LHR</td>
                  </tr>
                  <tr>
                    <td className="border-2 border-gray-400 px-4 py-2 font-semibold bg-gray-100">Flight Number / Date</td>
                    <td
                      className="border-2 border-gray-400 px-4 py-2 cursor-text hover:bg-yellow-50"
                      contentEditable
                      onBlur={(e) => setEmailData({ ...emailData, flightInfo: e.currentTarget.textContent || '' })}
                      suppressContentEditableWarning
                    >
                      {emailData.flightInfo ? (
                        <span className="text-gray-900">{emailData.flightInfo}</span>
                      ) : (
                        <span className="text-gray-400">AI0161/20Jun26</span>
                      )}
                    </td>
                  </tr>
                  <tr>
                    <td className="border-2 border-gray-400 px-4 py-2 font-semibold bg-gray-100">ETA / ETD</td>
                    <td
                      className="border-2 border-gray-400 px-4 py-2 cursor-text hover:bg-yellow-50"
                      contentEditable
                      onBlur={(e) => setEmailData({ ...emailData, eta: e.currentTarget.textContent || '' })}
                      suppressContentEditableWarning
                    >
                      {emailData.eta ? (
                        <span className="text-gray-900">{emailData.eta}</span>
                      ) : (
                        <span className="text-gray-400">[20th June]</span>
                      )}
                    </td>
                  </tr>
                  <tr>
                    <td className="border-2 border-gray-400 px-4 py-2 font-semibold bg-gray-100">Total Bag Quantity</td>
                    <td className="border-2 border-gray-400 px-4 py-2">{totalUniqueBags} Bags</td>
                  </tr>
                  <tr>
                    <td className="border-2 border-gray-400 px-4 py-2 font-semibold bg-gray-100">Total Weight</td>
                    <td className="border-2 border-gray-400 px-4 py-2">650 KG</td>
                  </tr>
                  <tr>
                    <td className="border-2 border-gray-400 px-4 py-2 font-semibold bg-gray-100">Total Parcels</td>
                    <td className="border border-gray-400 px-4 py-2">{totalParcels}</td>
                  </tr>
                </tbody>
              </table>

              <p
                className="text-sm text-gray-900 cursor-text hover:bg-yellow-50 p-2 rounded"
                contentEditable
                suppressContentEditableWarning
                onBlur={(e) => {
                  // Just for tracking, can be stored in state if needed
                }}
              >
                Please let us know if anything is required from our end.
              </p>

              {/* LM Carrier Table */}
              <table className="w-full border-separate border-spacing-0 border-2 border-gray-400 text-sm">
                <thead>
                  <tr>
                    <th className="border-2 border-gray-400 px-4 py-2 font-semibold bg-gray-100 text-left">LM Carrier</th>
                    <th className="border-2 border-gray-400 px-4 py-2 font-semibold bg-gray-100 text-left">Bag Number</th>
                  </tr>
                </thead>
                <tbody>
                  {results.map((result, idx) => (
                    <tr key={idx}>
                      <td className="border-2 border-gray-400 px-4 py-2">{result.carrier}</td>
                      <td className="border-2 border-gray-400 px-4 py-2">{result.bagNumbers.join(', ')}</td>
                    </tr>
                  ))}
                </tbody>
              </table>

              <p
                className="text-sm text-gray-900 cursor-text hover:bg-yellow-50 p-2 rounded"
                contentEditable
                suppressContentEditableWarning
                onBlur={(e) => {
                  // Just for tracking, can be stored in state if needed
                }}
              >
                There are {hvAwbs.length} high value shipment{hvAwbs.length !== 1 ? 's' : ''} in this MAWB that require special attention
              </p>

              <p
                className="text-sm text-gray-900 cursor-text hover:bg-yellow-50 p-2 rounded"
                contentEditable
                suppressContentEditableWarning
                onBlur={(e) => {
                  // Just for tracking, can be stored in state if needed
                }}
              >
                PFA: final MAWB copy{hvAwbs.length > 1 ? ', invoices' : ''} and Manifests
              </p>

              <p
                className="text-sm text-gray-900 cursor-text hover:bg-yellow-50 p-2 rounded"
                contentEditable
                suppressContentEditableWarning
                onBlur={(e) => {
                  // Just for tracking, can be stored in state if needed
                }}
              >
                Regards,<br/>Reyansh
              </p>
            </div>

            {/* Attachments Section */}
            <div className="bg-gray-50 rounded-lg p-6 mt-6 border border-gray-300">
              <h4 className="text-sm font-bold text-gray-900 mb-4">📎 Attachments:</h4>
              <div className="space-y-3">
                <div className="flex items-center justify-between">
                  <span className="text-sm text-gray-700">Delivery_Manifest_{emailData.mawb || '[MAWB]'}.xlsx</span>
                  <button
                    onClick={handleDownloadDeliveryManifest}
                    className="text-xs bg-green-500 hover:bg-green-600 text-white px-2 py-1 rounded transition-colors"
                  >
                    ⬇️ Download
                  </button>
                </div>
                <div className="flex items-center justify-between">
                  <span className="text-sm text-gray-700">LHR_MANIFEST_{emailData.mawb || '[MAWB]'}.xlsx</span>
                  <button
                    onClick={handleDownloadLHRManifest}
                    className="text-xs bg-green-500 hover:bg-green-600 text-white px-2 py-1 rounded transition-colors"
                  >
                    ⬇️ Download
                  </button>
                </div>
                {hvAwbs.map((awb, idx) => (
                  <div key={idx} className="flex items-center justify-between">
                    <span className="text-sm text-gray-700">
                      {awb}_INVOICE.xlsx {hvInvoices.has(awb) ? '(uploaded)' : '(pending)'}
                    </span>
                    {hvInvoices.has(awb) && (
                      <button
                        onClick={() => handleDownloadInvoice(awb)}
                        className="text-xs bg-green-500 hover:bg-green-600 text-white px-2 py-1 rounded transition-colors"
                      >
                        ⬇️ Download
                      </button>
                    )}
                  </div>
                ))}
              </div>
            </div>
          </div>

          {/* Email Modal - Frontend Only */}
          {showEmailModal && (
            <div className="fixed inset-0 bg-black bg-opacity-50 flex items-center justify-center z-50">
              <div className="bg-white rounded-lg shadow-lg p-8 max-w-lg w-full mx-4 space-y-4">
                <div>
                  <h2 className="text-lg font-bold text-gray-900 mb-2">Email Ready to Send</h2>
                  <p className="text-sm text-gray-600">Choose how you want to proceed:</p>
                </div>

                <div className="bg-blue-50 border border-blue-200 rounded-lg p-4">
                  <p className="text-sm text-blue-900">
                    ℹ️ This is a frontend-only application. Copy the email content below to your email client, then attach the downloaded Excel files.
                  </p>
                </div>

                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-2">Email Subject:</label>
                  <div className="bg-gray-50 border border-gray-300 rounded-lg p-3 text-sm text-gray-700 break-words">
                    PRE-ALERT – XINDUS to AJWW - {emailData.mawb || '[MAWB]'} – {emailData.flightInfo.split('/')[0] || '[AIRLINE]'} - {totalUniqueBags}Bags – {emailData.eta || '[DATE]'}
                  </div>
                </div>

                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-2">Recommended Recipients (To):</label>
                  <div className="bg-gray-50 border border-gray-300 rounded-lg p-3 max-h-24 overflow-y-auto text-xs text-gray-700">
                    {predefinedTo.map((to, idx) => <div key={idx}>{to}</div>)}
                  </div>
                </div>

                <div className="space-y-2">
                  <button
                    onClick={copyEmailToClipboard}
                    className="w-full px-4 py-3 bg-blue-600 hover:bg-blue-700 text-white font-medium rounded-lg transition-colors"
                  >
                    📋 Copy Email Content to Clipboard
                  </button>
                  <button
                    onClick={handleDownloadAll}
                    className="w-full px-4 py-3 bg-green-600 hover:bg-green-700 text-white font-medium rounded-lg transition-colors"
                  >
                    📥 Download All Attachments
                  </button>
                  <button
                    onClick={() => {
                      setShowEmailModal(false);
                      setEmailFlow(null);
                    }}
                    className="w-full px-4 py-3 bg-gray-300 hover:bg-gray-400 text-gray-900 font-medium rounded-lg transition-colors"
                  >
                    Close
                  </button>
                </div>
              </div>
            </div>
          )}
        </div>
      )}

      {/* Results */}
      {results.length > 0 && !isProcessed && (
        <div className="bg-white rounded-lg shadow-sm border border-orange-200 p-8 space-y-6">
          {roundingMessage && (
            <div className="p-3 bg-blue-50 border border-blue-200 rounded-lg">
              <p className="text-sm text-blue-800">{roundingMessage}</p>
            </div>
          )}
          <div>
            <h3 className="text-xl font-bold text-gray-900 mb-6">Last Mile Service - Bag Distribution</h3>
          <div className="space-y-4">
            {results.map((result, idx) => (
              <div key={idx} className="border border-orange-200 rounded-lg p-4 bg-orange-50">
                <p className="text-sm font-semibold text-gray-900 mb-2">{result.carrier}</p>
                <p className="text-sm text-gray-700">
                  {result.bagNumbers.join(', ')}
                </p>
              </div>
            ))}
          </div>
          </div>
        </div>
      )}
    </div>
  );
}
