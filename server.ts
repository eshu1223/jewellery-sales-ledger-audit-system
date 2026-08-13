import express from 'express';
import path from 'path';
import multer from 'multer';
import * as XLSX from 'xlsx';
import { createServer as createViteServer } from 'vite';

import {
  TransactionRow,
  AuditResultRow,
  AuditSummary
} from './src/backend/types';

import {
  getActiveGoldSilverRates,
  setActiveGoldSilverRates,
  DEFAULT_GOLD_SILVER_RATES
} from './src/backend/masterData';

import { runBatchAudit } from './src/backend/auditEngine';
import { getRateMaster } from './src/backend/rateMaster';
import { generateSampleJewelleryData } from './src/backend/sampleData';

import {
  generateExcelReport,
  generateCsvReport,
  generatePdfReport
} from './src/backend/exportService';


/* =========================================================
   FILE UPLOAD CONFIGURATION
========================================================= */

const storage = multer.memoryStorage();

const upload = multer({
  storage,
  limits: {
    fileSize: 50 * 1024 * 1024
  }
});


/* =========================================================
   AUDIT SESSION STATE
========================================================= */

let currentTransactions: TransactionRow[] = [];
let currentResults: AuditResultRow[] = [];
let currentSummary: AuditSummary | null = null;


/* =========================================================
   INITIAL EMPTY AUDIT
========================================================= */

const initial = runBatchAudit(currentTransactions);

currentResults = initial.results;
currentSummary = initial.summary;


/* =========================================================
   HEADER NORMALIZER
========================================================= */

function normalizeHeader(value: unknown): string {
  return String(value ?? '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}


/* =========================================================
   FIND VALUE FROM FLEXIBLE EXCEL HEADERS
========================================================= */

function getValue(
  row: Record<string, any>,
  ...keys: string[]
): any {

  const normalizedKeys = keys.map(normalizeHeader);

  for (const key of Object.keys(row)) {

    const normalizedColumn = normalizeHeader(key);

    if (normalizedKeys.includes(normalizedColumn)) {
      return row[key];
    }
  }

  return '';
}


/* =========================================================
   SAFE NUMBER PARSER
========================================================= */

function toNumber(
  value: unknown,
  defaultValue = 0
): number {

  if (typeof value === 'number') {
    return Number.isFinite(value) ? value : defaultValue;
  }

  const cleaned = String(value ?? '')
    .replace(/₹/g, '')
    .replace(/,/g, '')
    .trim();

  if (!cleaned) {
    return defaultValue;
  }

  const parsed = Number(cleaned);

  return Number.isFinite(parsed)
    ? parsed
    : defaultValue;
}


/* =========================================================
   FIND ACTUAL HEADER ROW
========================================================= */

function findHeaderRow(matrix: unknown[][]): number {

  return matrix.findIndex(row => {

    const values = row.map(normalizeHeader);

    const hasSNo =
      values.includes('sno') ||
      values.includes('srno') ||
      values.includes('slno');

    const hasDate =
      values.includes('date') ||
      values.includes('voucherdate') ||
      values.includes('txndate');

    const hasVoucher =
      values.includes('voucherno') ||
      values.includes('vouchernumber') ||
      values.includes('voucher');

    const hasProduct =
      values.includes('product') ||
      values.includes('productname') ||
      values.includes('item') ||
      values.includes('itemname');

    const hasUom =
      values.includes('uom') ||
      values.includes('unit') ||
      values.includes('unitofmeasure');

    return (
      hasSNo &&
      hasDate &&
      hasVoucher &&
      hasProduct &&
      hasUom
    );
  });
}


/* =========================================================
   PARSE EXCEL FILE
========================================================= */

function parseUploadedWorkbook(
  buffer: Buffer
): TransactionRow[] {

  const workbook = XLSX.read(buffer, {
    type: 'buffer',
    cellDates: false
  });

  if (!workbook.SheetNames.length) {
    throw new Error('Workbook does not contain any worksheets.');
  }

  const sheetName = workbook.SheetNames[0];

  const sheet = workbook.Sheets[sheetName];

  if (!sheet) {
    throw new Error(`Unable to read worksheet: ${sheetName}`);
  }


  /*
    IMPORTANT:

    We read the sheet as an array first.

    The assessment workbook contains information/title
    rows before the actual transaction header.

    Therefore we must locate the actual header instead
    of assuming row 1 is the header.
  */

  const matrix = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    defval: '',
    raw: true
  }) as unknown[][];


  if (!matrix.length) {
    throw new Error(
      'Uploaded workbook contains no readable rows.'
    );
  }


  /* Find the real transaction header */

  const headerIndex = findHeaderRow(matrix);


  if (headerIndex === -1) {

    throw new Error(
      'Could not find transaction header row. ' +
      'Required columns include SNo, Date, Voucher No, Product and UOM.'
    );
  }


  /* Extract headers */

  const headerRow = matrix[headerIndex];

  const headers = headerRow.map(
    (value, index) => {

      const header = String(value ?? '').trim();

      return header || `Column_${index}`;
    }
  );


  /* Extract rows after header */

  const dataRows = matrix
    .slice(headerIndex + 1)
    .filter(row =>
      row.some(
        value =>
          String(value ?? '').trim() !== ''
      )
    );


  if (!dataRows.length) {

    throw new Error(
      'Uploaded workbook contains no transaction rows.'
    );
  }


  /* Convert rows to objects */

  const rawJson: Record<string, any>[] =
    dataRows.map(row => {

      const obj: Record<string, any> = {};

      headers.forEach((header, index) => {

        obj[header] =
          row[index] ?? '';
      });

      return obj;
    });


  /* Convert Excel rows to TransactionRow */

  const rows: TransactionRow[] =
    rawJson.map((r, idx) => {

      const sNo =
        getValue(
          r,
          'sno',
          's.no',
          's.no.',
          'srno',
          'slno'
        ) ||
        (idx + 1);


      const date =
        getValue(
          r,
          'date',
          'voucherdate',
          'txndate'
        ) ||
        '';


      const voucherNo =
        getValue(
          r,
          'voucherno',
          'vouchernumber',
          'voucher',
          'vchno'
        ) ||
        `VCH/${idx + 1}`;


      const partyName =
        getValue(
          r,
          'nameoftheparty',
          'party',
          'partyname',
          'customername'
        ) ||
        'Cash Party';


      const salesAccount =
        String(
          getValue(
            r,
            'salesaccount',
            'salesacc'
          ) || ''
        ).trim();


      const otherAccount =
        String(
          getValue(
            r,
            'otheraccount',
            'account2',
            'paymentaccount'
          ) || ''
        ).trim();


      const product =
        String(
          getValue(
            r,
            'product',
            'productname',
            'item',
            'itemname'
          ) || ''
        ).trim();


      const uom =
        String(
          getValue(
            r,
            'uom',
            'unit',
            'unitofmeasure'
          ) || ''
        ).trim();


      const quantity =
        toNumber(
          getValue(
            r,
            'quantity',
            'qty',
            'weight'
          )
        );


      const freeQuantity =
        toNumber(
          getValue(
            r,
            'freequantity',
            'freeqty'
          )
        );


      const unitRate =
        toNumber(
          getValue(
            r,
            'unitrate',
            'rate',
            'price'
          )
        );


      /*
        If Gross Amount is present, use it.

        Otherwise calculate:

        Quantity × Unit Rate
      */

      const grossValue =
        toNumber(
          getValue(
            r,
            'grossamount',
            'gross',
            'amount'
          )
        );


      const grossAmount =
        grossValue !== 0
          ? grossValue
          : quantity * unitRate;


      const cgst =
        toNumber(
          getValue(r, 'cgst')
        );


      const sgst =
        toNumber(
          getValue(r, 'sgst')
        );


      const igst =
        toNumber(
          getValue(r, 'igst')
        );


      const gstValue =
        toNumber(
          getValue(
            r,
            'gstamount',
            'gst'
          )
        );


      const gstAmount =
        gstValue !== 0
          ? gstValue
          : cgst + sgst + igst;


      const netValue =
        toNumber(
          getValue(
            r,
            'netamount',
            'net'
          )
        );


      const netAmount =
        netValue !== 0
          ? netValue
          : grossAmount + gstAmount;


      const manualGrossWt =
        toNumber(
          getValue(
            r,
            'manualgrosswt',
            'manualwt'
          ),
          quantity
        );


      const autoGrossWt =
        toNumber(
          getValue(
            r,
            'autogrosswt',
            'autowt'
          ),
          quantity
        );


      const diffGrossWt =
        toNumber(
          getValue(
            r,
            'differenceingrosswt',
            'diffgrosswt',
            'diffwt'
          )
        );


      const pan =
        String(
          getValue(
            r,
            'pan'
          ) || ''
        );


      const addressProof =
        String(
          getValue(
            r,
            'addressproof'
          ) || ''
        );


      const address =
        String(
          getValue(
            r,
            'address'
          ) || ''
        );


      return {

        sNo,

        date:
          String(date),

        voucherNo:
          String(voucherNo),

        partyName:
          String(partyName),

        salesAccount,

        otherAccount,

        product,

        uom,

        quantity,

        freeQuantity,

        unitRate,

        grossAmount,

        cgst,

        sgst,

        igst,

        gstAmount,

        netAmount,

        manualGrossWt,

        autoGrossWt,

        diffGrossWt,

        pan,

        addressProof,

        address,

        rawRow: r
      };
    });


  return rows;
}


/* =========================================================
   START SERVER
========================================================= */

async function startServer() {

  const app = express();

  const PORT = 3000;


  /* BODY PARSERS */

  app.use(
    express.json({
      limit: '50mb'
    })
  );

  app.use(
    express.urlencoded({
      extended: true,
      limit: '50mb'
    })
  );


  /* =======================================================
     HEALTH CHECK
  ======================================================= */

  app.get(
    '/api/health',
    (req, res) => {

      res.json({
        status: 'ok',
        timestamp:
          new Date().toISOString()
      });

    }
  );


  /* =======================================================
     RATE MASTER
  ======================================================= */

  app.get(
    '/api/rate-master',
    (req, res) => {

      const entries =
        getRateMaster();

      res.json({
        count: entries.length,
        entries
      });

    }
  );


  /* =======================================================
     GOLD / SILVER RATES
  ======================================================= */

  app.get(
    '/api/gold-silver-rates',
    (req, res) => {

      res.json(
        getActiveGoldSilverRates()
      );

    }
  );


  /* =======================================================
     UPDATE GOLD / SILVER RATES
  ======================================================= */

  app.post(
    '/api/gold-silver-rates',
    (req, res) => {

      const rates = req.body;


      if (!Array.isArray(rates)) {

        return res.status(400).json({
          error:
            'Expected array of rate rules'
        });

      }


      setActiveGoldSilverRates(
        rates
      );


      if (
        currentTransactions.length > 0
      ) {

        const audited =
          runBatchAudit(
            currentTransactions
          );

        currentResults =
          audited.results;

        currentSummary =
          audited.summary;

      }


      res.json({

        success: true,

        rates:
          getActiveGoldSilverRates()

      });

    }
  );


  /* =======================================================
     RESET GOLD / SILVER RATES
  ======================================================= */

  app.post(
    '/api/gold-silver-rates/reset',
    (req, res) => {

      setActiveGoldSilverRates(
        DEFAULT_GOLD_SILVER_RATES
      );


      if (
        currentTransactions.length > 0
      ) {

        const audited =
          runBatchAudit(
            currentTransactions
          );

        currentResults =
          audited.results;

        currentSummary =
          audited.summary;

      }


      res.json({

        success: true,

        rates:
          getActiveGoldSilverRates()

      });

    }
  );


  /* =======================================================
     UPLOAD & VALIDATE EXCEL
  ======================================================= */

  app.post(
    '/api/audit/upload',
    upload.single('file'),
    (req, res) => {

      try {

        let rows:
          TransactionRow[] = [];


        /* -----------------------------------------------
           FILE UPLOAD
        ------------------------------------------------ */

        if (req.file) {

          rows =
            parseUploadedWorkbook(
              req.file.buffer
            );

        }


        /* -----------------------------------------------
           SAMPLE DATA
        ------------------------------------------------ */

        else if (
          req.body.sampleSize
        ) {

          rows =
            generateSampleJewelleryData(
              Number(
                req.body.sampleSize
              ) || 1097
            );

        }


        /* -----------------------------------------------
           NO INPUT
        ------------------------------------------------ */

        else {

          return res.status(400).json({

            error:
              'No file uploaded or sample size specified'

          });

        }


        /* -----------------------------------------------
           STORE TRANSACTIONS
        ------------------------------------------------ */

        currentTransactions =
          rows;


        /* -----------------------------------------------
           RUN AUDIT
        ------------------------------------------------ */

        const audited =
          runBatchAudit(rows);


        currentResults =
          audited.results;

        currentSummary =
          audited.summary;


        /* -----------------------------------------------
           RESPONSE
        ------------------------------------------------ */

        res.json({

          success: true,

          message:
            `Successfully processed ${rows.length} records`,

          summary:
            currentSummary

        });

      }

      catch (err: any) {

        console.error(
          'File parsing error:',
          err
        );


        res.status(500).json({

          error:
            'Failed to process workbook',

          details:
            err?.message ||
            String(err)

        });

      }

    }
  );


  /* =======================================================
     RUN / RE-RUN AUDIT
  ======================================================= */

  app.post(
    '/api/audit/run',
    (req, res) => {

      if (
        !currentTransactions ||
        currentTransactions.length === 0
      ) {

        currentTransactions =
          generateSampleJewelleryData(
            1097
          );

      }


      const audited =
        runBatchAudit(
          currentTransactions
        );


      currentResults =
        audited.results;

      currentSummary =
        audited.summary;


      res.json({

        success: true,

        summary:
          currentSummary,

        totalResults:
          currentResults.length

      });

    }
  );


  /* =======================================================
     AUDIT SUMMARY
  ======================================================= */

  app.get(
    '/api/audit/summary',
    (req, res) => {

      if (!currentSummary) {

        const audited =
          runBatchAudit(
            currentTransactions
          );

        currentResults =
          audited.results;

        currentSummary =
          audited.summary;

      }


      res.json(
        currentSummary
      );

    }
  );


  /* =======================================================
     AUDIT RESULTS
  ======================================================= */

  app.get(
    '/api/audit/results',
    (req, res) => {

      const page =
        parseInt(
          req.query.page as string
        ) || 1;


      const limit =
        parseInt(
          req.query.limit as string
        ) || 1000;


      const filter =
        (req.query.filter as string) ||
        'ALL';


      const search =
        (
          req.query.search as string ||
          ''
        )
          .toLowerCase()
          .trim();


      let filtered =
        currentResults;


      /* -----------------------------------------------
         FILTER
      ------------------------------------------------ */

      if (filter === 'ERROR') {

        filtered =
          filtered.filter(
            r =>
              r.status === 'ERROR'
          );

      }

      else if (filter === 'VALID') {

        filtered =
          filtered.filter(
            r =>
              r.status === 'VALID'
          );

      }

      else if (
        filter ===
        'INVALID_ACCOUNT_PRODUCT'
      ) {

        filtered =
          filtered.filter(
            r =>
              r.errors.some(
                e =>
                  e.type ===
                  'INVALID_ACCOUNT_PRODUCT'
              )
          );

      }

      else if (
        filter === 'RATE_DEVIATION'
      ) {

        filtered =
          filtered.filter(
            r =>
              r.errors.some(
                e =>
                  e.type ===
                  'RATE_DEVIATION'
              )
          );

      }

      else if (
        filter === 'INVALID_UOM'
      ) {

        filtered =
          filtered.filter(
            r =>
              r.errors.some(
                e =>
                  e.type ===
                  'INVALID_UOM'
              )
          );

      }

      else if (
        filter ===
        'MISSING_RATE_MASTER_DATA'
      ) {

        filtered =
          filtered.filter(
            r =>
              r.errors.some(
                e =>
                  e.type ===
                  'MISSING_RATE_MASTER_DATA'
              )
          );

      }

      else if (
        filter ===
        'INVALID_TRANSACTION_DATA'
      ) {

        filtered =
          filtered.filter(
            r =>
              r.errors.some(
                e =>
                  e.type ===
                  'INVALID_TRANSACTION_DATA'
              )
          );

      }


      /* -----------------------------------------------
         SEARCH
      ------------------------------------------------ */

      if (search) {

        filtered =
          filtered.filter(r => {

            const t =
              r.transaction;


            return (

              t.voucherNo
                ?.toLowerCase()
                .includes(search)

              ||

              t.partyName
                ?.toLowerCase()
                .includes(search)

              ||

              t.product
                ?.toLowerCase()
                .includes(search)

              ||

              t.salesAccount
                ?.toLowerCase()
                .includes(search)

              ||

              r.primaryMessage
                ?.toLowerCase()
                .includes(search)

            );

          });

      }


      /* -----------------------------------------------
         PAGINATION
      ------------------------------------------------ */

      const totalCount =
        filtered.length;


      const totalPages =
        Math.ceil(
          totalCount / limit
        ) || 1;


      const startIndex =
        (page - 1) * limit;


      const paginated =
        filtered.slice(
          startIndex,
          startIndex + limit
        );


      res.json({

        page,

        limit,

        totalCount,

        totalPages,

        filter,

        search,

        data:
          paginated

      });

    }
  );


  /* =======================================================
     EXPORT FILTER HELPER
  ======================================================= */

  const filterExportRows = (
    filter: string,
    search: string
  ) => {

    let filtered =
      currentResults;


    if (filter === 'ERROR') {

      filtered =
        filtered.filter(
          r =>
            r.status === 'ERROR'
        );

    }

    else if (filter === 'VALID') {

      filtered =
        filtered.filter(
          r =>
            r.status === 'VALID'
        );

    }

    else if (
      filter ===
      'INVALID_ACCOUNT_PRODUCT'
    ) {

      filtered =
        filtered.filter(
          r =>
            r.errors.some(
              e =>
                e.type ===
                'INVALID_ACCOUNT_PRODUCT'
            )
        );

    }

    else if (
      filter === 'RATE_DEVIATION'
    ) {

      filtered =
        filtered.filter(
          r =>
            r.errors.some(
              e =>
                e.type ===
                'RATE_DEVIATION'
            )
        );

    }

    else if (
      filter === 'INVALID_UOM'
    ) {

      filtered =
        filtered.filter(
          r =>
            r.errors.some(
              e =>
                e.type ===
                'INVALID_UOM'
            )
        );

    }

    else if (
      filter ===
      'MISSING_RATE_MASTER_DATA'
    ) {

      filtered =
        filtered.filter(
          r =>
            r.errors.some(
              e =>
                e.type ===
                'MISSING_RATE_MASTER_DATA'
            )
        );

    }

    else if (
      filter ===
      'INVALID_TRANSACTION_DATA'
    ) {

      filtered =
        filtered.filter(
          r =>
            r.errors.some(
              e =>
                e.type ===
                'INVALID_TRANSACTION_DATA'
            )
        );

    }


    if (search) {

      filtered =
        filtered.filter(r => {

          const t =
            r.transaction;


          return (

            t.voucherNo
              ?.toLowerCase()
              .includes(search)

            ||

            t.partyName
              ?.toLowerCase()
              .includes(search)

            ||

            t.product
              ?.toLowerCase()
              .includes(search)

            ||

            t.salesAccount
              ?.toLowerCase()
              .includes(search)

            ||

            r.primaryMessage
              ?.toLowerCase()
              .includes(search)

          );

        });

    }


    return filtered;

  };


  /* =======================================================
     EXPORT EXCEL
  ======================================================= */

  app.get(
    '/api/audit/export/excel',
    async (req, res) => {

      try {

        const filter =
          (req.query.filter as string) ||
          'ALL';


        const search =
          (
            req.query.search as string ||
            ''
          )
            .toLowerCase()
            .trim();


        const exportRows =
          filterExportRows(
            filter,
            search
          );


        const buffer =
          await generateExcelReport(
            exportRows,
            filter
          );


        res.setHeader(
          'Content-Type',
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        );


        res.setHeader(
          'Content-Disposition',
          `attachment; filename="Audit_Report_${filter}_${Date.now()}.xlsx"`
        );


        res.setHeader(
          'Content-Length',
          buffer.length.toString()
        );


        res.setHeader(
          'Cache-Control',
          'no-cache, no-store, must-revalidate'
        );


        res.setHeader(
          'Pragma',
          'no-cache'
        );


        res.setHeader(
          'Expires',
          '0'
        );


        res.send(buffer);

      }

      catch (err: any) {

        console.error(
          'Excel export error:',
          err
        );


        res.status(500).json({

          error:
            'Failed to generate Excel report',

          details:
            err?.message ||
            String(err)

        });

      }

    }
  );


  /* =======================================================
     EXPORT CSV
  ======================================================= */

  app.get(
    '/api/audit/export/csv',
    (req, res) => {

      try {

        const filter =
          (req.query.filter as string) ||
          'ALL';


        const search =
          (
            req.query.search as string ||
            ''
          )
            .toLowerCase()
            .trim();


        const exportRows =
          filterExportRows(
            filter,
            search
          );


        const csvContent =
          generateCsvReport(
            exportRows
          );


        const buffer =
          Buffer.from(
            csvContent,
            'utf-8'
          );


        res.setHeader(
          'Content-Type',
          'text/csv; charset=utf-8'
        );


        res.setHeader(
          'Content-Disposition',
          `attachment; filename="Audit_Report_${filter}_${Date.now()}.csv"`
        );


        res.setHeader(
          'Content-Length',
          buffer.length.toString()
        );


        res.setHeader(
          'Cache-Control',
          'no-cache, no-store, must-revalidate'
        );


        res.setHeader(
          'Pragma',
          'no-cache'
        );


        res.setHeader(
          'Expires',
          '0'
        );


        res.send(buffer);

      }

      catch (err: any) {

        console.error(
          'CSV export error:',
          err
        );


        res.status(500).json({

          error:
            'Failed to generate CSV report',

          details:
            err?.message ||
            String(err)

        });

      }

    }
  );


  /* =======================================================
     EXPORT PDF
  ======================================================= */

  app.get(
    '/api/audit/export/pdf',
    (req, res) => {

      try {

        const filter =
          (req.query.filter as string) ||
          'ALL';


        const search =
          (
            req.query.search as string ||
            ''
          )
            .toLowerCase()
            .trim();


        const exportRows =
          filterExportRows(
            filter,
            search
          );


        const currentAuditSummary =
          currentSummary ||
          runBatchAudit(
            currentTransactions
          ).summary;


        const buffer =
          generatePdfReport(
            exportRows,
            currentAuditSummary
          );


        res.setHeader(
          'Content-Type',
          'application/pdf'
        );


        res.setHeader(
          'Content-Disposition',
          `attachment; filename="Audit_Report_${filter}_${Date.now()}.pdf"`
        );


        res.setHeader(
          'Content-Length',
          buffer.length.toString()
        );


        res.setHeader(
          'Cache-Control',
          'no-cache, no-store, must-revalidate'
        );


        res.setHeader(
          'Pragma',
          'no-cache'
        );


        res.setHeader(
          'Expires',
          '0'
        );


        res.send(buffer);

      }

      catch (err: any) {

        console.error(
          'PDF export error:',
          err
        );


        res.status(500).json({

          error:
            'Failed to generate PDF report',

          details:
            err?.message ||
            String(err)

        });

      }

    }
  );


  /* =======================================================
     VITE DEVELOPMENT SERVER
  ======================================================= */

  if (
    process.env.NODE_ENV !==
    'production'
  ) {

    const vite =
      await createViteServer({

        server: {
          middlewareMode: true
        },

        appType: 'spa'

      });


    app.use(
      vite.middlewares
    );

  }


  /* =======================================================
     PRODUCTION STATIC FILES
  ======================================================= */

  else {

    const distPath =
      path.join(
        process.cwd(),
        'dist'
      );


    app.use(
      express.static(
        distPath
      )
    );


    app.get(
      '*',
      (req, res) => {

        res.sendFile(
          path.join(
            distPath,
            'index.html'
          )
        );

      }
    );

  }


  /* =======================================================
     START EXPRESS SERVER
  ======================================================= */

  app.listen(
    PORT,
    '0.0.0.0',
    () => {

      console.log(
        `Enterprise Jewellery Audit Server running on http://0.0.0.0:${PORT}`
      );

    }
  );

}


/* =========================================================
   START APPLICATION
========================================================= */

startServer();