import ExcelJS from 'exceljs';
import { request, APIResponse } from '@playwright/test';
import DigestFetch from 'digest-fetch';
import https from 'https';

export type ApiTestRow = {
    scenario: string;
    testResult: string;
    requestSenderOption: string;
    action: string;
    queryParameter: string;
    format: string;
    statusCode: string;
    expectedResult: string;
    actualResult: string;
};

export type ApiExecutionResult = {
    status: number;
    body: string;
    passed: boolean;
    //details: string;
};

const clean = (value: unknown): string => String(value ?? '').trim();

export async function readApiRows(filePath: string, sheetName?: string) {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(filePath);
    const worksheet = sheetName ? workbook.getWorksheet(sheetName) : workbook.worksheets[0];
    if (!worksheet) throw new Error(`Worksheet '${sheetName ?? ''}' was not found in ${filePath}`);

    const key = (value: unknown) => clean(value).toLowerCase().replace(/[^a-z0-9]/g, '');
    const columns = new Map<string, number>();
    worksheet.getRow(1).eachCell((cell, column) => {
        columns.set(key(cell.value), column);
    });

    const getValue = (row: ExcelJS.Row, names: string[]) => {
        for (const name of names) {
            const column = columns.get(key(name));
            if (column) return clean(row.getCell(column).value);
        }
        return '';
    };

    const rows: ApiTestRow[] = [];
    worksheet.eachRow((row, rowNumber) => {
        if (rowNumber === 1) return;
        rows.push({
            scenario: getValue(row, ['Scenario']),
            testResult: getValue(row, ['TestResult']),
            requestSenderOption: getValue(row, ['requestSenderOption']),
            action: getValue(row, ['action']),
            queryParameter: getValue(row, ['queryParameter']),
            format: getValue(row, ['format']),
            statusCode: getValue(row, ['statusCode']),
            expectedResult: getValue(row, ['expectedresult', 'expectedResult']),
            actualResult: getValue(row, ['ActualResult']),
        });
    });

    return { workbook, worksheet, rows };
}

export function buildUrl(
    base: string,
    requestSenderOption: string,
    action: string,
    queryParameter: string,
    format: string,
): string {
    let url: string;

    if (/^https?:\/\//i.test(requestSenderOption)) {
        url = requestSenderOption;
    } else {
        const path = requestSenderOption.startsWith('/') ? requestSenderOption : `/${requestSenderOption}`;
        url = `${base.replace(/\/$/, '')}${path}`;
    }

    const parameters: string[] = [];
    if (clean(action)) parameters.push(`action=${encodeURIComponent(clean(action))}`);
    
    ////-----------------------------Updated by Mitali- Start-----------------------------------////////////////
   
    //if (clean(queryParameter)) parameters.push(clean(queryParameter));
    if (clean(queryParameter)) {
            const encodedQueryParam = encodeURIComponent(clean(queryParameter));
            const queryParam = clean(queryParameter);
            if (queryParam.includes('=')) {
                const pairs = queryParam.split('&').map(pair => {
                    const [key, ...valueParts] = pair.split('=');
                    const value = valueParts.join('=');
                    return `${encodeURIComponent(key)}=${encodeURIComponent(value)}`;
                });
                parameters.push(pairs.join('&'));
            } else {
                parameters.push(encodedQueryParam);
            }
        }

    ////----------------------------Updated by Mitali -End---------------------------///////////////////////
    if (clean(format)) parameters.push(`format=${encodeURIComponent(clean(format))}`);

    if (parameters.length === 0) return url;

    const separator = url.includes('?') ? '&' : '?';
    return `${url}${separator}${parameters.join('&')}`;
}

export async function executeApi(row: ApiTestRow, url: string, authType: String, algorithm: String, deviceUserName: string, password: string): Promise<ApiExecutionResult> {
    const lowerUrl = url.toLowerCase();
    const method = 'get';

    let status = 0;
    let body = '';
    //console.log(url);

    if (authType === 'Basic') {
        const context = await request.newContext({
            ignoreHTTPSErrors: true,
            extraHTTPHeaders: {
                Authorization: `Basic ${Buffer.from(`${deviceUserName}:${password}`).toString('base64')}`,
                Accept: '*/*',
            },
        });

        try {
            const response: APIResponse = await context.fetch(url, {
                method: method.toUpperCase(),
                failOnStatusCode: false,
                maxRedirects: 0,
                timeout: 15000,
            });
            status = response.status();
            body = await response.text();
        } finally {
            await context.dispose();
        }
    } else {
        const client = new DigestFetch(deviceUserName, password, { algorithm: String(algorithm) });
        const agent = lowerUrl.startsWith('https://')
            ? new https.Agent({ rejectUnauthorized: false })
            : undefined;

        const globalObject = globalThis as typeof globalThis & { fetch?: typeof fetch };
        const originalFetch = globalObject.fetch;
        (globalObject as any).fetch = undefined;

        try {
            const response = await client.fetch(url, {
                method: method.toUpperCase(),
                headers: { Accept: '*/*' },
                redirect: 'manual',
                ...(agent ? { agent } : {}),
                timeout: 15000,
            } as any);
            status = response.status;
            body = await response.text();
        } finally {
            (globalObject as any).fetch = originalFetch;
        }
    }

    const normalize = (value: any): string =>
        String(value)
            .replace(/\r\n/g, "\n")
            .replace(/\r/g, "\n")
            .trim();

    const statusMatches = status === Number(row.statusCode);
    const bodyMatches = normalize(body) === normalize(row.expectedResult);
    const passed = statusMatches && bodyMatches;

    return { status, body, passed };
}

export async function writeApiResult(
    filePath: string,
    sheetName: string | undefined,
    excelRowNumber: number,
    result: ApiExecutionResult,
): Promise<void> {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(filePath);
    const worksheet = sheetName ? workbook.getWorksheet(sheetName) : workbook.worksheets[0];
    if (!worksheet) throw new Error('Excel worksheet was not found');

    const key = (value: unknown) => clean(value).toLowerCase().replace(/[^a-z0-9]/g, '');
    const findColumn = (names: string[]) => {
        for (let column = 1; column <= worksheet.columnCount; column++) {
            const header = key(worksheet.getRow(1).getCell(column).value);
            if (names.some(name => key(name) === header)) return column;
        }
    };

    const testResultColumn = findColumn(['TestResult']);
    const actualResultColumn = findColumn(['ActualResult']);
    if (!testResultColumn || !actualResultColumn) {
        throw new Error('Excel must contain TestResult and ActualResult columns');
    }

    const row = worksheet.getRow(excelRowNumber);
    row.getCell(testResultColumn).value = result.passed ? 'PASS' : 'FAIL';

    if (!result.passed) {
        row.getCell(actualResultColumn).value = result.body;
    } else {
        row.getCell(actualResultColumn).value = '';
    }

    await workbook.xlsx.writeFile(filePath);
}
