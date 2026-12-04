import { test, expect, Locator, APIRequestContext, request, APIResponse } from "@playwright/test";
import { ENV } from '../commanFn/env.js';
import { buildUrl, executeApi, readApiRows, writeApiResult } from '../commanFn/excelApi.js';

test.describe('Device API Tests', () => {
    for (const [deviceName, deviceIP] of Object.entries(ENV.deviceIP_API)) {

        // Ignore blank or empty IP addresses
        if (!deviceIP) {
            console.log(`Skipping ${deviceName}: IP address is empty`);
            continue;
        }

        test(`API Test - ${deviceName}`, async ({ request }) => {

            console.log(`Device Name: ${deviceName}`);
            console.log(`Device IP: ${deviceIP}`);

            const { worksheet, rows } = await readApiRows(ENV.excel_API_FilePath, deviceName);
            for (let index = 0; index < rows.length; index++) {
                const row = rows[index];
                if (!row.scenario && !row.requestSenderOption) continue;

                const excelRowNumber = index + 2;
                console.log(`Scenario ${row.scenario || excelRowNumber}`);

                const base = `${deviceIP}/device.cgi`;
                const url = buildUrl(base, row.requestSenderOption, row.action, row.queryParameter, row.format);
                const result = await executeApi(row, url, ENV.authentication_Type, ENV.algorithm, ENV.deviceUserName, ENV.password);

                await writeApiResult(ENV.excel_API_FilePath, deviceName ?? worksheet.name, excelRowNumber, result);
            }
        });
    }
});