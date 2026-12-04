import { test, expect, Locator, APIRequestContext, request, APIResponse } from "@playwright/test";
import { Buffer } from 'node:buffer';
import DigestFetch from 'digest-fetch';
import https from 'https';
import { ENV } from '../commanFn/env.js';

test('Verify Google homepage', async ({ page }) => {

    await page.goto('https://www.google.com');

    await expect(page).toHaveTitle(/Google/);

    console.log('Google homepage opened successfully');

});

test.describe('Google Tests', () => {
    for (let i = 1; i <= 5; i++) {

        test(`Test Case ${i}`, async ({ page }) => {

            console.log(`Executing iteration ${i}`);

            if (i === 3) {
                throw new Error("Test Case 3 Failed");
            }

            console.log(`Test Case ${i} Passed`);
        });
    }
});


test.describe('Device IPs Tests', () => {
    for (const [deviceName, deviceIP] of Object.entries(ENV.deviceIP_API)) {

        // Ignore blank or empty IP addresses
        if (!deviceIP) {
            console.log(`Skipping ${deviceName}: IP address is empty`);
            continue;
        }

        test(`API Test - ${deviceName}`, async ({ request }) => {

            console.log(`Device Name: ${deviceName}`);
            console.log(`Device IP: ${deviceIP}`);

            // Your API execution code here
            // Example:
            // const response = await request.get(`https://${deviceIP}/api/...`);

        });
    }
});