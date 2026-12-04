import * as dotenv from 'dotenv';
import * as path from 'node:path';

dotenv.config({ path: path.resolve(process.cwd(), '.env') });

export const ENV = {
    excel_API_FilePath: path.resolve(
        process.cwd(),
        process.env.Excel_API_File || ''
    ),
    authentication_Type: (process.env.Authentication_Type as 'Basic' | 'Digest') || 'Basic',
    algorithm: (process.env.Algorithm as 'MD5' | 'SHA-256') || 'MD5',
    deviceUserName: process.env.DeviceUserName ?? 'admin',
    password: process.env.Password ?? '1234',
    deviceIP_API: JSON.parse(process.env.DeviceIP_API || '{}') as Record<string, string>,
} as const;