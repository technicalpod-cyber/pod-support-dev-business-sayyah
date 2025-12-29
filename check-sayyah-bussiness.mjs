import axios from 'axios';
import dotenv from 'dotenv';
import XLSX from 'xlsx';
import path from 'path';
import { fileURLToPath } from 'url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

// مسیر فایل ورودی
const inputFile = path.resolve(__dirname, 'input.xlsx');
// مسیر فایل خروجی
const outputFile = path.resolve(__dirname, 'output.xlsx');

dotenv.config({ path: '.env' });

const HOST = process.env.HOST || 'https://api.pod.ir';
const HOST_URI = process.env.HOST_URI || 'srv/core';
const API_TOKEN = process.env.API_TOKEN || null;
const BASIC_URL = `${HOST}/${HOST_URI}`;

export async function getBusiness(id) {
    return axios.get(`${HOST}/${HOST_URI}/nzh/manage/getBusiness?businessId=${+id}`, {
        headers: {
            "_token_": API_TOKEN,
            "_token_issuer_": 1
        }
    });
}

export async function getSayyahStatuses(businessId, userId, sayyahOperationCode) {
    return axios.post(`${BASIC_URL}/nzh/manage/getSayyahStatuses/`, { businessId , offset: 0, size: 1 } , {
        headers: {
            '_token_': API_TOKEN,
            '_token_issuer_': 1,
            'Content-Type': 'application/x-www-form-urlencoded'
        }
    });
}

export function getDataExcel() {
    // خواندن فایل اکسل
    const workbook = XLSX.readFile(inputFile);
    const sheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[sheetName];
    // تبدیل شیت به آرایه‌ای از آبجکت‌ها
    return XLSX.utils.sheet_to_json(worksheet);
}

export async function updateDateSayyah(data) {
    // process per row 
    return Promise.all(data.map(async row => {

        const businessName = row['نام کسب و کار'];
        const businessId = row['شناسه کسب و کار'];
        const nationalId = row['شناسه ملی'];
    
        // منطق نمونه برای تعیین وضعیت سیاح
        let siyahStatus = 'SAYYAH_QUEUE_OPERATION_STATUS_UNKNOWN';
    
        if (businessName && businessId && nationalId) {
        const response = await getSayyahStatuses(businessId);
        const result = (!response?.data?.hasError) ? response?.data?.result : [];
        if (result.length > 0) {
            const isRegisterSayyahFail = result.some(row => row.status === 'SAYYAH_QUEUE_OPERATION_STATUS_FAILED');
            if (isRegisterSayyahFail) {
                siyahStatus = 'SAYYAH_QUEUE_OPERATION_STATUS_FAILED';
            } else {
                siyahStatus = 'SAYYAH_QUEUE_OPERATION_STATUS_DONE';
            }
        }
        return {
        ...row,
        'سیاح': siyahStatus
        };
    }

    }));
}

export function createOutputExcelFile(updatedData) {
    // تبدیل داده‌ها به شیت جدید
    const newWorksheet = XLSX.utils.json_to_sheet(updatedData);
    const newWorkbook = XLSX.utils.book_new();

    XLSX.utils.book_append_sheet(newWorkbook, newWorksheet, 'Result');

    // ذخیره فایل خروجی
    XLSX.writeFile(newWorkbook, outputFile);

    console.log('✅ فایل خروجی با موفقیت ایجاد شد:', outputFile);
}

