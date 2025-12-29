import { getBusiness, createOutputExcelFile, getDataExcel, updateDateSayyah } from './check-sayyah-bussiness.mjs';

async function runMain() {
    const updateDataResult = await updateDateSayyah(getDataExcel());
    const filteredData = updateDataResult.filter(row => {
        return row['سیاح'] !== 'SAYYAH_QUEUE_OPERATION_STATUS_DONE';
    });
    createOutputExcelFile(filteredData);
}

runMain();

