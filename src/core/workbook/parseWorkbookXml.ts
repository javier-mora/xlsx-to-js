import { getElementByName, getElementsByName } from "../utils";
import { Workbook } from "./types";

export const parseWorkbookXml = (str: string): Workbook => {
    const workbook: Workbook = {
        workSheets: [],
    }; 
    const xmlDoc = new DOMParser().parseFromString(str, 'text/xml');
    const workbookElement = getElementByName(xmlDoc, 'workbook');
    const date1904 = getElementByName(workbookElement, 'workbookPr')?.getAttribute('date1904');
    workbook.date1904 = date1904 === '1' || date1904 === 'true';
    const sheetsElement = getElementByName(workbookElement, 'sheets');
    const sheetsArray = getElementsByName(sheetsElement, 'sheet');

    if (sheetsArray) {
        sheetsArray.forEach(x => {
            workbook.workSheets.push({
                id: +(x.getAttribute('sheetId') ?? 0),
                name: x.getAttribute('name') ?? '',
                dimention: '',
                data: [],
                columnStyles: [],
                rowStyles: [],
                mergeCells: [],
                drawings: [],
                defaultColWidth: 8.43, // Excel default
                baseColWidth: 8, // typical base width in chars
                defaultRowHeight: 15, // points
                zeroHeight: false,
            });
        });
    }

    return workbook;
};
