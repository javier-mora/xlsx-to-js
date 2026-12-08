import { WorkSheet } from "../worksheet/types";

/** 
 * A collection of worksheets. 
 */
export interface Workbook {
    /** Define a sheet array and its contents. */
    workSheets: WorkSheet[];
    /** Excel's alternative date system, with 1904-01-01 as serial zero. */
    date1904?: boolean;
}
