/// <reference types="node" preserve="true" />
export default class SpinalExcelManager {
    static export(argExcelsData: Array<any> | Object): Promise<import("exceljs").Buffer[]>;
    static exportViaWorkbook(argExcelsData: Array<any> | Object): Promise<import("exceljs").Workbook[]>;
    static convertExcelToJson(file: Buffer | string): Promise<any>;
    static convertConfigurationFile(file: any): Promise<any>;
    private static convertInNavigator;
}
declare const excelManager: typeof SpinalExcelManager;
export { SpinalExcelManager, excelManager };
