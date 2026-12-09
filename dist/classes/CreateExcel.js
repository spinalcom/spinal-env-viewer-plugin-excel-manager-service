"use strict";
/*
 * Copyright 2020 SpinalCom - www.spinalcom.com
 *
 * This file is part of SpinalCore.
 *
 * Please read all of the following terms and conditions
 * of the Free Software license Agreement ("Agreement")
 * carefully.
 *
 * This Agreement is a legally binding contract between
 * the Licensee (as defined below) and SpinalCom that
 * sets forth the terms and conditions that govern your
 * use of the Program. By installing and/or using the
 * Program, you agree to abide by all the terms and
 * conditions stated or referenced herein.
 *
 * If you do not agree to abide by these terms and
 * conditions, do not demonstrate your acceptance and do
 * not install or use the Program.
 * You should have received a copy of the license along
 * with this file. If not, see
 * <http://resources.spinalcom.com/licenses.pdf>.
 */
var __createBinding = (this && this.__createBinding) || (Object.create ? (function(o, m, k, k2) {
    if (k2 === undefined) k2 = k;
    var desc = Object.getOwnPropertyDescriptor(m, k);
    if (!desc || ("get" in desc ? !m.__esModule : desc.writable || desc.configurable)) {
      desc = { enumerable: true, get: function() { return m[k]; } };
    }
    Object.defineProperty(o, k2, desc);
}) : (function(o, m, k, k2) {
    if (k2 === undefined) k2 = k;
    o[k2] = m[k];
}));
var __setModuleDefault = (this && this.__setModuleDefault) || (Object.create ? (function(o, v) {
    Object.defineProperty(o, "default", { enumerable: true, value: v });
}) : function(o, v) {
    o["default"] = v;
});
var __importStar = (this && this.__importStar) || (function () {
    var ownKeys = function(o) {
        ownKeys = Object.getOwnPropertyNames || function (o) {
            var ar = [];
            for (var k in o) if (Object.prototype.hasOwnProperty.call(o, k)) ar[ar.length] = k;
            return ar;
        };
        return ownKeys(o);
    };
    return function (mod) {
        if (mod && mod.__esModule) return mod;
        var result = {};
        if (mod != null) for (var k = ownKeys(mod), i = 0; i < k.length; i++) if (k[i] !== "default") __createBinding(result, mod, k[i]);
        __setModuleDefault(result, mod);
        return result;
    };
})();
Object.defineProperty(exports, "__esModule", { value: true });
const Excel = __importStar(require("exceljs"));
class CreateExcel {
    constructor(sheets, author = "spinalcom developer") {
        this.sheets = sheets;
        this.workbook = new Excel.Workbook();
        this.workbook.created = new Date(Date.now());
    }
    getWorkbook() {
        return this.workbook.xlsx.writeBuffer();
    }
    getWorkbookInstance() {
        return this.workbook;
    }
    async createSheet() {
        const promises = this.sheets.map(async (argSheet) => {
            let sheet = this.workbook.addWorksheet(argSheet.name, { properties: { tabColor: { argb: 'FFC0000' } } });
            sheet.state = 'visible';
            await this._addHeader(sheet, argSheet.header);
            this._addRows(sheet, argSheet.rows);
            return sheet;
        });
        return Promise.all(promises);
    }
    _addHeader(sheet, headers) {
        if (sheet.columns && sheet.columns.length > 0) {
            sheet.columns = [...sheet.columns, ...headers];
        }
        else {
            sheet.columns = headers;
        }
    }
    _addRows(sheet, argRows) {
        let rows = Array.isArray(argRows) ? argRows : [argRows];
        for (const row of rows) {
            sheet.addRow(row);
        }
    }
}
exports.default = CreateExcel;
//# sourceMappingURL=CreateExcel.js.map