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
class ConvertExcel {
    constructor() {
        this.workbook = new Excel.Workbook();
    }
    async toJson(data, headerRow = 1) {
        await this.workbook.xlsx.load(data);
        let result = {};
        this.workbook.eachSheet((sheet) => {
            result[sheet.name] = this._convertSheetToJson(sheet);
            // let begin = headerRow + 1;
            // const end = sheet.rowCount;
            // result[sheet.name] = [];
            // for (; begin <= end; begin++) {
            //     let res = {};
            //     let headers = this._getHeaders(sheet); // get headers
            //     headers.forEach(header => {
            //         res[header] = this._getValueByColumnHeader(sheet, begin, headers, header);
            //     })
            //     result[sheet.name].push(res);
            // }
        });
        return result;
    }
    async configurationToJson(data) {
        await this.workbook.xlsx.load(data);
        // let result = {}
        // this.workbook.eachSheet((sheet) => {
        //     let begin = headerRow + 1;
        //     const end = sheet.rowCount;
        //     result[sheet.name] = [];
        //     let headers = this._getHeaders(sheet);
        //     for (; begin <= end; begin++) {
        //         let res = {};
        //         headers.forEach(header => {
        //             const row = sheet.getRow(begin);
        //             res[header] = this._getValueByColumnHeader(sheet, header);
        //         })
        //         for (let index = 1; index <= 3; index++) {
        //             const header = this._getHeaders(sheet);
        //             const key = header[0].replace(":", "").trim();
        //             const value = header[1];
        //             res[key] = value;
        //         }
        //         result[sheet.name].push(res);
        //     }
        // })
        // return result;
    }
    _convertSheetToJson(sheet) {
        const headers = this._getHeaders(sheet);
        const rows = sheet.getRows(2, sheet.rowCount);
        const result = [];
        for (let i = 0; i < rows.length; i++) {
            let res = {};
            for (let col in headers) {
                const header = headers[col];
                res[header] = this._getValueByColumnHeader(rows[i], col);
            }
            result.push(res);
        }
        return result;
    }
    _getHeaders(sheet) {
        let result = {};
        let row = sheet.getRow(1);
        if (row === null || !row.values || !row.values.length)
            return {};
        for (let i = 1; i <= row.cellCount; i++) {
            let cell = row.getCell(i);
            result[i] = cell.text;
        }
        return result;
    }
    _getValueByColumnHeader(row, col) {
        let cell = this._foundCellByHeaderName(row, col);
        if (!cell)
            return "";
        return this._getCellValue(cell);
    }
    _foundCellByHeaderName(row, headerCol) {
        for (let i = 1; i <= row.cellCount; i++) {
            let cell = row.getCell(i);
            if (cell.col == headerCol)
                return cell;
        }
    }
    _getCellValue(cell) {
        const type = cell.type;
        switch (type) {
            case Excel.ValueType.Date:
                return cell.value.toLocaleDateString();
            case Excel.ValueType.Formula:
                return cell.value.result;
            case Excel.ValueType.Hyperlink:
                return cell.value.text;
            default:
                return cell.value;
        }
    }
}
exports.default = ConvertExcel;
//# sourceMappingURL=convertExcel.js.map