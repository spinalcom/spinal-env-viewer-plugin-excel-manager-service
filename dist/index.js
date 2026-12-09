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
var __importDefault = (this && this.__importDefault) || function (mod) {
    return (mod && mod.__esModule) ? mod : { "default": mod };
};
Object.defineProperty(exports, "__esModule", { value: true });
exports.excelManager = exports.SpinalExcelManager = void 0;
/// <reference types="node" preserve="true" />
const CreateExcel_1 = __importDefault(require("./classes/CreateExcel"));
const convertExcel_1 = __importDefault(require("./classes/convertExcel"));
const fs_1 = require("fs");
// console.log("FileReader", FileReader)
class SpinalExcelManager {
    static export(argExcelsData) {
        let excelsData = Array.isArray(argExcelsData) ? argExcelsData : [argExcelsData];
        let promises = excelsData.map(async (excel) => {
            let createExcel = new CreateExcel_1.default(excel.data);
            await createExcel.createSheet();
            return createExcel.getWorkbook();
        });
        return Promise.all(promises);
    }
    static exportViaWorkbook(argExcelsData) {
        let excelsData = Array.isArray(argExcelsData) ? argExcelsData : [argExcelsData];
        let promises = excelsData.map(async (excel) => {
            let createExcel = new CreateExcel_1.default(excel.data);
            await createExcel.createSheet();
            return createExcel.getWorkbookInstance();
        });
        return Promise.all(promises);
    }
    static async convertExcelToJson(file) {
        // console.log(file);
        let buffer;
        if (typeof file === "string") {
            buffer = (0, fs_1.readFileSync)(file);
        }
        else {
            buffer = file;
        }
        if (typeof window !== "undefined") {
            return this.convertInNavigator(buffer);
        }
        const convertExcel = new convertExcel_1.default();
        return convertExcel.toJson(buffer);
    }
    static convertConfigurationFile(file) {
        const headerRow = 6;
        const convertExcel = new convertExcel_1.default();
        const fileReader = new FileReader();
        // console.log("file", file);
        return new Promise((resolve, reject) => {
            fileReader.onload = async (_file) => {
                const data = _file.target.result;
                const json = await convertExcel.configurationToJson(data);
                return resolve(json);
            };
            ///////////////////////////////////////////////
            //                  On Error
            ///////////////////////////////////////////////
            fileReader.onerror = err => {
                reject(err);
            };
            fileReader.readAsArrayBuffer(file);
        });
    }
    static convertInNavigator(file) {
        const convertExcel = new convertExcel_1.default();
        const fileReader = new FileReader();
        return new Promise((resolve, reject) => {
            fileReader.onload = async (_file) => {
                const data = _file.target.result;
                const json = await convertExcel.toJson(data);
                return resolve(json);
            };
            //     ///////////////////////////////////////////////
            //     //                  On Error
            //     ///////////////////////////////////////////////
            fileReader.onerror = err => {
                reject(err);
            };
            fileReader.readAsArrayBuffer(file);
        });
    }
}
exports.default = SpinalExcelManager;
exports.SpinalExcelManager = SpinalExcelManager;
const globalRoot = typeof window === "undefined" ? global : window;
if (typeof globalRoot.spinal === 'undefined')
    globalRoot.spinal = {};
if (typeof globalRoot.spinal.excelManager === 'undefined') {
    globalRoot.spinal.excelManager = SpinalExcelManager;
}
globalRoot.excelManager = SpinalExcelManager;
const excelManager = SpinalExcelManager;
exports.excelManager = excelManager;
//# sourceMappingURL=index.js.map