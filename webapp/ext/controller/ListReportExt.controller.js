sap.ui.define([
    "sap/m/MessageToast",
    "sap/ui/core/BusyIndicator",
    "sap/m/MessageBox",
    "sap/ui/export/Spreadsheet",
    "sap/ui/export/library"
], function (MessageToast, BusyIndicator, MessageBox, Spreadsheet, exportLibrary) {
    'use strict';
    var EdmType = exportLibrary.EdmType;
    return {
        onInit: function () {
            this.getOwnerComponent().setModel(new sap.ui.model.json.JSONModel({
                excelData: null, // excel data  
                finalpostResponse: null,
                thresholdDiscountDownloadData: []
            }), "jExcelModel");            
        },
       
        //Handler function to display dialog fragment to upload the excel file
        onMassUploadBtnPress: function () {
            this._displayDialog("_pUploadFileDialog", "UploadFile");
        },
        // function to close the dialog - Upload file - reset the upload file dialog
        onUploadFileDialogClose: function () {
            this._pUploadFileDialog.then(function (oDialog) {
                oDialog.close();
                oDialog.destroy();
                this._pUploadFileDialog = null;
                this._file = null;
            }.bind(this));
        },
        // function to close the dialog - final response
        onFinalPostClose: function () {
            this._pFinalPostDialog.then(function (oDialog) {
                oDialog.close();
            }.bind(this));

        },
        // function to close the dialog - simulate dialog
        onSimulateDialogClose: function () {
            this._pSimulateDialog.then(function (oDialog) {
                oDialog.close();
            }.bind(this));
        },
        // handler function to display simulate screen when user uploads and file and clicks "Ok" button
        onUploadPress: function () {
            if (this._file) {
                this._displayFileContent(this._file);
            }
            else {
                MessageToast.show(this._getTextfromi18n("NoFileErrMessage"));
            }
        },
        // handler function when user uploads the file
        onUploadComplete: function (oEvent) {
            this._file = oEvent.getParameter("files") && oEvent.getParameter("files")[0];
        },
        // funtion to display open the dialog with dialog name and the fragment name
        _displayDialog: function (sDialog, sFragmentName) {
            // create dialog lazily
            if (!this[sDialog]) {
                this[sDialog] = this.loadFragment({
                    name: "com.wl.sd.zthresholddiscount.ext.fragment." + sFragmentName
                });
            }
            this[sDialog].then(function (oDialog) {
                oDialog.open();
            }.bind(this));
        },
        //read the file content , format it and display simulate screen
        _displayFileContent: function (file) {
            var excelData = {};
            if (file && window.FileReader) {
                var reader = new FileReader();
                reader.onload = function (e) {
                    try {
                        var data = e.target.result;
                        var workbook = XLSX.read(data, {
                            type: 'binary'
                        });
                        workbook.SheetNames.forEach(function (sheetName) {
                            excelData = XLSX.utils.sheet_to_row_object_array(workbook.Sheets[sheetName]);
                        });
                        // Setting the data to the local model                        
                        this.getOwnerComponent().getModel("jExcelModel").setProperty("/excelData", excelData);
                        this.getOwnerComponent().getModel("jExcelModel").setProperty("/formattedExcelData", this._formatData(excelData));

                        //incase the excel file data is blank then display error and return
                        if (!excelData || excelData.length <= 0) {
                            BusyIndicator.hide();
                            MessageToast.show(this._getTextfromi18n("emptyFile"));
                            return;
                        }
                        //display simulate dialog 
                        this._displayDialog("_pSimulateDialog", "Simulate");
                    } catch (error) {
                        MessageToast.show(this._getTextfromi18n("fileReadErrMsg"));
                    }
                }.bind(this);
                reader.onerror = function (ex) {
                    console.log(ex);
                };
                reader.readAsArrayBuffer(file);
            }
        },
        //funtion to display error when invalid file is uploaded
        handleTypeMissmatch: function () {
            MessageToast.show(this._getTextfromi18n("invalidFileTypeErrMsg"));
        },

        //function to format the excel data to the API input payload format data
        _formatData: function (aExcelData) {
            var aFormattedExcelData = [];
            aExcelData.forEach(oRow => {
                aFormattedExcelData.push({
                    "ThresholdNumber": oRow[this._getTextfromi18n("ThresholdNumber")] ? oRow[this._getTextfromi18n("ThresholdNumber")].toString() : "",
                    "ThresholdDescription": oRow[this._getTextfromi18n("ThresholdDescription")] ? oRow[this._getTextfromi18n("ThresholdDescription")].toString() : "",
                    "Category": oRow[this._getTextfromi18n("Category")] ? oRow[this._getTextfromi18n("Category")].toString() : "",
                    "CategoryValue": oRow[this._getTextfromi18n("CategoryValue")] ? oRow[this._getTextfromi18n("CategoryValue")].toString() : ""
                });
            });
            return aFormattedExcelData;
        },
        //handler function for Save button press in Simulate screen
        onSavePress: function () {
            //close the upload dialog and initialise the final response
            this.onUploadFileDialogClose();
            this.getView().getModel("jExcelModel").setProperty("/finalpostResponse", []);
            BusyIndicator.show();
            // get odata model and logic for api call
            var oModel = this.getOwnerComponent().getModel("MassUpload");
            var aDeferredGroups = oModel.getDeferredGroups();
            if (!aDeferredGroups.includes("gid")) {
                aDeferredGroups = aDeferredGroups.concat(["gid"]);
                oModel.setDeferredGroups(aDeferredGroups);
            };
            var aFormattedExcelData = this.getOwnerComponent().getModel("jExcelModel").getProperty("/formattedExcelData");

            //incase the file formatted data is empty then display error
            if (!aFormattedExcelData || aFormattedExcelData.length <= 0) {
                BusyIndicator.hide();
                MessageToast.show(this._getTextfromi18n("emptyFile"));
                return;
            }
            this._aResponseData = [];
            aFormattedExcelData.forEach(function (oRow, cid) {
                var oInput = oRow;
                oModel.create("/ZSD_I_CDS_MASSUPLOAD", oRow, {
                    groupId: "gid",
                    changeSetId: cid,
                    success: function (oData, oHdr) {
                        oHdr.InputData = oInput;
                        oHdr.header = oHdr;
                        this._aResponseData.push(oHdr);
                    }.bind(this),
                    error: function (oResponse, oHdr) {
                        this._aResponseData.push({
                            statusCode: oResponse["statusCode"],
                            statusText: oResponse["statusText"],
                            responseText: oResponse["responseText"],
                            InputData: oInput
                        });
                    }.bind(this),
                });
            }.bind(this));
            //batch call
            oModel.submitChanges({
                groupId: "gid",
                success: function (oData) {
                    BusyIndicator.hide();
                    this.onSimulateDialogClose();
                    //read the response and form the response from API call in format
                    this._formatResponse(this._aResponseData);
                    var aFinalRespData = this.getView().getModel("jExcelModel").getProperty("/finalpostResponse");
                    if (aFinalRespData && aFinalRespData.length > 0) {
                        // display the response screen after batch call
                        this._displayDialog("_pFinalPostDialog", "FinalPost");
                    }
                }.bind(this),
                error: function (oError) {
                    MessageBox.error(oError.message);
                    BusyIndicator.hide();
                }.bind(this),
            });

        },
        //function to get the value for the inputted i18n key and the placeholder parameter array
        _getTextfromi18n: function (sKey, aPlaceholderParam) {
            var oResourceModel = this.getView().getModel("i18n"),
                oBundle = oResourceModel.getResourceBundle(),
                sText = oBundle.getText(sKey, aPlaceholderParam);
            return sText;
        },
        // function to format the response of Batch call
        _formatResponse: function (oResponseData) {
            var oContext = this;
            var aResData = [];
            // loop into response to read each response
            oResponseData.map((row, idx) => {
                var sMessage = "";
                switch (true) {
                    //format success response of the request and push it to aResData
                    case row["statusCode"].toString().startsWith("2"):
                        {
                            sMessage = row.header.statusText;
                            var aSuccessData = oContext._getSuccessItemData(row.data, sMessage, "S", row.headers, idx + 1);//row.InputData,
                            if (aSuccessData && aSuccessData.length > 0) {
                                aResData = [...aResData, ...aSuccessData];
                            }
                            break;
                        }
                    //format error response of the request and push it to aResData
                    case row["statusCode"].toString().startsWith("4"): {
                        const oErrorData = JSON.parse(row.responseText).error.innererror.errordetails;
                        const oExtractmessage = oErrorData.map(Item => ({
                            code: Item.code,
                            message: Item.message
                        }))
                        if (JSON.parse(row.responseText).error.message.value) {
                            oExtractmessage.push({
                                code: "400",
                                message: JSON.parse(row.responseText).error.message.value
                            })
                        }
                        sMessage = JSON.parse(row.responseText).error.message.value;
                        var aErrorData = oContext._getErrorItemData(row.InputData, sMessage, "E", oExtractmessage, idx + 1);
                        if (aErrorData && aErrorData.length > 0) {
                            aResData = [...aResData, ...aErrorData];
                        }
                        break;
                    }
                    //format error of type internal server error starting with code 5 response of the request and push it to aResData
                    case row["statusCode"].toString().startsWith("5"): {
                        sMessage = row.responseText;
                        var aErrorData = oContext._getErrorItemData(row.data, sMessage, "E", null, idx + 1);
                        if (aErrorData && aErrorData.length > 0) {
                            aResData = [...aResData, ...aErrorData];
                        }
                        break;
                    }
                    default:
                        break;
                }
            });
            // set the formatted Responses and set to model
            this.getView().getModel("jExcelModel").setProperty("/finalpostResponse", aResData);

            //incase response does not have any data display error
            if (!aResData || aResData.length <= 0) {
                MessageToast.show(this._getTextfromi18n("noAPIResponse"));
            }
            BusyIndicator.hide();
        },
        //function to return the formatted info for Error Response
        _getErrorItemData: function (oData, sMessage, sCode, oExtractmessage, nRow) {
            var returnData = [];
            returnData.push({
                type: "Error",
                ...oData,
                message: sMessage,
                information: oExtractmessage,
                statusCode: sCode, // E
                row: nRow.toString()
            });

            return returnData;
        },
        //function to return the formatted info for Success Response
        _getSuccessItemData: function (oData, sMessage, sCode, oHeader, nRow) {
            var oHdrMessage = null;
            var returnData = [];
            if (oHeader && oHeader["sap-message"]) {
                try {
                    oHdrMessage = JSON.parse(oHeader["sap-message"]);
                } catch (error) {
                    console.log(error);
                }
            }
            //if severity is header then its an error record so push that in return data
            if (oHdrMessage && oHdrMessage.severity && oHdrMessage.severity === "error") {
                returnData.push({
                    type: "Error",
                    ...oData,
                    message: oHdrMessage.message,
                    information: null,
                    statusCode: "E",
                    row: nRow.toString()
                })
            } else {
                //push header data to return array
                returnData.push({
                    type: "Success",
                    ...oData,
                    message: sMessage,
                    statusCode: sCode,
                    row: nRow.toString()
                });
            }
            return returnData;
        },
        //handler funtion  to download the template in excel format
        onDownloadTemplate: function () {
            /* Creates the configuration and initializes the spreadsheet export */
            var aCategory = [
                "category.shipToAccount",
                "category.customerPricingGroup",
                "category.custIndCode",
                "category.buyingGroup",
                "category.rebateGroup",
                "category.salesOrg"
            ];
            var aDataSource = aCategory.map(key => ({
                "ThresholdNumber": "",
                "ThresholdDescription": "",
                "Category": this._getTextfromi18n(key),
                "CategoryValue": ""
            }));
            var oExportConfiguration = this._createExportConfiguration(aDataSource, this._getTextfromi18n("fileName")); //Threshold Discount.xlsx);
            this._downloadExcel(oExportConfiguration);
        },
        //handler funtion  to download the template in excel format
        _downloadExcel: function (oExportConfiguration) {
            var oSheet = new Spreadsheet(oExportConfiguration);
            oSheet.build().finally(function () {
                oSheet.destroy();
            });
        },
        // function to Return export configuration required for Excel Download
        _createExportConfiguration: function (aDataSource, sFileName) {
            var aColumns = [
                { label: this._getTextfromi18n("ThresholdNumber"), property: "ThresholdNumber", type: EdmType.String },
                { label: this._getTextfromi18n("ThresholdDescription"), property: "ThresholdDescription", type: EdmType.String },
                { label: this._getTextfromi18n("Category"), property: "Category", type: EdmType.String },
                { label: this._getTextfromi18n("CategoryValue"), property: "CategoryValue", type: EdmType.String },
            ];
            // create settings for downloading excel
            var oConfiguration = {
                workbook: {
                    columns: aColumns //columns
                },
                //set blank row for downloading blank excel template
                dataSource: aDataSource,
                fileName: sFileName
            };
            return oConfiguration;
        },
        // Handler function for Download Excel button where the threshold data from database would be downloaded
        onDownloadExcelBtnPress: function () {
            var oModel = this.getOwnerComponent().getModel();
            this.getView().getModel("jExcelModel").setProperty("/thresholdDiscountDownloadData", []);//clear the thresholdexcel data from local model
            this.downloadAPICall(oModel, null);// API call for threshold discount all data fetch
        },
        // function to call the API to fetch the threshold discount complete data from database
        downloadAPICall: function (oModel, nSkipToken) {
            var oParameter = {
                urlParameters: { paging: "cursor" },
                success: function (oData, oResponse) {
                    var aDownloadExcelData = this.getView()
                        .getModel("jExcelModel")
                        .getProperty("/thresholdDiscountDownloadData");
                    aDownloadExcelData = aDownloadExcelData.concat(oData.results);
                    if (oData.__next && oData.__next.split("$skiptoken=")[1]) {
                        this.getView().getModel("jExcelModel").setProperty("/thresholdDiscountDownloadData", aDownloadExcelData);
                        this.downloadAPICall(oModel, oData.__next.split("$skiptoken=")[1]);
                    }
                    else {
                        if (aDownloadExcelData.length > 0) {
                            this.getView().getModel("jExcelModel").setProperty("/thresholdDiscountDownloadData", aDownloadExcelData);                        
                            BusyIndicator.hide();
                            this._downloadThresoldDiscountData();                            
                        }
                        else {
                            BusyIndicator.hide();
                            MessageToast.show(this._getTextfromi18n("noDatafrmAPI"));
                        }
                    }
                }.bind(this),
                error: function (oError) {
                    MessageBox.error(
                        JSON.parse(oError.responseText).error.message.value
                    );
                    BusyIndicator.hide();
                }.bind(this),
            };
            if (nSkipToken) {
                oParameter.urlParameters = {
                    "$skiptoken": nSkipToken,
                    "paging": "cursor"
                };
            }
            oModel.read("/ZSD_I_CDS_EXCELDOWNLOAD", oParameter);
        },
        // function to download all threshold data 
        _downloadThresoldDiscountData: function () {
            var aDownloadExcelData = this.getView().getModel("jExcelModel").getProperty("/thresholdDiscountDownloadData");           
            var oSettings = this._createExportConfiguration(aDownloadExcelData, this._getTextfromi18n("downloadDataFileName"))
            this._downloadExcel(oSettings);
        }
    };
});