sap.ui.define([
    "sap/ui/core/mvc/Controller",
    "sap/m/MessageBox",
    "sap/m/MessageToast",
    'sap/ui/export/library',
    'sap/ui/export/Spreadsheet',
    "zsalesorderuploader/controller/xlsx.min",
],
    /**
     * @param {typeof sap.ui.core.mvc.Controller} Controller
     */
    function (Controller, MessageBox, MessageToast, exportLibrary, Spreadsheet,) {
        "use strict";
        var EdmType = exportLibrary.EdmType;
        return Controller.extend("zsalesorderuploader.controller.FirstScreen", {
            onInit: function () {
                this.getView().byId("idAvatar").setSrc(sap.ui.require.toUrl("zsalesorderuploader/css/KRN_Logo.png"))
                this.getView().byId("idButton").setText("Disable");
                this.getView().setModel(new sap.ui.model.json.JSONModel, "oDataModel");
                this.getView().getModel("oDataModel").setProperty("/aFirstTableData", []);
                this.getView().getModel("oDataModel").setProperty("/aSecondTableData", []);
            },
            onUploadButtonPress: function () {
                const that = this;
                const oTableModel = this.getView().getModel("oDataModel");
                const aFirstTableData = oTableModel.getProperty("/aFirstTableData");
                const UserfullName = sap.ushell.Container.getService("UserInfo").getFullName();
                const UserId = sap.ushell.Container.getService("UserInfo").getId();

                const currentDate = new Date();
                const currentDate1 = (currentDate.getDate()).toString().padStart(2, "0") + "-" + (currentDate.getMonth() + 1).toString().padStart(2, "0") + "-" + currentDate.getFullYear();
                const currentTime = currentDate.toLocaleTimeString('en-US', { timeZone: 'Asia/Kolkata', hour12: false });

                const dialog = new sap.m.Dialog({
                    title: 'Upload', type: 'Message', icon: 'sap-icon://upload',
                    content: [
                        new sap.ui.unified.FileUploader({
                            width: '100%', uploadUrl: 'upload/',
                            change: function (oEvent) {
                                var file = oEvent.getParameter('files')[0];
                                if (file && window.FileReader) {
                                    var reader = new FileReader();
                                    reader.onload = function (e) {
                                        var data = new Uint8Array(e.target.result);
                                        var workbook = XLSX.read(data, {
                                            type: 'array',
                                            cellDates: true
                                        });
                                        var worksheet = workbook.Sheets[workbook.SheetNames[0]];
                                        var jsonData = XLSX.utils.sheet_to_json(worksheet, {
                                            raw: false,
                                            dateNF: 'dd-MM-yyyy',
                                        });
                                        var aError = [];
                                        jsonData.forEach(function (item, index) {
                                            item.SerialNumber_ValueState = item.SerialNumber ? "None" : "Error";
                                            item.OrderType_ValueState = item.OrderType ? "None" : "Error";
                                            item.SalesOrderDate_ValueState = item.SalesOrderDate ? "None" : "Error";
                                            item.SalesOrg_ValueState = item.SalesOrg ? "None" : "Error";
                                            item.Plant_ValueState = item.Plant ? "None" : "Error";
                                            item.DistributionChannel_ValueState = item.DistributionChannel ? "None" : "Error";
                                            item.Division_ValueState = item.Division ? "None" : "Error";
                                            item.SoldtoPartyCode_ValueState = item.SoldtoPartyCode ? "None" : "Error";
                                            item.ShiptoParty_ValueState = item.ShiptoParty ? "None" : "Error";
                                            item.CustomerPONumber_ValueState = item.CustomerPONumber ? "None" : "Error";
                                            item.PurchaseOrderDate_ValueState = item.PurchaseOrderDate ? "None" : "Error";
                                            item.ItemNumber_ValueState = item.ItemNumber ? "None" : "Error";
                                            item.MaterialCode_ValueState = item.MaterialCode ? "None" : "Error";
                                            item.OrderQuantity_ValueState = item.OrderQuantity ? "None" : "Error";
                                            item.AllFieldEditable = true;
                                            if (!item.ShiptoParty || !item.DistributionChannel || !item.SerialNumber || !item.OrderType || !item.SalesOrderDate || !item.SalesOrg || !item.Plant || !item.Division || !item.SoldtoPartyCode
                                                || !item.CustomerPONumber
                                                || !item.PurchaseOrderDate
                                                || !item.ItemNumber
                                                || !item.MaterialCode
                                                || !item.OrderQuantity
                                            ) {
                                                aError.push(index + 1)
                                            }

                                        });
                                        var jsonData1 = [];
                                        jsonData.map(function (item) {
                                            var obj = item;
                                            const SalesOrderDate = new Date(item.SalesOrderDate);
                                            const SalesOrderDate1 = SalesOrderDate.getFullYear() + "-" + (SalesOrderDate.getMonth() + 1).toString().padStart(2, "0") + "-" + (SalesOrderDate.getDate()).toString().padStart(2, "0");

                                            const PurchaseOrderDate = new Date(item.PurchaseOrderDate);
                                            const PurchaseOrderDate1 = PurchaseOrderDate.getFullYear() + "-" + (PurchaseOrderDate.getMonth() + 1).toString().padStart(2, "0") + "-" + (PurchaseOrderDate.getDate()).toString().padStart(2, "0");
                                            const RequestedDeliveryDate = new Date(item.RequestedDeliveryDate);
                                            const RequestedDeliveryDate1 = RequestedDeliveryDate.getFullYear() + "-" + (RequestedDeliveryDate.getMonth() + 1).toString().padStart(2, "0") + "-" + (RequestedDeliveryDate.getDate()).toString().padStart(2, "0");

                                            if (!obj.hasOwnProperty('SerialNumber')) { obj['SerialNumber'] = ""; }
                                            if (!obj.hasOwnProperty('SerialNumber')) { obj['SerialNumber'] = ""; }
                                            if (!obj.hasOwnProperty('OrderType')) { obj['OrderType'] = ""; }
                                            if (!obj.hasOwnProperty('PurchaseOrderDate')) { obj['PurchaseOrderDate'] = ""; } else { obj['PurchaseOrderDate'] = PurchaseOrderDate1; }
                                            if (!obj.hasOwnProperty('RequestedDeliveryDate')) { obj['RequestedDeliveryDate'] = ""; } else { obj['RequestedDeliveryDate'] = RequestedDeliveryDate1; }
                                            if (!obj.hasOwnProperty('SalesOrderDate')) { obj['SalesOrderDate'] = ""; } else { obj['SalesOrderDate'] = SalesOrderDate1; }
                                            if (!obj.hasOwnProperty('SalesOrg')) { obj['SalesOrg'] = ""; }
                                            if (!obj.hasOwnProperty('Plant')) { obj['Plant'] = ""; }
                                            if (!obj.hasOwnProperty('DistributionChannel')) { obj['DistributionChannel'] = ""; } else { obj['DistributionChannel'] = (item.DistributionChannel).padStart(2, '0'); }
                                            if (!obj.hasOwnProperty('Division')) { obj['Division'] = ""; }
                                            if (!obj.hasOwnProperty('SoldtoPartyCode')) { obj['SoldtoPartyCode'] = ""; }
                                            if (!obj.hasOwnProperty('ShiptoParty')) { obj['ShiptoParty'] = ""; }
                                            if (!obj.hasOwnProperty('CustomerPONumber')) { obj['CustomerPONumber'] = ""; }
                                            if (!obj.hasOwnProperty('ItemNumber')) { obj['ItemNumber'] = ""; }
                                            if (!obj.hasOwnProperty('MaterialCode')) { obj['MaterialCode'] = ""; }
                                            if (!obj.hasOwnProperty('OrderQuantity')) { obj['OrderQuantity'] = ""; }
                                            if (!obj.hasOwnProperty('BasicPrice')) { obj['BasicPrice'] = ""; }
                                            if (!obj.hasOwnProperty('YY1_Rev2_SDI')) { obj['YY1_Rev2_SDI'] = ""; }
                                            if (!obj.hasOwnProperty('SalesOrderItemText')) { obj['SalesOrderItemText'] = ""; }
                                            if (!obj.hasOwnProperty('MaterialByCustomer')) { obj['MaterialByCustomer'] = ""; }
                                            if (!obj.hasOwnProperty('BasicPriceConditionType')) { obj['BasicPriceConditionType'] = ""; }
                                            jsonData1.push(item);
                                        })
                                        var aNewArr = aFirstTableData.concat(jsonData1);
                                        if (aError.length != 0) {
                                            MessageBox.warning("The excel you want to upload has wrong values at index " + (aError).toString(), {
                                                actions: [MessageBox.Action.YES, MessageBox.Action.NO],
                                                emphasizedAction: MessageBox.Action.YES,
                                                onClose: function (sAction) {
                                                    if (sAction == "YES") {
                                                        oTableModel.setProperty("/aFirstTableData", aNewArr)
                                                    }
                                                }
                                            });
                                        } else {
                                            oTableModel.setProperty("/aFirstTableData", aNewArr);
                                            that.getView().byId("idImportedOnText").setText(": " + currentDate1 + ", " + currentTime);
                                            that.getView().byId("idImportedByText").setText(": " + UserfullName + " (" + UserId + ")");
                                        }
                                    };
                                    reader.readAsArrayBuffer(file);
                                }
                                dialog.close();
                            },
                        }),
                    ],
                    endButton: new sap.m.Button({
                        text: 'Cancel',
                        press: function () {
                            dialog.close();
                        },
                    }),
                });
                dialog.open();
            },
            onAddButtonPress: function () {
                var that = this;
                var aBlankArr = that.getView().getModel("oDataModel").getProperty("/aFirstTableData");
                const isPresent = aBlankArr.findIndex(
                    jsr => jsr.SerialNumber === "" || jsr.OrderType === "" || jsr.SalesOrderDate === "" ||
                        jsr.SalesOrg === "" || jsr.Plant === "" || jsr.DistributionChannel === "" ||
                        jsr.Division === "" || jsr.SoldtoPartyCode === "" || jsr.ShiptoParty === ""
                );
                if (isPresent == -1) {
                    aBlankArr.unshift({
                        'SerialNumber': '',
                        'SerialNumber': '',
                        'OrderType': '',
                        'SalesOrderDate': '',
                        'SalesOrg': '',
                        'Plant': '',
                        'DistributionChannel': '',
                        'Division': '',
                        'SoldtoPartyCode': '',
                        'ShiptoParty': '',
                        'CustomerPONumber': '',
                        'RequestedDeliveryDate': '',
                        'PurchaseOrderDate': '',
                        'ItemNumber': '',
                        'MaterialCode': '',
                        'OrderQuantity': '',
                        'BasicPrice': '',
                        'YY1_Rev2_SDI': '',
                        'SalesOrderItemText': '',
                        'MaterialByCustomer': '',
                        'BasicPriceConditionType': '',
                        'SerialNumber_ValueState': 'None',
                        'OrderType_ValueState': 'None',
                        'SalesOrderDate_ValueState': 'None',
                        'SalesOrg_ValueState': 'None',
                        'Plant_ValueState': 'None',
                        'DistributionChannel_ValueState': 'None',
                        'Division_ValueState': 'None',
                        'SoldtoPartyCode_ValueState': 'None',
                        'ShiptoParty_ValueState': 'None',
                        'CustomerPONumber_ValueState': 'None',
                        'PurchaseOrderDate_ValueState': 'None',
                        'ItemNumber_ValueState': 'None',
                        'MaterialCode_ValueState': 'None',
                        'OrderQuantity_ValueState': 'None',
                        'BasicPriceConditionType_ValueState': 'None',
                    })
                    that.getView().getModel("oDataModel").setProperty("/aFirstTableData", aBlankArr);
                } else {
                    MessageBox.error("There is already an empty row")
                }
            },
            callVA03Tile: function (oEvent) {
                var obj = oEvent.getSource().getBindingContext('oDataModel').getObject();
                var navigationService = sap.ushell.Container.getService("CrossApplicationNavigation");
                var url = navigationService.hrefForExternal({
                    target: {
                        semanticObject: "SalesDocument",
                        action: "display"
                    },
                    params: {
                        SalesDocument: obj.SALESORDER
                    }
                });
                window.open(url, "_blank");
            },
            onCreateButtonPress: async function (oEvent) {
                var that = this;
                var aFirstTableData = that.getView().getModel("oDataModel").getProperty("/aFirstTableData");
                if (aFirstTableData.length != 0) {
                    const aFirstTableDatasUniq = aFirstTableData.filter((item, index, arr) => index === arr.findIndex(e => e.SerialNumber === item.SerialNumber));
                    // if (aFirstTableDatasUniq.length < 250) {
                    var aShiptoPartyError = [];
                    var aSerialNumberError = [];
                    var aSalesOrgError = [];
                    var aPlantError = [];
                    var aOrderTypeError = [];
                    var aSalesOrderDateError = [];
                    var aDivisionError = [];
                    var aSoldtoPartyCodeError = [];
                    var aDistributionChannelError = [];
                    var aCustomerPONumberError = [];
                    var aPurchaseOrderDateError = [];
                    var aItemNumberError = [];
                    var aMaterialCodeError = [];
                    var aOrderQuantityError = [];

                    aFirstTableData.forEach(function (item, index) {
                        if (!item.ShiptoParty) {
                            aShiptoPartyError.push(index + 1)
                            item.ShiptoParty_ValueState = "Error";
                        }
                        if (!item.DistributionChannel) {
                            aDistributionChannelError.push(index + 1)
                            item.DistributionChannel_ValueState = "Error";
                        }
                        if (!item.SerialNumber) {
                            aSerialNumberError.push(index + 1)
                            item.SerialNumber_ValueState = "Error";
                        }
                        if (!item.OrderType) {
                            aOrderTypeError.push(index + 1)
                            item.OrderType_ValueState = "Error";
                        }
                        if (!item.SalesOrderDate) {
                            aSalesOrderDateError.push(index + 1)
                            item.SalesOrderDate_ValueState = "Error";
                        }
                        if (!item.SalesOrg) {
                            aSalesOrgError.push(index + 1)
                            item.SalesOrg_ValueState = "Error";
                        }
                        if (!item.Plant) {
                            aPlantError.push(index + 1)
                            item.Plant_ValueState = "Error";
                        }
                        if (!item.Division) {
                            aDivisionError.push(index + 1)
                            item.Division_ValueState = "Error";
                        }
                        if (!item.SoldtoPartyCode) {
                            aSoldtoPartyCodeError.push(index + 1)
                            item.SoldtoPartyCode_ValueState = "Error";
                        }
                        if (!item.CustomerPONumber) {
                            aCustomerPONumberError.push(index + 1)
                            item.CustomerPONumber_ValueState = "Error";
                        }
                        if (!item.PurchaseOrderDate) {
                            aPurchaseOrderDateError.push(index + 1);
                            item.PurchaseOrderDate_ValueState = "Error";
                        }
                        if (!item.ItemNumber) {
                            aItemNumberError.push(index + 1);
                            item.ItemNumber_ValueState = "Error";
                        }
                        if (!item.MaterialCode) {
                            aMaterialCodeError.push(index + 1);
                            item.MaterialCode_ValueState = "Error";
                        }
                        if (!item.OrderQuantity) {
                            aOrderQuantityError.push(index + 1);
                            item.OrderQuantity_ValueState = "Error";
                        }
                    });
                    if (aShiptoPartyError.length != 0 || aSerialNumberError.length != 0 || aSalesOrgError.length != 0 || aPlantError.length != 0 || aOrderTypeError.length != 0 || aSalesOrderDateError.length != 0 || aDivisionError.length != 0 || aSoldtoPartyCodeError.length != 0 || aDistributionChannelError.length != 0 || aCustomerPONumberError.length != 0 || aPurchaseOrderDateError.length != 0 || aItemNumberError.length != 0 || aMaterialCodeError.length != 0 || aOrderQuantityError.length != 0) {
                        var aError = "The table has the "
                        if (aSerialNumberError.length != 0) { aError += "Serial Number at index " + (aSerialNumberError).toString() + ", " }
                        if (aShiptoPartyError.length != 0) { aError += "Ship to Party at index " + (aShiptoPartyError).toString() + ", " }
                        if (aSalesOrgError.length != 0) { aError += "Sales Org at index " + (aSalesOrgError).toString() + ", " }
                        if (aPlantError.length != 0) { aError += "Plant at index " + (aPlantError).toString() + ", " }
                        if (aOrderTypeError.length != 0) { aError += "Order Type at index " + (aOrderTypeError).toString() + ", " }
                        if (aSalesOrderDateError.length != 0) { aError += "Sales Order Date at index " + (aSalesOrderDateError).toString() + ", " }
                        if (aDivisionError.length != 0) { aError += "Division at index " + (aDivisionError).toString() + ", " }
                        if (aDistributionChannelError.length != 0) { aError += "Distribution at index " + (aDistributionChannelError).toString() + ", " }
                        if (aSoldtoPartyCodeError.length != 0) { aError += "Sold to Party at index " + (aSoldtoPartyCodeError).toString() + ", " }

                        if (aCustomerPONumberError.length != 0) { aError += "Customer PO Number at index " + (aCustomerPONumberError).toString() + ", " }
                        if (aPurchaseOrderDateError.length != 0) { aError += "Purchase order Date at index " + (aPurchaseOrderDateError).toString() + ", " }
                        if (aItemNumberError.length != 0) { aError += "Item Number at index " + (aItemNumberError).toString() + ", " }
                        if (aMaterialCodeError.length != 0) { aError += "Material Code at index " + (aMaterialCodeError).toString() + ", " }
                        if (aOrderQuantityError.length != 0) { aError += "Order Quantity at index " + (aOrderQuantityError).toString() + ", " }
                        that.getView().getModel("oDataModel").setProperty("/aFirstTableData", aFirstTableData)
                        MessageBox.error(aError + ' was Invalid');
                    } else {
                        var that = this;
                        that.getView().byId("idFailedObjectStatus").setText("0")
                        that.getView().byId("idCreatedObjectStatus").setText("0")
                        that.getView().byId("idProcessingStatusObjectStatus").setText("Processing")
                        that.getView().byId("idProcessingStatusObjectStatus").setState("Warning")
                        var aRespoArr = [];
                        aFirstTableData.map(function (items) {
                            var obj = items;
                            obj["SalesorderNumber"] = items.SerialNumber;
                            aRespoArr.push(obj)
                        })
                        // var SalesOrderArr = [];
                        that.getView().getModel("oDataModel").setProperty("/aSecondTableData", [])
                        var aRespoArr1 = aRespoArr;
                        const uniqueSOData = aRespoArr.filter((item, index, arr) => index === arr.findIndex(e => e.SerialNumber === item.SerialNumber));
                        const uniqueSOData1 = [];
                        uniqueSOData.forEach((item, index, arr) => {
                            const respoObject = {
                                "SalesOrderType": item.OrderType,
                                "SalesOrderDate": item.SalesOrderDate + "T00:00:00",
                                "CustomerPurchaseOrderDate": item.PurchaseOrderDate + "T00:00:00",
                                "SerialNumber": item.SerialNumber,
                                "SalesOrganization": item.SalesOrg,
                                "DistributionChannel": item.DistributionChannel,
                                "OrganizationDivision": item.Division,
                                "PurchaseOrderByCustomer": item.CustomerPONumber,
                                "RequestedDeliveryDate": item.RequestedDeliveryDate == '' ? null : item.RequestedDeliveryDate + "T00:00:00",
                                "SoldToParty": item.SoldtoPartyCode,
                                "to_Partner": [],
                                "to_Item": []
                            };

                            const filterArray = aRespoArr1.filter(jsr => jsr.SerialNumber === item.SerialNumber);
                            if (filterArray.length !== 0) {
                                filterArray.forEach(jsr => {
                                    const aNewObj = {
                                        "Material": jsr.MaterialCode,
                                        "ProductionPlant": jsr.Plant,
                                        "RequestedQuantity": jsr.OrderQuantity,
                                        "YY1_Rev2_SDI": jsr.YY1_Rev2_SDI,
                                        "SalesOrderItemText": jsr.SalesOrderItemText,
                                        "MaterialByCustomer": jsr.MaterialByCustomer,
                                        "to_PricingElement": []
                                    };
                                    if (jsr.BasicPrice) {
                                        aNewObj.to_PricingElement.push({
                                            "ConditionType": jsr.BasicPriceConditionType,
                                            "ConditionRateValue": jsr.BasicPrice
                                        });
                                    }
                                    respoObject.to_Item.push(aNewObj);
                                });
                            }
                            uniqueSOData1.push(respoObject);
                        })
                        var aSecondTableData = []
                        for (const item of uniqueSOData1) {
                            const obj = {
                                "SNO": item.SerialNumber,
                                "SALESORDER": "",
                                "CreationStatus": "Scheduled",
                                "ERROR": "",
                            };
                            aSecondTableData.push(obj)
                        }
                        that.getView().getModel("oDataModel").setProperty("/aSecondTableData", aSecondTableData);
                        var shedul = "Scheduling " + aSecondTableData.length + " Sales Orders";
                        var synth3 = window.speechSynthesis;
                        var utterThis3 = new SpeechSynthesisUtterance(shedul);
                        synth3.speak(utterThis3);
                        var oBusy1 = new sap.m.BusyDialog({
                            text: "Scheduling..."
                        });
                        oBusy1.open();
                        that.getView().byId("idFailedObjectStatus").setState("Error");
                        that.getView().byId("idCreatedObjectStatus").setState("Success");
                        $.ajax({
                            type: "GET",
                            url: "/sap/opu/odata/sap/API_SALES_ORDER_SRV/A_SalesOrder",
                            async: true,
                            contentType: "application/json",
                            dataType: 'json',
                            beforeSend: function (xhr) {
                                xhr.setRequestHeader('X-CSRF-Token', 'fetch');
                            },
                            complete: function (response) {
                                const token = response.getResponseHeader('X-CSRF-Token');
                                var url = "/sap/opu/odata/sap/API_SALES_ORDER_SRV/A_SalesOrder";
                                async function processUniqueSOData(uniqueSOData1, url, that) {
                                    const promises = [];
                                    for (let index = 0; index < uniqueSOData1.length; index++) {
                                        const item = uniqueSOData1[index];
                                        const newObj = { ...item };
                                        delete newObj.SerialNumber;
                                        const promise = new Promise((resolve, reject) => {
                                            $.ajax({
                                                type: "POST",
                                                url: url,
                                                async: true,
                                                headers: {
                                                    "X-CSRF-TOKEN": token,
                                                    "Accept": "application/json",
                                                    "Content-Type": "application/json",
                                                    "Authorization": "Basic UFBfU01QTDAxOnFrSEZWSlplZHhQRERvfmlBdVhDVGhVTjRycFZGUkdKUFNXZWt6cGo="
                                                },
                                                data: JSON.stringify(newObj),
                                                success: function (data) {
                                                    oBusy1.close();
                                                    const salesOrder = data.d.SalesOrder;
                                                    var SalesOrderArr = that.getView().getModel("oDataModel").getProperty("/aSecondTableData");
                                                    SalesOrderArr[index].SALESORDER = salesOrder;
                                                    SalesOrderArr[index].CreationStatus = "Created";
                                                    const Created = Number(that.getView().byId("idCreatedObjectStatus").getText()) + 1
                                                    that.getView().byId("idCreatedObjectStatus").setText((Created).toString());
                                                    that.getView().getModel("oDataModel").setProperty("/aSecondTableData", SalesOrderArr);
                                                    resolve("Success");
                                                },
                                                error: function (error) {
                                                    oBusy1.close();
                                                    const Failed = Number(that.getView().byId("idFailedObjectStatus").getText()) + 1
                                                    that.getView().byId("idFailedObjectStatus").setText((Failed).toString());
                                                    const message1 = (error.responseJSON.error.innererror.errordetails.length !== 0)
                                                        ? error.responseJSON.error.innererror.errordetails[0].message
                                                        : error.responseJSON.error.message.value;

                                                    var SalesOrderArr = that.getView().getModel("oDataModel").getProperty("/aSecondTableData");
                                                    SalesOrderArr[index].ERROR = message1;
                                                    SalesOrderArr[index].CreationStatus = "Failed";
                                                    that.getView().getModel("oDataModel").setProperty("/aSecondTableData", SalesOrderArr);
                                                    resolve("Error");
                                                }
                                            });
                                        });
                                        promises.push(promise);
                                        await promise;
                                    }
                                    const results = await Promise.all(promises);
                                    const aTextArr = [];
                                    aTextArr.push(...results);
                                    var shedul = "Sales Orders are Created";
                                    var synth3 = window.speechSynthesis;
                                    var utterThis3 = new SpeechSynthesisUtterance(shedul);
                                    MessageToast.show('Sales Order Created...');
                                    that.getView().byId("idFailedObjectStatus").setState("Error");
                                    that.getView().byId("idCreatedObjectStatus").setState("Success");
                                    var count = aTextArr.reduce(function (accumulator, currentValue) {
                                        return currentValue === "Error" ? accumulator + 1 : accumulator;
                                    }, 0);
                                    var count1 = aTextArr.reduce(function (accumulator, currentValue) {
                                        return currentValue === "Success" ? accumulator + 1 : accumulator;
                                    }, 0);
                                    if (count == 0) {
                                        that.getView().byId("idProcessingStatusObjectStatus").setText("Completed");
                                        that.getView().byId("idProcessingStatusObjectStatus").setState("Success");

                                        var shedul = aTextArr.length + " Sales Orders are Created";
                                        var synth3 = window.speechSynthesis;
                                        var utterThis3 = new SpeechSynthesisUtterance(shedul);
                                        synth3.speak(utterThis3);
                                        MessageBox.warning(aTextArr.length + " Sales Orders have been created would you like to download them", {
                                            actions: [MessageBox.Action.YES, MessageBox.Action.NO],
                                            emphasizedAction: MessageBox.Action.YES,
                                            onClose: function (sAction) {
                                                if (sAction == "YES") {
                                                    that.onExport();
                                                }
                                            }
                                        });
                                    } else {
                                        that.getView().byId("idProcessingStatusObjectStatus").setText("Completed");
                                        that.getView().byId("idProcessingStatusObjectStatus").setState("Warning");
                                    }
                                }
                                processUniqueSOData(uniqueSOData1, url, that).catch((error) => {
                                    console.error(error);
                                });
                            }
                        });
                    }
                    // }
                    // else {
                    // MessageBox.error("You can Create only 250 Sales Order!!!");
                    // }
                } else {
                    if (aFirstTableData.length == 0) {
                        MessageBox.error("Please Enter Table Data First!!!");
                    }
                    else if (aFirstTableData.length != 0 || aFirstTableData.length < 250) {
                        MessageBox.error("You can save only 250 lines!!!");
                    }
                }
            },
            createColumnConfig: function () {
                var aCols = [];
                aCols.push({
                    property: 'SNO',
                    type: EdmType.String
                });
                aCols.push({
                    property: 'SALESORDER',
                    type: EdmType.String
                });
                return aCols;
            },
            onExport: function () {
                var aCols, oRowBinding, oSettings, oSheet, oTable;
                if (!this._oTable) {
                    this._oTable = this.byId('idASecondTableDataTable');
                }
                oTable = this._oTable;
                oRowBinding = oTable.getBinding('items');
                aCols = this.createColumnConfig();
                oSettings = {
                    workbook: {
                        columns: aCols,
                        hierarchyLevel: 'Level'
                    },
                    dataSource: oRowBinding,
                    fileName: 'Created Sales Orders.xlsx',
                    worker: false // We need to disable worker because we are using a MockServer as OData Service
                };

                oSheet = new Spreadsheet(oSettings);
                oSheet.build().finally(function () {
                    oSheet.destroy();
                });
            },
            onDeleteButtonPress: function (oEvent) {
                if (oEvent.getSource().mAggregations.tooltip == "Delete First Table") {
                    var that = this, aSelectedIndex = that.getView().byId("idFirstTable").getSelectedIndices();
                    let newArray = that.getView().getModel("oDataModel").getProperty("/aFirstTableData").filter((element, index) => !aSelectedIndex.includes(index));

                    that.getView().getModel("oDataModel").setProperty("/aFirstTableData", newArray)

                } else if (oEvent.getSource().mAggregations.tooltip == "Delete Second Table") {
                    var that = this, aSelectedIndex = [];
                    var oTable = this.byId("idASecondTableDataTable");
                    var aSelectedItems = oTable.getSelectedItems();
                    aSelectedItems.forEach(function (oItem) {
                        aSelectedIndex.push(oTable.indexOfItem(oItem));
                    });
                    let newArray = that.getView().getModel("oDataModel").getProperty("/aSecondTableData").filter((element, index) => !aSelectedIndex.includes(index));
                    that.getView().getModel("oDataModel").setProperty("/aSecondTableData", newArray)
                }
            },
            onDownloadButtonPress: function (oEvent) {
                var rows = [{
                    "SerialNumber": "", "OrderType": "", "SalesOrderDate": "", "SalesOrg": "", "Plant": "", "DistributionChannel": "", "Division": "", "SoldtoPartyCode": "",
                    "ShiptoParty": "", "CustomerPONumber": "", "PurchaseOrderDate": "", "ItemNumber": "", "RequestedDeliveryDate": "",
                    "MaterialCode": "", "OrderQuantity": "", "BasicPrice": "", "BasicPriceConditionType": "ZR01", "YY1_Rev2_SDI": "",
                    "SalesOrderItemText": "", "MaterialByCustomer": "",
                }]
                var workbook = XLSX.utils.book_new();
                var worksheet2 = XLSX.utils.json_to_sheet(rows);
                var aWorkSheetArr = [];
                for (var D = 0; D < 16; D++) {
                    aWorkSheetArr.push({ width: 20 });
                }
                worksheet2['!cols'] = aWorkSheetArr;
                XLSX.utils.book_append_sheet(workbook, worksheet2, "Table");
                worksheet2['!autofilter'] = { ref: 'A1:Q1' };
                XLSX.writeFile(workbook, "Import Sales Order Template.xlsx");
            },



            onOrderTypeInputLiveChange: function (oEvent) {
                var oTableModel = this.getView().getModel('oDataModel');
                var sPath = oEvent.getSource().getBindingContext('oDataModel');
                oTableModel.getProperty(sPath.getPath()).OrderType_ValueState = oEvent.getParameter("value") == "" ? "Error" : "None";
                oTableModel.setProperty(sPath.getPath(), oTableModel.getProperty(sPath.getPath()));
            },
            onSalesOrderDateDatePickerChange: function (oEvent) {
                var oTableModel = this.getView().getModel('oDataModel');
                var sPath = oEvent.getSource().getBindingContext('oDataModel');
                oTableModel.getProperty(sPath.getPath()).SalesOrderDate_ValueState = oEvent.getParameter("value") == "" ? "Error" : "None";
                oTableModel.setProperty(sPath.getPath(), oTableModel.getProperty(sPath.getPath()));
            },
            onSerialNumberInputLiveChange: function (oEvent) {
                var oTableModel = this.getView().getModel('oDataModel');
                var sPath = oEvent.getSource().getBindingContext('oDataModel');
                oTableModel.getProperty(sPath.getPath()).SerialNumber_ValueState = oEvent.getParameter("value") == "" ? "Error" : "None";
                oTableModel.setProperty(sPath.getPath(), oTableModel.getProperty(sPath.getPath()));
            },
            onDistributionChannelInputLiveChange: function (oEvent) {
                var oTableModel = this.getView().getModel('oDataModel');
                var sPath = oEvent.getSource().getBindingContext('oDataModel');
                oTableModel.getProperty(sPath.getPath()).DistributionChannel_ValueState = oEvent.getParameter("value") == "" ? "Error" : "None";
                oTableModel.setProperty(sPath.getPath(), oTableModel.getProperty(sPath.getPath()));
            },
            onSalesOrgInputLiveChange: function (oEvent) {
                var oTableModel = this.getView().getModel('oDataModel');
                var sPath = oEvent.getSource().getBindingContext('oDataModel');
                oTableModel.getProperty(sPath.getPath()).SalesOrg_ValueState = oEvent.getParameter("value") == "" ? "Error" : "None";
                oTableModel.setProperty(sPath.getPath(), oTableModel.getProperty(sPath.getPath()));
            },
            onPlantInputLiveChange: function (oEvent) {
                var oTableModel = this.getView().getModel('oDataModel');
                var sPath = oEvent.getSource().getBindingContext('oDataModel');
                oTableModel.getProperty(sPath.getPath()).Plant_ValueState = oEvent.getParameter("value") == "" ? "Error" : "None";
                oTableModel.setProperty(sPath.getPath(), oTableModel.getProperty(sPath.getPath()));
            },
            onShiptoPartyInputLiveChange: function (oEvent) {
                var oTableModel = this.getView().getModel('oDataModel');
                var sPath = oEvent.getSource().getBindingContext('oDataModel');
                oTableModel.getProperty(sPath.getPath()).ShiptoParty_ValueState = oEvent.getParameter("value") == "" ? "Error" : "None";
                oTableModel.setProperty(sPath.getPath(), oTableModel.getProperty(sPath.getPath()));
            },
            onSoldtoPartyCodeInputLiveChange: function (oEvent) {
                var oTableModel = this.getView().getModel('oDataModel');
                var sPath = oEvent.getSource().getBindingContext('oDataModel');
                oTableModel.getProperty(sPath.getPath()).SoldtoPartyCode_ValueState = oEvent.getParameter("value") == "" ? "Error" : "None";
                oTableModel.setProperty(sPath.getPath(), oTableModel.getProperty(sPath.getPath()));
            },
            onDivisionInputLiveChange: function (oEvent) {
                var oTableModel = this.getView().getModel('oDataModel');
                var sPath = oEvent.getSource().getBindingContext('oDataModel');
                oTableModel.getProperty(sPath.getPath()).Division_ValueState = oEvent.getParameter("value") == "" ? "Error" : "None";
                oTableModel.setProperty(sPath.getPath(), oTableModel.getProperty(sPath.getPath()));
            },

            onPurchaseOrderDateDatePickerLiveChange: function (oEvent) {
                var oTableModel = this.getView().getModel('oDataModel');
                var sPath = oEvent.getSource().getBindingContext('oDataModel');
                oTableModel.getProperty(sPath.getPath()).PurchaseOrderDate_ValueState = oEvent.getParameter("value") == "" ? "Error" : "None";
                oTableModel.setProperty(sPath.getPath(), oTableModel.getProperty(sPath.getPath()));
            },

            onCustomerPONumberInputLiveChange: function (oEvent) {
                var oTableModel = this.getView().getModel('oDataModel');
                var sPath = oEvent.getSource().getBindingContext('oDataModel');
                oTableModel.getProperty(sPath.getPath()).CustomerPONumber_ValueState = oEvent.getParameter("value") == "" ? "Error" : "None";
                oTableModel.setProperty(sPath.getPath(), oTableModel.getProperty(sPath.getPath()));
            },



            onOrderQuantityInputLiveChange: function (oEvent) {
                var oTableModel = this.getView().getModel('oDataModel');
                var sPath = oEvent.getSource().getBindingContext('oDataModel');
                oTableModel.getProperty(sPath.getPath()).OrderQuantity_ValueState = oEvent.getParameter("value") == "" ? "Error" : "None";
                oTableModel.setProperty(sPath.getPath(), oTableModel.getProperty(sPath.getPath()));
            },

            onMaterialCodeInputLiveChange: function (oEvent) {
                var oTableModel = this.getView().getModel('oDataModel');
                var sPath = oEvent.getSource().getBindingContext('oDataModel');
                oTableModel.getProperty(sPath.getPath()).MaterialCode_ValueState = oEvent.getParameter("value") == "" ? "Error" : "None";
                oTableModel.setProperty(sPath.getPath(), oTableModel.getProperty(sPath.getPath()));
            },

            onItemNumberInputLiveChange: function (oEvent) {
                var oTableModel = this.getView().getModel('oDataModel');
                var sPath = oEvent.getSource().getBindingContext('oDataModel');
                oTableModel.getProperty(sPath.getPath()).ItemNumber_ValueState = oEvent.getParameter("value") == "" ? "Error" : "None";
                oTableModel.setProperty(sPath.getPath(), oTableModel.getProperty(sPath.getPath()));
            },

            formatAvailableToObjectState: function (statusText) {
                if (statusText == "Scheduled") {
                    return "Warning";
                } else if (statusText == "Failed") {
                    return "Error";

                } else if (statusText == "Created") {
                    return "Success";
                }
            },
            formatAvailableToObjectState2: function (statusText) {
                if (statusText == "Error") { return "Error"; }
                else if (statusText == "Success") { return "Success"; }
            },

        });
    });
