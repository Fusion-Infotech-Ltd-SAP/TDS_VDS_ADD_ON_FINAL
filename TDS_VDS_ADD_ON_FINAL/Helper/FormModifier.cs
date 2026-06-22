using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using SAPbouiCOM.Framework;

namespace TDS_VDS_ADD_ON_FINAL.Helper
{
    class FormModifier
    {
        public static void SBO_Application_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent, string formnum, string spos, string epos, string db)
        {

            BubbleEvent = true;
            try
            {

                if (pVal.FormTypeEx == formnum && pVal.EventType != SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD)
                {
                    
                    SAPbouiCOM.Form oform = Application.SBO_Application.Forms.GetFormByTypeAndCount(pVal.FormType, pVal.FormTypeCount);

                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD && pVal.BeforeAction == true)
                    {

                        // Adding TaxCode CFL 
                        SAPbouiCOM.ChooseFromListCollection oCfls = oform.ChooseFromLists;
                        SAPbouiCOM.ChooseFromListCreationParams oCFLCreationParams = (SAPbouiCOM.ChooseFromListCreationParams)Application.SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_ChooseFromListCreationParams);
                        oCFLCreationParams.MultiSelection = false;
                        oCFLCreationParams.ObjectType = "FIL_M_TAXSTP";
                        oCFLCreationParams.UniqueID = "CFL_OSEC";
                        oCfls.Add(oCFLCreationParams);

                        SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oform.Items.Item("38").Specific;
                        oMatrix.Columns.Item("U_TAXCODE").ChooseFromListUID = "CFL_OSEC";
                        oMatrix.Columns.Item("U_TAXCODE").ChooseFromListAlias = "Code";


                    }

                    else if (pVal.FormTypeEx == formnum && pVal.EventType == SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST && pVal.BeforeAction == false && pVal.ItemUID == "38" && pVal.ColUID == "U_TAXCODE")
                    {
                        int selectedRow = pVal.Row;

                        SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
                        SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("38").Specific;
                        SAPbouiCOM.EditText item = (SAPbouiCOM.EditText)oMatrix.Columns.Item("1").Cells.Item(selectedRow).Specific;
                        string itemCode = item.Value.Trim();

                        if (!string.IsNullOrWhiteSpace(itemCode))
                        {
                            try
                            {
                                SAPbouiCOM.ChooseFromListEvent cflEvent = (SAPbouiCOM.ChooseFromListEvent)pVal;
                                SAPbouiCOM.DataTable dt = cflEvent.SelectedObjects;

                                if (dt != null)
                                {
                                    string SectionCode = dt.GetValue("Code", 0).ToString();
                                    int row = pVal.Row;
                                    ((SAPbouiCOM.EditText)oMatrix.Columns.Item("U_TAXCODE").Cells.Item(row).Specific).Value = SectionCode;
                                }
                            }

                            catch (Exception ex)
                            {
                                oform.Freeze(false);
                            }
                        }
                        else
                        {
                            Application.SBO_Application.SetStatusBarMessage("Select Item First ", SAPbouiCOM.BoMessageTime.bmt_Short, true);
                        }
                    }

                   
                    else if (pVal.FormTypeEx == formnum && pVal.ItemUID == "38" && pVal.ColUID == "U_TAXINCL" && pVal.EventType == SAPbouiCOM.BoEventTypes.et_COMBO_SELECT && pVal.BeforeAction == false)
                    {
                        SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
                        SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oform.Items.Item("38").Specific;

                        try
                        {
                            string taxInclusiveValue = ((SAPbouiCOM.ComboBox)oMatrix.Columns.Item("U_TAXINCL").Cells.Item(pVal.Row).Specific).Selected.Value;
                            string taxCodeValue = ((SAPbouiCOM.EditText)oMatrix.Columns.Item("U_TAXCODE").Cells.Item(pVal.Row).Specific).Value.Trim();
                            decimal unitPrice = decimal.TryParse(((SAPbouiCOM.EditText)oMatrix.Columns.Item("14").Cells.Item(pVal.Row).Specific).Value.Replace("BDT", "").Trim(), out decimal temp) ? temp : 0.0m;

                            string query = $@"
                                        SELECT T0.""U_TAXRATE"" AS ""Rate""
                                         FROM ""@FIL_MH_TAXSTP"" T0
                                        WHERE T0.""Code"" = '{taxCodeValue}' ";

                            SAPbobsCOM.Recordset rSet = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                            rSet.DoQuery(query);

                            int taxRate = 0;
                            if (!rSet.EoF)
                            {
                                oform.Freeze(true);
                                taxRate = Convert.ToInt32(rSet.Fields.Item("Rate").Value);
                                decimal discount = 0.0m;

                                if (taxInclusiveValue == "N")
                                {
                                    discount = Math.Round(-((100 / (100.00m - taxRate) * 100) - 100), 2);
                                    ((SAPbouiCOM.EditText)oMatrix.Columns.Item("15").Cells.Item(pVal.Row).Specific).Value = discount.ToString("F2");

                                }
                                else
                                {
                                    ((SAPbouiCOM.EditText)oMatrix.Columns.Item("15").Cells.Item(pVal.Row).Specific).Value = discount.ToString("F2");
                                }
                                oform.Freeze(false);

                            }
                        }
                        catch(Exception ex)
                        {
                            oform.Freeze(false);
                        }
                       

                        
                    }
                }
            }
            catch (Exception ex)
            {
                Application.SBO_Application.SetStatusBarMessage("Error in Itemevnt for SAP Screen - " + ex.ToString(), SAPbouiCOM.BoMessageTime.bmt_Medium, true);
            }
        }


        public static void CollectData(string grpCode, SAPbouiCOM.Matrix oMatrix, int row, out double amt, out double tdsRate, out string tdsRank, out double vdsRate, out string vdsRank)
        {
            // Initialize output variables
            amt = 0.0;
            tdsRate = 0.0;
            vdsRate = 0.0;
            tdsRank = "";
            vdsRank = "";

            try
            {
                // Get updated value from column 21
                SAPbouiCOM.EditText oAmtCell = (SAPbouiCOM.EditText)oMatrix.Columns.Item("21").Cells.Item(row).Specific;
                string amtStr = oAmtCell.Value.Trim();
                string numericValue = amtStr.StartsWith("BDT") ? amtStr.Substring(4).Trim() : amtStr;

                amt = double.TryParse(numericValue, out double parsedAmt) ? parsedAmt : 0.0;

                // Query for TDS and VDS rates
                SAPbobsCOM.Recordset oRS = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                string query = $@"
            SELECT T1.""U_RANK"", T0.""U_WHLDTYPE"", T0.""U_RATE""
            FROM ""@FIL_MH_TVM"" T0
            INNER JOIN ""@FIL_MR_TVGRPM"" T1 ON T0.""Code"" = T1.""U_TAXCODE""
            WHERE T1.""Code"" = '{grpCode}'";

                oRS.DoQuery(query);

                while (!oRS.EoF)
                {
                    string type = oRS.Fields.Item("U_WHLDTYPE").Value.ToString();
                    string rank = oRS.Fields.Item("U_RANK").Value.ToString();
                    double rate = Convert.ToDouble(oRS.Fields.Item("U_RATE").Value);

                    if (type == "T") // TDS
                    {
                        tdsRate = rate;
                        tdsRank = rank;
                    }
                    else if (type == "V") // VDS
                    {
                        vdsRate = rate;
                        vdsRank = rank;
                    }

                    oRS.MoveNext();
                }
            }
            catch (Exception ex)
            {
                Application.SBO_Application.MessageBox("Error in CollectData: " + ex.Message);
            }
        }


        public static void SBO_Application_ItemEvent2(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent, string formnum, string spos, string epos, string db)
        {

            BubbleEvent = true;
            try
            {

                if (pVal.FormTypeEx == formnum && pVal.EventType != SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD)
                {

                    SAPbouiCOM.Form oform = Application.SBO_Application.Forms.GetFormByTypeAndCount(pVal.FormType, pVal.FormTypeCount);

                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD && pVal.BeforeAction == true)
                    {
                        //Total TDS Amount

                        SAPbouiCOM.Item StVAT = oform.Items.Add("ST_VAT", SAPbouiCOM.BoFormItemTypes.it_STATIC); // we are going to create
                        SAPbouiCOM.Item osrc = oform.Items.Item(spos);
                        StVAT.Top = osrc.Top + 15;
                        StVAT.Height = osrc.Height;
                        StVAT.Width = osrc.Width;
                        StVAT.Left = osrc.Left;


                        //property static field
                        SAPbouiCOM.StaticText osvat = ((SAPbouiCOM.StaticText)(StVAT.Specific));
                        osvat.Caption = "VAT Inclusive";


                        SAPbouiCOM.Item CbTDS = oform.Items.Add("CB_VAT", SAPbouiCOM.BoFormItemTypes.it_CHECK_BOX); // we are going to create
                        SAPbouiCOM.Item orsc1 = oform.Items.Item(epos);
                        CbTDS.Top = StVAT.Top;
                        CbTDS.Height = orsc1.Height;
                        CbTDS.Width = orsc1.Width;
                        CbTDS.Left = orsc1.Left;

                        //specific property for edit text.
                        SAPbouiCOM.CheckBox oedtds = (SAPbouiCOM.CheckBox)(CbTDS.Specific);
                        //oedtds.Item.Enabled = false; // to disABLE A FIELD.
                        oedtds.DataBind.SetBound(true, db, "U_VATINCL"); //TO SAVE THE VALUE IN TABLE


                        // Adding TaxCode CFL 
                        SAPbouiCOM.ChooseFromListCollection oCfls = oform.ChooseFromLists;
                        SAPbouiCOM.ChooseFromListCreationParams oCFLCreationParams = (SAPbouiCOM.ChooseFromListCreationParams)Application.SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_ChooseFromListCreationParams);
                        oCFLCreationParams.MultiSelection = false;
                        oCFLCreationParams.ObjectType = "FIL_M_TAXSTP";
                        oCFLCreationParams.UniqueID = "CFL_OSEC";
                        oCfls.Add(oCFLCreationParams);

                        SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oform.Items.Item("38").Specific;
                        //oMatrix.Columns.Item("U_TAXCODE").DataBind.SetBound(true, "OSTC", "U_TAXCODE");
                        oMatrix.Columns.Item("U_TAXCODE").ChooseFromListUID = "CFL_OSEC";
                        oMatrix.Columns.Item("U_TAXCODE").ChooseFromListAlias = "Code";
                    }

                    else if (pVal.FormTypeEx == formnum && pVal.EventType == SAPbouiCOM.BoEventTypes.et_GOT_FOCUS && pVal.BeforeAction == false && pVal.ItemUID == "38")
                    {
                        switch (pVal.ColUID)
                        {
                            case "1":
                                try
                                {
                                    int selectedRow = pVal.Row;

                                    SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
                                    SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("38").Specific;


                                    string VatInclusive = oForm.DataSources.DBDataSources.Item(db).GetValue("U_VATINCL", 0);
                                    string CardCode = oForm.DataSources.DBDataSources.Item(db).GetValue("CardCode", 0);
                                    string Date = oForm.DataSources.DBDataSources.Item(db).GetValue("DocDate", 0);

                                    SAPbouiCOM.EditText item = (SAPbouiCOM.EditText)oMatrix.Columns.Item("1").Cells.Item(selectedRow).Specific;
                                    string ItemCode = item.Value.Trim();

                                    SAPbouiCOM.EditText vatCodeField = (SAPbouiCOM.EditText)oMatrix.Columns.Item("160").Cells.Item(selectedRow).Specific;
                                    string vatCode = vatCodeField.Value.Trim();

                                    SAPbobsCOM.Recordset rSet = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                    string qStr = $"CALL GET_BP_ITEM_PRICE('{CardCode}', '{ItemCode}', '{Date}')";
                                    rSet.DoQuery(qStr);

                                    if (!rSet.EoF)
                                    {
                                        oform.Freeze(true);
                                        double priceVal = Convert.ToDouble(rSet.Fields.Item("Price").Value);
                                        oMatrix.SetCellWithoutValidation(selectedRow, "U_PRCINVAT", priceVal.ToString("F2"));

                                        GetItemPrice(vatCode, VatInclusive, oMatrix, selectedRow, out double ItemPrice);
                                        ((SAPbouiCOM.EditText)oMatrix.Columns.Item("14").Cells.Item(selectedRow).Specific).Value = ItemPrice.ToString("F2");
                                        oform.Freeze(false);
                                    }

                                }
                                catch (Exception ex)
                                {
                                    oform.Freeze(false);
                                }
                                break;
                        }
                    }

                    else if (pVal.FormTypeEx == formnum && pVal.EventType == SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST && pVal.BeforeAction == false && pVal.ItemUID == "38" && pVal.ColUID == "U_TAXCODE")
                    {
                        int selectedRow = pVal.Row;

                        SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
                        SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("38").Specific;
                        SAPbouiCOM.EditText item = (SAPbouiCOM.EditText)oMatrix.Columns.Item("1").Cells.Item(selectedRow).Specific;
                        string itemCode = item.Value.Trim();

                        if (!string.IsNullOrWhiteSpace(itemCode))
                        {
                            try
                            {
                                SAPbouiCOM.ChooseFromListEvent cflEvent = (SAPbouiCOM.ChooseFromListEvent)pVal;
                                SAPbouiCOM.DataTable dt = cflEvent.SelectedObjects;

                                if (dt != null)
                                {
                                    string SectionCode = dt.GetValue("Code", 0).ToString();
                                    int row = pVal.Row;
                                    ((SAPbouiCOM.EditText)oMatrix.Columns.Item("U_TAXCODE").Cells.Item(row).Specific).Value = SectionCode;
                                }
                            }

                            catch (Exception ex)
                            {
                                oform.Freeze(false);
                            }
                        }
                        else
                        {
                            Application.SBO_Application.SetStatusBarMessage("Select Item First ", SAPbouiCOM.BoMessageTime.bmt_Short, true);
                        }
                    }

                    else if (pVal.FormTypeEx == formnum && pVal.ItemUID == "38" && pVal.ColUID == "U_TAXINCL" && pVal.EventType == SAPbouiCOM.BoEventTypes.et_COMBO_SELECT && pVal.BeforeAction == false)
                    {
                        SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
                        SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oform.Items.Item("38").Specific;

                        try
                        {
                            string taxInclusiveValue = ((SAPbouiCOM.ComboBox)oMatrix.Columns.Item("U_TAXINCL").Cells.Item(pVal.Row).Specific).Selected.Value;
                            string taxCodeValue = ((SAPbouiCOM.EditText)oMatrix.Columns.Item("U_TAXCODE").Cells.Item(pVal.Row).Specific).Value.Trim();
                            decimal unitPrice = decimal.TryParse(((SAPbouiCOM.EditText)oMatrix.Columns.Item("14").Cells.Item(pVal.Row).Specific).Value.Replace("BDT", "").Trim(), out decimal temp) ? temp : 0.0m;

                            string query = $@"
                                        SELECT T0.""U_TAXRATE"" AS ""Rate""
                                         FROM ""@FIL_MH_TAXSTP"" T0
                                        WHERE T0.""Code"" = '{taxCodeValue}' ";

                            SAPbobsCOM.Recordset rSet = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                            rSet.DoQuery(query);

                            int taxRate = 0;
                            if (!rSet.EoF)
                            {
                                oform.Freeze(true);
                                taxRate = Convert.ToInt32(rSet.Fields.Item("Rate").Value);
                                decimal discount = 0.0m;

                                if (taxInclusiveValue == "N")
                                {
                                    discount = Math.Round(-((100 / (100.00m - taxRate) * 100) - 100), 2);
                                    ((SAPbouiCOM.EditText)oMatrix.Columns.Item("15").Cells.Item(pVal.Row).Specific).Value = discount.ToString("F2");

                                }
                                else
                                {
                                    ((SAPbouiCOM.EditText)oMatrix.Columns.Item("15").Cells.Item(pVal.Row).Specific).Value = discount.ToString("F2");
                                }
                                oform.Freeze(false);

                            }
                        }
                        catch (Exception ex)
                        {
                            oform.Freeze(false);
                        }



                    }

                    else if (pVal.FormTypeEx == formnum && pVal.EventType == SAPbouiCOM.BoEventTypes.et_LOST_FOCUS && pVal.BeforeAction == false && pVal.ItemUID == "38")
                    {
                        switch (pVal.ColUID)
                        {
                          
                            case "U_PRCINVAT":
                                try
                                {
                                    int selectedRow = pVal.Row;
                                    SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
                                    SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("38").Specific;
                                    SAPbouiCOM.EditText item = (SAPbouiCOM.EditText)oMatrix.Columns.Item("1").Cells.Item(selectedRow).Specific;
                                    string itemCode = item.Value.Trim();
                                    string VatInclusive = oForm.DataSources.DBDataSources.Item(db).GetValue("U_VATINCL", 0);

                                    if (!string.IsNullOrWhiteSpace(itemCode))
                                    {
                                        try
                                        {
                                            oform.Freeze(true);
                                            SAPbouiCOM.EditText vatCodeField = (SAPbouiCOM.EditText)oMatrix.Columns.Item("160").Cells.Item(selectedRow).Specific;
                                            string vatCode = vatCodeField.Value.Trim();
                                            GetItemPrice(vatCode, VatInclusive, oMatrix, selectedRow, out double ItemPrice);
                                            ((SAPbouiCOM.EditText)oMatrix.Columns.Item("14").Cells.Item(selectedRow).Specific).Value = ItemPrice.ToString("F2");
                                            oform.Freeze(false);

                                        }

                                        catch (Exception ex)
                                        {
                                            oform.Freeze(false);

                                        }
                                    }

                                    else
                                    {
                                        Application.SBO_Application.SetStatusBarMessage("Select Item First ", SAPbouiCOM.BoMessageTime.bmt_Short, true);
                                    }

                                }
                                catch (Exception ex)
                                {
                                    oform.Freeze(false);
                                }
                                break;
                        }
                    }


                    else if (pVal.FormTypeEx == formnum && pVal.EventType == SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST && pVal.BeforeAction == false && pVal.ItemUID == "38" && pVal.ColUID == "160")
                    {
                        int selectedRow = pVal.Row;

                        SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
                        SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("38").Specific;
                        SAPbouiCOM.EditText item = (SAPbouiCOM.EditText)oMatrix.Columns.Item("1").Cells.Item(selectedRow).Specific;
                        string itemCode = item.Value.Trim();
                        string VatInclusive = oForm.DataSources.DBDataSources.Item(db).GetValue("U_VATINCL", 0);

                        if (!string.IsNullOrWhiteSpace(itemCode))
                        {
                            try
                            {
                               
                                SAPbouiCOM.ChooseFromListEvent cflEvent = (SAPbouiCOM.ChooseFromListEvent)pVal;
                                SAPbouiCOM.DataTable dt = cflEvent.SelectedObjects;
                                if (dt != null)
                                {
                                    oform.Freeze(true);
                                    string vatCode = dt.GetValue("Code", 0).ToString();
                                    int row = pVal.Row;
                                    GetItemPrice(vatCode, VatInclusive, oMatrix, row, out double ItemPrice);
                                    ((SAPbouiCOM.EditText)oMatrix.Columns.Item("14").Cells.Item(row).Specific).Value = ItemPrice.ToString("F2");
                                    oform.Freeze(false);
                                }
                            }

                            catch (Exception ex)
                            {
                                oform.Freeze(false);
                            }
                        }
                        else
                        {
                            Application.SBO_Application.SetStatusBarMessage("Select Item First ", SAPbouiCOM.BoMessageTime.bmt_Short, true); 
                        }
                    }

                    //  For check box
                    else if (pVal.FormTypeEx == formnum && pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED && pVal.BeforeAction == false && pVal.ItemUID == "CB_VAT")
                    {
                        int selectedRow = pVal.Row;
                        SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
                        SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("38").Specific;
                        string VatInclusive = oForm.DataSources.DBDataSources.Item(db).GetValue("U_VATINCL", 0);

                        if (!string.IsNullOrWhiteSpace(VatInclusive))
                        {
                            try
                            {
                                oform.Freeze(true);

                                for (int row = 1; row <= oMatrix.RowCount - 1; row++)
                                {
                                    SAPbouiCOM.EditText item = (SAPbouiCOM.EditText)oMatrix.Columns.Item("1").Cells.Item(row).Specific;
                                    string itemCode = item.Value.Trim();
                                    SAPbouiCOM.EditText vatCodeField = (SAPbouiCOM.EditText)oMatrix.Columns.Item("160").Cells.Item(row).Specific;
                                    string vatCode = vatCodeField.Value.Trim();
                                    GetItemPrice(vatCode, VatInclusive, oMatrix, row, out double ItemPrice);
                                    ((SAPbouiCOM.EditText)oMatrix.Columns.Item("14").Cells.Item(row).Specific).Value = ItemPrice.ToString("F2");
                                }

                                oform.Freeze(false);
                            }

                            catch (Exception ex)
                            {
                                oform.Freeze(false);
                            }
                        }
                        else
                        {
                            Application.SBO_Application.SetStatusBarMessage("Select Item First ", SAPbouiCOM.BoMessageTime.bmt_Short, true);
                        }
                    }
    //                else if (pVal.FormTypeEx == formnum && pVal.EventType == SAPbouiCOM.BoEventTypes.et_VALIDATE && pVal.BeforeAction == false && pVal.ItemUID == "38" && pVal.ColUID == "288" && db == "OPOR")
    //                {
    //                    try
    //                    {
    //                        oform.Freeze(true);
    //                        int selectedRow = pVal.Row;

    //                        SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
    //                        SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("38").Specific;

    //                        SAPbouiCOM.EditText grossTotal = (SAPbouiCOM.EditText)oMatrix.Columns.Item("288").Cells.Item(selectedRow).Specific;
    //                        Application.SBO_Application.SetStatusBarMessage("Gross Total In Row " + grossTotal, SAPbouiCOM.BoMessageTime.bmt_Short, true);
    //                        oform.Freeze(false);
    //                    }
    //                    catch(Exception ex)
    //                    {
    //                        oform.Freeze(false);
    //                    }
    //                }
    //                else if (pVal.FormTypeEx == formnum
    //&& pVal.EventType == SAPbouiCOM.BoEventTypes.et_VALIDATE
    //&& pVal.BeforeAction == false
    //&& pVal.ItemUID == "38"
    //&& (pVal.ColUID == "11" || pVal.ColUID == "14" || pVal.ColUID == "15") // Qty, Price, Disc
    //&& db == "OPOR")
    //                {
    //                    try
    //                    {
    //                        SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
    //                        SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("38").Specific;

    //                        int row = pVal.Row;

    //                        // Force SAP to recalculate
    //                        //oMatrix.FlushToDataSource();

    //                        SAPbouiCOM.EditText grossTotal =
    //                            (SAPbouiCOM.EditText)oMatrix.Columns.Item("288").Cells.Item(row).Specific;

    //                        Application.SBO_Application.SetStatusBarMessage(
    //                            "Updated Gross Total: " + grossTotal.Value,
    //                            SAPbouiCOM.BoMessageTime.bmt_Short,
    //                            false
    //                        );
    //                    }
    //                    catch (Exception ex)
    //                    {
    //                    }
    //                }

                }

            }
            catch (Exception ex)
            {
                Application.SBO_Application.SetStatusBarMessage("Error in Itemevnt for SAP Screen - " + ex.ToString(), SAPbouiCOM.BoMessageTime.bmt_Medium, true);
            }
        }

        public static void GetItemPrice(string vatCode,string VatInclusive, SAPbouiCOM.Matrix oMatrix, int row, out double ItemPrice)
        {
            ItemPrice = 0.0;
            double vatRate = 0.0;
            double pInVat = 0.0;

            try
            {
                SAPbobsCOM.Recordset oRS = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                string query = $@" SELECT T0.""Code"", T0.""Name"", T0.""U_VATRATE""
                               FROM ""OSTC"" T0
                               WHERE T0.""Code"" = '{vatCode}'";

                oRS.DoQuery(query);
                if (oRS.RecordCount > 0)
                {
                    vatRate= Convert.ToDouble(oRS.Fields.Item("U_VATRATE").Value);
                }
                SAPbouiCOM.EditText priceInVat = (SAPbouiCOM.EditText)oMatrix.Columns.Item("U_PRCINVAT").Cells.Item(row).Specific;
                pInVat = Convert.ToDouble(priceInVat.Value);

                if (VatInclusive == "Y")
                {
                    ItemPrice = (pInVat * 100) / (100 + vatRate);

                }
                else
                {
                    ItemPrice = pInVat;
                }

            }
            catch (Exception ex)
            {
                Application.SBO_Application.MessageBox("Error in CollectData: " + ex.Message);
            }
        }

    }
}
