using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using SAPbouiCOM.Framework;
using TDS_VDS_ADD_ON_FINAL.Helper;

namespace TDS_VDS_ADD_ON_FINAL.Modules
{
    class PaymentsMeans
    {
        public PaymentsMeans()
        {
            Application.SBO_Application.ItemEvent += new SAPbouiCOM._IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);
        }

       
        private void SBO_Application_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                if (pVal.FormTypeEx == "196" && pVal.EventType != SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD)
                {
                    SAPbouiCOM.Form oform = Application.SBO_Application.Forms.GetFormByTypeAndCount(pVal.FormType, pVal.FormTypeCount);

                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD && pVal.BeforeAction == true)
                    {
                        oform.DataSources.UserDataSources.Add("UDPARENTID", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 50);
                        oform.DataSources.UserDataSources.Item("UDPARENTID").ValueEx = Global.G_UI_Application.Forms.ActiveForm.UniqueID;

                        SAPbouiCOM.Item oNewItemN;
                        SAPbouiCOM.Item oItem;
                        //Adding button
                        oNewItemN = oform.Items.Add("BTVATTDS", SAPbouiCOM.BoFormItemTypes.it_BUTTON);
                        oItem = oform.Items.Item("8");

                        oNewItemN.Left = oItem.Left + 100;
                        oNewItemN.Width = 180;
                        oNewItemN.Height = oItem.Height;
                        oNewItemN.Top = oItem.Top + 300;
                        oNewItemN.Visible = true;
                        oNewItemN.FromPane = 1;
                        oNewItemN.ToPane = 1;
                        SAPbouiCOM.Button btn = (SAPbouiCOM.Button)oNewItemN.Specific;
                        btn.Caption = "Calculate VAT & TDS";

                    }

                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED && pVal.BeforeAction == false && pVal.ItemUID == "BTVATTDS")
                    {
                        SAPbouiCOM.Form ParentForm = Global.G_UI_Application.Forms.Item(oform.DataSources.UserDataSources.Item("UDPARENTID").ValueEx);
                        SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        string CardCode = ((SAPbouiCOM.EditText)ParentForm.Items.Item("5").Specific).Value;
                        string DocDate = ((SAPbouiCOM.EditText)ParentForm.Items.Item("10").Specific).Value;
                        string SelectedInvoices = OutgoingPayment.GetSelectedDocuments((SAPbouiCOM.Matrix)ParentForm.Items.Item("20").Specific);
                        SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.GetFormByTypeAndCount(pVal.FormType, pVal.FormTypeCount);

                        oform.Freeze(true);


                        if (SelectedInvoices != "")
                        {
                            Application.SBO_Application.StatusBar.SetText("Loading, please wait...", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                            string qStr = "CALL SP_GetVATDeductibleAmount ('" + CardCode + "','" + SelectedInvoices + "');";
                            oRecordSet.DoQuery(qStr);

                            while (!oRecordSet.EoF)
                            {
                                SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("28").Specific;
                                bool RowFound = false;

                                for (int i = 1; i <= oMatrix.VisualRowCount - 1; i++)
                                {
                                    if (((SAPbouiCOM.ComboBox)oMatrix.Columns.Item("11").Cells.Item(i).Specific).Selected.Value == "BD"
                                        && ((SAPbouiCOM.ComboBox)oMatrix.Columns.Item("2").Cells.Item(i).Specific).Selected.Value == "BD^" + oRecordSet.Fields.Item("BankCode").Value.ToString()
                                        && ((SAPbouiCOM.ComboBox)oMatrix.Columns.Item("4").Cells.Item(i).Specific).Selected.Value == oRecordSet.Fields.Item("Account").Value.ToString())
                                    {
                                        ((SAPbouiCOM.EditText)oMatrix.Columns.Item("7").Cells.Item(i).Specific).Value = oRecordSet.Fields.Item("Amount").Value.ToString();
                                        ((SAPbouiCOM.EditText)oMatrix.Columns.Item("U_BASESUM").Cells.Item(i).Specific).Value = oRecordSet.Fields.Item("AppliedAmount").Value.ToString();
                                        RowFound = true;
                                        break;
                                    }
                                }

                                if (!RowFound)
                                {
                                    int RowNum = oMatrix.RowCount;
                                    ((SAPbouiCOM.EditText)oMatrix.Columns.Item("1").Cells.Item(RowNum).Specific).Value = DocDate;
                                    ((SAPbouiCOM.ComboBox)oMatrix.Columns.Item("11").Cells.Item(RowNum).Specific).Select("BD", SAPbouiCOM.BoSearchKey.psk_ByValue);
                                    ((SAPbouiCOM.ComboBox)oMatrix.Columns.Item("2").Cells.Item(RowNum).Specific).Select("BD^" + oRecordSet.Fields.Item("BankCode").Value.ToString(), SAPbouiCOM.BoSearchKey.psk_ByValue);
                                    ((SAPbouiCOM.ComboBox)oMatrix.Columns.Item("4").Cells.Item(RowNum).Specific).Select(oRecordSet.Fields.Item("Account").Value.ToString(), SAPbouiCOM.BoSearchKey.psk_ByValue);
                                    ((SAPbouiCOM.EditText)oMatrix.Columns.Item("7").Cells.Item(RowNum).Specific).Value = oRecordSet.Fields.Item("Amount").Value.ToString();
                                    ((SAPbouiCOM.EditText)oMatrix.Columns.Item("U_BASESUM").Cells.Item(RowNum).Specific).Value = oRecordSet.Fields.Item("AppliedAmount").Value.ToString();
                                    ((SAPbouiCOM.EditText)oMatrix.Columns.Item("U_RATE").Cells.Item(RowNum).Specific).Value = oRecordSet.Fields.Item("TaxRate").Value.ToString();
                                }

                                oRecordSet.MoveNext();
                            }
                            Application.SBO_Application.StatusBar.SetText( "VAT & Tax data loaded successfully.",  SAPbouiCOM.BoMessageTime.bmt_Short,SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                            SAPbouiCOM.Matrix oFinalMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("28").Specific;
                            int lastRow = oFinalMatrix.RowCount;

                            if (lastRow > 0)
                            {
                                try
                                {
                                    ((SAPbouiCOM.EditText)oFinalMatrix.Columns.Item("1").Cells.Item(lastRow).Specific).Value = DocDate;
                                    SAPbouiCOM.ComboBox lastCombo = (SAPbouiCOM.ComboBox)oFinalMatrix.Columns.Item("11").Cells.Item(lastRow).Specific;
                                    lastCombo.Select("", SAPbouiCOM.BoSearchKey.psk_ByValue);
                                    ((SAPbouiCOM.EditText)oForm.Items.Item("2007").Specific).Value = "";
                                    Application.SBO_Application.StatusBar.SetText("", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_None);
                                }
                                catch
                                {
                                    try
                                    {
                                        ((SAPbouiCOM.EditText)oFinalMatrix.Columns.Item("11").Cells.Item(lastRow).Specific).Value = "";
                                    }
                                    catch { }
                                }
                            }

                        }

                        oform.Freeze(false);

                    }

                }
            }
            catch (Exception ex)
            {
                Application.SBO_Application.SetStatusBarMessage("Error in Itemevnt for SAP Screen - " + ex.ToString(), SAPbouiCOM.BoMessageTime.bmt_Medium, true);
            }
        }

    }
}
