using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using TDS_VDS_ADD_ON_FINAL.Helper;

namespace TDS_VDS_ADD_ON_FINAL.Resources
{
    [FormAttribute("TDS_VDS_ADD_ON_FINAL.Resources.Form_UDO_TaxSetup", "Resources/Form_UDO_TaxSetup.b1f")]
    class Form_UDO_TaxSetup : UserFormBase
    {
        private SAPbouiCOM.StaticText STTAXCODE,STDSCR,STSECTION;
        private SAPbouiCOM.EditText ETTAXCODE,ETDSCR,ETSECTION,ETDOCENTRY;
        private SAPbouiCOM.Button Add, Cancel;
        private SAPbouiCOM.CheckBox CBACTIVE;
        public SAPbouiCOM.Conditions oCons;
        public SAPbouiCOM.Condition oCon;


        public Form_UDO_TaxSetup()
        {
        }
      
        public override void OnInitializeComponent()
        {
            this.STTAXCODE = ((SAPbouiCOM.StaticText)(this.GetItem("STTAXCODE").Specific));
            this.STDSCR = ((SAPbouiCOM.StaticText)(this.GetItem("STDSCR").Specific));
            this.ETTAXCODE = ((SAPbouiCOM.EditText)(this.GetItem("ETTAXCODE").Specific));
            this.ETDSCR = ((SAPbouiCOM.EditText)(this.GetItem("ETDSCR").Specific));
            this.STSECTION = ((SAPbouiCOM.StaticText)(this.GetItem("STSECTION").Specific));
            this.ETSECTION = ((SAPbouiCOM.EditText)(this.GetItem("ETSECTION").Specific));
            this.ETSECTION.ChooseFromListBefore += new SAPbouiCOM._IEditTextEvents_ChooseFromListBeforeEventHandler(this.ETSECTION_ChooseFromListBefore);
            this.ETSECTION.ChooseFromListAfter += new SAPbouiCOM._IEditTextEvents_ChooseFromListAfterEventHandler(this.ETSECTION_ChooseFromListAfter);
            //     this.MTX01.GotFocusAfter += new SAPbouiCOM._IMatrixEvents_GotFocusAfterEventHandler(this.MTX01_GotFocusAfter);
            this.Add = ((SAPbouiCOM.Button)(this.GetItem("1").Specific));
            //     this.Add.PressedAfter += new SAPbouiCOM._IButtonEvents_PressedAfterEventHandler(this.Add_PressedAfter);
            this.Add.PressedBefore += new SAPbouiCOM._IButtonEvents_PressedBeforeEventHandler(this.Add_PressedBefore);
            this.Cancel = ((SAPbouiCOM.Button)(this.GetItem("2").Specific));
            this.ETDOCENTRY = ((SAPbouiCOM.EditText)(this.GetItem("ETDOCENTRY").Specific));
            this.CBACTIVE = ((SAPbouiCOM.CheckBox)(this.GetItem("CBACTIVE").Specific));
            this.StaticText0 = ((SAPbouiCOM.StaticText)(this.GetItem("STTAXRATE").Specific));
            this.EditText0 = ((SAPbouiCOM.EditText)(this.GetItem("ETTAXRATE").Specific));
            this.OnCustomInitialize();

        }


        private void Form_RightClickBefore(ref SAPbouiCOM.ContextMenuInfo eventInfo, out bool BubbleEvent)
        {
            BubbleEvent = true;
            SAPbouiCOM.Form ofrom = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item(eventInfo.FormUID);

            if (eventInfo.ItemUID == "MTX01")
            {
                ofrom.EnableMenu("1293", true);
            }
            else
            {
                ofrom.EnableMenu("1293", false);
            }

        }
        private void ETSECTION_ChooseFromListAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item(pVal.FormUID);
            try
            {
                SAPbouiCOM.ISBOChooseFromListEventArg cflEvent = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal;
                string Uid = cflEvent.ChooseFromListUID;  // cfl unique id
                SAPbouiCOM.DataTable dtbCFL = cflEvent.SelectedObjects;
                if (!dtbCFL.IsEmpty)
                {
                  ((SAPbouiCOM.EditText)oform.Items.Item("ETSECTION").Specific).Value = dtbCFL.GetValue("Code", 0).ToString();
                  
                }
            }
            catch (Exception ex)
            {
                oform.Freeze(false);
            }

        }

        private void ETSECTION_ChooseFromListBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            //throw new System.NotImplementedException();
            SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
            try
            {
                if (pVal.InnerEvent == true)
                {
                    oForm.Freeze(true);
                    SAPbouiCOM.ChooseFromList ocfl = (SAPbouiCOM.ChooseFromList)oForm.ChooseFromLists.Item("CFL_SECTION");
                    //pVal.
                    //SAPbouiCOM.ISBOChooseFromListEventArg ocfl = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal;
                    oCons = null;
                    oCon = null;
                    ocfl.SetConditions(oCons);
                    oCons = ocfl.GetConditions();


                    oCon = oCons.Add();
                    oCon.Alias = "U_SECNTYPE";
                    oCon.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                    oCon.CondVal = "2";
                    oCon.Relationship = SAPbouiCOM.BoConditionRelationship.cr_AND;


                    // 2nd Condition → U_ACTIVE = 'Y'
                    oCon = oCons.Add();
                    oCon.Alias = "U_ACTIVE";
                    oCon.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                    oCon.CondVal = "Y";

                    ocfl.SetConditions(oCons);
                    oForm.Freeze(false);
                }


            }
            catch (Exception ex)
            {
                oForm.Freeze(false);
            }
        }


        //private void MTX01_GotFocusAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        //{
        //    SAPbouiCOM.Form oform = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item(pVal.FormUID);
        //    SAPbouiCOM.DBDataSource DBDataSourceLine = (SAPbouiCOM.DBDataSource)oform.DataSources.DBDataSources.Item("@FIL_MR_TAXSTP");

        //    try
        //    {
        //        if (pVal.InnerEvent == true && pVal.Row > 0 && pVal.ColUID == "CLRATE" && pVal.ItemUID == "MTX01")
        //        {
        //            SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oform.Items.Item("MTX01").Specific;

        //            int rowIndex = pVal.Row;
        //            Global.GFunc.SetNewLine(oMatrix, DBDataSourceLine, pVal.Row, "");
        //        }

        //    }
        //    catch (Exception ex)
        //    {
        //        oform.Freeze(false);
        //    }

        //}


        private void Add_PressedBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item(pVal.FormUID);
            if (oform.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE || oform.Mode == SAPbouiCOM.BoFormMode.fm_UPDATE_MODE)
            {
                oform.Freeze(true);
                ValidateForm(ref oform, ref BubbleEvent);
              //  ClearBlankRow(ref oform);
                oform.Freeze(false);
            }

        }


        //private void Form_DataLoadAfter(ref SAPbouiCOM.BusinessObjectInfo pVal)
        //{
        //    SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item(pVal.FormUID);
        //    SAPbouiCOM.DBDataSource DBDataSourceLine = (SAPbouiCOM.DBDataSource)oform.DataSources.DBDataSources.Item("@FIL_MR_TAXSTP");

        //    oform.Freeze(true);
        //    SAPbouiCOM.Matrix MTX01 = (SAPbouiCOM.Matrix)oform.Items.Item("MTX01").Specific;
        //    Global.GFunc.SetNewLine(MTX01, DBDataSourceLine, 1, "");
        //    oform.Freeze(false);

        //}


        private bool ValidateForm(ref SAPbouiCOM.Form pForm, ref bool BubbleEvent)
        {
            string TaxCode = pForm.DataSources.DBDataSources.Item("@FIL_MH_TAXSTP").GetValue("Code", 0);
            string TaxGL = pForm.DataSources.DBDataSources.Item("@FIL_MH_TAXSTP").GetValue("U_TAXGL", 0);
            SAPbouiCOM.DBDataSource DBDataSourceLine = (SAPbouiCOM.DBDataSource)pForm.DataSources.DBDataSources.Item("@FIL_MR_TAXSTP");
            SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            string MinAmount = pForm.DataSources.DBDataSources.Item("@FIL_MR_TAXSTP").GetValue("U_MINAMT", 0);

            string query = $"SELECT COUNT(*) FROM \"@FIL_MH_TAXSTP\" WHERE \"Code\" = '{TaxCode}'";
            oRecordSet.DoQuery(query);

            if (pForm.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE && Convert.ToInt32(oRecordSet.Fields.Item(0).Value) > 0)
            {
                Global.GFunc.ShowError("Tax Code already exists.");
                pForm.ActiveItem = "ETTAXCODE";
                return BubbleEvent = false;
            }
            
            else if (TaxCode == "")
            {
                Global.GFunc.ShowError("Enter Tax Code");
                pForm.ActiveItem = "ETTAXCODE";
                return BubbleEvent = false;
            }
          
            return BubbleEvent;
        }

        //private static void ClearBlankRow(ref SAPbouiCOM.Form pForm)
        //{

        //    SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)pForm.Items.Item("MTX01").Specific;
        //    for (int i = oMatrix.VisualRowCount; i >= 1; i--)
        //    {
        //        decimal MinAmount = Convert.ToDecimal(((SAPbouiCOM.EditText)oMatrix.Columns.Item("CLMINAMT").Cells.Item(i).Specific).Value);
        //        if (MinAmount == 0.0m && i != 1)
        //        {
        //            oMatrix.DeleteRow(i);
        //        }
        //        else
        //        {
        //            break;
        //        }
        //    }

        //}

        public override void OnInitializeFormEvents()
        {
         //   this.DataLoadAfter += new SAPbouiCOM.Framework.FormBase.DataLoadAfterHandler(this.Form_DataLoadAfter);
            this.RightClickBefore += new RightClickBeforeHandler(this.Form_RightClickBefore);

        }
        private void OnCustomInitialize()
        {
           
        }

        private SAPbouiCOM.StaticText StaticText0;
        private SAPbouiCOM.EditText EditText0;
    }
}
