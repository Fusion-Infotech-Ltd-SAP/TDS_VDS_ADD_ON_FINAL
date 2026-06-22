using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using SAPbouiCOM.Framework;
using TDS_VDS_ADD_ON_FINAL.Helper;

namespace TDS_VDS_ADD_ON_FINAL.Modules
{
    class Form_SYS_TaxCode
    {
        public Form_SYS_TaxCode()
        {
            Application.SBO_Application.ItemEvent += new SAPbouiCOM._IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);
        }
        public SAPbouiCOM.Conditions oCons;
        public SAPbouiCOM.Condition oCon;
        public string formNum = "82105";
        public string db = "OSTC";

        private void SBO_Application_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {

                if (pVal.FormTypeEx == formNum && pVal.EventType != SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD)
                {

                    SAPbouiCOM.Form oform = Application.SBO_Application.Forms.GetFormByTypeAndCount(pVal.FormType, pVal.FormTypeCount);

                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD && pVal.BeforeAction == true)
                    {
                        //Zero Vat Checkbox
                        var cbItem = oform.Items.Add("CBACTIVE", SAPbouiCOM.BoFormItemTypes.it_CHECK_BOX);
                        var anchor = oform.Items.Item("10000046");
                        cbItem.Top = anchor.Top + 20;
                        cbItem.Left = anchor.Left;
                        cbItem.Width = anchor.Width;
                        cbItem.Height = anchor.Height;

                        var cb = (SAPbouiCOM.CheckBox)cbItem.Specific;
                        cb.Caption = "Zero Vat";   
                        cb.DataBind.SetBound(true, db, "U_ACTIVE");

                        //Vat Rate
                        SAPbouiCOM.Item StVAT = oform.Items.Add("STVATRATE", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                        SAPbouiCOM.Item osrc = oform.Items.Item("11");
                        StVAT.Top = osrc.Top + 15;
                        StVAT.Height = osrc.Height;
                        StVAT.Width = osrc.Width;
                        StVAT.Left = osrc.Left;

                        SAPbouiCOM.StaticText osvat = ((SAPbouiCOM.StaticText)(StVAT.Specific));
                        osvat.Caption = "VAT Rate";


                        SAPbouiCOM.Item CbTDS = oform.Items.Add("ETVATRATE", SAPbouiCOM.BoFormItemTypes.it_EDIT);
                        SAPbouiCOM.Item orsc1 = oform.Items.Item("STVATRATE");
                        CbTDS.Top = StVAT.Top + 18;
                        CbTDS.Height = orsc1.Height;
                        CbTDS.Width = orsc1.Width;
                        CbTDS.Left = orsc1.Left;

                        SAPbouiCOM.EditText ETVATRATE = ((SAPbouiCOM.EditText)(CbTDS.Specific));
                        ETVATRATE.DataBind.SetBound(true, db, "U_VATRATE");

                        //Section
                        SAPbouiCOM.Item StSEC = oform.Items.Add("STSECTION", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                        SAPbouiCOM.Item osac = oform.Items.Item("CBACTIVE");
                        StSEC.Top = osac.Top + 15;
                        StSEC.Height = osac.Height;
                        StSEC.Width = osac.Width;
                        StSEC.Left = osac.Left;

                        SAPbouiCOM.StaticText ossec = ((SAPbouiCOM.StaticText)(StSEC.Specific));
                        ossec.Caption = "Section";


                        SAPbouiCOM.Item EtSEC = oform.Items.Add("ETSECTION", SAPbouiCOM.BoFormItemTypes.it_EDIT);
                        SAPbouiCOM.Item osac1 = oform.Items.Item("STSECTION");
                        EtSEC.Top = osac1.Top;
                        EtSEC.Height = osac1.Height;
                        EtSEC.Width = 80;
                        EtSEC.Left = osac1.Left + 45;

                        // Adding TaxCode CFL 
                        SAPbouiCOM.ChooseFromListCollection oCfls = oform.ChooseFromLists;
                        SAPbouiCOM.ChooseFromListCreationParams oCFLCreationParams = (SAPbouiCOM.ChooseFromListCreationParams)Application.SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_ChooseFromListCreationParams);
                        oCFLCreationParams.MultiSelection = false;
                        oCFLCreationParams.ObjectType = "FIL_M_SECTION";
                        oCFLCreationParams.UniqueID = "CFL_SECTION";
                        oCfls.Add(oCFLCreationParams);

                        SAPbouiCOM.EditText ETSECTION = ((SAPbouiCOM.EditText)(EtSEC.Specific));
                        ETSECTION.DataBind.SetBound(true, db, "U_SECTION");
                        ETSECTION.ChooseFromListUID = "CFL_SECTION";
                        ETSECTION.ChooseFromListAlias = "Code";
                      


                        SAPbouiCOM.ChooseFromList ocfl = (SAPbouiCOM.ChooseFromList)oform.ChooseFromLists.Item("CFL_SECTION");

                        oCons = null;
                        oCon = null;
                        ocfl.SetConditions(oCons);
                        oCons = ocfl.GetConditions();


                        oCon = oCons.Add();
                        oCon.Alias = "U_SECNTYPE";
                        oCon.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                        oCon.CondVal = "1";
                        oCon.Relationship = SAPbouiCOM.BoConditionRelationship.cr_AND;

                        // 2nd Condition → U_ACTIVE = 'Y'
                        oCon = oCons.Add();
                        oCon.Alias = "U_ACTIVE";
                        oCon.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                        oCon.CondVal = "Y";
                         
                        ocfl.SetConditions(oCons);
                    }
                    else if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST && pVal.BeforeAction == false && pVal.ItemUID == "ETSECTION")
                    {
                        try
                        {
                            oform.Freeze(true);
                            //SAPbouiCOM.ISBOChooseFromListEventArg cflEvent = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal;
                            SAPbouiCOM.ChooseFromListEvent cflEvent = (SAPbouiCOM.ChooseFromListEvent)pVal;
                            string Uid = cflEvent.ChooseFromListUID;  // cfl unique id
                            SAPbouiCOM.DataTable dtbCFL = cflEvent.SelectedObjects;
                            if (!dtbCFL.IsEmpty)
                            {
                                ((SAPbouiCOM.EditText)oform.Items.Item("ETSECTION").Specific).Value = dtbCFL.GetValue("Code", 0).ToString();
                                oform.Freeze(false);
                            }
                        }
                        catch (Exception ex)
                        {
                            oform.Freeze(false);
                        }
                    }
                    else if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED && pVal.BeforeAction == true && pVal.ItemUID == "1")
                    {
                        if (oform.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE || oform.Mode == SAPbouiCOM.BoFormMode.fm_UPDATE_MODE)
                        {
                            oform.Freeze(true);
                            string zeroVat = oform.DataSources.DBDataSources.Item("OSTC").GetValue("U_ACTIVE", 0);
                            double vatRate = Convert.ToDouble(oform.DataSources.DBDataSources.Item("OSTC").GetValue("U_VATRATE", 0));

                            if ((zeroVat == "N" || zeroVat == "") && vatRate == 0)
                            {
                                Global.GFunc.ShowError("Vat Rate Will be gretter than Zero");
                                oform.ActiveItem = "ETVATRATE";
                                BubbleEvent = false;
                            }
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
    }
}
