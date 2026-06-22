using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using SAPbouiCOM.Framework;
using TDS_VDS_ADD_ON_FINAL.Helper;

namespace TDS_VDS_ADD_ON_FINAL.Modules
{
    class APInvoice
    {
        public APInvoice()
        {
            Application.SBO_Application.ItemEvent += new SAPbouiCOM._IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);
        }

        public string formNum = "141";
        public string db = "OPCH";

        private void SBO_Application_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

            FormModifier.SBO_Application_ItemEvent2(FormUID, ref pVal, out BubbleEvent,
                                                     formNum, "2002", "2003", db);
            //try
            //{

            //    if (pVal.FormTypeEx == formNum && pVal.EventType != SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD)
            //    {

            //        SAPbouiCOM.Form oform = Application.SBO_Application.Forms.GetFormByTypeAndCount(pVal.FormType, pVal.FormTypeCount);

            //        if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD && pVal.BeforeAction == true)
            //        {
            //            //Tax Inclusive
            //            var cbItem = oform.Items.Add("CBVATINCL", SAPbouiCOM.BoFormItemTypes.it_CHECK_BOX);
            //            var anchor = oform.Items.Item("2002");
            //            cbItem.Top = anchor.Top + 20;
            //            cbItem.Left = anchor.Left;
            //            cbItem.Width = anchor.Width;
            //            cbItem.Height = anchor.Height;

            //            var cb = (SAPbouiCOM.CheckBox)cbItem.Specific;
            //            cb.Caption = "Tax Inclusive";
            //            cb.DataBind.SetBound(true, db, "U_VATINCL");

            //        }


            //    }



            //}


            //catch (Exception ex)
            //{
            //    Application.SBO_Application.SetStatusBarMessage("Error in Itemevnt for SAP Screen - " + ex.ToString(), SAPbouiCOM.BoMessageTime.bmt_Medium, true);
            //}
        }
         
    }
    
}
