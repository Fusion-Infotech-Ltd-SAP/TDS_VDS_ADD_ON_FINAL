using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using SAPbouiCOM.Framework;
using TDS_VDS_ADD_ON_FINAL.Helper;

namespace TDS_VDS_ADD_ON_FINAL.Modules
{
    class SalesOrder
    {
        public SalesOrder()
        {
            Application.SBO_Application.ItemEvent += new SAPbouiCOM._IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);
        }

        public string formnum = "139";
        public string spos = "86";
        public string epos = "46";
        public string db = "ORDR";

        private void SBO_Application_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            
            FormModifier.SBO_Application_ItemEvent2(FormUID, ref pVal, out BubbleEvent,
                                                      formnum, spos, epos, db);

        }
    }
}
