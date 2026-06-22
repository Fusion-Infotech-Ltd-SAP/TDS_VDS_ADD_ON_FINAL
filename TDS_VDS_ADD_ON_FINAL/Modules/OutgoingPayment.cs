using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Xml;
using SAPbouiCOM.Framework;
using TDS_VDS_ADD_ON_FINAL.Helper;


namespace TDS_VDS_ADD_ON_FINAL.Modules
{
    class OutgoingPayment
    {
        public OutgoingPayment()
        {
          //  Application.SBO_Application.ItemEvent += new SAPbouiCOM._IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);

        }

        internal static string GetSelectedDocuments(SAPbouiCOM.Matrix pMatrix)
        {
            int SelectedRows = 0;
            XmlDocument xDocuments = new XmlDocument();
            XmlElement xRoot = xDocuments.CreateElement("Docs");
            xDocuments.AppendChild(xRoot);
            for (int i = 1; i <= pMatrix.RowCount; i++)
            {
                SAPbouiCOM.CheckBox oCheck = (SAPbouiCOM.CheckBox)pMatrix.Columns.Item("10000127").Cells.Item(i).Specific;
                string ObjType = ((SAPbouiCOM.EditText)pMatrix.Columns.Item("45").Cells.Item(i).Specific).Value;
                if (oCheck.Checked && (ObjType == "18"))
                {
                    SelectedRows += 1;
                    int DocEntry = int.Parse(((SAPbouiCOM.EditText)pMatrix.Columns.Item("0").Cells.Item(i).Specific).Value);
                    double AppliedAmount = double.TryParse(((SAPbouiCOM.EditText)pMatrix.Columns.Item("24").Cells.Item(i).Specific).Value.Replace("BDT", "").Trim(), out double temp) ? temp : 0.0;


                    XmlNode xDoc = xDocuments.CreateElement("Doc");
                    xRoot.AppendChild(xDoc);
                    XmlNode xDocEntry = xDocuments.CreateElement("DocEntry");
                    xDocEntry.InnerText = DocEntry.ToString();
                    xDoc.AppendChild(xDocEntry);
                    XmlNode xObjType = xDocuments.CreateElement("ObjType");
                    xObjType.InnerText = ObjType;
                    xDoc.AppendChild(xObjType);
                    XmlNode xAppliedAmount = xDocuments.CreateElement("AppliedAmount");
                    xAppliedAmount.InnerText = AppliedAmount.ToString();
                    xDoc.AppendChild(xAppliedAmount);
                }
            }
            if (SelectedRows > 0)
                return xDocuments.OuterXml;
            else
                return "";
        }




    }
}
