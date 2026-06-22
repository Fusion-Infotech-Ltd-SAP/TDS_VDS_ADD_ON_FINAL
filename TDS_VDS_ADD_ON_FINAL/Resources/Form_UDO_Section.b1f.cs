using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace TDS_VDS_ADD_ON_FINAL.Resources
{
    [FormAttribute("TDS_VDS_ADD_ON_FINAL.Resources.Form_UDO_Section", "Resources/Form_UDO_Section.b1f")]
    class Form_UDO_Section : UserFormBase
    {
        public Form_UDO_Section()
        {
        }

        /// <summary>
        /// Initialize components. Called by framework after form created.
        /// </summary>
        public override void OnInitializeComponent()
        {
            this.StaticText0 = ((SAPbouiCOM.StaticText)(this.GetItem("STSECODE").Specific));
            this.StaticText1 = ((SAPbouiCOM.StaticText)(this.GetItem("STSECDES").Specific));
            this.EditText0 = ((SAPbouiCOM.EditText)(this.GetItem("ETSECODE").Specific));
            this.EditText1 = ((SAPbouiCOM.EditText)(this.GetItem("ETSECDES").Specific));
            this.StaticText2 = ((SAPbouiCOM.StaticText)(this.GetItem("STSECTYP").Specific));
            this.ComboBox0 = ((SAPbouiCOM.ComboBox)(this.GetItem("CMBSECTYP").Specific));
            this.CheckBox0 = ((SAPbouiCOM.CheckBox)(this.GetItem("CBACTIVE").Specific));
            this.Button0 = ((SAPbouiCOM.Button)(this.GetItem("1").Specific));
            this.Button1 = ((SAPbouiCOM.Button)(this.GetItem("2").Specific));
            this.EditText2 = ((SAPbouiCOM.EditText)(this.GetItem("ETDOCENTRY").Specific));
            this.OnCustomInitialize();

        }

        /// <summary>
        /// Initialize form event. Called by framework before form creation.
        /// </summary>
        public override void OnInitializeFormEvents()
        {
        }

        private SAPbouiCOM.StaticText StaticText0;

        private void OnCustomInitialize()
        {

        }

        private SAPbouiCOM.StaticText StaticText1;
        private SAPbouiCOM.EditText EditText0;
        private SAPbouiCOM.EditText EditText1;
        private SAPbouiCOM.StaticText StaticText2;
        private SAPbouiCOM.ComboBox ComboBox0;
        private SAPbouiCOM.CheckBox CheckBox0;
        private SAPbouiCOM.Button Button0;
        private SAPbouiCOM.Button Button1;
        private SAPbouiCOM.EditText EditText2;
    }
}
