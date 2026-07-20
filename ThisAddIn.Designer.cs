namespace OutlookAddinTemplate
{
    [System.ComponentModel.Design.HelpKeywordAttribute("Microsoft.Office.Tools.Outlook.Controls.OutlookAddIn")]
    internal partial class ThisAddIn
    {
        internal Microsoft.Office.Tools.Outlook.Application VstoApplication
        {
            get
            {
                return this.Application;
            }
        }
    }
}
