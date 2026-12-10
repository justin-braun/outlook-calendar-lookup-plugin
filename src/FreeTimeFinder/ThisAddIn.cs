using System;
using Office = Microsoft.Office.Core;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace FreeTimeFinder
{
    public partial class ThisAddIn
    {
        private Microsoft.Office.Tools.CustomTaskPane _pane;
        private FreeTimeRibbon _ribbon;

        protected override Office.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            _ribbon = new FreeTimeRibbon();
            return _ribbon;
        }

        internal void TogglePane()
        {
            if (_pane == null)
            {
                var control = new TaskPaneControl(Application);
                _pane = CustomTaskPanes.Add(control, "Find common free time");
                _pane.Width = 400;
                _pane.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
            }
            _pane.Visible = !_pane.Visible;
        }

        private void ThisAddIn_Startup(object sender, EventArgs e) { }

        private void ThisAddIn_Shutdown(object sender, EventArgs e) { }

        #region VSTO generated code
        private void InternalStartup()
        {
            Startup += ThisAddIn_Startup;
            Shutdown += ThisAddIn_Shutdown;
        }
        #endregion
    }
}
