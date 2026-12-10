using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using Office = Microsoft.Office.Core;

namespace FreeTimeFinder
{
    [ComVisible(true)]
    public class FreeTimeRibbon : Office.IRibbonExtensibility
    {
        private const string Xml = @"<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">
  <ribbon>
    <tabs>
      <tab idMso=""TabMail"">
        <group id=""FreeTimeGroupMail"" label=""Free time"">
          <button id=""FreeTimeButtonMail"" label=""Find common free time"" size=""large""
                  imageMso=""FindDialog"" screentip=""Find common free time""
                  supertip=""Find times when everyone on a list is free and copy them into an email.""
                  onAction=""OnToggle"" />
        </group>
      </tab>
      <tab idMso=""TabCalendar"">
        <group id=""FreeTimeGroupCal"" label=""Free time"">
          <button id=""FreeTimeButtonCal"" label=""Find common free time"" size=""large""
                  imageMso=""FindDialog"" screentip=""Find common free time""
                  onAction=""OnToggle"" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";

        public string GetCustomUI(string ribbonID) => Xml;

        public void OnToggle(Office.IRibbonControl control) => Globals.ThisAddIn.TogglePane();
    }
}
