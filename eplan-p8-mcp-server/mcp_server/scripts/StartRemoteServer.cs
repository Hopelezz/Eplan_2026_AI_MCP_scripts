using Eplan.EplApi.Scripting;
using System.Windows.Forms;

public class StartRemoteServer
{
    [Start]
    public void Run()
    {
        MessageBox.Show(
            "Remote connection setup:\r\n\r\n" +
            "1. Close the current EPLAN instance.\r\n" +
            "2. Start EPLAN from PowerShell with:\r\n" +
            "   \"C:\\Program Files\\EPLAN\\Platform\\2026.0.3\\Bin\\EPLAN.exe\" /Variant:\"Electric P8\" /EPLANSERVERPORT:49152\r\n" +
            "3. Return to Copilot and run: connect to eplan\r\n\r\n" +
            "This script is informational only.",
            "EPLAN Remote Setup",
            MessageBoxButtons.OK,
            MessageBoxIcon.Information);
    }
}
