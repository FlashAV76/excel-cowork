using System.Windows;

namespace ExcelAiAddin.TaskPane
{
    public enum McpRegisterResult { Register, Ok, Cancel }

    // Mirrors cnwizards' ShowMCPRegisterPrompt: a 3-button dialog
    // (Register MCP / OK / Cancel) shown when the selected CLI's MCP server is
    // not registered, so the user can register inline instead of seeing a passive
    // warning in the chat history.
    public partial class McpRegisterDialog : Window
    {
        public McpRegisterResult Result { get; private set; } = McpRegisterResult.Cancel;

        public McpRegisterDialog(string displayName)
        {
            InitializeComponent();
            MessageText.Text = $"The MCP server (excel-ai) is not registered for {displayName}.\n" +
                "Please register it before sending a message.";
        }

        private void RegisterBtn_Click(object sender, RoutedEventArgs e)
        {
            Result = McpRegisterResult.Register;
            DialogResult = true;
        }

        private void OkBtn_Click(object sender, RoutedEventArgs e)
        {
            Result = McpRegisterResult.Ok;
            DialogResult = true;
        }

        private void CancelBtn_Click(object sender, RoutedEventArgs e)
        {
            Result = McpRegisterResult.Cancel;
            DialogResult = true;
        }
    }
}
