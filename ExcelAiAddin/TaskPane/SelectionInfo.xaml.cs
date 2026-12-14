using System.Windows.Controls;

namespace ExcelAiAddin.TaskPane
{
    public partial class SelectionInfo : UserControl
    {
        public SelectionInfo()
        {
            InitializeComponent();
        }

        public void UpdateSelection(string address, int rows, int cols)
        {
            RangeText.Text = $"Range: {address}";
            SizeText.Text = $"{rows} rows x {cols} columns";
        }
    }
}
