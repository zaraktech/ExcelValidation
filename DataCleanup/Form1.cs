using ExcelValidation;
using Microsoft.Extensions.Logging;

namespace DataCleanup
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
        }

        private void btnBrowse_Click(object sender, EventArgs e)
        {
            openFileDialog1.Filter = "Excel Files (*.xlsx)|*.xlsx";
            openFileDialog1.Multiselect = false;
            openFileDialog1.CheckFileExists = true;
            openFileDialog1.CheckPathExists = true;


            if (openFileDialog1.ShowDialog() == DialogResult.OK)
            {
                txtFileName.Text = openFileDialog1.FileName;   // display selected file
            }
        }

        private async void btnExecute_Click(object sender, EventArgs e)
        {
            var validator = new OpportunityValidator();

            using var loggerFactory = LoggerFactory.Create(builder =>
            {
                builder.AddConsole();
            });

            ILogger logger = loggerFactory.CreateLogger("ExcelValidator");

            await validator.ValidateAsync(txtFileName.Text,

                @"C:\Output", dtpExpiry.Value,

                logger);

            MessageBox.Show("Data Cleanup Generation Completed!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);

        }
    }
}
    

