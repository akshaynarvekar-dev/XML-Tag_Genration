using System;
using System.Data.SqlClient;
using System.IO;
using System.Windows.Forms;
using System.Data;
using ExcelDataReader;
using System.Linq;
using System.Text;


namespace Tag_SqlMasterTable_Genration_app
{
    public partial class Form4 : Form
    {
        public Form4()
        {
            InitializeComponent();
        }

        private void Form4_Load(object sender, EventArgs e)
        {
            // Optional: Initialization on form load
        }

        private void btnConnect_Click(object sender, EventArgs e)
        {
            string connectionString = $"Server={txtServerName.Text};Integrated Security=True;";
            try
            {
                using (SqlConnection connection = new SqlConnection(connectionString))
                {
                    connection.Open();
                    MessageBox.Show("Connection successful!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Failed to connect to SQL Server:\n" + ex.Message, "Connection Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnBrowseExcel_Click(object sender, EventArgs e)
        {
            if (openFileDialog1.ShowDialog() == DialogResult.OK)
            {
                txtExcelFilePath.Text = openFileDialog1.FileName;
            }
        }

        private void btnBrowseFolder_Click(object sender, EventArgs e)
        {
            if (folderBrowserDialog1.ShowDialog() == DialogResult.OK)
            {
                txtDbSavePath.Text = folderBrowserDialog1.SelectedPath;
            }
        }

        private void btnCreateDbFromExcel_Click(object sender, EventArgs e)
        {
            string serverName = txtServerName.Text.Trim();
            string dbName = txtDatabaseName.Text.Trim();
            string excelPath = txtExcelFilePath.Text.Trim();
            string savePath = txtDbSavePath.Text.Trim();

            if (string.IsNullOrEmpty(serverName) || string.IsNullOrEmpty(dbName) ||
                string.IsNullOrEmpty(excelPath) || string.IsNullOrEmpty(savePath))
            {
                MessageBox.Show("Please fill in all fields and select paths.", "Missing Information", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string dbFilePath = Path.Combine(savePath, dbName + ".mdf");
            string logFilePath = Path.Combine(savePath, dbName + "_Log.ldf");
            string connectionString = $"Server={serverName};Integrated Security=True;";

            try
            {
                // STEP 1: Create the database
                using (SqlConnection connection = new SqlConnection(connectionString))
                {
                    connection.Open();

                    string createDbQuery = $@"
                CREATE DATABASE [{dbName}]
                ON PRIMARY (
                    NAME = N'{dbName}_Data',
                    FILENAME = '{dbFilePath}'
                )
                LOG ON (
                    NAME = N'{dbName}_Log',
                    FILENAME = '{logFilePath}'
                );";

                    using (SqlCommand cmd = new SqlCommand(createDbQuery, connection))
                    {
                        cmd.ExecuteNonQuery();
                    }

                    MessageBox.Show($"Database '{dbName}' created.", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }

                // STEP 2: Read Excel content

                using (var stream = File.Open(excelPath, FileMode.Open, FileAccess.Read))
                using (var reader = ExcelReaderFactory.CreateReader(stream))
                {
                    var result = reader.AsDataSet();

                    if (result.Tables.Count == 0)
                    {
                        MessageBox.Show("Excel file does not contain any sheets.", "No Data", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    string newDbConnStr = $"{connectionString}Initial Catalog={dbName};";
                    using (SqlConnection conn = new SqlConnection(newDbConnStr))
                    {
                        conn.Open();

                        foreach (DataTable sheet in result.Tables)
                        {
                            string tableName = sheet.TableName.Trim().Replace(" ", "_"); // Sanitize sheet name

                            if (sheet.Rows.Count == 0)
                                continue;

                            var headers = sheet.Rows[0].ItemArray.Select(h => h.ToString().Trim()).ToList();
                            var createColumns = headers.Select(h => $"[{h}] NVARCHAR(MAX)");
                            string createTableSql = $"CREATE TABLE [{tableName}] ({string.Join(", ", createColumns)})";

                            using (SqlCommand createCmd = new SqlCommand(createTableSql, conn))
                            {
                                createCmd.ExecuteNonQuery();
                            }

                            for (int i = 1; i < sheet.Rows.Count; i++) // skip header row
                            {
                                var row = sheet.Rows[i];
                                var values = row.ItemArray.Select(val => $"'{val.ToString().Replace("'", "''")}'");
                                string insertSql = $"INSERT INTO [{tableName}] ({string.Join(", ", headers.Select(h => $"[{h}]"))}) VALUES ({string.Join(", ", values)})";

                                using (SqlCommand insertCmd = new SqlCommand(insertSql, conn))
                                {
                                    insertCmd.ExecuteNonQuery();
                                }
                            }
                        }
                        // STEP 3: Backup the created database to a .bak file
                        string backupFilePath = Path.Combine(savePath, dbName + "_Backup.bak");
                        string backupQuery = $@"
                        BACKUP DATABASE [{dbName}]
                        TO DISK = N'{backupFilePath}'
                          WITH INIT, NAME = N'{dbName} - Full Backup';";

                        using (SqlConnection connection = new SqlConnection(connectionString))
                        {
                            connection.Open();
                            using (SqlCommand backupCmd = new SqlCommand(backupQuery, connection))
                            {
                                backupCmd.ExecuteNonQuery();
                            }
                            MessageBox.Show($"Database backup saved to:\n{backupFilePath}", "Backup Complete", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }


                        MessageBox.Show("All sheets imported as tables successfully.", "Import Complete", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error:\n" + ex.Message, "Exception", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

    }
}
