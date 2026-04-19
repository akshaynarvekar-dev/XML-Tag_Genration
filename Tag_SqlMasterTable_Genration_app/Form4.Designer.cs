namespace Tag_SqlMasterTable_Genration_app
{
    partial class Form4
    {
        private System.ComponentModel.IContainer components = null;

        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        private void InitializeComponent()
        {
            this.components = new System.ComponentModel.Container();

            this.label1 = new System.Windows.Forms.Label();
            this.lblServer = new System.Windows.Forms.Label();
            this.lblDatabase = new System.Windows.Forms.Label();
            this.txtServerName = new System.Windows.Forms.TextBox();
            this.txtDatabaseName = new System.Windows.Forms.TextBox();
            this.btnConnect = new System.Windows.Forms.Button();

            this.lblExcelFile = new System.Windows.Forms.Label();
            this.txtExcelFilePath = new System.Windows.Forms.TextBox();
            this.btnBrowseExcel = new System.Windows.Forms.Button();
            this.openFileDialog1 = new System.Windows.Forms.OpenFileDialog();

            this.btnCreateDbFromExcel = new System.Windows.Forms.Button();

            this.lblDbSavePath = new System.Windows.Forms.Label();
            this.txtDbSavePath = new System.Windows.Forms.TextBox();
            this.btnBrowseFolder = new System.Windows.Forms.Button();
            this.folderBrowserDialog1 = new System.Windows.Forms.FolderBrowserDialog();

            // 
            // label1
            // 
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 16F, System.Drawing.FontStyle.Bold);
            this.label1.ForeColor = System.Drawing.Color.Navy;
            this.label1.Location = new System.Drawing.Point(30, 20);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(350, 30);
            this.label1.TabIndex = 0;
            this.label1.Text = "SQL Server Connection";

            // 
            // lblServer
            // 
            this.lblServer.Location = new System.Drawing.Point(30, 70);
            this.lblServer.Name = "lblServer";
            this.lblServer.Size = new System.Drawing.Size(120, 20);
            this.lblServer.Text = "Server Name:";

            // 
            // txtServerName
            // 
            this.txtServerName.Location = new System.Drawing.Point(160, 67);
            this.txtServerName.Name = "txtServerName";
            this.txtServerName.Size = new System.Drawing.Size(200, 20);

            // 
            // lblDatabase
            // 
            this.lblDatabase.Location = new System.Drawing.Point(30, 110);
            this.lblDatabase.Name = "lblDatabase";
            this.lblDatabase.Size = new System.Drawing.Size(120, 20);
            this.lblDatabase.Text = "Database Name:";

            // 
            // txtDatabaseName
            // 
            this.txtDatabaseName.Location = new System.Drawing.Point(160, 107);
            this.txtDatabaseName.Name = "txtDatabaseName";
            this.txtDatabaseName.Size = new System.Drawing.Size(200, 20);

            // 
            // btnConnect
            // 
            this.btnConnect.Location = new System.Drawing.Point(160, 145);
            this.btnConnect.Name = "btnConnect";
            this.btnConnect.Size = new System.Drawing.Size(100, 30);
            this.btnConnect.Text = "Connect";
            this.btnConnect.UseVisualStyleBackColor = true;
            this.btnConnect.Click += new System.EventHandler(this.btnConnect_Click);

            // 
            // lblExcelFile
            // 
            this.lblExcelFile.Location = new System.Drawing.Point(30, 190);
            this.lblExcelFile.Name = "lblExcelFile";
            this.lblExcelFile.Size = new System.Drawing.Size(120, 20);
            this.lblExcelFile.Text = "Select Excel File:";

            // 
            // txtExcelFilePath
            // 
            this.txtExcelFilePath.Location = new System.Drawing.Point(160, 187);
            this.txtExcelFilePath.Name = "txtExcelFilePath";
            this.txtExcelFilePath.ReadOnly = true;
            this.txtExcelFilePath.Size = new System.Drawing.Size(200, 20);

            // 
            // btnBrowseExcel
            // 
            this.btnBrowseExcel.Location = new System.Drawing.Point(160, 215);
            this.btnBrowseExcel.Name = "btnBrowseExcel";
            this.btnBrowseExcel.Size = new System.Drawing.Size(100, 25);
            this.btnBrowseExcel.Text = "Browse";
            this.btnBrowseExcel.UseVisualStyleBackColor = true;
            this.btnBrowseExcel.Click += new System.EventHandler(this.btnBrowseExcel_Click);

            // 
            // btnCreateDbFromExcel
            // 
            this.btnCreateDbFromExcel.Location = new System.Drawing.Point(160, 250);
            this.btnCreateDbFromExcel.Name = "btnCreateDbFromExcel";
            this.btnCreateDbFromExcel.Size = new System.Drawing.Size(150, 30);
            this.btnCreateDbFromExcel.Text = "Create DB from Excel";
            this.btnCreateDbFromExcel.UseVisualStyleBackColor = true;
            this.btnCreateDbFromExcel.Click += new System.EventHandler(this.btnCreateDbFromExcel_Click);

            // 
            // lblDbSavePath
            // 
            this.lblDbSavePath.Location = new System.Drawing.Point(30, 290);
            this.lblDbSavePath.Name = "lblDbSavePath";
            this.lblDbSavePath.Size = new System.Drawing.Size(120, 20);
            this.lblDbSavePath.Text = "Save DB Path:";

            // 
            // txtDbSavePath
            // 
            this.txtDbSavePath.Location = new System.Drawing.Point(160, 287);
            this.txtDbSavePath.Name = "txtDbSavePath";
            this.txtDbSavePath.ReadOnly = true;
            this.txtDbSavePath.Size = new System.Drawing.Size(200, 20);

            // 
            // btnBrowseFolder
            // 
            this.btnBrowseFolder.Location = new System.Drawing.Point(160, 315);
            this.btnBrowseFolder.Name = "btnBrowseFolder";
            this.btnBrowseFolder.Size = new System.Drawing.Size(100, 25);
            this.btnBrowseFolder.Text = "Browse Folder";
            this.btnBrowseFolder.UseVisualStyleBackColor = true;
            this.btnBrowseFolder.Click += new System.EventHandler(this.btnBrowseFolder_Click);

            // 
            // Form4
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(420, 370);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.lblServer);
            this.Controls.Add(this.txtServerName);
            this.Controls.Add(this.lblDatabase);
            this.Controls.Add(this.txtDatabaseName);
            this.Controls.Add(this.btnConnect);

            this.Controls.Add(this.lblExcelFile);
            this.Controls.Add(this.txtExcelFilePath);
            this.Controls.Add(this.btnBrowseExcel);
            this.Controls.Add(this.btnCreateDbFromExcel);

            this.Controls.Add(this.lblDbSavePath);
            this.Controls.Add(this.txtDbSavePath);
            this.Controls.Add(this.btnBrowseFolder);

            this.Name = "Form4";
            this.Text = "SQL Server Connection";
            this.Load += new System.EventHandler(this.Form4_Load);
            this.ResumeLayout(false);
            this.PerformLayout();
        }

        #endregion

        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label lblServer;
        private System.Windows.Forms.Label lblDatabase;
        private System.Windows.Forms.TextBox txtServerName;
        private System.Windows.Forms.TextBox txtDatabaseName;
        private System.Windows.Forms.Button btnConnect;

        private System.Windows.Forms.Label lblExcelFile;
        private System.Windows.Forms.TextBox txtExcelFilePath;
        private System.Windows.Forms.Button btnBrowseExcel;
        private System.Windows.Forms.OpenFileDialog openFileDialog1;

        private System.Windows.Forms.Button btnCreateDbFromExcel;

        private System.Windows.Forms.Label lblDbSavePath;
        private System.Windows.Forms.TextBox txtDbSavePath;
        private System.Windows.Forms.Button btnBrowseFolder;
        private System.Windows.Forms.FolderBrowserDialog folderBrowserDialog1;

    }
}
