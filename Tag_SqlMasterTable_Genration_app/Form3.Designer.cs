using System;
using System.Drawing;
using System.Windows.Forms;

namespace Tag_SqlMasterTable_Genration_app
{
    partial class Form3
    {
        private System.ComponentModel.IContainer components = null;
        private TextBox txt_ExcelInput1;
        private TextBox txt_ExcelInput2;
        private TextBox txt_ExcelInput3;
        private TextBox txt_Output;
        private Button btn_Generate;
        private Label lbl_ExcelInput1;
        private Label lbl_ExcelInput2;
        private Label lbl_ExcelInput3;
        private Label lbl_Output;
        private Button btn_DownloadExcel;

        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null)) components.Dispose();
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        private void InitializeComponent()
        {
            this.txt_ExcelInput1 = new TextBox();
            this.txt_ExcelInput2 = new TextBox();
            this.txt_ExcelInput3 = new TextBox();
            this.txt_Output = new TextBox();
            this.btn_Generate = new Button();
            this.lbl_ExcelInput1 = new Label();
            this.lbl_ExcelInput2 = new Label();
            this.lbl_ExcelInput3 = new Label();
            this.lbl_Output = new Label();
            this.btn_DownloadExcel = new Button();
            this.SuspendLayout();
            // 
            // txt_ExcelInput1
            // 
            this.txt_ExcelInput1.BackColor = System.Drawing.Color.White;
            this.txt_ExcelInput1.Font = new System.Drawing.Font("Segoe UI", 10F);
            this.txt_ExcelInput1.Location = new System.Drawing.Point(31, 44);
            this.txt_ExcelInput1.Multiline = true;
            this.txt_ExcelInput1.ScrollBars = ScrollBars.Vertical;
            this.txt_ExcelInput1.Size = new System.Drawing.Size(300, 200);
            this.txt_ExcelInput1.TabIndex = 0;
            // 
            // txt_ExcelInput2
            // 
            this.txt_ExcelInput2.BackColor = System.Drawing.Color.White;
            this.txt_ExcelInput2.Font = new System.Drawing.Font("Segoe UI", 10F);
            this.txt_ExcelInput2.Location = new System.Drawing.Point(391, 44);
            this.txt_ExcelInput2.Multiline = true;
            this.txt_ExcelInput2.ScrollBars = ScrollBars.Vertical;
            this.txt_ExcelInput2.Size = new System.Drawing.Size(300, 200);
            this.txt_ExcelInput2.TabIndex = 1;
            // 
            // txt_ExcelInput3
            // 
            this.txt_ExcelInput3.BackColor = System.Drawing.Color.White;
            this.txt_ExcelInput3.Font = new System.Drawing.Font("Segoe UI", 10F);
            this.txt_ExcelInput3.Location = new System.Drawing.Point(760, 44);
            this.txt_ExcelInput3.Multiline = true;
            this.txt_ExcelInput3.ScrollBars = ScrollBars.Vertical;
            this.txt_ExcelInput3.Size = new System.Drawing.Size(300, 200);
            this.txt_ExcelInput3.TabIndex = 2;
            // 
            // txt_Output
            // 
            this.txt_Output.BackColor = System.Drawing.Color.White;
            this.txt_Output.Font = new System.Drawing.Font("Segoe UI", 10F);
            this.txt_Output.Location = new System.Drawing.Point(31, 300);
            this.txt_Output.Multiline = true;
            this.txt_Output.ScrollBars = ScrollBars.Vertical;
            this.txt_Output.Size = new System.Drawing.Size(1029, 200);
            this.txt_Output.TabIndex = 3;
            // 
            // btn_Generate
            // 
            this.btn_Generate.BackColor = System.Drawing.Color.LightSkyBlue;
            this.btn_Generate.FlatStyle = FlatStyle.Flat;
            this.btn_Generate.Font = new System.Drawing.Font("Segoe UI", 12F, FontStyle.Bold);
            this.btn_Generate.Location = new System.Drawing.Point(276, 547);
            this.btn_Generate.Size = new System.Drawing.Size(200, 40);
            this.btn_Generate.TabIndex = 4;
            this.btn_Generate.Text = "Generate Output";
            this.btn_Generate.UseVisualStyleBackColor = false;
            this.btn_Generate.Click += new EventHandler(this.btn_Generate_Click);
            // 
            // btn_DownloadExcel
            // 
            this.btn_DownloadExcel.BackColor = System.Drawing.Color.LightGreen;
            this.btn_DownloadExcel.FlatStyle = FlatStyle.Flat;
            this.btn_DownloadExcel.Font = new System.Drawing.Font("Segoe UI", 12F, FontStyle.Bold);
            this.btn_DownloadExcel.Location = new System.Drawing.Point(662, 547);
            this.btn_DownloadExcel.Size = new System.Drawing.Size(200, 40);
            this.btn_DownloadExcel.TabIndex = 5;
            this.btn_DownloadExcel.Text = "Download Excel";
            this.btn_DownloadExcel.UseVisualStyleBackColor = false;
            this.btn_DownloadExcel.Click += new EventHandler(this.btn_DownloadExcel_Click);
            // 
            // Labels
            this.lbl_ExcelInput1.Text = "ALARMS SHEET";
            this.lbl_ExcelInput1.Location = new System.Drawing.Point(78, 9);
            this.lbl_ExcelInput1.Size = new System.Drawing.Size(150, 23);
            this.lbl_ExcelInput1.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;

            this.lbl_ExcelInput2.Text = "EVENTS SHEET";
            this.lbl_ExcelInput2.Location = new System.Drawing.Point(464, 9);
            this.lbl_ExcelInput2.Size = new System.Drawing.Size(150, 23);
            this.lbl_ExcelInput2.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;

            this.lbl_ExcelInput3.Text = "TANKLINEUP SHEET";
            this.lbl_ExcelInput3.Location = new System.Drawing.Point(817, 9);
            this.lbl_ExcelInput3.Size = new System.Drawing.Size(180, 23);
            this.lbl_ExcelInput3.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;

            this.lbl_Output.Text = "OUTPUT";
            this.lbl_Output.Location = new System.Drawing.Point(479, 263);
            this.lbl_Output.Size = new System.Drawing.Size(120, 34);
            this.lbl_Output.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;

            // 
            // Form3
            // 
            this.BackColor = System.Drawing.Color.WhiteSmoke;
            this.ClientSize = new System.Drawing.Size(1370, 787);
            this.Controls.Add(this.txt_ExcelInput1);
            this.Controls.Add(this.txt_ExcelInput2);
            this.Controls.Add(this.txt_ExcelInput3);
            this.Controls.Add(this.txt_Output);
            this.Controls.Add(this.btn_Generate);
            this.Controls.Add(this.btn_DownloadExcel);
            this.Controls.Add(this.lbl_ExcelInput1);
            this.Controls.Add(this.lbl_ExcelInput2);
            this.Controls.Add(this.lbl_ExcelInput3);
            this.Controls.Add(this.lbl_Output);
            this.Name = "Form3";
            this.Text = "Excel Input to Output Generator";
            this.Load += new EventHandler(this.Form3_Load);
            this.ResumeLayout(false);
            this.PerformLayout();
        }

        #endregion
    }
}
