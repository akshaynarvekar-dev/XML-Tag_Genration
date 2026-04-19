using System;
using System.Drawing;
using System.Windows.Forms;

namespace Tag_SqlMasterTable_Genration_app
{
    partial class Form2
    {
        private System.ComponentModel.IContainer components = null;
        private TextBox txt_ExcelInput;
        private TextBox txt_ExcelInput2;
        private TextBox txt_TagName;
        private TextBox txt_DataType;
        private TextBox txt_PlcAddress;
        private TextBox txt_CorrectedOutput;
        private Button btn_Generate;
        private Button btn_Download;

        private Label lbl_ExcelInput;
        private Label lbl_ExcelInput2;
        private Label lbl_TagName;
        private Label lbl_DataType;
        private Label lbl_PlcAddress;
        private TextBox txt_ExcelInput3;
        private TextBox txt_ExcelInput4;
        private TextBox txt_ExcelInput5;
        private Label lbl_ExcelInput3;
        private Label lbl_ExcelInput4;
        private Label lbl_ExcelInput5;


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
            this.txt_ExcelInput = new System.Windows.Forms.TextBox();
            this.txt_ExcelInput2 = new System.Windows.Forms.TextBox();
            this.txt_TagName = new System.Windows.Forms.TextBox();
            this.txt_DataType = new System.Windows.Forms.TextBox();
            this.txt_PlcAddress = new System.Windows.Forms.TextBox();
            this.txt_CorrectedOutput = new System.Windows.Forms.TextBox();
            this.btn_Generate = new System.Windows.Forms.Button();
            this.btn_Download = new System.Windows.Forms.Button();
            this.lbl_ExcelInput = new System.Windows.Forms.Label();
            this.lbl_ExcelInput2 = new System.Windows.Forms.Label();
            this.lbl_TagName = new System.Windows.Forms.Label();
            this.lbl_DataType = new System.Windows.Forms.Label();
            this.lbl_PlcAddress = new System.Windows.Forms.Label();
            this.txt_ExcelInput3 = new System.Windows.Forms.TextBox();
            this.lbl_ExcelInput3 = new System.Windows.Forms.Label();
            this.txt_ExcelInput4 = new System.Windows.Forms.TextBox();
            this.lbl_ExcelInput4 = new System.Windows.Forms.Label();
            this.txt_ExcelInput5 = new System.Windows.Forms.TextBox();
            this.lbl_ExcelInput5 = new System.Windows.Forms.Label();
            this.SuspendLayout();
            // 
            // txt_ExcelInput
            // 
            this.txt_ExcelInput.BackColor = System.Drawing.Color.White;
            this.txt_ExcelInput.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txt_ExcelInput.Font = new System.Drawing.Font("Segoe UI", 10F);
            this.txt_ExcelInput.ForeColor = System.Drawing.Color.Black;
            this.txt_ExcelInput.Location = new System.Drawing.Point(20, 29);
            this.txt_ExcelInput.Multiline = true;
            this.txt_ExcelInput.Name = "txt_ExcelInput";
            this.txt_ExcelInput.ScrollBars = System.Windows.Forms.ScrollBars.Vertical;
            this.txt_ExcelInput.Size = new System.Drawing.Size(290, 220);
            this.txt_ExcelInput.TabIndex = 0;
            this.txt_ExcelInput.MaxLength = 1000000; // ✅ Allows large input


            // 
            // txt_ExcelInput2
            // 
            this.txt_ExcelInput2.BackColor = System.Drawing.Color.White;
            this.txt_ExcelInput2.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txt_ExcelInput2.Font = new System.Drawing.Font("Segoe UI", 10F);
            this.txt_ExcelInput2.ForeColor = System.Drawing.Color.Black;
            this.txt_ExcelInput2.Location = new System.Drawing.Point(330, 29);
            this.txt_ExcelInput2.Multiline = true;
            this.txt_ExcelInput2.Name = "txt_ExcelInput2";
            this.txt_ExcelInput2.ScrollBars = System.Windows.Forms.ScrollBars.Vertical;
            this.txt_ExcelInput2.Size = new System.Drawing.Size(325, 220);
            this.txt_ExcelInput2.TabIndex = 1;
            this.txt_ExcelInput2.MaxLength = 1000000;
            // 
            // txt_TagName
            // 
            this.txt_TagName.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(235)))), ((int)(((byte)(235)))), ((int)(((byte)(235)))));
            this.txt_TagName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txt_TagName.Font = new System.Drawing.Font("Segoe UI", 10F);
            this.txt_TagName.ForeColor = System.Drawing.Color.Black;
            this.txt_TagName.Location = new System.Drawing.Point(330, 287);
            this.txt_TagName.Multiline = true;
            this.txt_TagName.Name = "txt_TagName";
            this.txt_TagName.ReadOnly = true;
            this.txt_TagName.ScrollBars = System.Windows.Forms.ScrollBars.Vertical;
            this.txt_TagName.Size = new System.Drawing.Size(325, 215);
            this.txt_TagName.TabIndex = 2;
            // 
            // txt_DataType
            // 
            this.txt_DataType.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(235)))), ((int)(((byte)(235)))), ((int)(((byte)(235)))));
            this.txt_DataType.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txt_DataType.Font = new System.Drawing.Font("Segoe UI", 10F);
            this.txt_DataType.ForeColor = System.Drawing.Color.Black;
            this.txt_DataType.Location = new System.Drawing.Point(670, 287);
            this.txt_DataType.Multiline = true;
            this.txt_DataType.Name = "txt_DataType";
            this.txt_DataType.ReadOnly = true;
            this.txt_DataType.ScrollBars = System.Windows.Forms.ScrollBars.Vertical;
            this.txt_DataType.Size = new System.Drawing.Size(350, 215);
            this.txt_DataType.TabIndex = 3;
            // 
            // txt_PlcAddress
            // 
            this.txt_PlcAddress.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(235)))), ((int)(((byte)(235)))), ((int)(((byte)(235)))));
            this.txt_PlcAddress.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txt_PlcAddress.Font = new System.Drawing.Font("Segoe UI", 10F);
            this.txt_PlcAddress.ForeColor = System.Drawing.Color.Black;
            this.txt_PlcAddress.Location = new System.Drawing.Point(1030, 287);
            this.txt_PlcAddress.Multiline = true;
            this.txt_PlcAddress.Name = "txt_PlcAddress";
            this.txt_PlcAddress.ReadOnly = true;
            this.txt_PlcAddress.ScrollBars = System.Windows.Forms.ScrollBars.Vertical;
            this.txt_PlcAddress.Size = new System.Drawing.Size(350, 215);
            this.txt_PlcAddress.TabIndex = 4;
            // 
            // txt_CorrectedOutput
            // 
            this.txt_CorrectedOutput.AcceptsReturn = true;
            this.txt_CorrectedOutput.AcceptsTab = true;
            this.txt_CorrectedOutput.BackColor = System.Drawing.Color.White;
            this.txt_CorrectedOutput.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txt_CorrectedOutput.Font = new System.Drawing.Font("Consolas", 11F);
            this.txt_CorrectedOutput.ForeColor = System.Drawing.Color.Black;
            this.txt_CorrectedOutput.Location = new System.Drawing.Point(270, 525);
            this.txt_CorrectedOutput.Multiline = true;
            this.txt_CorrectedOutput.Name = "txt_CorrectedOutput";
            this.txt_CorrectedOutput.ScrollBars = System.Windows.Forms.ScrollBars.Vertical;
            this.txt_CorrectedOutput.Size = new System.Drawing.Size(740, 272);
            this.txt_CorrectedOutput.TabIndex = 5;
            this.txt_CorrectedOutput.TextChanged += new System.EventHandler(this.txt_CorrectedOutput_TextChanged);
            // 
            // btn_Generate
            // 
            this.btn_Generate.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(33)))), ((int)(((byte)(150)))), ((int)(((byte)(243)))));
            this.btn_Generate.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btn_Generate.FlatAppearance.BorderSize = 0;
            this.btn_Generate.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btn_Generate.Font = new System.Drawing.Font("Segoe UI", 12F, System.Drawing.FontStyle.Bold);
            this.btn_Generate.ForeColor = System.Drawing.Color.White;
            this.btn_Generate.Location = new System.Drawing.Point(1030, 635);
            this.btn_Generate.Name = "btn_Generate";
            this.btn_Generate.Size = new System.Drawing.Size(220, 45);
            this.btn_Generate.TabIndex = 6;
            this.btn_Generate.Text = "Generate XML";
            this.btn_Generate.UseVisualStyleBackColor = false;
            this.btn_Generate.Click += new System.EventHandler(this.btn_Generate_Click);
            // 
            // btn_Download
            // 
            this.btn_Download.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(33)))), ((int)(((byte)(150)))), ((int)(((byte)(243)))));
            this.btn_Download.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btn_Download.FlatAppearance.BorderSize = 0;
            this.btn_Download.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btn_Download.Font = new System.Drawing.Font("Segoe UI", 12F, System.Drawing.FontStyle.Bold);
            this.btn_Download.ForeColor = System.Drawing.Color.White;
            this.btn_Download.Location = new System.Drawing.Point(1030, 700);
            this.btn_Download.Name = "btn_Download";
            this.btn_Download.Size = new System.Drawing.Size(220, 45);
            this.btn_Download.TabIndex = 7;
            this.btn_Download.Text = "Download XML";
            this.btn_Download.UseVisualStyleBackColor = false;
            this.btn_Download.Click += new System.EventHandler(this.btn_Download_Click);
            // 
            // lbl_ExcelInput
            // 
            this.lbl_ExcelInput.AutoSize = true;
            this.lbl_ExcelInput.Font = new System.Drawing.Font("Segoe UI", 10F, System.Drawing.FontStyle.Bold);
            this.lbl_ExcelInput.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(45)))), ((int)(((byte)(50)))), ((int)(((byte)(60)))));
            this.lbl_ExcelInput.Location = new System.Drawing.Point(20, 7);
            this.lbl_ExcelInput.Name = "lbl_ExcelInput";
            this.lbl_ExcelInput.Size = new System.Drawing.Size(146, 19);
            this.lbl_ExcelInput.TabIndex = 7;
            this.lbl_ExcelInput.Text = "SCADA Analog Tags:";
            // 
            // lbl_ExcelInput2
            // 
            this.lbl_ExcelInput2.AutoSize = true;
            this.lbl_ExcelInput2.Font = new System.Drawing.Font("Segoe UI", 10F, System.Drawing.FontStyle.Bold);
            this.lbl_ExcelInput2.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(45)))), ((int)(((byte)(50)))), ((int)(((byte)(60)))));
            this.lbl_ExcelInput2.Location = new System.Drawing.Point(370, 7);
            this.lbl_ExcelInput2.Name = "lbl_ExcelInput2";
            this.lbl_ExcelInput2.Size = new System.Drawing.Size(142, 19);
            this.lbl_ExcelInput2.TabIndex = 8;
            this.lbl_ExcelInput2.Text = "SCADA Digital Tags:";
            // 
            // lbl_TagName
            // 
            this.lbl_TagName.AutoSize = true;
            this.lbl_TagName.Font = new System.Drawing.Font("Segoe UI", 10F, System.Drawing.FontStyle.Bold);
            this.lbl_TagName.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(45)))), ((int)(((byte)(50)))), ((int)(((byte)(60)))));
            this.lbl_TagName.Location = new System.Drawing.Point(330, 265);
            this.lbl_TagName.Name = "lbl_TagName";
            this.lbl_TagName.Size = new System.Drawing.Size(81, 19);
            this.lbl_TagName.TabIndex = 9;
            this.lbl_TagName.Text = "Tag Name:";
            // 
            // lbl_DataType
            // 
            this.lbl_DataType.AutoSize = true;
            this.lbl_DataType.Font = new System.Drawing.Font("Segoe UI", 10F, System.Drawing.FontStyle.Bold);
            this.lbl_DataType.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(45)))), ((int)(((byte)(50)))), ((int)(((byte)(60)))));
            this.lbl_DataType.Location = new System.Drawing.Point(670, 265);
            this.lbl_DataType.Name = "lbl_DataType";
            this.lbl_DataType.Size = new System.Drawing.Size(80, 19);
            this.lbl_DataType.TabIndex = 10;
            this.lbl_DataType.Text = "Data Type:";
            // 
            // lbl_PlcAddress
            // 
            this.lbl_PlcAddress.AutoSize = true;
            this.lbl_PlcAddress.Font = new System.Drawing.Font("Segoe UI", 10F, System.Drawing.FontStyle.Bold);
            this.lbl_PlcAddress.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(45)))), ((int)(((byte)(50)))), ((int)(((byte)(60)))));
            this.lbl_PlcAddress.Location = new System.Drawing.Point(1030, 265);
            this.lbl_PlcAddress.Name = "lbl_PlcAddress";
            this.lbl_PlcAddress.Size = new System.Drawing.Size(96, 19);
            this.lbl_PlcAddress.TabIndex = 11;
            this.lbl_PlcAddress.Text = "PLC Address:";
            // 
            // txt_ExcelInput3
            // 
            this.txt_ExcelInput3.BackColor = System.Drawing.Color.White;
            this.txt_ExcelInput3.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txt_ExcelInput3.Font = new System.Drawing.Font("Segoe UI", 10F);
            this.txt_ExcelInput3.ForeColor = System.Drawing.Color.Black;
            this.txt_ExcelInput3.Location = new System.Drawing.Point(670, 29);
            this.txt_ExcelInput3.Multiline = true;
            this.txt_ExcelInput3.Name = "txt_ExcelInput3";
            this.txt_ExcelInput3.ScrollBars = System.Windows.Forms.ScrollBars.Vertical;
            this.txt_ExcelInput3.Size = new System.Drawing.Size(350, 220);
            this.txt_ExcelInput3.TabIndex = 12;
            this.txt_ExcelInput3.TextChanged += new System.EventHandler(this.txt_ExcelInput3_TextChanged);
            this.txt_ExcelInput3.MaxLength = 1000000;
            // 
            // lbl_ExcelInput3
            // 
            this.lbl_ExcelInput3.AutoSize = true;
            this.lbl_ExcelInput3.Font = new System.Drawing.Font("Segoe UI", 10F, System.Drawing.FontStyle.Bold);
            this.lbl_ExcelInput3.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(45)))), ((int)(((byte)(50)))), ((int)(((byte)(60)))));
            this.lbl_ExcelInput3.Location = new System.Drawing.Point(670, 7);
            this.lbl_ExcelInput3.Name = "lbl_ExcelInput3";
            this.lbl_ExcelInput3.Size = new System.Drawing.Size(124, 19);
            this.lbl_ExcelInput3.TabIndex = 13;
            this.lbl_ExcelInput3.Text = "SCADA Data Log:";
            // 
            // txt_ExcelInput4
            // 
            this.txt_ExcelInput4.BackColor = System.Drawing.Color.White;
            this.txt_ExcelInput4.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txt_ExcelInput4.Font = new System.Drawing.Font("Segoe UI", 10F);
            this.txt_ExcelInput4.ForeColor = System.Drawing.Color.Black;
            this.txt_ExcelInput4.Location = new System.Drawing.Point(1030, 29);
            this.txt_ExcelInput4.Multiline = true;
            this.txt_ExcelInput4.Name = "txt_ExcelInput4";
            this.txt_ExcelInput4.ScrollBars = System.Windows.Forms.ScrollBars.Vertical;
            this.txt_ExcelInput4.Size = new System.Drawing.Size(350, 220);
            this.txt_ExcelInput4.TabIndex = 13;
            this.txt_ExcelInput.MaxLength = 1000000;
            // lbl_ExcelInput4
            // 
            this.lbl_ExcelInput4.AutoSize = true;
            this.lbl_ExcelInput4.Font = new System.Drawing.Font("Segoe UI", 10F, System.Drawing.FontStyle.Bold);
            this.lbl_ExcelInput4.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(45)))), ((int)(((byte)(50)))), ((int)(((byte)(60)))));
            this.lbl_ExcelInput4.Location = new System.Drawing.Point(1030, 7);
            this.lbl_ExcelInput4.Name = "lbl_ExcelInput4";
            this.lbl_ExcelInput4.Size = new System.Drawing.Size(94, 19);
            this.lbl_ExcelInput4.TabIndex = 14;
            this.lbl_ExcelInput4.Text = "Events sheet:";
            // 
            // txt_ExcelInput5
            // 
            this.txt_ExcelInput5.BackColor = System.Drawing.Color.White;
            this.txt_ExcelInput5.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txt_ExcelInput5.Font = new System.Drawing.Font("Segoe UI", 10F);
            this.txt_ExcelInput5.ForeColor = System.Drawing.Color.Black;
            this.txt_ExcelInput5.Location = new System.Drawing.Point(20, 287);
            this.txt_ExcelInput5.Multiline = true;
            this.txt_ExcelInput5.Name = "txt_ExcelInput5";
            this.txt_ExcelInput5.ScrollBars = System.Windows.Forms.ScrollBars.Vertical;
            this.txt_ExcelInput5.Size = new System.Drawing.Size(290, 215);
            this.txt_ExcelInput5.TabIndex = 14;
            this.txt_ExcelInput5.MaxLength = 1000000;
            // 
            // lbl_ExcelInput5
            // 
            this.lbl_ExcelInput5.AutoSize = true;
            this.lbl_ExcelInput5.Font = new System.Drawing.Font("Segoe UI", 10F, System.Drawing.FontStyle.Bold);
            this.lbl_ExcelInput5.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(45)))), ((int)(((byte)(50)))), ((int)(((byte)(60)))));
            this.lbl_ExcelInput5.Location = new System.Drawing.Point(20, 265);
            this.lbl_ExcelInput5.Name = "lbl_ExcelInput5";
            this.lbl_ExcelInput5.Size = new System.Drawing.Size(107, 19);
            this.lbl_ExcelInput5.TabIndex = 15;
            this.lbl_ExcelInput5.Text = "Alarms Sheets:";
            // 
            // Form2
            // 
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(248)))), ((int)(((byte)(255)))));
            this.ClientSize = new System.Drawing.Size(1385, 809);
            this.Controls.Add(this.txt_ExcelInput);
            this.Controls.Add(this.txt_ExcelInput2);
            this.Controls.Add(this.txt_ExcelInput3);
            this.Controls.Add(this.txt_ExcelInput4);
            this.Controls.Add(this.txt_ExcelInput5);
            this.Controls.Add(this.txt_TagName);
            this.Controls.Add(this.txt_DataType);
            this.Controls.Add(this.txt_PlcAddress);
            this.Controls.Add(this.txt_CorrectedOutput);
            this.Controls.Add(this.btn_Generate);
            this.Controls.Add(this.btn_Download);
            this.Controls.Add(this.lbl_ExcelInput);
            this.Controls.Add(this.lbl_ExcelInput2);
            this.Controls.Add(this.lbl_ExcelInput3);
            this.Controls.Add(this.lbl_ExcelInput4);
            this.Controls.Add(this.lbl_ExcelInput5);
            this.Controls.Add(this.lbl_TagName);
            this.Controls.Add(this.lbl_DataType);
            this.Controls.Add(this.lbl_PlcAddress);
            this.Font = new System.Drawing.Font("Segoe UI", 10F);
            this.Name = "Form2";
            this.Text = "Tag XML Generator";
            this.ResumeLayout(false);

            this.Load += new System.EventHandler(this.Form2_Load_1);
            this.FormClosing += new FormClosingEventHandler(Form2_FormClosing);

            this.PerformLayout();



        }
        private void Form2_FormClosing(object sender, FormClosingEventArgs e)
{
    // Cancel the close request
    e.Cancel = true;

    // Optionally, show a message to user
    MessageBox.Show("This form cannot be closed.", "Warning", MessageBoxButtons.OK, MessageBoxIcon.Warning);
}


        private void txt_ExcelInput3_TextChanged(object sender, EventArgs e)
        {
            // No changes needed here
        }

        private void txt_CorrectedOutput_TextChanged(object sender, EventArgs e)
        {
            // No changes needed here
        }

        

        #endregion
    }
}

