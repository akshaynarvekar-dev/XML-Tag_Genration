using System;
using System.Drawing;
using System.Windows.Forms;

namespace Tag_SqlMasterTable_Genration_app
{
    partial class Form1
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.label10 = new System.Windows.Forms.Label();
            this.Btn_DatabaseSheetGen = new System.Windows.Forms.Button();
            this.Btn_OpenNewForm = new System.Windows.Forms.Button();
            this.SuspendLayout();
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 18F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.ForeColor = System.Drawing.Color.Yellow;
            this.label10.Location = new System.Drawing.Point(503, 29);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(635, 29);
            this.label10.TabIndex = 6;
            this.label10.Text = "Xml Tags and SQL Master Tables Generation System";
            // 
            // Btn_DatabaseSheetGen
            // 
            this.Btn_DatabaseSheetGen.Font = new System.Drawing.Font("Microsoft Sans Serif", 14.25F, System.Drawing.FontStyle.Bold);
            this.Btn_DatabaseSheetGen.Location = new System.Drawing.Point(12, 136);
            this.Btn_DatabaseSheetGen.Name = "Btn_DatabaseSheetGen";
            this.Btn_DatabaseSheetGen.Size = new System.Drawing.Size(283, 37);
            this.Btn_DatabaseSheetGen.TabIndex = 71;
            this.Btn_DatabaseSheetGen.Text = "Database Sheet Generation";
            this.Btn_DatabaseSheetGen.UseVisualStyleBackColor = true;
            this.Btn_DatabaseSheetGen.Click += new System.EventHandler(this.Btn_DatabaseSheetGen_Click);
            // 
            // Btn_OpenNewForm
            // 
            this.Btn_OpenNewForm.Font = new System.Drawing.Font("Microsoft Sans Serif", 14.25F, System.Drawing.FontStyle.Bold);
            this.Btn_OpenNewForm.Location = new System.Drawing.Point(12, 75);
            this.Btn_OpenNewForm.Name = "Btn_OpenNewForm";
            this.Btn_OpenNewForm.Size = new System.Drawing.Size(283, 37);
            this.Btn_OpenNewForm.TabIndex = 70;
            this.Btn_OpenNewForm.Text = "XML Tag generation ";
            this.Btn_OpenNewForm.UseVisualStyleBackColor = true;
            this.Btn_OpenNewForm.Click += new System.EventHandler(this.Btn_OpenNewForm_Click);
            // 
            // Form1
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.DarkSlateGray;
            this.ClientSize = new System.Drawing.Size(1877, 1061);
            this.Controls.Add(this.Btn_OpenNewForm);
            this.Controls.Add(this.label10);
            this.Controls.Add(this.Btn_DatabaseSheetGen);
            this.Name = "Form1";
            this.Text = "Form1";
            this.Load += new System.EventHandler(this.Form1_Load);
            this.ResumeLayout(false);
            this.PerformLayout();

            // XML Tag Generation Panel
            this.pnlXmlTagGeneration = new System.Windows.Forms.Panel();
            this.pnlXmlTagGeneration.BackColor = System.Drawing.Color.Teal;
            this.pnlXmlTagGeneration.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.pnlXmlTagGeneration.Location = new Point(320, 75); // Appears to the right of buttons
            this.pnlXmlTagGeneration.Name = "pnlXmlTagGeneration";
            this.pnlXmlTagGeneration.Size = new System.Drawing.Size(1500, 800);
            this.pnlXmlTagGeneration.Visible = false;

            // Sample Label
            Label lblXmlTitle = new Label();
            lblXmlTitle.Text = "XML Tag Generation Screen";
            lblXmlTitle.Font = new Font("Microsoft Sans Serif", 14, FontStyle.Bold);
            lblXmlTitle.ForeColor = Color.Yellow;
            lblXmlTitle.Location = new Point(100, 20);
            lblXmlTitle.AutoSize = true;

            Button btnCloseXmlPanel = new Button();
            btnCloseXmlPanel.Text = "Close";
            btnCloseXmlPanel.Location = new Point(500, 10);
            btnCloseXmlPanel.Click += (s, e) => { pnlXmlTagGeneration.Visible = false; };

            this.pnlXmlTagGeneration.Controls.Add(lblXmlTitle);
            this.pnlXmlTagGeneration.Controls.Add(btnCloseXmlPanel);
            this.Controls.Add(this.pnlXmlTagGeneration);


            Button CloseXmlPanel = new Button();
            CloseXmlPanel.Text = "X";
            CloseXmlPanel.Font = new Font("Arial", 10, FontStyle.Bold);
            CloseXmlPanel.ForeColor = Color.White;
            CloseXmlPanel.BackColor = Color.Red;
            CloseXmlPanel.Location = new Point(pnlXmlTagGeneration.Width - 40, 5);
            CloseXmlPanel.Size = new Size(30, 30);
            CloseXmlPanel.Click += (s, e) => pnlXmlTagGeneration.Visible = false;
            pnlXmlTagGeneration.Controls.Add(CloseXmlPanel);


            // Database Sheet Panel
            this.pnlDatabaseSheet = new System.Windows.Forms.Panel();
            this.pnlDatabaseSheet.BackColor = System.Drawing.Color.MidnightBlue;
            this.pnlDatabaseSheet.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.pnlDatabaseSheet.Location = new System.Drawing.Point(320, 75);
            this.pnlDatabaseSheet.Name = "pnlDatabaseSheet";
            this.pnlDatabaseSheet.Size = new System.Drawing.Size(1500, 800);
            this.pnlDatabaseSheet.Visible = false;

            Label lblDbTitle = new Label();
            lblDbTitle.Text = "Database Sheet Generation Screen";
            lblDbTitle.Font = new Font("Microsoft Sans Serif", 14, FontStyle.Bold);
            lblDbTitle.ForeColor = Color.White;
            lblDbTitle.Location = new Point(100, 20);
            lblDbTitle.AutoSize = true;

            

            Button btnCloseDbPanel = new Button();
            btnCloseDbPanel.Text = "X";
            btnCloseDbPanel.Font = new Font("Arial", 10, FontStyle.Bold);
            btnCloseDbPanel.ForeColor = Color.White;
            btnCloseDbPanel.BackColor = Color.Red;
            btnCloseDbPanel.Location = new Point(pnlDatabaseSheet.Width - 40, 5);
            btnCloseDbPanel.Size = new Size(30, 30);
            btnCloseDbPanel.Click += (s, e) => pnlXmlTagGeneration.Visible = false;
            pnlXmlTagGeneration.Controls.Add(btnCloseDbPanel);

            this.pnlDatabaseSheet.Controls.Add(lblDbTitle);
            pnlDatabaseSheet.Controls.Add(btnCloseDbPanel); // ✅ Correct
            this.Controls.Add(this.pnlDatabaseSheet);


            AddCloseButtonToPanel(pnlXmlTagGeneration);
            AddCloseButtonToPanel(pnlDatabaseSheet);


            // Btn_SqlServerConnection
            this.Btn_SqlServerConnection = new System.Windows.Forms.Button();
            this.Btn_SqlServerConnection.Font = new System.Drawing.Font("Microsoft Sans Serif", 14.25F, System.Drawing.FontStyle.Bold);
            this.Btn_SqlServerConnection.Location = new System.Drawing.Point(12, 197); // Adjust Y-position as needed
            this.Btn_SqlServerConnection.Name = "Btn_SqlServerConnection";
            this.Btn_SqlServerConnection.Size = new System.Drawing.Size(283, 37);
            this.Btn_SqlServerConnection.TabIndex = 72;
            this.Btn_SqlServerConnection.Text = "SQL Server Connection";
            this.Btn_SqlServerConnection.UseVisualStyleBackColor = true;
            this.Btn_SqlServerConnection.Click += new System.EventHandler(this.Btn_SqlServerConnection_Click);
            this.Controls.Add(this.Btn_SqlServerConnection);



        }



        #endregion
        private System.Windows.Forms.Panel pnlXmlTagGeneration;
        private System.Windows.Forms.Panel pnlDatabaseSheet;
        private System.Windows.Forms.Button Btn_SqlServerConnection;

        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.Button Btn_DatabaseSheetGen;
        private System.Windows.Forms.Button Btn_OpenNewForm;
        //private System.Windows.Forms.ComboBox comboBox1;
        //private System.Windows.Forms.Button Btn_Import_ICD;
        //private System.Windows.Forms.TextBox txt_SqlServerName;
    }
}

