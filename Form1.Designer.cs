namespace QRPrint
{
    partial class Form1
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

        #region Код, автоматически созданный конструктором форм Windows

        private void InitializeComponent()
        {
            this.lblActNumber = new System.Windows.Forms.Label();
            this.txtActNumber = new System.Windows.Forms.TextBox();
            this.btnLoadSn = new System.Windows.Forms.Button();
            this.btnGenerateQr = new System.Windows.Forms.Button();
            this.dgvSerials = new System.Windows.Forms.DataGridView();
            this.lblHint = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.dgvSerials)).BeginInit();
            this.SuspendLayout();
            //
            // lblActNumber
            //
            this.lblActNumber.AutoSize = true;
            this.lblActNumber.Location = new System.Drawing.Point(12, 15);
            this.lblActNumber.Name = "lblActNumber";
            this.lblActNumber.Size = new System.Drawing.Size(78, 15);
            this.lblActNumber.TabIndex = 0;
            this.lblActNumber.Text = "Номер акта:";
            //
            // txtActNumber
            //
            this.txtActNumber.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.txtActNumber.Location = new System.Drawing.Point(96, 12);
            this.txtActNumber.Name = "txtActNumber";
            this.txtActNumber.Size = new System.Drawing.Size(200, 23);
            this.txtActNumber.TabIndex = 1;
            //
            // btnLoadSn
            //
            this.btnLoadSn.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
            this.btnLoadSn.Location = new System.Drawing.Point(560, 10);
            this.btnLoadSn.Name = "btnLoadSn";
            this.btnLoadSn.Size = new System.Drawing.Size(160, 28);
            this.btnLoadSn.TabIndex = 2;
            this.btnLoadSn.Text = "Загрузить SN";
            this.btnLoadSn.UseVisualStyleBackColor = true;
            this.btnLoadSn.Click += new System.EventHandler(this.btnLoadSn_Click);
            //
            // btnGenerateQr
            //
            this.btnGenerateQr.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
            this.btnGenerateQr.Location = new System.Drawing.Point(560, 44);
            this.btnGenerateQr.Name = "btnGenerateQr";
            this.btnGenerateQr.Size = new System.Drawing.Size(160, 28);
            this.btnGenerateQr.TabIndex = 3;
            this.btnGenerateQr.Text = "Сгенерировать QR";
            this.btnGenerateQr.UseVisualStyleBackColor = true;
            this.btnGenerateQr.Click += new System.EventHandler(this.btnGenerateQr_Click);
            //
            // dgvSerials
            //
            this.dgvSerials.AllowUserToAddRows = false;
            this.dgvSerials.AllowUserToDeleteRows = false;
            this.dgvSerials.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom)
            | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.dgvSerials.AutoSizeColumnsMode = System.Windows.Forms.DataGridViewAutoSizeColumnsMode.Fill;
            this.dgvSerials.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgvSerials.Location = new System.Drawing.Point(12, 88);
            this.dgvSerials.MultiSelect = false;
            this.dgvSerials.Name = "dgvSerials";
            this.dgvSerials.ReadOnly = true;
            this.dgvSerials.RowHeadersVisible = false;
            this.dgvSerials.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.dgvSerials.Size = new System.Drawing.Size(708, 350);
            this.dgvSerials.TabIndex = 4;
            //
            // lblHint
            //
            this.lblHint.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left)
            | System.Windows.Forms.AnchorStyles.Right)));
            this.lblHint.ForeColor = System.Drawing.SystemColors.GrayText;
            this.lblHint.Location = new System.Drawing.Point(12, 44);
            this.lblHint.Name = "lblHint";
            this.lblHint.Size = new System.Drawing.Size(530, 38);
            this.lblHint.TabIndex = 5;
            this.lblHint.Text = "Серийные номера загружаются из первого столбца Excel (A). Шаблон Word — Template.docx в папке программы (как в SaveData1).";
            //
            // Form1
            //
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(732, 450);
            this.Controls.Add(this.lblHint);
            this.Controls.Add(this.dgvSerials);
            this.Controls.Add(this.btnGenerateQr);
            this.Controls.Add(this.btnLoadSn);
            this.Controls.Add(this.txtActNumber);
            this.Controls.Add(this.lblActNumber);
            this.MinimumSize = new System.Drawing.Size(500, 320);
            this.Name = "Form1";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Печать QR по списку SN";
            ((System.ComponentModel.ISupportInitialize)(this.dgvSerials)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();
        }

        #endregion

        private System.Windows.Forms.Label lblActNumber;
        private System.Windows.Forms.TextBox txtActNumber;
        private System.Windows.Forms.Button btnLoadSn;
        private System.Windows.Forms.Button btnGenerateQr;
        private System.Windows.Forms.DataGridView dgvSerials;
        private System.Windows.Forms.Label lblHint;
    }
}
