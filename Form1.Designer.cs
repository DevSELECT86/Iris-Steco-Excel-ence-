namespace Steco_Excel_ence_
{
    partial class Form
    {
        /// <summary>
        /// Variable nécessaire au concepteur.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Nettoyage des ressources utilisées.
        /// </summary>
        /// <param name="disposing">true si les ressources managées doivent être supprimées ; sinon, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Code généré par le Concepteur Windows Form

        /// <summary>
        /// Méthode requise pour la prise en charge du concepteur - ne modifiez pas
        /// le contenu de cette méthode avec l'éditeur de code.
        /// </summary>
        private void InitializeComponent()
        {
            this.components = new System.ComponentModel.Container();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Form));
            this.ouvrir = new System.Windows.Forms.Button();
            this.adresse = new System.Windows.Forms.Label();
            this.OFD1 = new System.Windows.Forms.OpenFileDialog();
            this.colonne = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.action = new System.Windows.Forms.Label();
            this.timer1 = new System.Windows.Forms.Timer(this.components);
            this.PDF = new System.Windows.Forms.CheckBox();
            this.DWG = new System.Windows.Forms.CheckBox();
            this.TAG = new System.Windows.Forms.CheckBox();
            this.ArecupererBOX = new System.Windows.Forms.GroupBox();
            this.DXF = new System.Windows.Forms.CheckBox();
            this.label4 = new System.Windows.Forms.Label();
            this.iris = new System.Windows.Forms.ComboBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.BiblioAdresse = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.label7 = new System.Windows.Forms.Label();
            this.Fabrication = new System.Windows.Forms.ComboBox();
            this.label8 = new System.Windows.Forms.Label();
            this.Camion = new System.Windows.Forms.ComboBox();
            this.label9 = new System.Windows.Forms.Label();
            this.ArecupererBOX.SuspendLayout();
            this.SuspendLayout();
            // 
            // ouvrir
            // 
            resources.ApplyResources(this.ouvrir, "ouvrir");
            this.ouvrir.Name = "ouvrir";
            this.ouvrir.UseVisualStyleBackColor = true;
            this.ouvrir.Click += new System.EventHandler(this.ouvrir_Click);
            // 
            // adresse
            // 
            resources.ApplyResources(this.adresse, "adresse");
            this.adresse.Name = "adresse";
            // 
            // OFD1
            // 
            this.OFD1.FileName = "openFileDialog1";
            // 
            // colonne
            // 
            this.colonne.AllowDrop = true;
            this.colonne.AutoCompleteSource = System.Windows.Forms.AutoCompleteSource.FileSystem;
            this.colonne.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            resources.ApplyResources(this.colonne, "colonne");
            this.colonne.ForeColor = System.Drawing.SystemColors.WindowText;
            this.colonne.FormattingEnabled = true;
            this.colonne.Items.AddRange(new object[] {
            resources.GetString("colonne.Items"),
            resources.GetString("colonne.Items1"),
            resources.GetString("colonne.Items2"),
            resources.GetString("colonne.Items3"),
            resources.GetString("colonne.Items4"),
            resources.GetString("colonne.Items5"),
            resources.GetString("colonne.Items6"),
            resources.GetString("colonne.Items7"),
            resources.GetString("colonne.Items8"),
            resources.GetString("colonne.Items9"),
            resources.GetString("colonne.Items10"),
            resources.GetString("colonne.Items11"),
            resources.GetString("colonne.Items12"),
            resources.GetString("colonne.Items13"),
            resources.GetString("colonne.Items14"),
            resources.GetString("colonne.Items15"),
            resources.GetString("colonne.Items16"),
            resources.GetString("colonne.Items17"),
            resources.GetString("colonne.Items18"),
            resources.GetString("colonne.Items19"),
            resources.GetString("colonne.Items20"),
            resources.GetString("colonne.Items21"),
            resources.GetString("colonne.Items22"),
            resources.GetString("colonne.Items23"),
            resources.GetString("colonne.Items24"),
            resources.GetString("colonne.Items25"),
            resources.GetString("colonne.Items26"),
            resources.GetString("colonne.Items27"),
            resources.GetString("colonne.Items28"),
            resources.GetString("colonne.Items29"),
            resources.GetString("colonne.Items30"),
            resources.GetString("colonne.Items31"),
            resources.GetString("colonne.Items32"),
            resources.GetString("colonne.Items33"),
            resources.GetString("colonne.Items34"),
            resources.GetString("colonne.Items35"),
            resources.GetString("colonne.Items36"),
            resources.GetString("colonne.Items37"),
            resources.GetString("colonne.Items38"),
            resources.GetString("colonne.Items39"),
            resources.GetString("colonne.Items40"),
            resources.GetString("colonne.Items41"),
            resources.GetString("colonne.Items42"),
            resources.GetString("colonne.Items43"),
            resources.GetString("colonne.Items44"),
            resources.GetString("colonne.Items45"),
            resources.GetString("colonne.Items46"),
            resources.GetString("colonne.Items47"),
            resources.GetString("colonne.Items48"),
            resources.GetString("colonne.Items49"),
            resources.GetString("colonne.Items50")});
            this.colonne.Name = "colonne";
            // 
            // label1
            // 
            resources.ApplyResources(this.label1, "label1");
            this.label1.Name = "label1";
            this.label1.Click += new System.EventHandler(this.label1_Click);
            // 
            // label2
            // 
            resources.ApplyResources(this.label2, "label2");
            this.label2.Name = "label2";
            this.label2.Click += new System.EventHandler(this.label2_Click);
            // 
            // action
            // 
            resources.ApplyResources(this.action, "action");
            this.action.Name = "action";
            // 
            // PDF
            // 
            resources.ApplyResources(this.PDF, "PDF");
            this.PDF.Checked = true;
            this.PDF.CheckState = System.Windows.Forms.CheckState.Checked;
            this.PDF.Name = "PDF";
            this.PDF.UseVisualStyleBackColor = true;
            // 
            // DWG
            // 
            resources.ApplyResources(this.DWG, "DWG");
            this.DWG.Checked = true;
            this.DWG.CheckState = System.Windows.Forms.CheckState.Checked;
            this.DWG.Name = "DWG";
            this.DWG.UseVisualStyleBackColor = true;
            // 
            // TAG
            // 
            resources.ApplyResources(this.TAG, "TAG");
            this.TAG.Checked = true;
            this.TAG.CheckState = System.Windows.Forms.CheckState.Checked;
            this.TAG.Name = "TAG";
            this.TAG.UseVisualStyleBackColor = true;
            // 
            // ArecupererBOX
            // 
            this.ArecupererBOX.Controls.Add(this.DXF);
            this.ArecupererBOX.Controls.Add(this.PDF);
            this.ArecupererBOX.Controls.Add(this.DWG);
            this.ArecupererBOX.Controls.Add(this.TAG);
            resources.ApplyResources(this.ArecupererBOX, "ArecupererBOX");
            this.ArecupererBOX.Name = "ArecupererBOX";
            this.ArecupererBOX.TabStop = false;
            // 
            // DXF
            // 
            resources.ApplyResources(this.DXF, "DXF");
            this.DXF.Checked = true;
            this.DXF.CheckState = System.Windows.Forms.CheckState.Checked;
            this.DXF.Name = "DXF";
            this.DXF.UseVisualStyleBackColor = true;
            // 
            // label4
            // 
            resources.ApplyResources(this.label4, "label4");
            this.label4.Name = "label4";
            // 
            // iris
            // 
            this.iris.AllowDrop = true;
            this.iris.AutoCompleteSource = System.Windows.Forms.AutoCompleteSource.FileSystem;
            this.iris.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.iris.ForeColor = System.Drawing.SystemColors.WindowText;
            this.iris.FormattingEnabled = true;
            this.iris.Items.AddRange(new object[] {
            resources.GetString("iris.Items"),
            resources.GetString("iris.Items1"),
            resources.GetString("iris.Items2"),
            resources.GetString("iris.Items3"),
            resources.GetString("iris.Items4"),
            resources.GetString("iris.Items5"),
            resources.GetString("iris.Items6"),
            resources.GetString("iris.Items7"),
            resources.GetString("iris.Items8"),
            resources.GetString("iris.Items9"),
            resources.GetString("iris.Items10"),
            resources.GetString("iris.Items11"),
            resources.GetString("iris.Items12"),
            resources.GetString("iris.Items13"),
            resources.GetString("iris.Items14"),
            resources.GetString("iris.Items15"),
            resources.GetString("iris.Items16"),
            resources.GetString("iris.Items17"),
            resources.GetString("iris.Items18"),
            resources.GetString("iris.Items19"),
            resources.GetString("iris.Items20"),
            resources.GetString("iris.Items21"),
            resources.GetString("iris.Items22"),
            resources.GetString("iris.Items23"),
            resources.GetString("iris.Items24"),
            resources.GetString("iris.Items25"),
            resources.GetString("iris.Items26"),
            resources.GetString("iris.Items27"),
            resources.GetString("iris.Items28"),
            resources.GetString("iris.Items29"),
            resources.GetString("iris.Items30"),
            resources.GetString("iris.Items31"),
            resources.GetString("iris.Items32"),
            resources.GetString("iris.Items33"),
            resources.GetString("iris.Items34"),
            resources.GetString("iris.Items35"),
            resources.GetString("iris.Items36"),
            resources.GetString("iris.Items37"),
            resources.GetString("iris.Items38"),
            resources.GetString("iris.Items39"),
            resources.GetString("iris.Items40"),
            resources.GetString("iris.Items41"),
            resources.GetString("iris.Items42"),
            resources.GetString("iris.Items43"),
            resources.GetString("iris.Items44"),
            resources.GetString("iris.Items45"),
            resources.GetString("iris.Items46"),
            resources.GetString("iris.Items47"),
            resources.GetString("iris.Items48"),
            resources.GetString("iris.Items49"),
            resources.GetString("iris.Items50")});
            resources.ApplyResources(this.iris, "iris");
            this.iris.Name = "iris";
            // 
            // label3
            // 
            resources.ApplyResources(this.label3, "label3");
            this.label3.Name = "label3";
            // 
            // label5
            // 
            resources.ApplyResources(this.label5, "label5");
            this.label5.Name = "label5";
            // 
            // BiblioAdresse
            // 
            resources.ApplyResources(this.BiblioAdresse, "BiblioAdresse");
            this.BiblioAdresse.Name = "BiblioAdresse";
            // 
            // label6
            // 
            resources.ApplyResources(this.label6, "label6");
            this.label6.Name = "label6";
            // 
            // label7
            // 
            resources.ApplyResources(this.label7, "label7");
            this.label7.Name = "label7";
            // 
            // Fabrication
            // 
            this.Fabrication.AllowDrop = true;
            this.Fabrication.AutoCompleteSource = System.Windows.Forms.AutoCompleteSource.FileSystem;
            this.Fabrication.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.Fabrication.ForeColor = System.Drawing.SystemColors.WindowText;
            this.Fabrication.FormattingEnabled = true;
            this.Fabrication.Items.AddRange(new object[] {
            resources.GetString("Fabrication.Items"),
            resources.GetString("Fabrication.Items1"),
            resources.GetString("Fabrication.Items2"),
            resources.GetString("Fabrication.Items3"),
            resources.GetString("Fabrication.Items4"),
            resources.GetString("Fabrication.Items5"),
            resources.GetString("Fabrication.Items6"),
            resources.GetString("Fabrication.Items7"),
            resources.GetString("Fabrication.Items8"),
            resources.GetString("Fabrication.Items9"),
            resources.GetString("Fabrication.Items10"),
            resources.GetString("Fabrication.Items11"),
            resources.GetString("Fabrication.Items12"),
            resources.GetString("Fabrication.Items13"),
            resources.GetString("Fabrication.Items14"),
            resources.GetString("Fabrication.Items15"),
            resources.GetString("Fabrication.Items16"),
            resources.GetString("Fabrication.Items17"),
            resources.GetString("Fabrication.Items18"),
            resources.GetString("Fabrication.Items19"),
            resources.GetString("Fabrication.Items20"),
            resources.GetString("Fabrication.Items21"),
            resources.GetString("Fabrication.Items22"),
            resources.GetString("Fabrication.Items23"),
            resources.GetString("Fabrication.Items24"),
            resources.GetString("Fabrication.Items25"),
            resources.GetString("Fabrication.Items26"),
            resources.GetString("Fabrication.Items27"),
            resources.GetString("Fabrication.Items28"),
            resources.GetString("Fabrication.Items29"),
            resources.GetString("Fabrication.Items30"),
            resources.GetString("Fabrication.Items31"),
            resources.GetString("Fabrication.Items32"),
            resources.GetString("Fabrication.Items33"),
            resources.GetString("Fabrication.Items34"),
            resources.GetString("Fabrication.Items35"),
            resources.GetString("Fabrication.Items36"),
            resources.GetString("Fabrication.Items37"),
            resources.GetString("Fabrication.Items38"),
            resources.GetString("Fabrication.Items39"),
            resources.GetString("Fabrication.Items40"),
            resources.GetString("Fabrication.Items41"),
            resources.GetString("Fabrication.Items42"),
            resources.GetString("Fabrication.Items43"),
            resources.GetString("Fabrication.Items44"),
            resources.GetString("Fabrication.Items45"),
            resources.GetString("Fabrication.Items46"),
            resources.GetString("Fabrication.Items47"),
            resources.GetString("Fabrication.Items48"),
            resources.GetString("Fabrication.Items49"),
            resources.GetString("Fabrication.Items50")});
            resources.ApplyResources(this.Fabrication, "Fabrication");
            this.Fabrication.Name = "Fabrication";
            // 
            // label8
            // 
            resources.ApplyResources(this.label8, "label8");
            this.label8.Name = "label8";
            // 
            // Camion
            // 
            this.Camion.AllowDrop = true;
            this.Camion.AutoCompleteSource = System.Windows.Forms.AutoCompleteSource.FileSystem;
            this.Camion.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.Camion.ForeColor = System.Drawing.SystemColors.WindowText;
            this.Camion.FormattingEnabled = true;
            this.Camion.Items.AddRange(new object[] {
            resources.GetString("Camion.Items"),
            resources.GetString("Camion.Items1"),
            resources.GetString("Camion.Items2"),
            resources.GetString("Camion.Items3"),
            resources.GetString("Camion.Items4"),
            resources.GetString("Camion.Items5"),
            resources.GetString("Camion.Items6"),
            resources.GetString("Camion.Items7"),
            resources.GetString("Camion.Items8"),
            resources.GetString("Camion.Items9"),
            resources.GetString("Camion.Items10"),
            resources.GetString("Camion.Items11"),
            resources.GetString("Camion.Items12"),
            resources.GetString("Camion.Items13"),
            resources.GetString("Camion.Items14"),
            resources.GetString("Camion.Items15"),
            resources.GetString("Camion.Items16"),
            resources.GetString("Camion.Items17"),
            resources.GetString("Camion.Items18"),
            resources.GetString("Camion.Items19"),
            resources.GetString("Camion.Items20"),
            resources.GetString("Camion.Items21"),
            resources.GetString("Camion.Items22"),
            resources.GetString("Camion.Items23"),
            resources.GetString("Camion.Items24"),
            resources.GetString("Camion.Items25"),
            resources.GetString("Camion.Items26"),
            resources.GetString("Camion.Items27"),
            resources.GetString("Camion.Items28"),
            resources.GetString("Camion.Items29"),
            resources.GetString("Camion.Items30"),
            resources.GetString("Camion.Items31"),
            resources.GetString("Camion.Items32"),
            resources.GetString("Camion.Items33"),
            resources.GetString("Camion.Items34"),
            resources.GetString("Camion.Items35"),
            resources.GetString("Camion.Items36"),
            resources.GetString("Camion.Items37"),
            resources.GetString("Camion.Items38"),
            resources.GetString("Camion.Items39"),
            resources.GetString("Camion.Items40"),
            resources.GetString("Camion.Items41"),
            resources.GetString("Camion.Items42"),
            resources.GetString("Camion.Items43"),
            resources.GetString("Camion.Items44"),
            resources.GetString("Camion.Items45"),
            resources.GetString("Camion.Items46"),
            resources.GetString("Camion.Items47"),
            resources.GetString("Camion.Items48"),
            resources.GetString("Camion.Items49"),
            resources.GetString("Camion.Items50")});
            resources.ApplyResources(this.Camion, "Camion");
            this.Camion.Name = "Camion";
            // 
            // label9
            // 
            resources.ApplyResources(this.label9, "label9");
            this.label9.Name = "label9";
            // 
            // Form
            // 
            resources.ApplyResources(this, "$this");
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.Controls.Add(this.label9);
            this.Controls.Add(this.label8);
            this.Controls.Add(this.Camion);
            this.Controls.Add(this.label7);
            this.Controls.Add(this.Fabrication);
            this.Controls.Add(this.BiblioAdresse);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.iris);
            this.Controls.Add(this.ArecupererBOX);
            this.Controls.Add(this.action);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.colonne);
            this.Controls.Add(this.adresse);
            this.Controls.Add(this.ouvrir);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Name = "Form";
            this.ArecupererBOX.ResumeLayout(false);
            this.ArecupererBOX.PerformLayout();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion
        private System.Windows.Forms.Button ouvrir;
        private System.Windows.Forms.Label adresse;
        private System.Windows.Forms.OpenFileDialog OFD1;
        public System.Windows.Forms.ComboBox colonne;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label action;
        private System.Windows.Forms.Timer timer1;
        private System.Windows.Forms.CheckBox PDF;
        private System.Windows.Forms.CheckBox DWG;
        private System.Windows.Forms.CheckBox TAG;
        private System.Windows.Forms.GroupBox ArecupererBOX;
        private System.Windows.Forms.CheckBox DXF;
        private System.Windows.Forms.Label label4;
        public System.Windows.Forms.ComboBox iris;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox BiblioAdresse;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label7;
        public System.Windows.Forms.ComboBox Fabrication;
        private System.Windows.Forms.Label label8;
        public System.Windows.Forms.ComboBox Camion;
        private System.Windows.Forms.Label label9;
    }
}

