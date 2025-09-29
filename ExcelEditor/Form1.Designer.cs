namespace ExcelEditor
{
    partial class Form1
    {
        /// <summary>
        /// 必需的设计器变量。
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// 清理所有正在使用的资源。
        /// </summary>
        /// <param name="disposing">如果应释放托管资源，为 true；否则为 false。</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows 窗体设计器生成的代码

        /// <summary>
        /// 设计器支持所需的方法 - 不要修改
        /// 使用代码编辑器修改此方法的内容。
        /// </summary>
        private void InitializeComponent()
        {
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Form1));
            this.toolStrip1 = new System.Windows.Forms.ToolStrip();
            this.tsbtnOpenFile = new System.Windows.Forms.ToolStripButton();
            this.tsbtnSaveFile = new System.Windows.Forms.ToolStripButton();
            this.tsbtnAddTask = new System.Windows.Forms.ToolStripButton();
            this.tsbtnAddSubTask = new System.Windows.Forms.ToolStripButton();
            this.tsbtnDeleteTask = new System.Windows.Forms.ToolStripButton();
            this.tsbtnPromote = new System.Windows.Forms.ToolStripButton();
            this.tsbtnDemote = new System.Windows.Forms.ToolStripButton();
            this.statusStrip1 = new System.Windows.Forms.StatusStrip();
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.tabPage1 = new System.Windows.Forms.TabPage();
            this.tabPage2 = new System.Windows.Forms.TabPage();
            this.toolStrip1.SuspendLayout();
            this.tabControl1.SuspendLayout();
            this.SuspendLayout();
            // 
            // toolStrip1
            // 
            this.toolStrip1.ImageScalingSize = new System.Drawing.Size(32, 32);
            this.toolStrip1.Items.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.tsbtnOpenFile,
            this.tsbtnSaveFile,
            this.tsbtnAddTask,
            this.tsbtnAddSubTask,
            this.tsbtnDeleteTask,
            this.tsbtnPromote,
            this.tsbtnDemote});
            this.toolStrip1.Location = new System.Drawing.Point(0, 0);
            this.toolStrip1.Name = "toolStrip1";
            this.toolStrip1.Padding = new System.Windows.Forms.Padding(0, 0, 4, 0);
            this.toolStrip1.Size = new System.Drawing.Size(2048, 42);
            this.toolStrip1.TabIndex = 0;
            this.toolStrip1.Text = "toolStrip1";
            // 
            // tsbtnOpenFile
            // 
            this.tsbtnOpenFile.DisplayStyle = System.Windows.Forms.ToolStripItemDisplayStyle.Image;
            this.tsbtnOpenFile.Image = ((System.Drawing.Image)(resources.GetObject("tsbtnOpenFile.Image")));
            this.tsbtnOpenFile.ImageTransparentColor = System.Drawing.Color.Magenta;
            this.tsbtnOpenFile.Name = "tsbtnOpenFile";
            this.tsbtnOpenFile.Size = new System.Drawing.Size(46, 36);
            this.tsbtnOpenFile.Text = "Open File";
            this.tsbtnOpenFile.Click += new System.EventHandler(this.toolOpenFile_Click);
            // 
            // tsbtnSaveFile
            // 
            this.tsbtnSaveFile.DisplayStyle = System.Windows.Forms.ToolStripItemDisplayStyle.Image;
            this.tsbtnSaveFile.Image = ((System.Drawing.Image)(resources.GetObject("tsbtnSaveFile.Image")));
            this.tsbtnSaveFile.ImageTransparentColor = System.Drawing.Color.Magenta;
            this.tsbtnSaveFile.Name = "tsbtnSaveFile";
            this.tsbtnSaveFile.Size = new System.Drawing.Size(46, 36);
            this.tsbtnSaveFile.Text = "Save";
            this.tsbtnSaveFile.Click += new System.EventHandler(this.tsbtnSaveFile_Click);
            // 
            // tsbtnAddTask
            // 
            this.tsbtnAddTask.DisplayStyle = System.Windows.Forms.ToolStripItemDisplayStyle.Image;
            this.tsbtnAddTask.Image = ((System.Drawing.Image)(resources.GetObject("tsbtnAddTask.Image")));
            this.tsbtnAddTask.ImageTransparentColor = System.Drawing.Color.Magenta;
            this.tsbtnAddTask.Name = "tsbtnAddTask";
            this.tsbtnAddTask.Size = new System.Drawing.Size(46, 36);
            this.tsbtnAddTask.Text = "Add Task";
            this.tsbtnAddTask.Click += new System.EventHandler(this.tsbtnAddTask_Click);
            // 
            // tsbtnAddSubTask
            // 
            this.tsbtnAddSubTask.DisplayStyle = System.Windows.Forms.ToolStripItemDisplayStyle.Image;
            this.tsbtnAddSubTask.Image = ((System.Drawing.Image)(resources.GetObject("tsbtnAddSubTask.Image")));
            this.tsbtnAddSubTask.ImageTransparentColor = System.Drawing.Color.Magenta;
            this.tsbtnAddSubTask.Name = "tsbtnAddSubTask";
            this.tsbtnAddSubTask.Size = new System.Drawing.Size(46, 36);
            this.tsbtnAddSubTask.Text = "Add Sub-Task";
            this.tsbtnAddSubTask.Click += new System.EventHandler(this.tsbtnAddSubTask_Click);
            // 
            // tsbtnDeleteTask
            // 
            this.tsbtnDeleteTask.DisplayStyle = System.Windows.Forms.ToolStripItemDisplayStyle.Image;
            this.tsbtnDeleteTask.Image = ((System.Drawing.Image)(resources.GetObject("tsbtnDeleteTask.Image")));
            this.tsbtnDeleteTask.ImageTransparentColor = System.Drawing.Color.Magenta;
            this.tsbtnDeleteTask.Name = "tsbtnDeleteTask";
            this.tsbtnDeleteTask.Size = new System.Drawing.Size(46, 36);
            this.tsbtnDeleteTask.Text = "Delete Task";
            this.tsbtnDeleteTask.Click += new System.EventHandler(this.tsbtnDeleteTask_Click);
            // 
            // tsbtnPromote
            // 
            this.tsbtnPromote.DisplayStyle = System.Windows.Forms.ToolStripItemDisplayStyle.Image;
            this.tsbtnPromote.Image = ((System.Drawing.Image)(resources.GetObject("tsbtnPromote.Image")));
            this.tsbtnPromote.ImageTransparentColor = System.Drawing.Color.Magenta;
            this.tsbtnPromote.Name = "tsbtnPromote";
            this.tsbtnPromote.Size = new System.Drawing.Size(46, 36);
            this.tsbtnPromote.Text = "Promote Task";
            this.tsbtnPromote.Click += new System.EventHandler(this.tsbtnPromote_Click);
            // 
            // tsbtnDemote
            // 
            this.tsbtnDemote.DisplayStyle = System.Windows.Forms.ToolStripItemDisplayStyle.Image;
            this.tsbtnDemote.Image = ((System.Drawing.Image)(resources.GetObject("tsbtnDemote.Image")));
            this.tsbtnDemote.ImageTransparentColor = System.Drawing.Color.Magenta;
            this.tsbtnDemote.Name = "tsbtnDemote";
            this.tsbtnDemote.Size = new System.Drawing.Size(46, 36);
            this.tsbtnDemote.Text = "Demote Task";
            this.tsbtnDemote.Click += new System.EventHandler(this.tsbtnDemote_Click);
            // 
            // statusStrip1
            // 
            this.statusStrip1.ImageScalingSize = new System.Drawing.Size(32, 32);
            this.statusStrip1.Location = new System.Drawing.Point(0, 982);
            this.statusStrip1.Name = "statusStrip1";
            this.statusStrip1.Padding = new System.Windows.Forms.Padding(2, 0, 28, 0);
            this.statusStrip1.Size = new System.Drawing.Size(2048, 22);
            this.statusStrip1.TabIndex = 1;
            this.statusStrip1.Text = "statusStrip1";
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.tabPage1);
            this.tabControl1.Controls.Add(this.tabPage2);
            this.tabControl1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.tabControl1.Location = new System.Drawing.Point(0, 42);
            this.tabControl1.Margin = new System.Windows.Forms.Padding(6);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(2048, 940);
            this.tabControl1.TabIndex = 2;
            // 
            // tabPage1
            // 
            this.tabPage1.Location = new System.Drawing.Point(8, 39);
            this.tabPage1.Margin = new System.Windows.Forms.Padding(6);
            this.tabPage1.Name = "tabPage1";
            this.tabPage1.Padding = new System.Windows.Forms.Padding(6);
            this.tabPage1.Size = new System.Drawing.Size(2032, 893);
            this.tabPage1.TabIndex = 0;
            this.tabPage1.Text = "tabPage1";
            this.tabPage1.UseVisualStyleBackColor = true;
            // 
            // tabPage2
            // 
            this.tabPage2.Location = new System.Drawing.Point(8, 39);
            this.tabPage2.Margin = new System.Windows.Forms.Padding(6);
            this.tabPage2.Name = "tabPage2";
            this.tabPage2.Padding = new System.Windows.Forms.Padding(6);
            this.tabPage2.Size = new System.Drawing.Size(4080, 1717);
            this.tabPage2.TabIndex = 1;
            this.tabPage2.Text = "tabPage2";
            this.tabPage2.UseVisualStyleBackColor = true;
            // 
            // Form1
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(12F, 24F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(2048, 1004);
            this.Controls.Add(this.tabControl1);
            this.Controls.Add(this.statusStrip1);
            this.Controls.Add(this.toolStrip1);
            this.Margin = new System.Windows.Forms.Padding(6);
            this.Name = "Form1";
            this.Text = "Form1";
            this.toolStrip1.ResumeLayout(false);
            this.toolStrip1.PerformLayout();
            this.tabControl1.ResumeLayout(false);
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.ToolStrip toolStrip1;
        private System.Windows.Forms.StatusStrip statusStrip1;
        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage tabPage1;
        private System.Windows.Forms.TabPage tabPage2;
        private System.Windows.Forms.ToolStripButton tsbtnOpenFile;
        private System.Windows.Forms.ToolStripButton tsbtnSaveFile;
        private System.Windows.Forms.ToolStripButton tsbtnAddTask;
        private System.Windows.Forms.ToolStripButton tsbtnAddSubTask;
        private System.Windows.Forms.ToolStripButton tsbtnDeleteTask;
        private System.Windows.Forms.ToolStripButton tsbtnPromote;
        private System.Windows.Forms.ToolStripButton tsbtnDemote;
    }
}

