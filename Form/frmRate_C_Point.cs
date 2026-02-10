using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using DevExpress.XtraEditors;

using DevExpress.XtraGrid.Views.Grid;
using DevExpress.XtraGrid.Views.Grid.ViewInfo;

using System.IO;
using OMS.Form;
using F_LOGIS_CODE.CommonA;
using F_LOGIS_CODE.SQL;
using OMS.SQL;
using F_LOGIS_CODE.Form;

namespace OMS.Form
{
    public partial class frmRate_C_Point : DevExpress.XtraEditors.XtraForm
    {
        //=====
        frmCustomer _frmCustomer = null;

        //=====
        DataTable dt_1 = new DataTable();
        public frmRate_C_Point()
        {
            InitializeComponent();
        }

        private void frmLinerView_Load(object sender, EventArgs e)
        {
            dt_1 = f_co_cust_1.get_Liner_CUST1();
            grd_List.DataSource = dt_1;

            grd_List_View.RefreshData();
        }

        private void cmd_Excel_Download_Click(object sender, EventArgs e)
        {
            //=====
            SaveFileDialog dlg = new SaveFileDialog();
            dlg.Filter = "*.xlsx|*.xlsx";
            dlg.FileName = "RateContactPoint" + DateTime.Now.ToString("_yyyymmdd_hhmmss");
            if (dlg.ShowDialog() == DialogResult.OK)
            {
                grd_List_View.ExportToXlsx(dlg.FileName);
                VerifyFileProduced(dlg.FileName, "Excel");
            }
        }

        private void VerifyFileProduced(string fileName, string TypeFile)
        {
            //=====
            FileInfo fileInfo = new FileInfo(fileName);
            if (fileInfo.Exists)
            {
                MessageBox.Show("Excel File completed...! ", "Data Saved", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                MessageBox.Show("Data Not Saved", "File Not Saved", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            dt_1 = f_co_cust_1.get_Liner_CUST1();
            grd_List.DataSource = dt_1;

            grd_List_View.RefreshData();
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void grd_List_DoubleClick(object sender, EventArgs e)
        {
            string sLiner_ID = "";

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_List_View.FocusedRowHandle;

            if (rowHandle >= 0)
            {
                sLiner_ID = grd_List_View.GetRowCellValue(rowHandle, "cust_id").ToString().Trim();

                //=====
                if (_frmCustomer == null) _frmCustomer = new frmCustomer();
                if (_frmCustomer.IsDisposed == true) _frmCustomer = new frmCustomer();

                if (Properties.Settings.Default.Multi_Window != "Y")
                {
                    if (Common.formIsExist(_frmCustomer.GetType(), frmMain._Main_Frm))
                    {
                        //=====
                        _frmCustomer = new frmCustomer();

                        _frmCustomer.MdiParent = this.MdiParent;
                        _frmCustomer.Show();
                        _frmCustomer.txt_Customer_ID.Text = sLiner_ID;
                        _frmCustomer.cmdSearch_Click(null, null);
                    }
                    else
                    {
                        _frmCustomer.MdiParent = this.MdiParent;
                        _frmCustomer.Show();
                        _frmCustomer.txt_Customer_ID.Text = sLiner_ID;
                        _frmCustomer.cmdSearch_Click(null, null);
                    }
                }
                else
                {
                    frmCustomer frm = new frmCustomer();

                    frm.MdiParent = this.MdiParent;
                    frm.Show();
                    frm.txt_Customer_ID.Text = sLiner_ID;
                    frm.cmdSearch_Click(null, null);
                }
            }

            //=====
            Cursor.Current = Cursors.Default;
        }
    }

    
}