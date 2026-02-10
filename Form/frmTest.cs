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
//using DevExpress.Xpf.Charts;
using DevExpress.XtraCharts;
using DevExpress.XtraEditors.Repository;

using OMS.SQL;

namespace OMS.Form
{
    public partial class frmTest : DevExpress.XtraEditors.XtraForm
    {
        //=====
        public static DataTable dt_1 = new DataTable();

        public frmTest()
        {
            InitializeComponent();
        }

        private void simpleButton1_Click(object sender, EventArgs e)
        {
            //dt_1 = sqlTest.get_Air_Port();

            ////XtraMessageBox.Show("aaaaa");

            //sqlTest.get_Air_Port();

            //gridControl1.DataSource = sqlTest.dt_Test;

            ////=====
            //textEdit2.Text = "";
            //textEdit3.Text = "";

            ////=====
            //if (textEdit1.Text.Trim() != "")
            //{
            //    sqlTest.Get_TA1(textEdit1.Text);

            //    if (sqlTest.dt_Test.Rows.Count > 0)
            //    {
            //        textEdit2.Text = sqlTest.dt_Test.Rows[0]["F2"].ToString();
            //        textEdit3.Text = sqlTest.dt_Test.Rows[0]["F3"].ToString();

            //        gridControl1.DataSource = sqlTest.dt_Test;
            //    }
            //    else
            //    {
            //        XtraMessageBox.Show("Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            //    }
            //}
            //else
            //{
            //    textEdit1.Text = "";

            //    sqlTest.Get_TA1();
            //    gridControl1.DataSource = sqlTest.dt_Test;
            //}
        }

        private void simpleButton4_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void simpleButton3_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = null;

            if (textEdit1.Text.Trim() != "")
            {
                DialogResult dialogResult = XtraMessageBox.Show("Would you like to Insert it...?   ", "[ Insert ]", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (dialogResult == DialogResult.Yes)
                    sResult = sqlTest.Save_TA1(textEdit1.Text.Trim(), textEdit2.Text.Trim(), textEdit3.Text.Trim());

                //=====
                textEdit1.Text = "";
                simpleButton1_Click(null, null);
            }
        }

        private void simpleButton2_Click(object sender, EventArgs e)
        {
            string sResult = null;

            if (textEdit1.Text.Trim() != "")
            {
                DialogResult dialogResult = XtraMessageBox.Show("Would you like to Delete it...?   ", "[ Delete ]", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (dialogResult == DialogResult.Yes)
                    sResult = sqlTest.Delete_TA1 (textEdit1.Text.Trim());

                //=====
                textEdit1.Text = "";
                simpleButton1_Click(null, null);
            }
        }

        private void frmTest_Load(object sender, EventArgs e)
        {

        }


        private void simpleButton5_Click(object sender, EventArgs e)
        {
            //=====
            int iMove_Day;

            //=====
            DataTable _tbl = new DataTable();

            _tbl.Columns.Add("B_REF_NO", typeof(string));
            _tbl.Columns.Add("POD", typeof(string));
            _tbl.Columns.Add("DEP_DATE", typeof(string));
            _tbl.Columns.Add("DEP_WAIT", typeof(Image));
            _tbl.Columns.Add("C1", typeof(Image));
            _tbl.Columns.Add("C2", typeof(Image));
            _tbl.Columns.Add("C3", typeof(Image));
            _tbl.Columns.Add("C4", typeof(Image));
            _tbl.Columns.Add("C5", typeof(Image));
            _tbl.Columns.Add("C6", typeof(Image));
            _tbl.Columns.Add("C7", typeof(Image));
            _tbl.Columns.Add("C8", typeof(Image));
            _tbl.Columns.Add("C9", typeof(Image));
            _tbl.Columns.Add("C10", typeof(Image));
            _tbl.Columns.Add("ARR", typeof(Image));
            _tbl.Columns.Add("ARR_DATE", typeof(string));
            _tbl.Columns.Add("ARR_NAME", typeof(string));

            gridControl1.DataSource = _tbl;


            iMove_Day = iget_Move_Day(textEdit2.Text, textEdit3.Text);

            gridView1.AddNewRow();
            int iRowHandle = gridView1.GetRowHandle(gridView1.DataRowCount);
            if (gridView1.IsNewItemRow(iRowHandle))
            {
                //=====
                gridView1.SetRowCellValue(iRowHandle, gridView1.Columns[0], "FMB00001");
                gridView1.SetRowCellValue(iRowHandle, gridView1.Columns[1], "DEHAM");
                gridView1.SetRowCellValue(iRowHandle, gridView1.Columns[2], textEdit2.Text);

                gridView1.SetRowCellValue(iRowHandle, gridView1.Columns[3 + iMove_Day], Properties.Resources._29);

                gridView1.SetRowCellValue(iRowHandle, gridView1.Columns[15], textEdit3.Text);
                gridView1.SetRowCellValue(iRowHandle, gridView1.Columns[16], "KRPUS");
            }


            //RepositoryItemCheckEdit checkEdit = gridControl1.RepositoryItems.Add("CheckEdit") as RepositoryItemCheckEdit;

            ////checkEdit.PictureChecked = Image.FromFile("..\\..\\read.bmp");
            //checkEdit.PictureChecked = Properties.Resources._23;

            ////checkEdit.PictureUnchecked = Image.FromFile("..\\..\\unread.bmp");
            //checkEdit.PictureChecked = Properties.Resources._23;

            //checkEdit.CheckStyle = DevExpress.XtraEditors.Controls.CheckStyles.UserDefined;

            //DataTable _tbl = new DataTable();
            //_tbl.Columns.Add("A", typeof(Image));
            //_tbl.Columns.Add("B", typeof(string));
            //_tbl.Columns.Add("C", typeof(string));

            

            //gridControl1.DataSource = _tbl;
            //gridView1.Columns["A"].ColumnEdit = new RepositoryItemPictureEdit();

            //gridView1.AddNewRow();
            //int iRowHandle = gridView1.GetRowHandle(gridView1.DataRowCount);

            //gridView1.SetRowCellValue(iRowHandle, gridView1.Columns["A"], Properties.Resources._23);
            
            

        }

        private int iget_Move_Day(string sArg_ETD, string sArg_ETA)
        {
            //=====
            DateTime sETD = new DateTime(1985, 11, 26);
            DateTime sETA = new DateTime(1985, 11, 27);
            DateTime sCurr_Time = new DateTime(1985, 11, 27);

            int iMove_Day;
            int iTotal_Time;
            int iBasis_Time;
            int iOP_Time;
            int iDiff_Time;
            int iDiff_Day;

            string data1 = sArg_ETD;
            string data2 = sArg_ETA;

            TimeSpan result;

            //=====
            sETD = new DateTime(Int32.Parse(data1.Substring(0, 4)), Int32.Parse(data1.Substring(4, 2)), Int32.Parse(data1.Substring(6, 2)));
            sETA = new DateTime(Int32.Parse(data2.Substring(0, 4)), Int32.Parse(data2.Substring(4, 2)), Int32.Parse(data2.Substring(6, 2)));
            sCurr_Time = new DateTime(Int32.Parse(DateTime.Now.ToString("yyyy")), Int32.Parse(DateTime.Now.ToString("MM")), Int32.Parse(DateTime.Now.ToString("dd")));
            result = sETA - sETD;
            iTotal_Time = Int32.Parse(result.TotalHours.ToString());
            iBasis_Time = iTotal_Time / 10;

            result = sCurr_Time - sETD;
            iOP_Time = Int32.Parse(result.TotalHours.ToString());

            iDiff_Time = iTotal_Time - iOP_Time;
            iDiff_Day = iDiff_Time / iBasis_Time;

            if (iOP_Time > 0)
                iMove_Day = 10 - iDiff_Day;
            else
                iMove_Day = 0;

            if (sETA <= sCurr_Time)
                iMove_Day = 11;

            //=====
            return iMove_Day;
        }

        private void popupContainerEdit1_Properties_Popup(object sender, EventArgs e)
        {

        }

        private void popupContainerEdit2_Enter(object sender, EventArgs e)
        {
            popupContainerEdit2.Properties.PopupControl = popupContainerControl1;
        }

    }
}