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
using OMS.SQL;
using F_LOGIS_CODE.CommonA;

namespace OMS.Form
{
    public partial class frmQuotation_Search_View : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable dt_Search = new DataTable();
        frmQuotation_Input _frm_Desc;

        public frmQuotation_Search_View(frmQuotation_Input _frm_Src)
        {
            InitializeComponent();

            _frm_Desc = _frm_Src;

            dt_Search = f_sl_quo_main.get_Quo_Main();

            grd_List.DataSource = dt_Search;
        }

        private void Grid_Clear()
        {
            dt_Search.Clear();
            grd_List.DataSource = null;
            grd_List.DataSource = dt_Search;
        }

        private void cmdSearch_1_Click(object sender, EventArgs e)
        {
            //=====
            search_Code_Grid_View("CUST_ID LIKE", "CUST_NAME LIKE", "POL_NAME LIKE", "POD_NAME LIKE", txt_Search.Text.Trim());
        }

        private void search_Code_Grid_View(string sArg_SQL_Text_1, string sArg_SQL_Text_2, string sArg_SQL_Text_3, string sArg_SQL_Text_4, string sArg_Key)
        {
            //=====
            DataRow[] dr_Imsi = dt_Search.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                   sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                   sArg_SQL_Text_3 + " '%" + sArg_Key + "%' " + " OR " +
                                                   sArg_SQL_Text_4 + " '%" + sArg_Key + "%' ");

            if (dr_Imsi.Length > 0)
            {
                DataTable dt_Imsi = dr_Imsi.CopyToDataTable();
                grd_List.DataSource = dt_Imsi;
            }
            else
            {
                XtraMessageBox.Show("Data not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                Grid_Clear(); Application.DoEvents();
                dt_Search = f_sl_quo_main.get_Quo_Main();
            }
        }

        private void grd_List_View_DoubleClick(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            iRowHandle = grd_List_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                if (!grd_List_View.IsEmpty)
                {
                    _frm_Desc.txt_Quotation_No.Text = grd_List_View.GetRowCellValue(iRowHandle, "quo_no").ToString().Trim();

                    _frm_Desc.cmd_Search_Click(null, null);
                }
            }

            //=====
            this.Close();
        }

        private void txt_Search_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                cmdSearch_1_Click(null, null);
            }
        }

        private void cmdExit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void frmQuotation_Search_View_Load(object sender, EventArgs e)
        {
            //=====
            this.Size = new Size(1047, 718);
        }

        private void grd_List_View_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                grd_List_View_DoubleClick(null, null);
            }
        }

        private void grd_List_View_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            //=====
            string sTemp = "";

            switch (e.Column.FieldName)
            {
                case "ship_method":
                    sTemp = e.DisplayText.Trim();
                    switch (sTemp)
                    {
                        case "OE": e.DisplayText = "Ocean Export"; break;
                        case "OI": e.DisplayText = "Ocean Import"; break;
                        case "AE": e.DisplayText = "Air Export"; break;
                        case "AI": e.DisplayText = "Air Import"; break;
                        case "TT": e.DisplayText = "Triangle"; break;
                        case "NN": e.DisplayText = "NONE"; break;
                    }
                    break;

                case "sales_type":
                    sTemp = e.DisplayText.Trim();
                    switch (sTemp)
                    {
                        case "S": e.DisplayText = "SALES"; break;
                        case "O": e.DisplayText = "NOMI"; break;
                        case "F": e.DisplayText = "FREE"; break;
                        case "L": e.DisplayText = "LEAD"; break;
                        case "N": e.DisplayText = "NONE"; break;
                    }
                    break;

                case "cargo_type":
                    sTemp = e.DisplayText.Trim();
                    switch (sTemp)
                    {
                        case "F": e.DisplayText = "FCL"; break;
                        case "L": e.DisplayText = "LCL"; break;
                    }
                    break;

                case "validate":
                    sTemp = e.DisplayText.Trim();
                    if (sTemp.Length == 8)
                    {
                        e.DisplayText = Common.convert_8_DateTime(sTemp);
                    }
                    break;
            }
        }

     
    }
}