using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.SqlClient;

using DevExpress.XtraEditors;

using OMS.SQL;
using F_LOGIS_CODE.CommonA;

namespace OMS.Form
{
    public partial class frmBooking_DIM_SI : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable dt_1 = new DataTable();
        DataTable _tbl = new DataTable();
        SqlDataReader dr_1;

        frmBookingInput_SI __frm;

        public frmBooking_DIM_SI(frmBookingInput_SI _frm)
        {
            //=====
            InitializeComponent();
            __frm = _frm;
            //=====
            grd_List.DataSource = CreateTable();
        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("unit", typeof(string));
            _tbl.Columns.Add("horizontal", typeof(string));
            _tbl.Columns.Add("vertical", typeof(string));
            _tbl.Columns.Add("high", typeof(string));
            _tbl.Columns.Add("gw", typeof(string));
            _tbl.Columns.Add("qty", typeof(string));
            _tbl.Columns.Add("cbm", typeof(string));
            _tbl.Columns.Add("vwt", typeof(string));
            _tbl.Columns.Add("gwt", typeof(string));
            
            return _tbl;
        }

        private void frmBooking_DIM_Load(object sender, EventArgs e)
        {
            //=====
            if (lbl_ShipType.Text == "AIR")
            {
                cbo_Unit.Properties.Items.Add("CM");
                cbo_Unit.Properties.Items.Add("MM");
                cbo_Unit.Text = "CM";
            }
            else
            {
                cbo_Unit.Properties.Items.Add("MM");
                cbo_Unit.Properties.Items.Add("CM");
                cbo_Unit.Text = "MM";
            }

            //=====
            dimension_Search();

            //=====
            cbm_Hap();

        }

        private void dimension_Search()
        {
            //=====
            int iRowHandle;

            //=====
            _tbl.Clear();
            grd_List.DataSource = null;
            grd_List.DataSource = _tbl;

            if (txt_B_REF_No.Text.Trim() != "")
            {
                //=====
                dr_1 = f_om_booking_dimension.get_Dimension(txt_B_REF_No.Text);
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        grd_View.AddNewRow();
                        iRowHandle = grd_View.GetRowHandle(grd_View.DataRowCount);

                        grd_View.SetRowCellValue(iRowHandle, "unit", dr_1["unit"].ToString().Trim());
                        grd_View.SetRowCellValue(iRowHandle, "horizontal", dr_1["horizontal"].ToString().Trim());
                        grd_View.SetRowCellValue(iRowHandle, "vertical", dr_1["vertical"].ToString().Trim());
                        grd_View.SetRowCellValue(iRowHandle, "high", dr_1["high"].ToString().Trim());
                        grd_View.SetRowCellValue(iRowHandle, "gw", dr_1["gw"].ToString().Trim());
                        grd_View.SetRowCellValue(iRowHandle, "qty", dr_1["qty"].ToString().Trim());
                        grd_View.SetRowCellValue(iRowHandle, "cbm", dr_1["cbm"].ToString().Trim());
                        grd_View.SetRowCellValue(iRowHandle, "vwt", dr_1["vwt"].ToString().Trim());
                        grd_View.SetRowCellValue(iRowHandle, "gwt", dr_1["gwt"].ToString().Trim());
                    }
                }
                dr_1.Close();
                grd_View.RefreshData();
            }
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void cmd_Insert_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;

            //======
            grd_View.AddNewRow();
            iRowHandle = grd_View.GetRowHandle(grd_View.DataRowCount);
            if (grd_View.IsNewItemRow(iRowHandle))
            {
                //=====
                grd_View.SetRowCellValue(iRowHandle, "unit", txt_Unit.Text.Trim());
                grd_View.SetRowCellValue(iRowHandle, "horizontal", txt_Hori.Text.Trim());
                grd_View.SetRowCellValue(iRowHandle, "vertical", txt_Vert.Text.Trim());
                grd_View.SetRowCellValue(iRowHandle, "high", txt_High.Text.Trim());
                grd_View.SetRowCellValue(iRowHandle, "gw", txt_GW.Text.Trim());
                grd_View.SetRowCellValue(iRowHandle, "qty", txt_QTY.Text.Trim());
                grd_View.SetRowCellValue(iRowHandle, "cbm", txt_CBM.Text.Trim());
                grd_View.SetRowCellValue(iRowHandle, "vwt", txt_V_WT.Text.Trim());
                grd_View.SetRowCellValue(iRowHandle, "gwt", txt_G_WT.Text.Trim());
            }

            grd_View.RefreshData();

            //=====
            cbm_Hap();
            
            //=====
            Application.DoEvents();
            txt_Hori.Text = "";
            txt_Vert.Text = "";
            txt_High.Text = "";
            txt_GW.Text = "";
            txt_QTY.Text = "";
            txt_CBM.Text = "";
            txt_V_WT.Text = "";
            txt_G_WT.Text = "";
            txt_Hori.Focus();
        }

        private void cbm_Hap()
        {
            //=====
            int iQTY_Hap = 0;
            double dCBM_Hap = 0, dVWT_Hap = 0, dGWT_Hap = 0;
            string sCBM, sVWT, sQTY, sGWT;
            
            //=====
            for (int i = 0; i <= grd_View.DataRowCount - 1; i++)
            {
                sQTY = grd_View.GetRowCellValue(i, "qty").ToString();
                sCBM = grd_View.GetRowCellValue(i, "cbm").ToString();
                sVWT = grd_View.GetRowCellValue(i, "vwt").ToString();
                sGWT = grd_View.GetRowCellValue(i, "gwt").ToString();

                if (sQTY != "") iQTY_Hap += int.Parse(sQTY);
                if (sCBM != "") dCBM_Hap += double.Parse(sCBM);
                if (sVWT != "") dVWT_Hap += double.Parse(sVWT);
                if (sGWT != "") dGWT_Hap += double.Parse(sGWT);
            }

            txt_QTY_Hap.Text = iQTY_Hap.ToString();

            dCBM_Hap = Math.Round(dCBM_Hap - 0.0005, 3);
            txt_CBM_Hap.Text = dCBM_Hap.ToString();
            txt_VWT_Hap.Text = dVWT_Hap.ToString();
            txt_GWT_Hap.Text = dGWT_Hap.ToString();
        }

        private void txt_QTY_Leave(object sender, EventArgs e)
        {
            //=====
            double d_Cal_Temp = 0, d_GW_Cal_Temp = 0, d_Hori = 0, d_Vert = 0, d_High = 0, d_GW = 0, d_Qty = 0, d_V_WT = 0;
            
            //=====
            if (txt_Hori.Text.Trim() != "") d_Hori = double.Parse(txt_Hori.Text.Trim());
            if (txt_Vert.Text.Trim() != "") d_Vert = double.Parse(txt_Vert.Text.Trim());
            if (txt_High.Text.Trim() != "") d_High = double.Parse(txt_High.Text.Trim());
            if (txt_GW.Text.Trim() != "") d_GW = double.Parse(txt_GW.Text.Trim());
            if (txt_QTY.Text.Trim() != "") d_Qty = double.Parse(txt_QTY.Text.Trim());

            if(lbl_ShipType.Text == "AIR")
            {
                //===== AIR Dimension mm 를 cm 로 변경
                if (txt_Unit.Text == "MM")
                {
                    d_Hori = (d_Hori * 0.1);
                    d_Vert = (d_Vert * 0.1);
                    d_High = (d_High * 0.1);
                }

                d_Cal_Temp = (d_Hori * d_Vert * d_High) * d_Qty;

                d_V_WT = (d_Cal_Temp / 6000);
                d_Cal_Temp = d_V_WT / 167;

                //=====
                txt_CBM.Text = string.Format("{0:#,##0.##}", d_Cal_Temp);
                txt_V_WT.Text = string.Format("{0:#,##0.##}", d_V_WT);
            }
            else
            {
                //===== SEA Dimension
                if (txt_Unit.Text == "MM")
                {
                    d_Hori = (d_Hori * 0.1);
                    d_Vert = (d_Vert * 0.1);
                    d_High = (d_High * 0.1);
                }
                //if (txt_Unit.Text == "MM")
                //{
                //    d_Hori = (d_Hori * 0.001);
                //    d_Vert = (d_Vert * 0.001);
                //    d_High = (d_High * 0.001);
                //}

                //if (txt_Unit.Text == "CM")
                //{
                //    d_Hori = (d_Hori * 0.01);
                //    d_Vert = (d_Vert * 0.01);
                //    d_High = (d_High * 0.01);
                //}

                d_Cal_Temp = (d_Hori * d_Vert * d_High) * d_Qty;

                d_V_WT = (d_Cal_Temp / 6000);
                d_Cal_Temp = d_V_WT / 167;

                txt_CBM.Text = string.Format("{0:#,##0.###}", d_Cal_Temp);
                txt_V_WT.Text = string.Format("{0:#,##0.##}", d_V_WT);
            }

            if (txt_GW.Text.Trim() != "")
            {
                d_GW_Cal_Temp = d_GW * d_Qty;

                txt_G_WT.Text = string.Format("{0:#,##0.###}", d_GW_Cal_Temp);
            }
        }

        private void txt_Hori_Leave(object sender, EventArgs e)
        {
            //=====
            txt_Unit.Text = cbo_Unit.Text;
            //=====
            if (txt_Hori.Text == "") txt_Hori.Text = "0";
        }

        private void cmd_G_Delete_Click(object sender, EventArgs e)
        {
            //=====
            grd_View.DeleteRow(grd_View.FocusedRowHandle);

            //=====
            cbm_Hap();
        }

        private void txt_Vert_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_Vert.Text == "") txt_Vert.Text = "0";
        }

        private void cbo_Unit_TextChanged(object sender, EventArgs e)
        {
            //=====
            txt_Unit.Text = cbo_Unit.Text;
            txt_Hori.Focus();
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sSeq, sUnit, sHori, sVert, sHigh, sGW, sQty, sCBM, sVWT, sGWT;

            //=====
            if (txt_B_REF_No.Text == "") { XtraMessageBox.Show("not Save...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            if (lbl_Close.Text == "Close") { XtraMessageBox.Show("not Save...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            //if (Common.comVarUserID != lbl_WriteBy.Text && Common.comVarUserID != lbl_OP.Text) { XtraMessageBox.Show("not Save...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }

            //===== 일단은 지우기
            sResult = f_om_booking_dimension.delete_Dimension(txt_B_REF_No.Text);

            //===== 저장
            for (int i = 0; i <= grd_View.DataRowCount - 1; i++)
            {
                sSeq = (i + 1).ToString("00");

                sUnit = grd_View.GetRowCellValue(i, "unit").ToString().Trim();
                sHori = grd_View.GetRowCellValue(i, "horizontal").ToString().Trim();
                sVert = grd_View.GetRowCellValue(i, "vertical").ToString().Trim();
                sHigh = grd_View.GetRowCellValue(i, "high").ToString().Trim();
                sGW = grd_View.GetRowCellValue(i, "gw").ToString().Trim();
                sQty = grd_View.GetRowCellValue(i, "qty").ToString().Trim();
                sCBM = grd_View.GetRowCellValue(i, "cbm").ToString().Trim();
                sVWT = grd_View.GetRowCellValue(i, "vwt").ToString().Trim();
                sGWT = grd_View.GetRowCellValue(i, "gwt").ToString().Trim();

                sResult = f_om_booking_dimension.save_Dimension(txt_B_REF_No.Text, sSeq, sUnit, sHori, sVert, sHigh, sGW, sQty, sCBM, sVWT, sGWT);
            }

            //=====
            dimension_Search();

            //=====
            cbm_Hap();

            //=====
            XtraMessageBox.Show("Save Completed...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult;

            //=====
            if (txt_B_REF_No.Text == "") { XtraMessageBox.Show("not Save...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            if (lbl_Close.Text == "Close") { XtraMessageBox.Show("not Save...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            //if (Common.comVarUserID != lbl_WriteBy.Text && Common.comVarUserID != lbl_OP.Text) { XtraMessageBox.Show("not Save...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }

            //===== 일단은 지우기
            sResult = f_om_booking_dimension.delete_Dimension(txt_B_REF_No.Text);

            //=====
            dimension_Search();

            //=====
            cbm_Hap();
        }

        private void frmBooking_DIM_Activated(object sender, EventArgs e)
        {
            //=====
            this.Size = new System.Drawing.Size(803, 410);
        }

        private void txt_High_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_High.Text == "") txt_High.Text = "0";
        }

        private void frmBooking_DIM_FormClosed(object sender, FormClosedEventArgs e)
        {
            //=====
            __frm.txt_PKG_QTY.Text = "";
            __frm.txt_Dimension.Text = "";
            __frm.txt_C_WT.Text = "";
            __frm.txt_G_WT.Text = "";

            if (lbl_ShipType.Text == "AIR")
            {
                //===== AIR 일 경우
                __frm.txt_PKG_QTY.Text = string.Format("{0:#,##0}", Convert.ToDouble(txt_QTY_Hap.Text));
                __frm.txt_Dimension.Text = string.Format("{0:#,##0.###}", Convert.ToDouble(txt_CBM_Hap.Text));
                __frm.txt_C_WT.Text = string.Format("{0:#,##0.##}", Convert.ToDouble(txt_VWT_Hap.Text));
                __frm.txt_G_WT.Text = string.Format("{0:#,##0.##}", Convert.ToDouble(txt_GWT_Hap.Text));
            }
            else
            {
                //===== SEA 일 경우
                __frm.txt_PKG_QTY.Text = string.Format("{0:#,##0}", Convert.ToDouble(txt_QTY_Hap.Text));
                __frm.txt_Dimension.Text = string.Format("{0:#,##0.###}", Convert.ToDouble(txt_CBM_Hap.Text));
                __frm.txt_C_WT.Text = string.Format("{0:#,##0.##}", Convert.ToDouble(txt_VWT_Hap.Text));
                __frm.txt_G_WT.Text = string.Format("{0:#,##0.##}", Convert.ToDouble(txt_GWT_Hap.Text));
            }
        }

        private void grd_List_Click(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_View.FocusedRowHandle;

            if (rowHandle >= 0)
            {
                if (!grd_View.IsEmpty)
                {
                    txt_Unit.Text = grd_View.GetRowCellValue(rowHandle, "unit").ToString();
                    txt_Hori.Text = grd_View.GetRowCellValue(rowHandle, "horizontal").ToString();
                    txt_Vert.Text = grd_View.GetRowCellValue(rowHandle, "vertical").ToString();
                    txt_High.Text = grd_View.GetRowCellValue(rowHandle, "high").ToString();
                    txt_GW.Text = grd_View.GetRowCellValue(rowHandle, "gw").ToString();
                    txt_QTY.Text = grd_View.GetRowCellValue(rowHandle, "qty").ToString();
                    txt_CBM.Text = grd_View.GetRowCellValue(rowHandle, "cbm").ToString();
                    txt_V_WT.Text = grd_View.GetRowCellValue(rowHandle, "vwt").ToString();
                    txt_G_WT.Text = grd_View.GetRowCellValue(rowHandle, "gwt").ToString();
                }
            }

            Cursor.Current = Cursors.Default;
        }
    }
}