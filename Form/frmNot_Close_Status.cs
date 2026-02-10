using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Windows.Forms;
using System.Drawing;

using DevExpress.XtraEditors;
using DevExpress.XtraCharts;

using OMS.SQL;
using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;
using F_LOGIS_CODE.Form;

namespace OMS.Form
{
    public partial class frmNot_Close_Status : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable _tbl = new DataTable();
    
        DataTable dt_POPUP = new DataTable();

        public frmNot_Close_Status()
        {
            InitializeComponent();

            //===== 초기화
            CreateTable();
        }

        private DataTable CreateTable()
        {

            //=====
            _tbl.Columns.Add("seq", typeof(string));
            _tbl.Columns.Add("ship_method", typeof(string));
            _tbl.Columns.Add("ship_type", typeof(string));
            _tbl.Columns.Add("b_ref_no", typeof(string));
            _tbl.Columns.Add("cust_name", typeof(string));
            _tbl.Columns.Add("etd", typeof(string));
            _tbl.Columns.Add("eta", typeof(string));          
            _tbl.Columns.Add("fm_cs_id", typeof(string));
            _tbl.Columns.Add("fm_cs_name", typeof(string));
            _tbl.Columns.Add("mbl_no", typeof(string));
            _tbl.Columns.Add("hbl_no", typeof(string));
                        
            return _tbl;
        }

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            int iSeq = 0, iTotal_Seq = 0; ;
            string sShip_Method, sShip_Type, sB_Ref_No, sCust_Name, sETD, sETA, sFM_CS_ID, sFM_CS_Name, sMbl_No, sHbl_No;

            //=====
            SqlDataReader dr_1;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            _tbl.Clear(); Application.DoEvents();
            grd_List.DataSource = null; Application.DoEvents();
           
            dr_1 = f_om_booking.get_Booking_CS_ID(pop_FM_CS.Text.Trim(), "S", "O");
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    iSeq++;
                    iTotal_Seq++;
                    sShip_Method = "Ocean Freight";
                    sShip_Type = "Outbound";
                    sB_Ref_No = dr_1["b_ref_no"].ToString().Trim();
                    sCust_Name = dr_1["cust_name"].ToString().Trim();
                    sETD = Common.convert_8_DateTime(dr_1["port_1_etd"].ToString().Trim());
                    sETA = Common.convert_8_DateTime(dr_1["port_1_eta"].ToString().Trim());
                    sFM_CS_ID = dr_1["fm_cs_id"].ToString().Trim();
                    sFM_CS_Name = dr_1["fm_cs_name"].ToString().Trim();
                    sMbl_No = dr_1["mbl_no"].ToString().Trim();
                    sHbl_No = dr_1["hbl_no"].ToString().Trim();

                    display_Grid_DataSet(iSeq.ToString(), sShip_Method, sShip_Type, sB_Ref_No, sCust_Name, sETD, sETA, sFM_CS_ID, sFM_CS_Name, sMbl_No, sHbl_No);
                   
                    Application.DoEvents();
                }
            }
            dr_1.Close();
            if (iSeq != 0)
                display_Grid_DataSet("", "해상 수출 수량", iSeq.ToString(), "", "", "", "", "", "", "", "");

            iSeq = 0;

            dr_1 = f_om_booking.get_Booking_CS_ID(pop_FM_CS.Text.Trim(), "S", "I");
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    iSeq++;
                    iTotal_Seq++;
                    sShip_Method = "Ocean Freight";
                    sShip_Type = "Inbound";
                    sB_Ref_No = dr_1["b_ref_no"].ToString().Trim();
                    sCust_Name = dr_1["cust_name"].ToString().Trim();
                    sETD = Common.convert_8_DateTime(dr_1["port_1_etd"].ToString().Trim());
                    sETA = Common.convert_8_DateTime(dr_1["port_1_eta"].ToString().Trim());
                    sFM_CS_ID = dr_1["fm_cs_id"].ToString().Trim();
                    sFM_CS_Name = dr_1["fm_cs_name"].ToString().Trim();
                    sMbl_No = dr_1["mbl_no"].ToString().Trim();
                    sHbl_No = dr_1["hbl_no"].ToString().Trim();

                    display_Grid_DataSet(iSeq.ToString(), sShip_Method, sShip_Type, sB_Ref_No, sCust_Name, sETD, sETA, sFM_CS_ID, sFM_CS_Name, sMbl_No, sHbl_No);

                    Application.DoEvents();
                }
            }
            dr_1.Close();

            if (iSeq != 0)
                display_Grid_DataSet("", "해상 수입 수량", iSeq.ToString(), "", "", "", "", "", "", "", "");

            iSeq = 0;

            dr_1 = f_om_booking.get_Booking_CS_ID(pop_FM_CS.Text.Trim(), "A", "O");
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    iSeq++;
                    iTotal_Seq++;
                    sShip_Method = "Air Freight";
                    sShip_Type = "Outbound";
                    sB_Ref_No = dr_1["b_ref_no"].ToString().Trim();
                    sCust_Name = dr_1["cust_name"].ToString().Trim();
                    sETD = Common.convert_8_DateTime(dr_1["port_1_etd"].ToString().Trim());
                    sETA = Common.convert_8_DateTime(dr_1["port_1_eta"].ToString().Trim());
                    sFM_CS_ID = dr_1["fm_cs_id"].ToString().Trim();
                    sFM_CS_Name = dr_1["fm_cs_name"].ToString().Trim();
                    sMbl_No = dr_1["mbl_no"].ToString().Trim();
                    sHbl_No = dr_1["hbl_no"].ToString().Trim();

                    display_Grid_DataSet(iSeq.ToString(), sShip_Method, sShip_Type, sB_Ref_No, sCust_Name, sETD, sETA, sFM_CS_ID, sFM_CS_Name, sMbl_No, sHbl_No);

                    Application.DoEvents();
                }
            }
            dr_1.Close();

            if (iSeq != 0)
                display_Grid_DataSet("", "항공 수출 수량", iSeq.ToString(), "", "", "", "", "", "", "", "");
           
            iSeq = 0;

            dr_1 = f_om_booking.get_Booking_CS_ID(pop_FM_CS.Text.Trim(), "A", "I");
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    iSeq++;
                    iTotal_Seq++;
                    sShip_Method = "Air Freight";
                    sShip_Type = "Inbound";
                    sB_Ref_No = dr_1["b_ref_no"].ToString().Trim();
                    sCust_Name = dr_1["cust_name"].ToString().Trim();
                    sETD = Common.convert_8_DateTime(dr_1["port_1_etd"].ToString().Trim());
                    sETA = Common.convert_8_DateTime(dr_1["port_1_eta"].ToString().Trim());
                    sFM_CS_ID = dr_1["fm_cs_id"].ToString().Trim();
                    sFM_CS_Name = dr_1["fm_cs_name"].ToString().Trim();
                    sMbl_No = dr_1["mbl_no"].ToString().Trim();
                    sHbl_No = dr_1["hbl_no"].ToString().Trim();

                    display_Grid_DataSet(iSeq.ToString(), sShip_Method, sShip_Type, sB_Ref_No, sCust_Name, sETD, sETA, sFM_CS_ID, sFM_CS_Name, sMbl_No, sHbl_No);

                    Application.DoEvents();
                }
            }
            dr_1.Close();

            if (iSeq != 0)
                display_Grid_DataSet("", "항공 수입 수량", iSeq.ToString(), "" , "", "", "", "", "", "", "");

            if (iTotal_Seq != 0)
                display_Grid_DataSet("", "전체 수량", iTotal_Seq.ToString(), "", "", "", "", "", "", "", "");

            grd_List.DataSource = _tbl;
            banded_grd_View.RefreshData();
            grd_List.RefreshDataSource();        
           
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }


     
        private void display_Grid_DataSet(string sArg_Seq, string sArg_Ship_Method, string sArg_Ship_Type, string sArg_B_Ref_No, string sArg_Cust_Name, string sArg_ETD, string sArg_ETA, 
                                          string sArg_FM_CS_ID, string sArg_FM_CS_Name, string sArg_bl_No, string sArg_Hbl_No)
        {
            //=====
            DataRow dt_row = null;
       
            //=====
            dt_row = _tbl.NewRow();
            dt_row["seq"] = sArg_Seq;
            dt_row["ship_method"] = sArg_Ship_Method;
            dt_row["ship_type"] = sArg_Ship_Type;
            dt_row["b_ref_no"] = sArg_B_Ref_No;
            dt_row["cust_name"] = sArg_Cust_Name;
            dt_row["etd"] = sArg_ETD;
            dt_row["eta"] = sArg_ETA;
            dt_row["fm_cs_id"] = sArg_FM_CS_ID;
            dt_row["fm_cs_name"] = sArg_FM_CS_Name;
            dt_row["mbl_no"] = sArg_bl_No;
            dt_row["hbl_no"] = sArg_Hbl_No;
           
                                                   
            _tbl.Rows.Add(dt_row);
        }

        private void frmLiquidation_Status_Load(object sender, EventArgs e)
        {
            //cmd_Search_Click(null, null);
            pop_FM_CS_Leave(null, null);
        }       

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void banded_grd_View_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            string sShip_Metohd;

            sShip_Metohd = banded_grd_View.GetRowCellDisplayText(e.RowHandle, "ship_method");

            if (sShip_Metohd == "항공 수입 수량" || sShip_Metohd == "항공 수출 수량" ||sShip_Metohd == "해상 수입 수량" ||sShip_Metohd == "해상 수출 수량")
            {
                e.Appearance.BackColor = Color.LightSeaGreen;
            }

            if (sShip_Metohd == "전체 수량" )
            {
                e.Appearance.BackColor = Color.LightCoral;
            }
                      
        }

        private void banded_grd_View_DoubleClick(object sender, EventArgs e)
        {
            string sField_Name, sB_Ref_No;
            int iColumn, iRowHandle;

            sField_Name = banded_grd_View.FocusedColumn.FieldName;

            iRowHandle = banded_grd_View.FocusedRowHandle;

            iColumn = banded_grd_View.FocusedColumn.ColumnHandle;

            if(sField_Name == "b_ref_no")
                if (iRowHandle >= 0)
                {
                    //=====
                    if (banded_grd_View.GetRowCellValue(iRowHandle, "ship_type").ToString() == "" || banded_grd_View.GetRowCellValue(iRowHandle, "ship_method").ToString() == "")
                        return;

                    Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

                    sB_Ref_No = banded_grd_View.GetRowCellValue(iRowHandle, "b_ref_no").ToString().Trim();

                    if (banded_grd_View.GetRowCellValue(iRowHandle, "ship_type").ToString() == "Inbound" && banded_grd_View.GetRowCellValue(iRowHandle, "ship_method").ToString() == "Ocean Freight")
                    {
                        //=====
                        if (frmMain._frmBookingInput_SI == null) frmMain._frmBookingInput_SI = new frmBookingInput_SI();
                        if (frmMain._frmBookingInput_SI.IsDisposed == true) frmMain._frmBookingInput_SI = new frmBookingInput_SI();

                        if (Properties.Settings.Default.Multi_Window != "Y")
                        {
                            if (Common.formIsExist(frmMain._frmBookingInput_SI.GetType(), frmMain._Main_Frm))
                            {
                                //=====
                                frmMain._frmBookingInput_SI = new frmBookingInput_SI();
                                frmMain._frmBookingInput_SI.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput_SI.txt_B_REF_No.Text = sB_Ref_No;
                                frmMain._frmBookingInput_SI.Show();
                                frmMain._frmBookingInput_SI.cmd_Search_Click(null, null);
                            }
                            else
                            {
                                frmMain._frmBookingInput_SI.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput_SI.txt_B_REF_No.Text = sB_Ref_No;
                                frmMain._frmBookingInput_SI.Show();
                                frmMain._frmBookingInput_SI.cmd_Search_Click(null, null);
                            }
                        }
                        else
                        {
                            //=====
                            frmBookingInput_SI _frm = new frmBookingInput_SI();
                            _frm.MdiParent = this.MdiParent;
                            _frm.txt_B_REF_No.Text = sB_Ref_No;
                            _frm.Show();
                            _frm.cmd_Search_Click(null, null);
                        }
                    }

                    if (banded_grd_View.GetRowCellValue(iRowHandle, "ship_type").ToString() == "Inbound" && banded_grd_View.GetRowCellValue(iRowHandle, "ship_method").ToString() == "Air Freight")
                    {
                        //=====
                        if (frmMain._frmBookingInput == null) frmMain._frmBookingInput = new frmBookingInput();
                        if (frmMain._frmBookingInput.IsDisposed == true) frmMain._frmBookingInput = new frmBookingInput();

                        if (Properties.Settings.Default.Multi_Window != "Y")
                        {
                            if (Common.formIsExist(frmMain._frmBookingInput.GetType(), frmMain._Main_Frm))
                            {
                                //=====
                                frmMain._frmBookingInput = new frmBookingInput();
                                frmMain._frmBookingInput.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput.txt_B_REF_No.Text = sB_Ref_No;
                                frmMain._frmBookingInput.Show();
                                frmMain._frmBookingInput.cmd_Search_Click(null, null);
                            }
                            else
                            {
                                //=====
                                frmMain._frmBookingInput.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput.txt_B_REF_No.Text = sB_Ref_No;
                                frmMain._frmBookingInput.Show();
                                frmMain._frmBookingInput.cmd_Search_Click(null, null);
                            }
                        }
                        else
                        {
                            //=====
                            frmBookingInput _frm = new frmBookingInput();
                            _frm.MdiParent = this.MdiParent;
                            _frm.txt_B_REF_No.Text = sB_Ref_No;
                            _frm.Show();
                            _frm.cmd_Search_Click(null, null);
                        }
                    }

                    if (banded_grd_View.GetRowCellValue(iRowHandle, "ship_type").ToString() == "Outbound" && banded_grd_View.GetRowCellValue(iRowHandle, "ship_method").ToString() == "Ocean Freight")
                    {
                        //=====
                        if (frmMain._frmBookingInput_SO == null) frmMain._frmBookingInput_SO = new frmBookingInput_SO();
                        if (frmMain._frmBookingInput_SO.IsDisposed == true) frmMain._frmBookingInput_SO = new frmBookingInput_SO();

                        if (Properties.Settings.Default.Multi_Window != "Y")
                        {
                            if (Common.formIsExist(frmMain._frmBookingInput_SO.GetType(), frmMain._Main_Frm))
                            {
                                //=====
                                frmMain._frmBookingInput_SO = new frmBookingInput_SO();
                                frmMain._frmBookingInput_SO.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput_SO.txt_B_REF_No.Text = sB_Ref_No;
                                frmMain._frmBookingInput_SO.Show();
                                frmMain._frmBookingInput_SO.cmd_Search_Click(null, null);
                            }
                            else
                            {
                                frmMain._frmBookingInput_SO.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput_SO.txt_B_REF_No.Text = sB_Ref_No;
                                frmMain._frmBookingInput_SO.Show();
                                frmMain._frmBookingInput_SO.cmd_Search_Click(null, null);
                            }
                        }
                        else
                        {
                            //=====
                            frmBookingInput_SO _frm = new frmBookingInput_SO();
                            _frm.MdiParent = this.MdiParent;
                            _frm.txt_B_REF_No.Text = sB_Ref_No;
                            _frm.Show();
                            _frm.cmd_Search_Click(null, null);
                        }
                    }

                    if (banded_grd_View.GetRowCellValue(iRowHandle, "ship_type").ToString() == "Outbound" && banded_grd_View.GetRowCellValue(iRowHandle, "ship_method").ToString() == "Air Freight")
                    {
                        //=====
                        if (frmMain._frmBookingInput_AO == null) frmMain._frmBookingInput_AO = new frmBookingInput_AO();
                        if (frmMain._frmBookingInput_AO.IsDisposed == true) frmMain._frmBookingInput_AO = new frmBookingInput_AO();

                        if (Properties.Settings.Default.Multi_Window != "Y")
                        {
                            if (Common.formIsExist(frmMain._frmBookingInput_AO.GetType(), frmMain._Main_Frm))
                            {
                                //=====
                                frmMain._frmBookingInput_AO = new frmBookingInput_AO();
                                frmMain._frmBookingInput_AO.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput_AO.txt_B_REF_No.Text = sB_Ref_No;
                                frmMain._frmBookingInput_AO.Show();
                                frmMain._frmBookingInput_AO.cmd_Search_Click(null, null);
                            }
                            else
                            {
                                //=====
                                frmMain._frmBookingInput_AO.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput_AO.txt_B_REF_No.Text = sB_Ref_No;
                                frmMain._frmBookingInput_AO.Show();
                                frmMain._frmBookingInput_AO.cmd_Search_Click(null, null);
                            }
                        }
                        else
                        {
                            //=====
                            frmBookingInput_AO _frm = new frmBookingInput_AO();
                            _frm.MdiParent = this.MdiParent;
                            _frm.txt_B_REF_No.Text = sB_Ref_No;
                            _frm.Show();
                            _frm.cmd_Search_Click(null, null);
                        }
                    }

                    Cursor.Current = Cursors.Default; Application.DoEvents();

                }
        }

        private void pop_FM_CS_Enter(object sender, EventArgs e)
        {
            //=====
            pop_FM_CS.Properties.PopupControl = pop_Help1;
        }

        private void pop_FM_CS_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_FM_CS.Text.Trim() == "") { txt_FM_CS_Name.Text = ""; return; }

            //=====
            dt_POPUP = f_co_user.Get_USER(pop_FM_CS.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_FM_CS_Name.Text = dt_POPUP.Rows[0]["USER_KNAME"].ToString();
                //pop_FR_Code.Focus();
            }
            else
            {
                XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_FM_CS.Text = "";
                txt_FM_CS_Name.Text = "";
                //pop_FM_CS.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_FM_CS_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_user.Get_USER_JobProcess();
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ CS PIC USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ CS PIC USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", "", txt_DESC.Text.Trim(), "THREE"); break; }
                   
                    default: { break; }
                }
            }

            if (e.KeyCode == Keys.Down)
            {
                grd_Help1_View.Focus();
            }
        }

        private void search_Code_Grid_View(string sArg_SQL_Text_1, string sArg_SQL_Text_2, string sArg_SQL_Text_3, string sArg_SQL_Text_4,
                                          string sArg_Key, string sArg_Flag)
        {
            switch (sArg_Flag)
            {
                case "TWO":
                    //=====
                    DataRow[] dr_Imsi_1 = dt_POPUP.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_2 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_1.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_1.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;

                case "THREE":
                    //=====
                    DataRow[] dr_Imsi_2 = dt_POPUP.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_3 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_2.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_2.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;

                case "FOUR":
                    //=====
                    DataRow[] dr_Imsi_3 = dt_POPUP.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_3 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_4 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_3.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_3.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;
            }
        }

        private void grd_Help1_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sCode = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_Help1_View.FocusedRowHandle;
            if (rowHandle >= 0)
                sCode = grd_Help1_View.GetRowCellValue(rowHandle, col_CODE1).ToString().Trim();

            //=====
            switch (lbl_Title.Text.Trim())
            {
                case "[ CS PIC USER CODE ]": { pop_FM_CS.Text = sCode; break; }               
                default: { break; }
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_Help1.OwnerEdit.ClosePopup();
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                grd_Help1_DoubleClick(null, null);
        }

        private void cmd_Make_Excel_Click(object sender, EventArgs e)
        {
            //=====
            SaveFileDialog dlg = new SaveFileDialog();
            dlg.Filter = "*.xlsx|";
            dlg.FileName = "Close_Wait_Status" + Common.comVarUserDate;
            if (dlg.ShowDialog() == DialogResult.OK)
            {
                banded_grd_View.ExportToXlsx(dlg.FileName + ".xlsx");
                Application.DoEvents();
                XtraMessageBox.Show("Excel File has been created.", "[ Create ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
       

    }
}