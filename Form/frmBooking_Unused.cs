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
using System.Data.SqlClient;

using OMS.SQL;
using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;

namespace OMS.Form
{
    public partial class frmBooking_Unused : DevExpress.XtraEditors.XtraForm
    {
        //=====
        frmBookingInput_SO _frmBookingInput_SO = null;
        frmBookingInput_SI _frmBookingInput_SI = null;
        frmBookingInput_AO _frmBookingInput_AO = null;
        frmBookingInput _frmBookingInput = null;

        //=====
        DataTable _tbl = new DataTable();        
        DataTable dt_1 = new DataTable();

        public frmBooking_Unused()
        {
            InitializeComponent();

            CreateTable();
        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("b_ref_no", typeof(string));
            _tbl.Columns.Add("booking_dt", typeof(string));           
            _tbl.Columns.Add("cust_id", typeof(string));
            _tbl.Columns.Add("cust_name", typeof(string));
            _tbl.Columns.Add("ship_method", typeof(string));
            _tbl.Columns.Add("ship_type", typeof(string));
            _tbl.Columns.Add("fm_cs_name", typeof(string));          
           
            return _tbl;
        }

        private void pop_FM_CS_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_user.Get_USER_1(" '25', '09' ");
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CS PIC USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void frmBooking_Unused_Load(object sender, EventArgs e)
        {
            dtm_Date1.Text = DateTime.Today.AddDays(-3).ToString("yyyy-MM-dd");
            dtm_Date2.Text = DateTime.Today.ToString("yyyy-MM-dd");

            cbo_io_type.Text = "ALL";
            cbo_SA_type.Text = "ALL";
        }

        private void pop_FM_CS_Enter(object sender, EventArgs e)
        {
            //=====
            pop_FM_CS.Properties.PopupControl = pop_Help1;
        }

        public void pop_FM_CS_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_FM_CS.Text.Trim() == "")
            {
                txt_FM_CS_Name.Text = "";
                return;
            }
            else
            {               

                //=====
                dt_1 = f_co_user.Get_USER(pop_FM_CS.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_FM_CS_Name.Text = dt_1.Rows[0]["USER_KNAME"].ToString();
                    //pop_FM_OP.Focus();
                }
                else
                {
                    XtraMessageBox.Show("C/S Code not found...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txt_FM_CS_Name.Text = "";
                }
                dt_1.Dispose();
            }
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                   
                    case "[ CS PIC USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    
                    default: { break; }
                }
            }
        }

        private void search_Code_Grid_View(string sArg_SQL_Text_1, string sArg_SQL_Text_2, string sArg_SQL_Text_3, string sArg_Key, string sArg_Flag)
        {
            switch (sArg_Flag)
            {
                case "TWO":
                    //=====
                    DataRow[] dr_Imsi_1 = dt_1.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                      sArg_SQL_Text_2 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_1.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_1.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;

                case "THREE":
                    //=====
                    DataRow[] dr_Imsi_2 = dt_1.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                      sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                      sArg_SQL_Text_3 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_2.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_2.CopyToDataTable();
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
                sCode = grd_Help1_View.GetRowCellValue(rowHandle, col_CODE1).ToString();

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

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Size = new Size(0, 0);
            this.Close();
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====         
            pop_FM_CS.ClosePopup();
          
            //=====
            dt_1.Dispose();
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
                grd_Help1_DoubleClick(null, null);
        }

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sB_Ref_No, sBooking_DT, sCust_ID, sCust_Name, sShip_Method, sShip_Type, sCS_Name, sIO_Type, sSA_Type;
            int OMS_Count = 0;

            //=====
            if (dtm_Date1.Text.Trim() == "" || dtm_Date2.Text.Trim() == "")
            {
                XtraMessageBox.Show("Booking Date 가 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }            

            if (cbo_SA_type.Text == "SEA")
            {
                sSA_Type = "S";                
            }
            else if (cbo_SA_type.Text == "AIR")
            {
                sSA_Type = "A";                
            }           
            else
            {
                sSA_Type = "ALL";   
            }

            if (cbo_io_type.Text == "Outbound")
            {
                sIO_Type = "O";
            }
            else if (cbo_io_type.Text == "Inbound")
            {
                sIO_Type = "I";
            }
            else
            {
                sIO_Type = "A";
            }
         
            //=====
            SqlDataReader dr_1 = null;                   

            Cursor.Current = Cursors.WaitCursor;
            _tbl.Clear(); Application.DoEvents();
            grd_List.DataSource = null; Application.DoEvents();          

            dr_1 = f_om_booking.get_Booking_Unused(dtm_Date1.Text.Replace("-", ""), dtm_Date2.Text.Replace("-", ""), sSA_Type, sIO_Type, pop_FM_CS.Text.Trim());
            if (dr_1.HasRows)
            {               
                while (dr_1.Read())
                {                                        
                    sB_Ref_No    = dr_1["b_ref_no"].ToString().Trim();                    
                    sBooking_DT  = Common.convert_8_DateTime(dr_1["booking_dt"].ToString().Trim());
                    sCust_ID     = dr_1["cust_id"].ToString().Trim();
                    sCust_Name   = dr_1["cust_name"].ToString().Trim();
                    
                    sShip_Method = dr_1["ship_method"].ToString().Trim();
                    if (sShip_Method == "S")
                        sShip_Method = "SEA";
                    else
                        sShip_Method = "AIR";

                    sShip_Type   = dr_1["ship_type"].ToString().Trim();                   
                    sCS_Name     = dr_1["fm_cs_name"].ToString().Trim();

                    display_Grid_DataSet(sB_Ref_No, sBooking_DT, sCust_ID, sCust_Name, sShip_Method, sShip_Type, sCS_Name);

                    OMS_Count++;
                }
            }
            dr_1.Close();

            //=====
            grd_List.DataSource = _tbl;
            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();

            grd_List_View.FocusedRowHandle = -1;

            lbl_Search_Count.Text = "[ 조회 건수 :  " + OMS_Count + "  ]";

            Cursor.Current = Cursors.Default; Application.DoEvents();

            //=====
            XtraMessageBox.Show("조회가 완료 되었습니다...!\0\0\0\0\0", "[ Search ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void display_Grid_DataSet(string sArg_B_Ref_No, string sArg_Booking_DT, string sArg_Cust_ID, string sArg_Cust_Name, string sArg_Ship_Metod, string sArg_Ship_Type, string sArg_CS_Name)
        {
            DataRow dt_row = null;

            //=====
            dt_row = _tbl.NewRow();
            dt_row["b_ref_no"] = sArg_B_Ref_No;
            dt_row["booking_dt"] = sArg_Booking_DT;
            dt_row["cust_id"] = sArg_Cust_ID;
            dt_row["cust_name"] = sArg_Cust_Name;
            dt_row["ship_method"] = sArg_Ship_Metod;
            dt_row["ship_type"] = sArg_Ship_Type;
            dt_row["fm_cs_name"] = sArg_CS_Name;
            _tbl.Rows.Add(dt_row);
           
        }

        private void grd_List_View_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sB_REF_No = null;
            string sShip_Method = "", sShip_Type = "", sField_Name;

            int iRowHandle;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            iRowHandle = grd_List_View.FocusedRowHandle;
            sField_Name = grd_List_View.FocusedColumn.FieldName;

            if (iRowHandle >= 0)
            {
                //=====
                sB_REF_No = grd_List_View.GetRowCellValue(iRowHandle, "b_ref_no").ToString();
                sShip_Method = grd_List_View.GetRowCellValue(iRowHandle, "ship_method").ToString();
                sShip_Type = grd_List_View.GetRowCellValue(iRowHandle, "ship_type").ToString();
                if (sField_Name == "b_ref_no")
                {
                    if (sShip_Type == "O")
                    {
                        if (sShip_Method == "SEA")
                        {
                            //===== Multi Window
                            if (_frmBookingInput_SO == null) _frmBookingInput_SO = new frmBookingInput_SO();
                            if (_frmBookingInput_SO.IsDisposed == true) _frmBookingInput_SO = new frmBookingInput_SO();

                            if (Properties.Settings.Default.Multi_Window != "Y")
                            {
                                if (Common.formIsExist(_frmBookingInput_SO.GetType(), frmMain._Main_Frm))
                                {
                                    //=====
                                    _frmBookingInput_SO = new frmBookingInput_SO();
                                    _frmBookingInput_SO.MdiParent = this.MdiParent;
                                    _frmBookingInput_SO.Show();
                                    _frmBookingInput_SO.txt_B_REF_No.Text = sB_REF_No;
                                    _frmBookingInput_SO.cmd_Search_Click(null, null);
                                }
                                else
                                {
                                    _frmBookingInput_SO.MdiParent = this.MdiParent;
                                    _frmBookingInput_SO.Show();
                                    _frmBookingInput_SO.txt_B_REF_No.Text = sB_REF_No;
                                    _frmBookingInput_SO.cmd_Search_Click(null, null);
                                }
                            }
                            else
                            {
                                frmBookingInput_SO frm = new frmBookingInput_SO();
                                frm.MdiParent = this.MdiParent;
                                frm.Show();
                                frm.txt_B_REF_No.Text = sB_REF_No;
                                frm.cmd_Search_Click(null, null);
                            }
                        }
                        else
                        {
                            //===== Multi Window
                            if (_frmBookingInput_AO == null) _frmBookingInput_AO = new frmBookingInput_AO();
                            if (_frmBookingInput_AO.IsDisposed == true) _frmBookingInput_AO = new frmBookingInput_AO();

                            if (Properties.Settings.Default.Multi_Window != "Y")
                            {
                                if (Common.formIsExist(_frmBookingInput_AO.GetType(), frmMain._Main_Frm))
                                {
                                    //=====
                                    _frmBookingInput_AO = new frmBookingInput_AO();
                                    _frmBookingInput_AO.MdiParent = this.MdiParent;
                                    _frmBookingInput_AO.Show();
                                    _frmBookingInput_AO.txt_B_REF_No.Text = sB_REF_No;
                                    _frmBookingInput_AO.cmd_Search_Click(null, null);
                                }
                                else
                                {
                                    _frmBookingInput_AO.MdiParent = this.MdiParent;
                                    _frmBookingInput_AO.Show();
                                    _frmBookingInput_AO.txt_B_REF_No.Text = sB_REF_No;
                                    _frmBookingInput_AO.cmd_Search_Click(null, null);
                                }
                            }
                            else
                            {
                                frmBookingInput_AO frm = new frmBookingInput_AO();
                                frm.MdiParent = this.MdiParent;
                                frm.Show();
                                frm.txt_B_REF_No.Text = sB_REF_No;
                                frm.cmd_Search_Click(null, null);
                            }
                        }
                    }
                    else
                    {
                        if (sShip_Method == "SEA")
                        {
                            //===== Multi Window
                            if (_frmBookingInput_SI == null) _frmBookingInput_SI = new frmBookingInput_SI();
                            if (_frmBookingInput_SI.IsDisposed == true) _frmBookingInput_SI = new frmBookingInput_SI();

                            if (Properties.Settings.Default.Multi_Window != "Y")
                            {
                                if (Common.formIsExist(_frmBookingInput_SI.GetType(), frmMain._Main_Frm))
                                {
                                    //=====
                                    _frmBookingInput_SI = new frmBookingInput_SI();
                                    _frmBookingInput_SI.MdiParent = this.MdiParent;
                                    _frmBookingInput_SI.Show();
                                    _frmBookingInput_SI.txt_B_REF_No.Text = sB_REF_No;
                                    _frmBookingInput_SI.cmd_Search_Click(null, null);
                                }
                                else
                                {
                                    _frmBookingInput_SI.MdiParent = this.MdiParent;
                                    _frmBookingInput_SI.Show();
                                    _frmBookingInput_SI.txt_B_REF_No.Text = sB_REF_No;
                                    _frmBookingInput_SI.cmd_Search_Click(null, null);
                                }
                            }
                            else
                            {
                                frmBookingInput_SI frm = new frmBookingInput_SI();
                                frm.MdiParent = this.MdiParent;
                                frm.Show();
                                frm.txt_B_REF_No.Text = sB_REF_No;
                                frm.cmd_Search_Click(null, null);
                            }
                        }
                        else
                        {
                            //===== Multi Window
                            if (_frmBookingInput == null) _frmBookingInput = new frmBookingInput();
                            if (_frmBookingInput.IsDisposed == true) _frmBookingInput = new frmBookingInput();

                            if (Properties.Settings.Default.Multi_Window != "Y")
                            {
                                if (Common.formIsExist(_frmBookingInput.GetType(), frmMain._Main_Frm))
                                {
                                    //=====
                                    _frmBookingInput = new frmBookingInput();
                                    _frmBookingInput.MdiParent = this.MdiParent;
                                    _frmBookingInput.Show();
                                    _frmBookingInput.txt_B_REF_No.Text = sB_REF_No;
                                    _frmBookingInput.cmd_Search_Click(null, null);
                                }
                                else
                                {
                                    _frmBookingInput.MdiParent = this.MdiParent;
                                    _frmBookingInput.Show();
                                    _frmBookingInput.txt_B_REF_No.Text = sB_REF_No;
                                    _frmBookingInput.cmd_Search_Click(null, null);
                                }
                            }
                            else
                            {
                                frmBookingInput frm = new frmBookingInput();
                                frm.MdiParent = this.MdiParent;
                                frm.Show();
                                frm.txt_B_REF_No.Text = sB_REF_No;
                                frm.cmd_Search_Click(null, null);
                            }
                        }
                    }

                }
            }
        }





    }
}