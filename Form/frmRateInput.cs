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

using F_LOGIS_CODE.CommonA;
using F_LOGIS_CODE.SQL;

using OMS.SQL;
namespace OMS.Form
{
    public partial class frmRateInput : DevExpress.XtraEditors.XtraForm
    {
        DataTable dt_1 = new DataTable();
        DataTable dt_2 = new DataTable();
        DataTable dt_3 = new DataTable();
        DataTable dt_4 = new DataTable();

        public frmRateInput()
        {
            InitializeComponent();
        }

        private void cmdExit_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void cmdInput_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = null;

            //=====
            string sRate_Number = null, sRate_Num_Temp = null;
            string sInput_DT = null;
            string sExp_Start_DT = null, sExp_End_DT = null, sExp_End_DT2;
            string sRad_NTR_TYPE = null;

            string sCnt_20FT = null, sCnt_40FT = null, sCnt_40HC = null;

            //=====
            sInput_DT = DT_Input_Date.Text.Replace("-", "").Replace("_", "");
            sExp_Start_DT = DT_Exp_Start.Text.Replace("-", "").Replace("_", "");
            sExp_End_DT = DT_Exp_End.Text.Replace("-", "").Replace("_", "");
            sExp_End_DT2 = DT_Exp_End2.Text.Replace("-", "").Replace("_", "");

            //=====
            sCnt_20FT = txt_Cnt_20FT.Text.Replace(",", "");
            sCnt_40FT = txt_Cnt_40FT.Text.Replace(",", "");
            sCnt_40HC = txt_Cnt_40HC.Text.Replace(",", "");

            if (rad_DRY.Checked == true)
                sRad_NTR_TYPE = "R";
            else if (rad_RF.Checked == true)
                sRad_NTR_TYPE = "G";

            if (txt_Rate_Number.Text.Trim() == "")
            {
                if (rad_FCL.Checked == true)
                {
                    if (pop_POL_ID.Text == "") { XtraMessageBox.Show("You have to Insert POL ID ...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop); }
                    else if (txt_POL_Name.Text == "") { XtraMessageBox.Show("You have to Insert POL Name ...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);  }
                    else if (pop_POD_ID.Text == "") { XtraMessageBox.Show("You have to Insert POD ID ...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);  }
                    else
                    {
                        //=====
                        sRate_Number = f_co_set_no.getSetNo_1("RATE");

                        //=====
                        sResult = f_om_rate.save_Rate_FCL(sRate_Number, pop_POL_ID.Text.Trim().Replace("'", "`"),
                                                          txt_POL_Name.Text.Trim().Replace("'", "`"),         pop_POD_ID.Text.Trim().Replace("'", "`"),
                                                          txt_POD_Name.Text.Trim().Replace("'", "`"),         pop_Liner.Text.Trim().Replace("'", "`"),
                                                          txt_Liner_Name.Text.Trim().Replace("'", "`"),       pop_SalesMan_ID.Text.Trim().Replace("'", "`"),
                                                          txt_SalesMan_Name.Text.Trim().Replace("'", "`"),    Common.comVarUserDate, pop_Partner.Text.Trim().Replace("'", "`"),
                                                          txt_Partner_Name.Text.Trim().Replace("'", "`"),     sCnt_20FT, sCnt_40FT,
                                                          sCnt_40HC, sRad_NTR_TYPE, sExp_Start_DT, sExp_End_DT, mem_Remarks.Text.Trim().Replace("'", "`"),
                                                          txt_Area_ID.Text.Trim(), txt_Area_Name.Text.Trim(), txt_Country_ID.Text.Trim(), 
                                                          txt_Country_Name.Text.Trim(),                       txt_SC_Num.Text.Trim());

                        txt_Rate_Number.Text = sRate_Number;
                        
                        Rate_Search_FCL(sRate_Number);
                        Application.DoEvents();
                        //=====
                        XtraMessageBox.Show("Save Completed...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }


                }
                else if (rad_LCL.Checked == true)
                {
                    //=====
                    if (pop_POL2.Text == "") { XtraMessageBox.Show(" You have to Insert POL ID ...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop); }
                    else if (txt_POL_Name2.Text == "") { XtraMessageBox.Show(" You have to Insert POL Name Please Key Press Enter POL ID...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop); }
                    else if (pop_POD2.Text == "") { XtraMessageBox.Show(" You have to Insert POD ID ...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop); }
                    else if (txt_POD_Name2.Text == "") { XtraMessageBox.Show(" You have to Insert POD Name Please Key Press Enter POD ID ...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop); }
                    else
                    {
                        //=====
                        sRate_Number = f_co_set_no.getSetNo_1("RATE");

                        sResult = f_om_rate.save_Rate_LCL(sRate_Number, pop_POL2.Text.Trim().Replace("'", "`"),
                                                          txt_POL_Name2.Text.Trim().Replace("'", "`"), pop_POD2.Text.Trim().Replace("'", "`"),
                                                          txt_POD_Name2.Text.Trim().Replace("'", "`"), pop_Console.Text.Trim().Replace("'", "`"),
                                                          txt_Console_Name.Text.Trim().Replace("'", "`"), pop_LCL_Partner.Text.Trim().Replace("'", "`"),
                                                          txt_LCL_Partner_Name.Text.Trim().Replace("'", "`"), txt_Fright_Charge.Text.Trim(),
                                                          pop_Inland_Port.Text.Trim().Replace("'", "`"), txt_Inland_Port_Name.Text.Trim().Replace("'", "`"), pop_Inland.Text.Trim().Replace("'", "`"),
                                                          txt_Inland_Name.Text.Trim().Replace("'", "`"), txt_Inland_Charge.Text.Trim(), sExp_End_DT2, mem_Remarks2.Text.Trim().Replace("'", "`"),
                                                          txt_Area_ID2.Text.Trim(), txt_Area_Name2.Text.Trim(), txt_Country_ID2.Text.Trim(), txt_Country_Name2.Text.Trim());
                        
                        txt_Rate_Number.Text = sRate_Number;
                        
                        Rate_Search_LCL(sRate_Number);
                        Application.DoEvents();
                        //=====
                        XtraMessageBox.Show("Save Completed...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }

                }
            }
            else
            {

                if (rad_FCL.Checked == true)
                {
                    sRate_Num_Temp = txt_Rate_Number.Text.Trim();

                    if (f_om_rate.check_Data(sRate_Num_Temp, "FCL") == "Y")
                    {
                        sInput_DT = DT_Input_Date.Text.Replace("-", "");
                        //===== Update
                        DialogResult sYesNo = XtraMessageBox.Show("Would you like to up-date...?   ", "[ Up-Date ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                        if (sYesNo.ToString() == "Cancel")
                            return;

                        //===== 일단은 Delete
                        sResult = f_om_rate.delete_Rate(txt_Rate_Number.Text.Trim(), "FCL");
                        //===== 다시 저장 Save
                        sResult = f_om_rate.save_Rate_FCL(sRate_Num_Temp, pop_POL_ID.Text.Trim().Replace("'", "`"),
                                                          txt_POL_Name.Text.Trim().Replace("'", "`"), pop_POD_ID.Text.Trim().Replace("'", "`"),
                                                          txt_POD_Name.Text.Trim().Replace("'", "`"), pop_Liner.Text.Trim().Replace("'", "`"),
                                                          txt_Liner_Name.Text.Trim().Replace("'", "`"), pop_SalesMan_ID.Text.Trim().Replace("'", "`"),
                                                          txt_SalesMan_Name.Text.Trim().Replace("'", "`"), sInput_DT, pop_Partner.Text.Trim().Replace("'", "`"),
                                                          txt_Partner_Name.Text.Trim().Replace("'", "`"), sCnt_20FT, sCnt_40FT,
                                                          sCnt_40HC, sRad_NTR_TYPE, sExp_Start_DT, sExp_End_DT, mem_Remarks.Text.Trim().Replace("'", "`"),
                                                          txt_Area_ID.Text.Trim(), txt_Area_Name.Text.Trim(), txt_Country_ID.Text.Trim(),
                                                          txt_Country_Name.Text.Trim(), txt_SC_Num.Text.Trim());

                        //=====
                        txt_Rate_Number.Text = sRate_Num_Temp;
                        
                        Rate_Search_FCL(sRate_Num_Temp);
                        Application.DoEvents();

                        //=====
                        XtraMessageBox.Show("Up-Date Completed...!   ", "[ Up-Date ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        //===== Booking Data 가 존재하지 않음.  새로 생성
                        XtraMessageBox.Show("Rate data not found.  New Data... Would you like to add the information...?   ", "[ New Data ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        //===== Form Clear
                        form_Clear_FCL();

                        txt_Rate_Number.Text = "";
                        //pop_POL_ID.Focus();
                    }
                }
                else if (rad_LCL.Checked == true)
                {
                    sRate_Num_Temp = txt_Rate_Number.Text.Trim();
                    if (f_om_rate.check_Data(sRate_Num_Temp, "LCL") == "Y")
                    {

                        //===== Update
                        DialogResult sYesNo = XtraMessageBox.Show("Would you like to up-date...?   ", "[ Up-Date ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                        if (sYesNo.ToString() == "Cancel")
                            return;
                        //===== 일단은 Delete
                        sResult = f_om_rate.delete_Rate(txt_Rate_Number.Text.Trim(), "LCL");
                        //===== 다시 저장 Save
                        sResult = f_om_rate.save_Rate_LCL(sRate_Num_Temp, pop_POL2.Text.Trim().Replace("'", "`"),
                                                              txt_POL_Name2.Text.Trim().Replace("'", "`"), pop_POD2.Text.Trim().Replace("'", "`"),
                                                              txt_POD_Name2.Text.Trim().Replace("'", "`"), pop_Console.Text.Trim().Replace("'", "`"),
                                                              txt_Console_Name.Text.Trim().Replace("'", "`"), pop_LCL_Partner.Text.Trim().Replace("'", "`"),
                                                              txt_LCL_Partner_Name.Text.Trim().Replace("'", "`"), txt_Fright_Charge.Text.Trim(),
                                                              pop_Inland_Port.Text.Trim().Replace("'", "`"), txt_Inland_Port_Name.Text.Trim().Replace("'", "`"), pop_Inland.Text.Trim().Replace("'", "`"),
                                                              txt_Inland_Name.Text.Trim().Replace("'", "`"), txt_Inland_Charge.Text.Trim(), sExp_End_DT2, mem_Remarks2.Text.Trim().Replace("'", "`"),
                                                              txt_Area_ID2.Text.Trim(), txt_Area_Name2.Text.Trim(), txt_Country_ID2.Text.Trim(), txt_Country_Name2.Text.Trim());

                        //=====
                        txt_Rate_Number.Text = sRate_Num_Temp;
                        
                        Rate_Search_LCL(sRate_Num_Temp);
                        Application.DoEvents();
                        
                        //=====
                        XtraMessageBox.Show("Up-Date Completed...!   ", "[ Up-Date ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        //===== Booking Data 가 존재하지 않음.  새로 생성
                        XtraMessageBox.Show("Rate data not found.  New Data... Would you like to add the information...?   ", "[ New Data ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        //===== Form Clear
                        form_Clear_LCL();

                        txt_Rate_Number.Text = "";
                        //pop_POL_ID.Focus();
                    }
                }

            }

        }

        private void frmRateInput_Load(object sender, EventArgs e)
        {
            //=====
            txt_WriteBy.Text = Common.comVarUserID;
            rad_FCL_Click(null, null);
        }

        private void rad_FCL_Click(object sender, EventArgs e)
        {
            //=====
            Panel_FCL.Enabled = true;
            Panel_LCL.Enabled = false;
            form_Clear_LCL();
        }

        private void rad_LCL_Click(object sender, EventArgs e)
        {
            //=====
            Panel_LCL.Enabled = true;
            Panel_FCL.Enabled = false;
            form_Clear_FCL();
        }

        private void form_Clear_FCL()
        {
            pop_POL2.Focus();
            pop_POL_ID.Text = ""; txt_POL_Name.Text = ""; pop_POD_ID.Text = ""; txt_POD_Name.Text = "";
            txt_Area_Name.Text = ""; txt_Country_Name.Text = ""; pop_Liner.Text = ""; txt_Liner_Name.Text = "";
            pop_SalesMan_ID.Text = ""; txt_SalesMan_Name.Text = ""; pop_Partner.Text = ""; txt_Partner_Name.Text = "";
            txt_Cnt_20FT.Text = ""; txt_Cnt_40FT.Text = ""; txt_Cnt_40HC.Text = "";
            mem_Remarks.Text = ""; DT_Exp_Start.Text = ""; DT_Exp_End.Text = ""; txt_SC_Num.Text = "";
            txt_WriteBy.Text = "";
            rad_DRY.Checked = true;

        }

        private void form_Clear_LCL()
        {
            pop_POL_ID.Focus();
            pop_POL2.Text = ""; pop_POD2.Text = ""; pop_Inland_Port.Text = "";
            pop_Console.Text = ""; txt_Console_Name.Text = ""; txt_POL_Name2.Text = ""; txt_POD_Name2.Text = "";
            txt_Inland_Port_Name.Text = ""; txt_Console_Name.Text = ""; pop_LCL_Partner.Text = ""; txt_LCL_Partner_Name.Text = "";
            txt_Inland_Charge.Text = ""; pop_Inland.Text = ""; txt_Inland_Name.Text = ""; txt_Fright_Charge.Text = "";
            txt_Area_Name2.Text = ""; txt_Country_Name2.Text = ""; txt_Total_Charge.Text = "";
            txt_WriteBy.Text = "";
            mem_Remarks2.Text = ""; DT_Exp_End2.Text = "";
        }

     
        private void pop_POL_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                if (DT_Input_Date.Text == "")
                    DT_Input_Date.DateTime = DateTime.Now;

                //=====
                if (pop_POL_ID.Text == "")
                {
                    //pop_POL_ID.Focus();
                    txt_POL_Name.Text = "";
                    return;
                }


                dt_1 = f_co_sea_port.get_SEA_Port(pop_POL_ID.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_POL_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    //pop_POD.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_POL_Name.Text = "";
                    pop_POL_ID.Text = "";
                    //pop_POL_ID.Focus();
                }
                dt_1.Dispose();
            }
        }

        private void pop_POD_KeyDown(object sender, KeyEventArgs e)
        {
            string sArea_ID = null;
            string sNation_ID = null;
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                if (pop_POD_ID.Text == "")
                {
                    txt_POD_Name.Text = "";
                    //pop_Carr.Focus();
                    return;
                }

                dt_1 = f_co_sea_port.get_SEA_Port(pop_POD_ID.Text.Trim());

                if (dt_1.Rows.Count > 0)
                {
                    //=====
                    txt_POD_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    sArea_ID = dt_1.Rows[0]["AREA_ID"].ToString();
                    txt_Area_ID.Text = sArea_ID;
                    sNation_ID = dt_1.Rows[0]["NATION_ID"].ToString();
                    txt_Country_ID.Text = sNation_ID;

                    //=====
                    dt_2 = f_co_area.get_Area_Name(sArea_ID);
                    if (dt_2.Rows.Count > 0)
                        txt_Area_Name.Text = dt_2.Rows[0]["AREA_NAME"].ToString();

                    dt_3 = f_co_nation.get_Nation_Name(sNation_ID);
                    if (dt_3.Rows.Count > 0)
                        txt_Country_Name.Text = dt_3.Rows[0]["NATION_NAME"].ToString();


                    //pop_Carr.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_POD_Name.Text = "";
                    pop_POD_ID.Text = "";
                    //pop_POD_ID.Focus();
                }
                dt_1.Dispose();
                dt_2.Dispose();
                dt_3.Dispose();
            }
        }

        private void pop_POL_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ POL SEA PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_POL_Enter(object sender, EventArgs e)
        {
            pop_POL_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_POD_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ POD SEA PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_POD_Enter(object sender, EventArgs e)
        {
            pop_POD_ID.Properties.PopupControl = pop_Help1;
        }

        private void cmdDelete_Click(object sender, EventArgs e)
        {
            string sResult = null;

            if (txt_Rate_Number.Text == "")
            {
                XtraMessageBox.Show("You have to Insert RateNumber", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                //txt_Rate_Number.Focus();
            }
            else
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete ?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                if (rad_FCL.Checked == true)
                {
                    sResult = f_om_rate.delete_Rate(txt_Rate_Number.Text.Trim(), "FCL");
                    txt_Rate_Number.Text = "";
                    form_Clear_FCL();
                    //txt_Rate_Number.Focus();
                }
                else if (rad_LCL.Checked == true)
                {
                    sResult = f_om_rate.delete_Rate(txt_Rate_Number.Text.Trim(), "LCL");
                    txt_Rate_Number.Text = "";
                    form_Clear_LCL();
                    //txt_Rate_Number.Focus();
                }
                XtraMessageBox.Show("Delete Completed...!   ", "[ Delete ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }


        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ POL SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POL SEA PORT CODE  ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POD SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POD SEA PORT CODE  ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CUSTOMER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ VIA SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CONSOLE CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ LINER SALESMAN CODE ]": { search_Code_Grid_View("SEQ LIKE", "PIC_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ Partner CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ Co-Load Partner CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    default: { break; }
                }
            }

            if (e.KeyCode == Keys.Down)
            {
                grd_Help1_View.Focus();
            }
        }

        private void search_Code_Grid_View(string sArg_SQL_Text_1, string sArg_SQL_Text_2, string sArg_SQL_Text_3, string sArg_Key, string sArg_Flag)
        {
            switch ( sArg_Flag )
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

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_POL_ID.ClosePopup();
            pop_POD_ID.ClosePopup();
            pop_Liner.ClosePopup();
            pop_POL2.ClosePopup();
            pop_POD2.ClosePopup();
            pop_Inland_Port.ClosePopup();
            pop_Console.ClosePopup();
            pop_SalesMan_ID.ClosePopup();
            pop_Partner.ClosePopup();
            pop_Inland.ClosePopup();
            pop_LCL_Partner.ClosePopup();

            //=====
            dt_1.Dispose();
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
                case "[ POL SEA PORT CODE ]": { pop_POL_ID.Text = sCode; break; }
                case "[ POL SEA PORT CODE  ]": { pop_POL2.Text = sCode; break; }
                case "[ POD SEA PORT CODE ]": { pop_POD_ID.Text = sCode; break; }
                case "[ POD SEA PORT CODE  ]": { pop_POD2.Text = sCode; break; }
                case "[ CUSTOMER CODE ]": { pop_Liner.Text = sCode; break; }
                case "[ VIA SEA PORT CODE ]": { pop_Inland_Port.Text = sCode; break; }
                case "[ CONSOLE CODE ]": { pop_Console.Text = sCode; break; }
                case "[ LINER SALESMAN CODE ]": { pop_SalesMan_ID.Text = sCode; break; }
                case "[ Partner CODE ]": { pop_Partner.Text = sCode; break; }
                case "[ Inland Partner CODE ]": { pop_Inland.Text = sCode; break; }
                case "[ Co-Load Partner CODE ]": { pop_LCL_Partner.Text = sCode; break; }
                default: { break; }
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void pop_Liner_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                if (pop_SalesMan_ID.Text == "")
                    pop_SalesMan_ID.Text = "01";

                //=====
                if (pop_Liner.Text == "")
                {
                    txt_Liner_Name.Text = "";
                    //pop_Carr.Focus();
                    return;
                }

                dt_1 = f_co_customer.get_Customer_Liner(pop_Liner.Text.Trim(), "L");
                if (dt_1.Rows.Count > 0)
                {
                    txt_Liner_Name.Text = dt_1.Rows[0]["cust_ename"].ToString();
                    //pop_Carr.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_Liner_Name.Text = "";
                    pop_Liner.Text = "";
                    //pop_Liner.Focus();
                }
                dt_1.Dispose();
            }
        }

        private void pop_Liner_Enter(object sender, EventArgs e)
        {
            pop_Liner.Properties.PopupControl = pop_Help1;
        }

        private void pop_Liner_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_customer.get_Customer("", "LINER");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CUSTOMER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_POL2_Enter(object sender, EventArgs e)
        {
            pop_POL2.Properties.PopupControl = pop_Help1;
        }

        private void pop_POL2_KeyDown(object sender, KeyEventArgs e)
        {

         
        }

        private void pop_POL2_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ POL SEA PORT CODE  ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_POD2_Enter(object sender, EventArgs e)
        {
            pop_POD2.Properties.PopupControl = pop_Help1;
        }

        private void pop_POD2_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        private void pop_POD2_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ POD SEA PORT CODE  ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_VIA_Enter(object sender, EventArgs e)
        {
            pop_Inland_Port.Properties.PopupControl = pop_Help1;
        }

        private void pop_VIA_KeyDown(object sender, KeyEventArgs e)
        {
          
        }

        private void pop_VIA_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ VIA SEA PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Console_Enter(object sender, EventArgs e)
        {
            pop_Console.Properties.PopupControl = pop_Help1;
        }

        private void pop_Console_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void pop_Console_Properties_Popup(object sender, EventArgs e)
        {
            //dt_1 = f_co_customer.get_Customer_Multi("'O', 'F', 'M'");
            dt_1 = f_co_customer.get_Customer("", "CO-LOAD");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CONSOLE CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        public bool Rate_Search_FCL(string sArg_Rate_Number)
        {
            //=====
            string sRate_Num = null;
            string sContainer_Type = null;
            string sDT_Exp_Start = null, sDT_EXP_End = null;
            string sDT_Input = null, sWrite_By = null;

            //=====
            form_Clear_FCL();
            Application.DoEvents();

            sRate_Num = sArg_Rate_Number;
            dt_1 = f_om_rate.search_Rate_FCL(sRate_Num);

            if (dt_1.Rows.Count > 0)
            {
                //=====
                pop_POL_ID.Text = dt_1.Rows[0]["POL_ID"].ToString().Trim();
                txt_POL_Name.Text = dt_1.Rows[0]["POL_NAME"].ToString().Trim();
                pop_POD_ID.Text = dt_1.Rows[0]["POD_ID"].ToString().Trim();
                txt_POD_Name.Text = dt_1.Rows[0]["POD_NAME"].ToString().Trim();
                pop_Liner.Text = dt_1.Rows[0]["LINER_ID"].ToString().Trim();
                txt_Liner_Name.Text = dt_1.Rows[0]["LINER_NAME"].ToString().Trim();
                pop_SalesMan_ID.Text = dt_1.Rows[0]["L_SALES_ID"].ToString().Trim();
                txt_SalesMan_Name.Text = dt_1.Rows[0]["L_SALESMAN"].ToString().Trim();
                pop_Partner.Text = dt_1.Rows[0]["PARTNER_ID"].ToString().Trim();
                txt_Partner_Name.Text = dt_1.Rows[0]["PARTNER_NAME"].ToString().Trim();
                txt_Cnt_20FT.Text = dt_1.Rows[0]["CNTR_20FT"].ToString().Trim();
                txt_Cnt_40FT.Text = dt_1.Rows[0]["CNTR_40FT"].ToString().Trim();
                txt_Cnt_40HC.Text = dt_1.Rows[0]["CNTR_40HC"].ToString().Trim();
                sContainer_Type = dt_1.Rows[0]["CNTR_TYPE"].ToString().Trim();
                mem_Remarks.Text = dt_1.Rows[0]["REMARKS"].ToString().Trim();
                sDT_Exp_Start = dt_1.Rows[0]["EXP_START_DT"].ToString().Trim();
                sDT_EXP_End = dt_1.Rows[0]["EXP_END_DT"].ToString().Trim();
                txt_SC_Num.Text = dt_1.Rows[0]["SC_NUMBER"].ToString().Trim();
                sWrite_By = dt_1.Rows[0]["W_ID"].ToString().Trim();
                sDT_Input = dt_1.Rows[0]["INPUT_DATE"].ToString().Trim();

                //=====
                switch (sContainer_Type)
                {
                    case "R":
                        rad_DRY.Checked = true;
                        break;
                    case "G":
                        rad_RF.Checked = true;
                        break;
                }

                //=====
                if (sDT_Exp_Start.Trim().ToString() == "")
                    DT_Exp_Start.EditValue = "";
                else
                    DT_Exp_Start.DateTime = DateTime.ParseExact(sDT_Exp_Start, "yyyyMMdd", null);

                if (sDT_EXP_End.Trim().ToString() == "")
                    DT_Exp_End.EditValue = "";
                else
                    DT_Exp_End.DateTime = DateTime.ParseExact(sDT_EXP_End, "yyyyMMdd", null);

                if (sDT_Input.Trim().ToString() == "")
                    DT_Input_Date.EditValue = "";
                else
                    DT_Input_Date.DateTime = DateTime.ParseExact(sDT_Input, "yyyyMMdd", null);

                //=====
                if (txt_Cnt_20FT.Text != "")
                    txt_Cnt_20FT.Text = string.Format("{0:#,###}", Convert.ToDouble(txt_Cnt_20FT.Text));

                if (txt_Cnt_40FT.Text != "")
                    txt_Cnt_40FT.Text = string.Format("{0:#,###}", Convert.ToDouble(txt_Cnt_40FT.Text));

                if (txt_Cnt_40HC.Text != "")
                    txt_Cnt_40HC.Text = string.Format("{0:#,###}", Convert.ToDouble(txt_Cnt_40HC.Text));

                dt_1.Dispose();

                // 2016 - 07 - 18 Write By Korean Name Modify ( 김도연 )
                if (sWrite_By != "")
                   txt_WriteBy.Text = f_co_user.Get_USER_K_Name(sWrite_By);

                return true;
            }
            else
            {
                dt_1.Dispose();
                return false;
            }


        }

        public bool Rate_Search_LCL(string sArg_Rate_Number)
        {
            rad_LCL.Checked = true;
            rad_LCL_Click(null, null);
            txt_Rate_Number.Text = sArg_Rate_Number;

            string sRate_Num = null;
            string sDT_EXP_End = null;
            string sWrite_By = null;

            //=====
            form_Clear_LCL();
            Application.DoEvents();

            sRate_Num = sArg_Rate_Number;
            dt_1 = f_om_rate.search_Rate_LCL(sRate_Num);

            if (dt_1.Rows.Count > 0)
            {
                //=====
                pop_POL2.Text = dt_1.Rows[0]["POL_ID"].ToString().Trim();
                txt_POL_Name2.Text = dt_1.Rows[0]["POL_NAME"].ToString().Trim();
                pop_POD2.Text = dt_1.Rows[0]["POD_ID"].ToString().Trim();
                txt_POD_Name2.Text = dt_1.Rows[0]["POD_NAME"].ToString().Trim();
                pop_Console.Text = dt_1.Rows[0]["CONSOLE_ID"].ToString().Trim();
                txt_Console_Name.Text = dt_1.Rows[0]["CONSOLE_NAME"].ToString().Trim();
                pop_LCL_Partner.Text = dt_1.Rows[0]["PARTNER_ID"].ToString().Trim();
                txt_LCL_Partner_Name.Text = dt_1.Rows[0]["PARTNER_NAME"].ToString().Trim();
                txt_Fright_Charge.Text = dt_1.Rows[0]["FREIGHT_CHARGE"].ToString().Trim();
                pop_Inland_Port.Text = dt_1.Rows[0]["INLAND_PORT_ID"].ToString().Trim();
                txt_Inland_Port_Name.Text = dt_1.Rows[0]["INLAND_PORT_NAME"].ToString().Trim();
                pop_Inland.Text = dt_1.Rows[0]["INLAND_ID"].ToString().Trim();
                txt_Inland_Name.Text = dt_1.Rows[0]["INLAND_NAME"].ToString().Trim();
                txt_Inland_Charge.Text = dt_1.Rows[0]["INLAND_CHARGE"].ToString().Trim();
                sDT_EXP_End = dt_1.Rows[0]["EXP_END_dT"].ToString().Trim();
                mem_Remarks2.Text = dt_1.Rows[0]["REMARKS"].ToString().Trim();
                sWrite_By = dt_1.Rows[0]["w_id"].ToString().Trim();

                //=====
                //=====
                string temp1 = null;
                string temp2 = null;
                string result = null;


                if (txt_Fright_Charge.Text == "")
                    txt_Fright_Charge.Text = "0";

                if (txt_Inland_Charge.Text == "")
                    txt_Inland_Charge.Text = "0";

                temp1 = (Convert.ToDouble(txt_Fright_Charge.Text)).ToString();
                temp2 = (Convert.ToDouble(txt_Inland_Charge.Text)).ToString();
                double val1 = Convert.ToDouble(temp1);
                double val2 = Convert.ToDouble(temp2);

                result = (val1 + val2).ToString();
                txt_Fright_Charge.Text = string.Format("{0:#,###}", double.Parse(temp1));
                txt_Inland_Charge.Text = string.Format("{0:#,###}", double.Parse(temp2));
                txt_Total_Charge.Text = string.Format("{0:#,###}", double.Parse(result));

                //=====
                if (sDT_EXP_End.Trim().ToString() == "")
                    DT_Exp_End2.EditValue = "";
                else
                    DT_Exp_End2.DateTime = DateTime.ParseExact(sDT_EXP_End, "yyyyMMdd", null);

                if (sWrite_By != "")
                    txt_WriteBy.Text = f_co_user.Get_USER_K_Name(sWrite_By);

                dt_1.Dispose();
                return true;
            }
            else
            {
                dt_1.Dispose();
                return false;
            }
        }

        private void pop_SalesMan_ID_Enter(object sender, EventArgs e)
        {
            pop_SalesMan_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_SalesMan_ID_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                if (pop_SalesMan_ID.Text == "")
                {
                    txt_SalesMan_Name.Text = "";
                    //pop_Carr.Focus();
                    return;
                }

                dt_1 = f_co_cust_1.get_Liner_SalesMan(pop_Liner.Text.Trim(), pop_SalesMan_ID.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_SalesMan_Name.Text = dt_1.Rows[0]["PIC_NAME"].ToString();
                    //pop_Carr.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_SalesMan_Name.Text = "";
                    pop_SalesMan_ID.Text = "";
                    //pop_SalesMan_ID.Focus();
                }
                dt_1.Dispose();
            }
        }

        private void pop_SalesMan_ID_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_cust_1.get_Liner_SalesMan(pop_Liner.Text.Trim());
            grd_Help1_View.Columns[0].FieldName = "seq";
            grd_Help1_View.Columns[1].FieldName = "pic_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ LINER SALESMAN CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Partner_Enter(object sender, EventArgs e)
        {
            pop_Partner.Properties.PopupControl = pop_Help1;
        }

        private void pop_Partner_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                if (pop_Partner.Text == "")
                {
                    txt_Partner_Name.Text = "";
                    //pop_Carr.Focus();
                    return;
                }

                dt_1 = f_co_customer.get_Customer_Liner(pop_Partner.Text.Trim(), "P");
                if (dt_1.Rows.Count > 0)
                {
                    txt_Partner_Name.Text = dt_1.Rows[0]["CUST_ENAME"].ToString();
                    //pop_Carr.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_Partner_Name.Text = "";
                    pop_Partner.Text = "";
                    //pop_Partner.Focus();
                }
                dt_1.Dispose();
            }
        }

        private void pop_Partner_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_customer.get_Customer_Liner("P");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ Partner CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Inland_Enter(object sender, EventArgs e)
        {
            pop_Inland.Properties.PopupControl = pop_Help1;
        }

        private void pop_Inland_KeyDown(object sender, KeyEventArgs e)
        {
         
        }

        private void pop_Inland_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_customer.get_Customer_Liner("P");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ Inland Partner CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_LCL_Partner_Enter(object sender, EventArgs e)
        {
            pop_LCL_Partner.Properties.PopupControl = pop_Help1;
        }

        private void pop_LCL_Partner_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        private void pop_LCL_Partner_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_customer.get_Customer_Liner("P");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ Co-Load Partner CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void txt_Fright_Charge_Properties_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!(Char.IsDigit(e.KeyChar)) && e.KeyChar != 8 && e.KeyChar != 45 && e.KeyChar != 46) //8:백스페이스,45:마이너스,46:소수점
            {
                e.Handled = true;
            }
        }

        private void txt_Cnt_20FT_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!(Char.IsDigit(e.KeyChar)) && e.KeyChar != 8 && e.KeyChar != 45 && e.KeyChar != 46) //8:백스페이스,45:마이너스,46:소수점
            {
                e.Handled = true;
                string temp1 = null;
                if (txt_Cnt_20FT.Text.Trim() == null || txt_Cnt_20FT.Text.Trim() == "") txt_Cnt_20FT.Text = "0";

                temp1 = (Convert.ToDouble(txt_Cnt_20FT.Text)).ToString();
                txt_Cnt_20FT.Text = string.Format("{0:#,###}", double.Parse(temp1));
            }
        }

        private void txt_Cnt_40FT_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!(Char.IsDigit(e.KeyChar)) && e.KeyChar != 8 && e.KeyChar != 45 && e.KeyChar != 46) //8:백스페이스,45:마이너스,46:소수점
            {
                e.Handled = true;
                string temp1 = null;
                if (txt_Cnt_40FT.Text.Trim() == null || txt_Cnt_40FT.Text.Trim() == "") txt_Cnt_40FT.Text = "0";

                temp1 = (Convert.ToDouble(txt_Cnt_40FT.Text)).ToString();
                txt_Cnt_40FT.Text = string.Format("{0:#,###}", double.Parse(temp1));
            }
        }

        private void txt_Cnt_40HC_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!(Char.IsDigit(e.KeyChar)) && e.KeyChar != 8 && e.KeyChar != 45 && e.KeyChar != 46) //8:백스페이스,45:마이너스,46:소수점
            {
                e.Handled = true;
                string temp1 = null;

                if (txt_Cnt_40HC.Text.Trim() == null || txt_Cnt_40HC.Text.Trim() == "") txt_Cnt_40HC.Text = "0";

                temp1 = (Convert.ToDouble(txt_Cnt_40HC.Text)).ToString();
                txt_Cnt_40HC.Text = string.Format("{0:#,###}", double.Parse(temp1));
            }
        }

        private void txt_Inland_Charge_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!(Char.IsDigit(e.KeyChar)) && e.KeyChar != 8 && e.KeyChar != 45 && e.KeyChar != 46) //8:백스페이스,45:마이너스,46:소수점
            {
                //=====
                e.Handled = true;
                string temp1 = null;
                string temp2 = null;
                string result = null;

                //=====
                if (txt_Fright_Charge.Text.Trim() != "" && txt_Fright_Charge.Text.Trim() != "0")
                {
                    temp1 = (Convert.ToDouble(txt_Fright_Charge.Text)).ToString();
                    txt_Fright_Charge.Text = string.Format("{0:#,###}", double.Parse(temp1));
                }
                else
                {
                    txt_Fright_Charge.Text = "0";
                }

                if (txt_Inland_Charge.Text.Trim() != "" && txt_Inland_Charge.Text.Trim() != "0")
                {
                    temp2 = (Convert.ToDouble(txt_Inland_Charge.Text)).ToString();
                    txt_Inland_Charge.Text = string.Format("{0:#,###}", double.Parse(temp2));
                }
                else
                {
                    txt_Inland_Charge.Text = "0";
                }

                //=====
                double val1 = Convert.ToDouble(temp1);
                double val2 = Convert.ToDouble(temp2);
                result = (val1 + val2).ToString();
                txt_Total_Charge.Text = string.Format("{0:#,###}", double.Parse(result));

            }
        }

        private void txt_Fright_Charge_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!(Char.IsDigit(e.KeyChar)) && e.KeyChar != 8 && e.KeyChar != 45 && e.KeyChar != 46) //8:백스페이스,45:마이너스,46:소수점
            {
                //=====
                e.Handled = true;
                string temp1 = null;
                string temp2 = null;
                string result = null;

                //=====
                if (txt_Fright_Charge.Text.Trim() != "" && txt_Fright_Charge.Text.Trim() != "0")
                {
                    temp1 = (Convert.ToDouble(txt_Fright_Charge.Text)).ToString();
                    txt_Fright_Charge.Text = string.Format("{0:#,###}", double.Parse(temp1));
                }
                else
                {
                    txt_Fright_Charge.Text = "0";
                }

                if (txt_Inland_Charge.Text.Trim() != "" && txt_Inland_Charge.Text.Trim() != "0")
                {
                    temp2 = (Convert.ToDouble(txt_Inland_Charge.Text)).ToString();
                    txt_Inland_Charge.Text = string.Format("{0:#,###}", double.Parse(temp2));
                }
                else
                {
                    txt_Inland_Charge.Text = "0";
                }

                //=====
                double val1 = Convert.ToDouble(temp1);
                double val2 = Convert.ToDouble(temp2);
                result = (val1 + val2).ToString();
                txt_Total_Charge.Text = string.Format("{0:#,###}", double.Parse(result));
            }
        }

        private void txt_Cnt_20FT_Leave(object sender, EventArgs e)
        {
            string temp1 = null;


            if (txt_Cnt_20FT.Text == "")
                txt_Cnt_20FT.Text = "0";

            if (txt_Cnt_20FT.Text.Trim() != null)
            {
                temp1 = (Convert.ToDouble(txt_Cnt_20FT.Text)).ToString();
                txt_Cnt_20FT.Text = string.Format("{0:#,###}", double.Parse(temp1));
            }

        }

        private void txt_Cnt_40FT_Leave(object sender, EventArgs e)
        {
            string temp1 = null;

            if (txt_Cnt_40FT.Text == "")
                txt_Cnt_40FT.Text = "0";

            if (txt_Cnt_40FT.Text.Trim() != null)
            {
                temp1 = (Convert.ToDouble(txt_Cnt_40FT.Text)).ToString();
                txt_Cnt_40FT.Text = string.Format("{0:#,###}", double.Parse(temp1));
            }
        }

        private void txt_Cnt_40HC_Leave(object sender, EventArgs e)
        {
            string temp1 = null;

            if (txt_Cnt_40HC.Text == "")
                txt_Cnt_40HC.Text = "0";

            if (txt_Cnt_40HC.Text.Trim() != null)
            {
                temp1 = (Convert.ToDouble(txt_Cnt_40HC.Text)).ToString();
                txt_Cnt_40HC.Text = string.Format("{0:#,###}", double.Parse(temp1));
            }
        }

        private void txt_Fright_Charge_Leave(object sender, EventArgs e)
        {
            string temp1 = null;
            string temp2 = null;
            string result = null;
            
            //=====
            if (txt_Fright_Charge.Text.Trim() != "" && txt_Fright_Charge.Text.Trim() != "0")
            {
                temp1 = (Convert.ToDouble(txt_Fright_Charge.Text)).ToString();
                txt_Fright_Charge.Text = string.Format("{0:#,###}", double.Parse(temp1));
            }
            else
            {
                txt_Fright_Charge.Text = "0";
            }

            if (txt_Inland_Charge.Text.Trim() != "" && txt_Inland_Charge.Text.Trim() != "0")
            {
                temp2 = (Convert.ToDouble(txt_Inland_Charge.Text)).ToString();
                txt_Inland_Charge.Text = string.Format("{0:#,###}", double.Parse(temp2));
            }
            else
            {
                txt_Inland_Charge.Text = "0";
            }

            //=====
            double val1 = Convert.ToDouble(temp1);
            double val2 = Convert.ToDouble(temp2);
            result = (val1 + val2).ToString();
            txt_Total_Charge.Text = string.Format("{0:#,###}", double.Parse(result));
        }

        private void txt_Inland_Charge_Leave(object sender, EventArgs e)
        {
            string temp1 = null;
            string temp2 = null;
            string result = null;

            //=====
            if (txt_Fright_Charge.Text.Trim() != "" && txt_Fright_Charge.Text.Trim() != "0")
            {
                temp1 = (Convert.ToDouble(txt_Fright_Charge.Text)).ToString();
                txt_Fright_Charge.Text = string.Format("{0:#,###}", double.Parse(temp1));
            }
            else
            {
                txt_Fright_Charge.Text = "0";
            }

            if (txt_Inland_Charge.Text.Trim() != "" && txt_Inland_Charge.Text.Trim() != "0")
            {
                temp2 = (Convert.ToDouble(txt_Inland_Charge.Text)).ToString();
                txt_Inland_Charge.Text = string.Format("{0:#,###}", double.Parse(temp2));
            }
            else
            {
                txt_Inland_Charge.Text = "0";
            }

            //=====
            double val1 = Convert.ToDouble(temp1);
            double val2 = Convert.ToDouble(temp2);
            result = (val1 + val2).ToString();
            txt_Total_Charge.Text = string.Format("{0:#,###}", double.Parse(result));
        }



        //==================== FCL =================================
        private void pop_POL_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (DT_Input_Date.Text == "")
                DT_Input_Date.DateTime = DateTime.Now;

            //=====
            if (pop_POL_ID.Text == "")
            {
                txt_POL_Name.Text = "";
                return;
            }


            dt_1 = f_co_sea_port.get_SEA_Port(pop_POL_ID.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_POL_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("POL Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_POL_Name.Text = "";
                pop_POL_ID.Text = "";
                //pop_POL_ID.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_POD_ID_Leave(object sender, EventArgs e)
        {
            string sArea_ID = null;
            string sNation_ID = null;

            //=====
            if (pop_POD_ID.Text == "")
            {
                txt_POD_Name.Text = "";
                return;
            }

            dt_1 = f_co_sea_port.get_SEA_Port(pop_POD_ID.Text.Trim());

            if (dt_1.Rows.Count > 0)
            {
                //=====
                txt_POD_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                sArea_ID = dt_1.Rows[0]["AREA_ID"].ToString();
                txt_Area_ID.Text = sArea_ID;
                sNation_ID = dt_1.Rows[0]["NATION_ID"].ToString();
                txt_Country_ID.Text = sNation_ID;

                //=====
                dt_2 = f_co_area.get_Area_Name(sArea_ID);
                if (dt_2.Rows.Count > 0)
                    txt_Area_Name.Text = dt_2.Rows[0]["AREA_NAME"].ToString();

                dt_3 = f_co_nation.get_Nation_Name(sNation_ID);
                if (dt_3.Rows.Count > 0)
                    txt_Country_Name.Text = dt_3.Rows[0]["NATION_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("POD Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_POD_Name.Text = "";
                pop_POD_ID.Text = "";
                //pop_POD_ID.Focus();
            }
            dt_1.Dispose();
            dt_2.Dispose();
            dt_3.Dispose();
        }

        private void pop_Liner_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Liner.Text == "")
            {
                txt_Liner_Name.Text = "";
                return;
            }
            else
            {
                pop_SalesMan_ID.Focus();
            }

            //dt_1 = f_co_customer.get_Customer_Liner(pop_Liner.Text.Trim(), "L");
            dt_1 = f_co_customer.get_Customer(pop_Liner.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Liner_Name.Text = dt_1.Rows[0]["cust_ename"].ToString();

                dt_2 = f_co_cust_1.get_CUST_1(pop_Liner.Text.Trim());

                if (dt_2.Rows.Count > 0)
                {
                    pop_SalesMan_ID.Text = dt_2.Rows[0]["seq"].ToString().Trim();
                    txt_SalesMan_Name.Text = dt_2.Rows[0]["pic_name"].ToString().Trim();
                }
                else
                {
                    pop_SalesMan_ID.Text = "";
                    txt_SalesMan_Name.Text = "";
                }

            }
            else
            {
                XtraMessageBox.Show("Liner Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_Liner_Name.Text = "";
                pop_Liner.Text = "";
                //pop_Liner.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_SalesMan_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_SalesMan_ID.Text == "")
            {
                txt_SalesMan_Name.Text = "";
                return;
            }

            dt_1 = f_co_cust_1.get_Liner_SalesMan(pop_Liner.Text.Trim(), pop_SalesMan_ID.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_SalesMan_Name.Text = dt_1.Rows[0]["PIC_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("SalesMan Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_SalesMan_Name.Text = "";
                pop_SalesMan_ID.Text = "";
                //pop_SalesMan_ID.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_Partner_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Partner.Text == "")
            {
                txt_Partner_Name.Text = "";
                return;
            }

            dt_1 = f_co_customer.get_Customer_Liner(pop_Partner.Text.Trim(), "P");
            if (dt_1.Rows.Count > 0)
            {
                txt_Partner_Name.Text = dt_1.Rows[0]["CUST_ENAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Partner Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_Partner_Name.Text = "";
                pop_Partner.Text = "";
                //pop_Partner.Focus();
            }
            dt_1.Dispose();
        }


        //================= LCL ====================================================
        private void pop_POL2_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POL2.Text == "")
            {
                txt_POL_Name2.Text = "";
                return;
            }

            dt_1 = f_co_sea_port.get_SEA_Port(pop_POL2.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_POL_Name2.Text = dt_1.Rows[0]["PORT_NAME"].ToString();

                //pop_POD2.Focus();
            }
            else
            {
                XtraMessageBox.Show("POL Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_POL_Name2.Text = "";
                pop_POL2.Text = "";
                //pop_POL2.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_POD2_Leave(object sender, EventArgs e)
        {
            string sArea_ID = null;
            string sNation_ID = null;

            //=====
            if (pop_POD2.Text == "")
            {
                txt_POD_Name2.Text = "";
                return;
            }

            dt_1 = f_co_sea_port.get_SEA_Port(pop_POD2.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                //=====
                txt_POD_Name2.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                sArea_ID = dt_1.Rows[0]["AREA_ID"].ToString();
                txt_Area_ID2.Text = sArea_ID;
                sNation_ID = dt_1.Rows[0]["NATION_ID"].ToString();
                txt_Country_ID2.Text = sNation_ID;

                //=====
                dt_2 = f_co_area.get_Area_Name(sArea_ID);
                if (dt_2.Rows.Count > 0)
                    txt_Area_Name2.Text = dt_2.Rows[0]["AREA_NAME"].ToString();

                dt_3 = f_co_nation.get_Nation_Name(sNation_ID);
                if (dt_3.Rows.Count > 0)
                    txt_Country_Name2.Text = dt_3.Rows[0]["NATION_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("POD Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_POD_Name2.Text = "";
                pop_POD2.Text = "";
                //pop_POD2.Focus();
            }
            dt_1.Dispose();
            dt_2.Dispose();
            dt_3.Dispose();
        }

        private void pop_Inland_Port_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Inland_Port.Text == "")
            {
                txt_Inland_Port_Name.Text = "";
                return;
            }

            dt_1 = f_co_sea_port.get_SEA_Port(pop_Inland_Port.Text.Trim());

            if (dt_1.Rows.Count > 0)
            {
                txt_Inland_Port_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_Inland_Port_Name.Text = "";
                pop_Inland_Port.Text = "";
                //pop_Inland_Port.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_Inland_Leave(object sender, EventArgs e)
        {

            //=====
            if (pop_Inland.Text == "")
            {
                txt_Inland_Name.Text = "";
                return;
            }

            dt_1 = f_co_customer.get_Customer_Liner(pop_Inland.Text.Trim(), "P");
            if (dt_1.Rows.Count > 0)
            {
                txt_Inland_Name.Text = dt_1.Rows[0]["CUST_ENAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_Inland_Name.Text = "";
                pop_Inland.Text = "";
                //pop_Inland.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_Console_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Console.Text == "")
            {
                txt_Console_Name.Text = "";
                return;
            }

            dt_1 = f_co_customer.get_Customer(pop_Console.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Console_Name.Text = dt_1.Rows[0]["CUST_ENAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Console Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_Console_Name.Text = "";
                pop_Console.Text = "";
                //pop_Console.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_LCL_Partner_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_LCL_Partner.Text == "")
            {
                txt_LCL_Partner_Name.Text = "";
                return;
            }

            dt_1 = f_co_customer.get_Customer_Liner(pop_LCL_Partner.Text.Trim(), "P");
            if (dt_1.Rows.Count > 0)
            {
                txt_LCL_Partner_Name.Text = dt_1.Rows[0]["CUST_ENAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Partner Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_LCL_Partner_Name.Text = "";
                pop_LCL_Partner.Text = "";
                //pop_LCL_Partner.Focus();
            }
            dt_1.Dispose();
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                grd_Help1_DoubleClick(null, null);
        }

        private void cmd_Copy_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = null;

            //=====
            string sRate_Number = null, sRate_Num_Temp = null;
            string sInput_DT = null;
            string sExp_Start_DT = null, sExp_End_DT = null, sExp_End_DT2;
            string sRad_NTR_TYPE = null;

            string sCnt_20FT = null, sCnt_40FT = null, sCnt_40HC = null;

            //=====
            sInput_DT = DT_Input_Date.Text.Replace("-", "");
            sExp_Start_DT = DT_Exp_Start.Text.Replace("-", "");
            sExp_End_DT = DT_Exp_End.Text.Replace("-", "");
            sExp_End_DT2 = DT_Exp_End2.Text.Replace("-", "");

            //=====
            sCnt_20FT = txt_Cnt_20FT.Text.Replace(",", "");
            sCnt_40FT = txt_Cnt_40FT.Text.Replace(",", "");
            sCnt_40HC = txt_Cnt_40HC.Text.Replace(",", "");

            if (rad_DRY.Checked == true)
                sRad_NTR_TYPE = "R";
            else if (rad_RF.Checked == true)
                sRad_NTR_TYPE = "G";

            if (txt_Rate_Number.Text.Trim() == "")
            {
                if (rad_FCL.Checked == true)
                {
                    if (pop_POL_ID.Text == "") { XtraMessageBox.Show("You have to Insert POL ID ...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop); }
                    else if (txt_POL_Name.Text == "") { XtraMessageBox.Show("You have to Insert POL Name ...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop); }
                    else if (pop_POD_ID.Text == "") { XtraMessageBox.Show("You have to Insert POD ID ...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);  }
                    else if (pop_Liner.Text == "") { XtraMessageBox.Show("You have to Insert Liner ID ...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);  }
                    else if (txt_Liner_Name.Text == "") { XtraMessageBox.Show("You have to Insert Liner Name ...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);  }
                    else if (pop_SalesMan_ID.Text == "" && txt_SalesMan_Name.Text == "" && pop_Partner.Text == "" && txt_Partner_Name.Text == "")
                    {
                        XtraMessageBox.Show("You have to Insert SalesMan Data ...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    }
                    else
                    {
                        //=====
                        sRate_Number = f_co_set_no.getSetNo_1("RATE");

                        //=====
                        sResult = f_om_rate.save_Rate_FCL(sRate_Number, pop_POL_ID.Text.Trim().Replace("'", "`"),
                                                           txt_POL_Name.Text.Trim().Replace("'", "`"), pop_POD_ID.Text.Trim().Replace("'", "`"),
                                                           txt_POD_Name.Text.Trim().Replace("'", "`"), pop_Liner.Text.Trim().Replace("'", "`"),
                                                           txt_Liner_Name.Text.Trim().Replace("'", "`"), pop_SalesMan_ID.Text.Trim().Replace("'", "`"),
                                                           txt_SalesMan_Name.Text.Trim().Replace("'", "`"), sInput_DT, pop_Partner.Text.Trim().Replace("'", "`"),
                                                           txt_Partner_Name.Text.Trim().Replace("'", "`"), sCnt_20FT, sCnt_40FT,
                                                           sCnt_40HC, sRad_NTR_TYPE, sExp_Start_DT, sExp_End_DT, mem_Remarks.Text.Trim(),
                                                           txt_Area_ID.Text.Trim(), txt_Area_Name.Text.Trim(), txt_Country_ID.Text.Trim(),
                                                           txt_Country_Name.Text.Trim(), txt_SC_Num.Text.Trim());

                        txt_Rate_Number.Text = sRate_Number;
                        form_Clear_FCL();
                        Rate_Search_FCL(sRate_Number);
                        Application.DoEvents();
                        //=====
                        XtraMessageBox.Show("Copy Completed...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }


                }
                else if (rad_LCL.Checked == true)
                {
                    //=====
                    if (pop_POL2.Text == "") { XtraMessageBox.Show(" You have to Insert POL ID ...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop); }
                    else if (txt_POL_Name2.Text == "") { XtraMessageBox.Show(" You have to Insert POL Name Please Key Press Enter POL ID...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);  }
                    else if (pop_POD2.Text == "") { XtraMessageBox.Show(" You have to Insert POD ID ...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);}
                    else if (txt_POD_Name2.Text == "") { XtraMessageBox.Show(" You have to Insert POD Name Please Key Press Enter POD ID ...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop); }
                    else
                    {
                        //=====
                        sRate_Number = f_co_set_no.getSetNo_1("RATE");

                        sResult = f_om_rate.save_Rate_LCL(sRate_Number, pop_POL2.Text.Trim().Replace("'", "`"),
                                                          txt_POL_Name2.Text.Trim().Replace("'", "`"), pop_POD2.Text.Trim().Replace("'", "`"),
                                                          txt_POD_Name2.Text.Trim().Replace("'", "`"), pop_Console.Text.Trim().Replace("'", "`"),
                                                          txt_Console_Name.Text.Trim().Replace("'", "`"), pop_LCL_Partner.Text.Trim().Replace("'", "`"),
                                                          txt_LCL_Partner_Name.Text.Trim().Replace("'", "`"), txt_Fright_Charge.Text.Trim(),
                                                          pop_Inland_Port.Text.Trim().Replace("'", "`"), txt_Inland_Port_Name.Text.Trim().Replace("'", "`"), pop_Inland.Text.Trim().Replace("'", "`"),
                                                          txt_Inland_Name.Text.Trim().Replace("'", "`"), txt_Inland_Charge.Text.Trim(), sExp_End_DT2, mem_Remarks2.Text.Trim(),
                                                          txt_Area_ID2.Text.Trim(), txt_Area_Name2.Text.Trim(), txt_Country_ID2.Text.Trim(), txt_Country_Name2.Text.Trim());

                        txt_Rate_Number.Text = sRate_Number;
                        form_Clear_LCL();
                        Rate_Search_LCL(sRate_Number);
                        Application.DoEvents();
                        //=====
                        XtraMessageBox.Show("Copy Completed...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }

                }
            }
            else
            {

                if (rad_FCL.Checked == true)
                {
                    sRate_Num_Temp = txt_Rate_Number.Text.Trim();

                    if (f_om_rate.check_Data(sRate_Num_Temp, "FCL") == "Y")
                    {
                        sInput_DT = DT_Input_Date.Text.Replace("-", "");
                        //===== Update
                        DialogResult sYesNo = XtraMessageBox.Show("Would you like to up-date...?   ", "[ Up-Date ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                        if (sYesNo.ToString() == "Cancel")
                            return;

                        //===== 일단은 Delete
                        sResult = f_om_rate.delete_Rate(txt_Rate_Number.Text.Trim(), "FCL");
                        //===== 다시 저장 Save
                        sResult = f_om_rate.save_Rate_FCL(sRate_Num_Temp, pop_POL_ID.Text.Trim().Replace("'", "`"),
                                                           txt_POL_Name.Text.Trim().Replace("'", "`"), pop_POD_ID.Text.Trim().Replace("'", "`"),
                                                           txt_POD_Name.Text.Trim().Replace("'", "`"), pop_Liner.Text.Trim().Replace("'", "`"),
                                                           txt_Liner_Name.Text.Trim().Replace("'", "`"), pop_SalesMan_ID.Text.Trim().Replace("'", "`"),
                                                           txt_SalesMan_Name.Text.Trim().Replace("'", "`"), sInput_DT, pop_Partner.Text.Trim().Replace("'", "`"),
                                                           txt_Partner_Name.Text.Trim().Replace("'", "`"), sCnt_20FT, sCnt_40FT,
                                                           sCnt_40HC, sRad_NTR_TYPE, sExp_Start_DT, sExp_End_DT, mem_Remarks.Text.Trim(),
                                                           txt_Area_ID.Text.Trim(), txt_Area_Name.Text.Trim(), txt_Country_ID.Text.Trim(),
                                                           txt_Country_Name.Text.Trim(), txt_SC_Num.Text.Trim());
                        //=====
                        XtraMessageBox.Show("Up-Date Completed...!   ", "[ Up-Date ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        //===== Booking Data 가 존재하지 않음.  새로 생성
                        XtraMessageBox.Show("Rate data not found.  New Data... Would you like to add the information...?   ", "[ New Data ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        //===== Form Clear
                        form_Clear_FCL();

                        txt_Rate_Number.Text = "";
                        //pop_POL_ID.Focus();
                    }
                }
                else if (rad_LCL.Checked == true)
                {
                    sRate_Num_Temp = txt_Rate_Number.Text.Trim();
                    if (f_om_rate.check_Data(sRate_Num_Temp, "LCL") == "Y")
                    {

                        //===== Update
                        DialogResult sYesNo = XtraMessageBox.Show("Would you like to up-date...?   ", "[ Up-Date ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                        if (sYesNo.ToString() == "Cancel")
                            return;
                        //===== 일단은 Delete
                        sResult = f_om_rate.delete_Rate(txt_Rate_Number.Text.Trim(), "LCL");
                        //===== 다시 저장 Save
                        sResult = f_om_rate.save_Rate_LCL(sRate_Num_Temp, pop_POL2.Text.Trim().Replace("'", "`"),
                                                              txt_POL_Name2.Text.Trim().Replace("'", "`"), pop_POD2.Text.Trim().Replace("'", "`"),
                                                              txt_POD_Name2.Text.Trim().Replace("'", "`"), pop_Console.Text.Trim().Replace("'", "`"),
                                                              txt_Console_Name.Text.Trim().Replace("'", "`"), pop_LCL_Partner.Text.Trim().Replace("'", "`"),
                                                              txt_LCL_Partner_Name.Text.Trim().Replace("'", "`"), txt_Fright_Charge.Text.Trim(),
                                                              pop_Inland_Port.Text.Trim().Replace("'", "`"), txt_Inland_Port_Name.Text.Trim().Replace("'", "`"), pop_Inland.Text.Trim().Replace("'", "`"),
                                                              txt_Inland_Name.Text.Trim().Replace("'", "`"), txt_Inland_Charge.Text.Trim(), sExp_End_DT2, mem_Remarks2.Text.Trim(),
                                                              txt_Area_ID2.Text.Trim(), txt_Area_Name2.Text.Trim(), txt_Country_ID2.Text.Trim(), txt_Country_Name2.Text.Trim());
                        //=====
                        XtraMessageBox.Show("Up-Date Completed...!   ", "[ Up-Date ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        //===== Booking Data 가 존재하지 않음.  새로 생성
                        XtraMessageBox.Show("Rate data not found.  New Data... Would you like to add the information...?   ", "[ New Data ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        //===== Form Clear
                        form_Clear_LCL();

                        txt_Rate_Number.Text = "";
                        //pop_POL_ID.Focus();
                    }
                }

            }
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            string sArg_Rate_Number = null;
            Boolean sResult;

            if (txt_Rate_Number.Text.Trim() != "")
            {
                sArg_Rate_Number = txt_Rate_Number.Text.Trim();
                sResult = Rate_Search_FCL(sArg_Rate_Number);
                if (sResult == true)
                    return;

                sResult = Rate_Search_LCL(sArg_Rate_Number);
                if (sResult == true)
                    return;
                else
                {
                    
                    rad_FCL.Checked = true;
                    rad_FCL_Click(null, null);
                    XtraMessageBox.Show("Rate Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    //txt_Rate_Number.Focus();
                }
            }
            else
            {
                //txt_Rate_Number.Focus();
                XtraMessageBox.Show("You have to Insert Rate Number ...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            }
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            Keys key = keyData;

            switch (key)
            {
                case Keys.F3:
                    if ((keyData) != 0)
                    {
                        cmdInput_Click(null, null);
                        return true;
                    }
                    break;
            }

            return base.ProcessCmdKey(ref msg, keyData);
        }
    }
}