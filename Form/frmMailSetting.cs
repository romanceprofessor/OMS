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
using OMS.SQL;

namespace OMS.Form
{
    public partial class frmMailSetting : DevExpress.XtraEditors.XtraForm
    {
        DataTable dt_1 = new DataTable();
        DataTable dt_2 = new DataTable();
        DataTable dt_3 = new DataTable();

        public frmMailSetting()
        {
            InitializeComponent();
        }

        private void cmd_Apply_Receipt_Click(object sender, EventArgs e)
        {
            if (txt_Receipt_Mail.Text == "")
            {
                XtraMessageBox.Show(" You have to Insert Receipt Mail Name ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txt_Receipt_Mail.Focus();
            }
            else if (txt_Grp_t.Text.Trim() == "")
            {
                XtraMessageBox.Show(" You have to Select Group ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                int iHandle;

                string sSeq = "";
                string sRad = txt_Chk_Rad.Text.Trim();
                grd_List_View2.AddNewRow();
                iHandle = grd_List_View2.GetRowHandle(grd_List_View2.DataRowCount);
                if (grd_List_View2.IsNewItemRow(iHandle))
                {
                    //=====
                    sSeq = (grd_List_View2.DataRowCount + 1).ToString();
                    sSeq = Int32.Parse(sSeq).ToString("00");

                    grd_List_View2.SetRowCellValue(iHandle, grd_List_View2.Columns["user_id"], Common.comVarUserID);
                    grd_List_View2.SetRowCellValue(iHandle, grd_List_View2.Columns["module_f"], sRad);
                    grd_List_View2.SetRowCellValue(iHandle, grd_List_View2.Columns["grp_t"], txt_Grp_t.Text.Trim());
                    grd_List_View2.SetRowCellValue(iHandle, grd_List_View2.Columns["seq"], sSeq);
                    grd_List_View2.SetRowCellValue(iHandle, grd_List_View2.Columns["mail_addr"], txt_Receipt_Mail.Text.Trim());
                }

                txt_Receipt_Mail.Text = "";

                grd_List_View2.RefreshData();
                Application.DoEvents();
            }
           
        }

        private void cmd_Delete_Receipt_Click(object sender, EventArgs e)
        {
            Cursor.Current = Cursors.WaitCursor;
            //=====
            if (txt_Group_Name.Text.Trim() == "")
            {
                XtraMessageBox.Show(" You have to select Group Name ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txt_Group_Name.Focus();
                return;
            }
            else
                grd_List_View2.DeleteRow(grd_List_View2.FocusedRowHandle);
        }

        private void cmd_Apply_Reference_Click(object sender, EventArgs e)
        {
            Cursor.Current = Cursors.WaitCursor;
            if (txt_Reference_Mail.Text == "")
            {
                XtraMessageBox.Show(" You have to Insert Reference Mail Name ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txt_Reference_Mail.Focus();
            }
            else if (txt_Grp_t.Text.Trim() == "")
            {
                XtraMessageBox.Show(" You have to Select Group ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                int iHandle;

                string sSeq = "";
                string sRad = txt_Chk_Rad.Text.Trim();
                grd_List_View3.AddNewRow();
                iHandle = grd_List_View3.GetRowHandle(grd_List_View3.DataRowCount);
                if (grd_List_View3.IsNewItemRow(iHandle))
                {
                    //=====
                    sSeq = (grd_List_View3.DataRowCount + 1).ToString();
                    sSeq = Int32.Parse(sSeq).ToString("00");

                    grd_List_View3.SetRowCellValue(iHandle, grd_List_View3.Columns["user_id"], Common.comVarUserID);
                    grd_List_View3.SetRowCellValue(iHandle, grd_List_View3.Columns["module_f"], sRad );
                    grd_List_View3.SetRowCellValue(iHandle, grd_List_View3.Columns["grp_t"], txt_Grp_t.Text.Trim());
                    grd_List_View3.SetRowCellValue(iHandle, grd_List_View2.Columns["seq"], sSeq);
                    grd_List_View3.SetRowCellValue(iHandle, grd_List_View3.Columns["mail_addr"], txt_Reference_Mail.Text.Trim());
                }

                txt_Reference_Mail.Text = "";

                grd_List_View3.RefreshData();
                Application.DoEvents();
            }

        }

        private void cmd_Delete_Reference_Click(object sender, EventArgs e)
        {
            Cursor.Current = Cursors.WaitCursor;
            //=====
            if (txt_Group_Name.Text.Trim() == "")
            {
                XtraMessageBox.Show(" You have to select Group Name ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txt_Group_Name.Focus();
                return;
            }
            else
                grd_List_View3.DeleteRow(grd_List_View3.FocusedRowHandle);
        }

        private void cmd_Group_Create_Click(object sender, EventArgs e)
        {
            string sChk = null;
            string sRad = null;
            
            if (rad_OMS.Checked == true)
                sRad = "O";
            else if (rad_AIR.Checked == true)
                sRad = "A";
            else if (rad_SEA.Checked == true)
                sRad = "S";
            else
                sRad = "C";

            string sResult = null;
            Cursor.Current = Cursors.WaitCursor;

            sChk = f_co_mail_main.check_Data(txt_Group_Name.Text.Trim());

            if (sChk == "")
            {
                if (txt_Group_Name.Text != "")
                {
                    DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() == "Cancel")
                        return;

                    sResult = f_co_mail_main.create_Mail_Group(sRad, txt_Group_Name.Text.Trim());
                    SearchList1();
                    //=====
                    XtraMessageBox.Show("Save Completed...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    txt_Group_Name.Focus();

                    grd_List_View1.RefreshData();
                    txt_Group_Name.Text = "";
                }
                else
                {
                    XtraMessageBox.Show(" You have to Insert Group Name ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txt_Group_Name.Focus();
                    return;
                }
            }
            else
            {
                XtraMessageBox.Show(" Group Name이 중복 됩니다. ");
                txt_Group_Name.Text = "";
                return;
            }
        }

        private void cmd_Group_Delete_Click(object sender, EventArgs e)
        {
            string sResult_Group = null;
            string sResult_Receipt = null;
            string sResult_Reference = null;
            string sGrp_t = null;

            if( txt_Grp_t.Text == "")
            {
                XtraMessageBox.Show(" You have to Select Group ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            //=====
            Cursor.Current = Cursors.WaitCursor;
            sGrp_t = txt_Grp_t.Text.Trim();

            sResult_Group = f_co_mail_main.delete_Mail_Group(sGrp_t);
            sResult_Receipt = f_co_mail_send_addr.delete_S(Common.comVarUserID, sGrp_t);
            sResult_Reference = f_co_mail_send_addr.delete_R(Common.comVarUserID, sGrp_t);
            
            //=====
            grd_List_View1.RefreshData();
            txt_Group_Name.Text = "";
            rad_OMS.Checked = true;

            //=====
            SearchList1();
            SearchList2();
            SearchList3();

            XtraMessageBox.Show(" 삭제 되었습니다. ");
           
        }

        private void cmd_Exit_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void frmMailSetting_Load(object sender, EventArgs e)
        {
            SearchList1();
        }

        private void SearchList1()
        {
            string sUserID = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;
            sUserID = Common.comVarUserID.ToString().Trim();
            //=====
            dt_1 = f_co_mail_main.get_Mail_Group(sUserID);
            grd_List1.DataSource = dt_1;

            //=====
            grd_List_View1.RefreshData();
            dt_1.Dispose();

            //=====
            txt_Group_Name.Focus();

           
        }

        private void SearchList2()
        {
            string sUserID = null;
            sUserID = Common.comVarUserID.ToString().Trim();
            Cursor.Current = Cursors.WaitCursor;
            //=====
            dt_2 = f_co_mail_send_addr.get_Mail_S(sUserID, txt_Grp_t.Text);
            grd_List2.DataSource = dt_2;
            grd_List_View2.RefreshData();
            dt_2.Dispose();
        }

        private void SearchList3()
        {
            string sUserID = null;
            sUserID = Common.comVarUserID.ToString().Trim();
            Cursor.Current = Cursors.WaitCursor;
            //=====
            dt_3 = f_co_mail_send_addr.get_Mail_R(sUserID, txt_Grp_t.Text);
            grd_List3.DataSource = dt_3;
            grd_List_View3.RefreshData();
            dt_3.Dispose();
        }

        private void grd_List1_Click(object sender, EventArgs e)
        {
            string sGroup_Name = null;
            string sModule = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_List_View1.FocusedRowHandle;

            if (rowHandle >= 0)
            {
                //=====
                sGroup_Name = grd_List_View1.GetRowCellValue(rowHandle, "grp_t").ToString();
                sModule = grd_List_View1.GetRowCellValue(rowHandle, "module_f").ToString();
            }

            dt_2 = f_co_mail_send_addr.get_Cell_S(sGroup_Name);
            grd_List2.DataSource = dt_2;
            grd_List_View2.RefreshData();
            dt_2.Dispose();

            dt_3 = f_co_mail_send_addr.get_Cell_R(sGroup_Name);
            grd_List3.DataSource = dt_3;
            grd_List_View3.RefreshData();
            dt_3.Dispose();

            switch(sModule)
            {
                case "O":
                    rad_OMS.Checked = true;
                    txt_Chk_Rad.Text = "O";
                    break;
                case "A":
                    rad_AIR.Checked = true;
                    txt_Chk_Rad.Text = "A";
                    break;
                case "S":
                    rad_SEA.Checked = true;
                    txt_Chk_Rad.Text = "S";
                    break;
                case "C":
                    rad_Account.Checked = true;
                    txt_Chk_Rad.Text = "C";
                    break;
            }

            txt_Group_Name.Text = sGroup_Name.Trim();
            txt_Grp_t.Text= sGroup_Name.Trim();

        }

        private void grd_List2_Click(object sender, EventArgs e)
        {
            string sSMail = null;
            string sSeq = null;
            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_List_View2.FocusedRowHandle;

            if (rowHandle >= 0)
            {
                //=====
                sSMail = grd_List_View2.GetRowCellValue(rowHandle, "mail_addr").ToString();
                sSeq = grd_List_View2.GetRowCellValue(rowHandle, "seq").ToString();
            }


            txt_Seq.Text = sSeq;

        }

        private void grd_List3_Click(object sender, EventArgs e)
        {
            string sSMail = null;
            string sSeq = null;
            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_List_View3.FocusedRowHandle;

            if (rowHandle >= 0)
            {
                //=====
                sSMail = grd_List_View3.GetRowCellValue(rowHandle, "mail_addr").ToString();
                sSeq = grd_List_View3.GetRowCellValue(rowHandle, "seq").ToString();
            }


            txt_Seq.Text = sSeq;
        }

        private void cmdInput_Click(object sender, EventArgs e)
        {
            if (txt_Grp_t.Text == "")
            {
                XtraMessageBox.Show(" You have to Select Group Name ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txt_Group_Name.Focus();
                return;
            }
            else
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                Receipt_Save(Common.comVarUserID);
                Reference_Save(Common.comVarUserID);
                grd_List_View1.RefreshData();
                grd_List_View2.RefreshData();

                SearchList1();
                SearchList2();
            }
        }

        private void Receipt_Save(string sArg_User_ID)
        {
            //=====
            string sModule_f = null;
            string sGrp_t = null;
            string sGrp_t_Tmp = txt_Grp_t.Text;
            string sSeq = null;
            string sMail_Addr = null;

            string sReceipt_Delete = null;
            string sReceipt_Save = null;

            //=====
            sReceipt_Delete = f_co_mail_send_addr.delete_S(sArg_User_ID, sGrp_t_Tmp);

            for (int i = 0; i <= grd_List_View2.DataRowCount - 1; i++)
            {
                sModule_f = grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["module_f"]).ToString();
                sGrp_t = grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["grp_t"]).ToString();
                sSeq = grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["seq"]).ToString();
                sMail_Addr = grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["mail_addr"]).ToString();

                sReceipt_Save = f_co_mail_send_addr.create_S(sArg_User_ID, sModule_f, sGrp_t, sSeq, sMail_Addr);
            }
        }

        private void Reference_Save(string sArg_User_ID)
        {
            //=====
            string sModule_f = null;
            string sGrp_t = null;
            string sGrp_t_Tmp = txt_Grp_t.Text;
            string sSeq = null;
            string sMail_Addr = null;

            string sReceipt_Delete = null;
            string sReceipt_Save = null;

            //=====
            sReceipt_Delete = f_co_mail_send_addr.delete_R(sArg_User_ID, sGrp_t_Tmp);

            for (int i = 0; i <= grd_List_View3.DataRowCount - 1; i++)
            {
                sModule_f = grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["module_f"]).ToString();
                sGrp_t = grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["grp_t"]).ToString();
                sSeq = grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["seq"]).ToString();
                sMail_Addr = grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["mail_addr"]).ToString();

                sReceipt_Save = f_co_mail_send_addr.create_R(sArg_User_ID, sModule_f, sGrp_t, sSeq, sMail_Addr);
            }
        }

        private void txt_Receipt_Mail_KeyDown(object sender, KeyEventArgs e)
        {
            
        }
    }
}