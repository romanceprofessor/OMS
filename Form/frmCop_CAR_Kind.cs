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
using F_LOGIS_CODE.CommonA;
using System.IO;
using F_LOGIS_CODE.SQL;

namespace OMS.Form
{
    public partial class frmCop_CAR_Kind : DevExpress.XtraEditors.XtraForm
    {
        //=====
        string sDocument_Path_62 = @"\\203.242.218.62\oms\IMAGE\";
        string sDocument_Path_58 = @"\\203.242.218.58\oms\IMAGE\";
        string sDocument_Local_Path = "C:\\OMS\\IMAGE\\";

        public frmCop_CAR_Kind()
        {
            InitializeComponent();
        }

        private void frmCop_CAR_Kind_Load(object sender, EventArgs e)
        {
            Search_List();
        }

        private void Form_Clear()
        {
            txt_Car_Id.Text = "";
            txt_CarName.Text = "";
            txt_Car_Reg_No.Text = "";
            dtm_Buy_Date.Text = "";
            txt_Dest_Nu_Km.Text = "";
            mem_Remark.Text = "";
            txt_Car_F_Name.Text = "";
            txt_Car_File.Text = "";
            img_Car.Image = null;
        }

        private void lst_Car_DoubleClick(object sender, EventArgs e)
        {
            SqlDataReader dr_1, dr_Sub;
            string sCar_Reg_No = "", sBuy_Date="", sFile_Name="", sSch = "";
            //=====
            Cursor.Current = Cursors.WaitCursor;

            sCar_Reg_No = lst_Car.Text;
            if (sCar_Reg_No=="")
            {
                Form_Clear();
                txt_Dest_Nu_Km.Properties.ReadOnly = false;
                txt_Dest_Nu_Km.Properties.Appearance.BackColor = Color.White;
            }
            else
            {
                txt_Dest_Nu_Km.Properties.ReadOnly = true;
                txt_Dest_Nu_Km.Properties.Appearance.BackColor = Color.LightGray;

                dr_1 = f_sl_cop_car_kind.get_Cop_Car_Kind(sCar_Reg_No);
                if (dr_1.HasRows)
                {
                    dr_1.Read();
                    txt_Car_Id.Text = dr_1["car_id"].ToString().Trim();
                    txt_CarName.Text = dr_1["car_type"].ToString().Trim();
                    txt_Car_Reg_No.Text = dr_1["car_reg_no"].ToString().Trim();
                    sBuy_Date = dr_1["car_buy_date"].ToString().Trim();
                    if (sBuy_Date != "")
                    {
                        dtm_Buy_Date.Text = sBuy_Date.Substring(0, 4) + "-" + sBuy_Date.Substring(4, 2) + "-" + sBuy_Date.Substring(6, 2);
                    }
                    else
                    {
                        dtm_Buy_Date.Text = "";
                    }

                    sSch = dr_1["car_sch"].ToString().Trim();
                    if (sSch == "Y") chk_Sch.Checked = true;
                    else chk_Sch.Checked = false;

                    //====== Car img
                    if (dr_1["car_f_name"].ToString().Trim() != "")
                    {
                        sFile_Name = dr_1["car_f_name"].ToString().Trim();
                    }

                    cmd_Find.Enabled = false;
                    cmd_Car_Img_DEL.Enabled = false;
                    txt_Car_F_Name.Text = sFile_Name;
                    

                    //====== 누적 거리
                    dr_Sub = f_sl_cop_car_sub.get_Max_Nu_KM(sCar_Reg_No.Substring(sCar_Reg_No.Length - 4, 4));
                    if (dr_Sub.HasRows)
                    {
                        dr_Sub.Read();
                        string s;
                        s = dr_Sub["dest_nu_km"].ToString().Trim();
                        if (s == "")
                        {
                            txt_Dest_Nu_Km.Text = dr_1["car_dest_nu_km"].ToString().Trim();
                        }
                        else
                        {
                            txt_Dest_Nu_Km.Text = s;
                        }
                        
                    }
                    else
                    {
                        txt_Dest_Nu_Km.Text = dr_1["car_dest_nu_km"].ToString().Trim();
                    }
                    dr_Sub.Close();

                    mem_Remark.Text = dr_1["car_remark"].ToString().Trim();
                }
                dr_1.Close();
                
                cmd_View_Click(null, null);
            }

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void lst_Car_Click(object sender, EventArgs e)
        {
            lst_Car_DoubleClick(null, null);
        }

        private void lst_Car_KeyDown(object sender, KeyEventArgs e)
        {
            lst_Car_DoubleClick(null, null);
        }

        private void Search_List()
        {
            SqlDataReader dr_1 = f_sl_cop_car_kind.get_Cop_Car_Kind();
            string sCar_Name = "";

            lst_Car.Items.Clear();
            Form_Clear();
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    lst_Car.Items.Add(dr_1["car_reg_no"].ToString().Trim());
                }
            }
            lst_Car.Items.Add("");

            dr_1.Close();
            lst_Car_DoubleClick(null, null);
        }


        private void cmd_Save_Click(object sender, EventArgs e)
        {
            string sCar_Id = "";
            string sCar_Type = "", sSch = "", sReg_No = "", sReg_No_1 = "", sBuy_Date="", sDest_Nu_Km = "", sRemark = "";
            Boolean bCheck = false;
            SqlDataReader dr_1;
            
            sCar_Id = txt_Car_Id.Text.ToString() ;
            sCar_Type = txt_CarName.Text.Trim();
            sReg_No = txt_Car_Reg_No.Text.Trim();
            sBuy_Date = dtm_Buy_Date.Text.Trim().Replace("-", "");
            sDest_Nu_Km = txt_Dest_Nu_Km.Text.Trim();
            sRemark = mem_Remark.Text.Trim();

            if (chk_Sch.Checked == true) sSch = "Y";
            else sSch = "N";
           
            if(sCar_Type=="" || sReg_No=="" || sBuy_Date==""){
                XtraMessageBox.Show("No Items to insert...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            sReg_No_1 = sReg_No.Substring(sReg_No.Length - 4, 4);

            for (int i = 0; i < lst_Car.ItemCount; i++)
            {
                if (sReg_No == lst_Car.GetItemText(i).Trim())
                {
                    bCheck = true; //update
                }
            }

            if (sDest_Nu_Km == "") sDest_Nu_Km = "0";

                //===== Save
            if (bCheck == false)
                {
                    DialogResult sYesNo = XtraMessageBox.Show("Would you like to  Save...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() == "Cancel")
                        return;

                    dr_1 = f_sl_cop_car_kind.get_Max_Car_Id();
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();
                        sCar_Id = dr_1["car_id"].ToString().Trim();
                    }
                    dr_1.Close();

                    if(sCar_Id == "")
                    {
                        sCar_Id ="1";
                    }
                    else
                    {
                        sCar_Id = (Convert.ToInt32(sCar_Id)+1).ToString().Trim();
                    }

                    //saveDocument_Image(sCar_Id, sReg_No);  이미지는 수작업으로 등록합니다.
                    f_sl_cop_car_kind.save_Cop_Car_Kind(sCar_Id, sCar_Type, sReg_No, sReg_No_1, sBuy_Date, sDest_Nu_Km, sRemark, sSch);
 
                    if (sSch == "N")
                    {
                        f_sl_cop_car_main.delete_Cop_Car_Main(sReg_No_1);
                    }

                    Search_List();
                }
                else  // ==== Update
                {
                    DialogResult sYesNo = XtraMessageBox.Show("Would you like to up-date...?   ", "[ Update ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() == "Cancel")
                        return;

                    //saveDocument_Image(sCar_Id, sReg_No); 이미지는 수작업으로 등록합니다.
                    f_sl_cop_car_kind.update_Cop_Car_Kind(sCar_Id, sCar_Type, sReg_No, sReg_No_1, sBuy_Date, sRemark, sSch);
                    
                    if (sSch == "N")
                    {
                        f_sl_cop_car_main.delete_Cop_Car_Main(sReg_No_1);
                    }
                    Search_List();
                }

        }

        private void saveDocument_Image(string sArg_Car_Id, string sArg_Reg_No)
        {
            //=====
            string sDocument_Dir_62, sDocument_Dir_58, sSourceFile, sDestFile, sResult;
            string sCar_DIR = "", s_New_Car_F_Name = "";

            //=====
            sDocument_Dir_62 = sDocument_Path_62;
            sDocument_Dir_58 = sDocument_Path_58;

            //===== Car Image 저장
            if (txt_Car_F_Name.Text.Trim() != "")
            {
                s_New_Car_F_Name = "CAR_" + txt_Car_F_Name.Text.Trim();
                sSourceFile = txt_Car_File.Text.Trim();

                //===== 62번에 img 복사
                sDestFile = sDocument_Dir_62 + @"\" + s_New_Car_F_Name;
                File.Copy(sSourceFile, sDestFile, true);

                //===== 58번에 img 복사
                sDestFile = sDocument_Dir_58 + @"\" + s_New_Car_F_Name;
                File.Copy(sSourceFile, sDestFile, true);

                //===== Save Car File
                sResult = f_sl_cop_car_kind.update_Cop_Car_File(sArg_Car_Id, sArg_Reg_No, s_New_Car_F_Name);
            }
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            string sCar_Id = "";
            string sCar_Type = "", sReg_No = "", sReg_No_1 = "", sBuy_Date = "", sDest_Nu_Km = "", sRemark = "";

            sCar_Id = txt_Car_Id.Text.ToString();
            sReg_No = txt_Car_Reg_No.Text.Trim();
            sReg_No_1 = sReg_No.Substring(4,4);
            //===== Save
            if (sCar_Id == "")
            {
                XtraMessageBox.Show("No Items to Delete...!   ", "[ Delete ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            else  
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Error);
                if (sYesNo.ToString() == "Cancel")
                    return;

                f_sl_cop_car_kind.delete_Cop_Car_Kind(sCar_Id, sReg_No);
                f_sl_cop_car_main.delete_Cop_Car_Main(sReg_No_1);

                Search_List();
            }
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void cmd_Find_Click(object sender, EventArgs e)
        {
            OpenFileDialog _fileDialog = new OpenFileDialog();
            _fileDialog.Title = "[ Car Image ]";
            _fileDialog.Filter = "All File|*.*";

            if (_fileDialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
            {
                txt_Car_F_Name.Text = _fileDialog.SafeFileName;
                txt_Car_File.Text = _fileDialog.FileName;
            }
        }

        private void cmd_View_Click(object sender, EventArgs e)
        {
            //=====
            string sDocument_Dir = "", sF_Name ="" ;

            //=====
            sF_Name = txt_Car_F_Name.Text.Trim();

            //=====
            if (sF_Name != "")
            {
                sDocument_Dir = sDocument_Local_Path + sF_Name + @"";

                if (File.Exists(sDocument_Dir) == true)
                {
                    //=====
                    img_Car.Image = System.Drawing.Image.FromFile(sDocument_Dir);
                }
                else
                {
                    img_Car.Image = null;
                }
            }
            else
            {
                img_Car.Image = null;
            }

        }

        private void cmd_Car_Img_DEL_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sCar_Id = "", sReg_No = "", sCar_F_Name = "", sDocument_Local_Path = "";
            Boolean bCheck = false;

            //sDocument_Local_Path = "C:\\OMS\\IMAGE\\";
            sCar_Id=txt_Car_Id.Text.Trim();
            sReg_No=txt_Car_Reg_No.Text.Trim();
            sCar_F_Name = txt_Car_F_Name.Text.Trim();
            //=====
            if (sCar_F_Name != "")
            {
                //=====
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to delete it(Image File)...?   ", "[ Invoice Image Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                //===== 62번 서버 삭제
                if (File.Exists(sDocument_Path_62 + @"\" + sCar_F_Name) == true)
                {
                    File.Delete(sDocument_Path_62 + @"\" + sCar_F_Name); Application.DoEvents();
                    bCheck = true;
                }
                
                //===== 58번 서버 삭제
                if (File.Exists(sDocument_Path_58 + @"\" + sCar_F_Name) == true)
                {
                    File.Delete(sDocument_Path_58 + @"\" + sCar_F_Name); Application.DoEvents();
                    bCheck = true;
                }

                //===== 로컬 사진 삭제
                if (bCheck==true && File.Exists(sDocument_Local_Path + sCar_F_Name + @"") == true)
                {

                    File.Delete(sDocument_Local_Path + sCar_F_Name + @""); Application.DoEvents();
                }
                
                sResult = f_sl_cop_car_kind.update_Cop_Car_File(sCar_Id, sReg_No, "");

                //=====
                lst_Car_DoubleClick(null, null);
            }
        }
    }
}