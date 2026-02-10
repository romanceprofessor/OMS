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
using DevExpress.XtraScheduler;
using System.Data.SqlClient;
using DevExpress.XtraScheduler.Drawing;
using OMS.SQL;

namespace OMS.Form
{
    public partial class frmCop_CAR_Sch : DevExpress.XtraEditors.XtraForm
    {
        public frmCop_CAR_Sch()
        {
            InitializeComponent();
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void frmCop_CAR_Sch_Load(object sender, EventArgs e)
        {
            //=====
            txt_Year.Text = Common.comVarUserDate.Substring(0, 4);
            cbo_Month.Text = Common.comVarUserDate.Substring(4, 2);

            cmd_EmptyCar_Click(null, null);
        }

        private void cmd_NextMonth_Click(object sender, EventArgs e)
        {
            int month = cbo_Month.SelectedIndex + 1;
            if (month > 11)
            {
                txt_Year.Text = (int.Parse(txt_Year.Text) + 1).ToString();
                month = 0;
            }
            cbo_Month.SelectedIndex = month;

            Application.DoEvents();

            cmd_EmptyCar_Click(null, null);
        }

        private void cmd_PrevMonth_Click(object sender, EventArgs e)
        {
            int month = cbo_Month.SelectedIndex - 1;
            if (month < 0)
            {
                txt_Year.Text = (int.Parse(txt_Year.Text) - 1).ToString();
                month = 11;
            }
            cbo_Month.SelectedIndex = month;

            cmd_EmptyCar_Click(null, null);
        }

        private void cmd_EmptyCar_Click(object sender, EventArgs e)
        {
            SqlDataReader dr_Car, dr_Main, dr_Sub, dr_Day;
            Appointment appt;
            string sStart_Date = "", sEnd_Date = "";  // DB에서 가져온 날짜를 날짜형식으로 변환 해 appt에 넣을 변수. (20181101 -> 2018/11/01)
            string date_1, date_2, sAppt_Date=""; // 매 달 시작일과 말일.
            string sDay_End; // 마지막 날짜, 그 달의 날짜 수.
            string sOP_ID="", sOP_Name="", sDest="", sW_ID="", sW_DT="";
            int iCar_Count=0;
            int year, month, day;
            string sBuy_Date = "";
            DateTime dateValue;

            sch_1.Storage.Appointments.Clear();

            //=====
            switch (cbo_Month.Text)
            {
                case "01": { sDay_End = "31"; break; }
                case "02": { sDay_End = "28"; break; }
                case "03": { sDay_End = "31"; break; }
                case "04": { sDay_End = "30"; break; }
                case "05": { sDay_End = "31"; break; }
                case "06": { sDay_End = "30"; break; }
                case "07": { sDay_End = "31"; break; }
                case "08": { sDay_End = "31"; break; }
                case "09": { sDay_End = "30"; break; }
                case "10": { sDay_End = "31"; break; }
                case "11": { sDay_End = "30"; break; }
                case "12": { sDay_End = "31"; break; }
                default: { sDay_End = ""; break; }
            }

            date_1 = txt_Year.Text + "-" + cbo_Month.Text + "-" + "01";
            date_2 = txt_Year.Text + "-" + cbo_Month.Text + "-" + sDay_End;

            DateTime dYYYYMMDD_1 = Convert.ToDateTime(date_1);
            DateTime dYYYYMMDD_2 = Convert.ToDateTime(date_2);
            DateTime dImsi = dYYYYMMDD_1;


            sch_1.LimitInterval.Start = dYYYYMMDD_1;
            sch_1.LimitInterval.End = dYYYYMMDD_2;
            Application.DoEvents();

            sch_1.Refresh();
            sch_1.RefreshData();

            Application.DoEvents();


            //===== 데이터 있는지 가져와서 없으면 스케줄러에 날짜 별 차량 등록. 기본 세팅.
            dr_Main = f_sl_cop_car_main.get_Cop_Car_Main(dYYYYMMDD_1, dYYYYMMDD_2);
            if (!dr_Main.HasRows)
            {
                for (int i = 0; i < Int32.Parse(sDay_End); i++)//31일이면 0~30번.
                {
                    dr_Car = f_sl_cop_car_main.get_Cop_Car();
                    if (dr_Car.HasRows)
                    {
                        while (dr_Car.Read())
                        {
                            sBuy_Date = dr_Car["car_buy_date"].ToString().Trim();
                            dateValue = new DateTime(dImsi.Year, dImsi.Month, dImsi.Day);

                            //if (dateValue.ToString("dddd") != "토요일" && dateValue.ToString("dddd") != "일요일")
                            //{
                            //    DateTime d1 = DateTime.Parse(sBuy_Date.Substring(0, 4) + "/" + sBuy_Date.Substring(4, 2) + "/" + sBuy_Date.Substring(6, 2));
                            //    //DateTime d2 = dImsi;

                            //    if (d1 <= dImsi)
                            //    {
                            //        f_sl_cop_car_main.save_Cop_Car_Main(dImsi.ToString().Trim().Replace("-", "").Substring(0, 8), dr_Car["car_reg_no_1"].ToString().Trim());
                            //    }
                            //}

                            DateTime d1 = DateTime.Parse(sBuy_Date.Substring(0, 4) + "/" + sBuy_Date.Substring(4, 2) + "/" + sBuy_Date.Substring(6, 2));
                            if (d1 <= dImsi)
                            {
                                //===== 20191202 이후 매각된 차량번호 5891은 스케줄러에 표시X.
                                if(dImsi <= DateTime.Parse("2019-12-02") || dr_Car["car_reg_no_1"].ToString().Trim() != "5891")
                                {
                                    if (dImsi <= DateTime.Parse("2021-01-01") || dr_Car["car_reg_no_1"].ToString().Trim() != "2746")
                                    {
                                        f_sl_cop_car_main.save_Cop_Car_Main(dImsi.ToString().Trim().Replace("-", "").Substring(0, 8), dr_Car["car_reg_no_1"].ToString().Trim());
                                    }
                                    
                                }
                            }
                        }
                    }
                    dImsi = dImsi.AddDays(1);
                    dr_Car.Close();
                }
            }
            dr_Main.Close();


            dImsi = dYYYYMMDD_1;
            string sImsi_Reg = "";
            Boolean bImsi_Check = false;

            //====== 차량이 추가 된 경우 기존의 스케줄러에 추가된 차량 배치.
            dr_Car = f_sl_cop_car_kind.get_Cop_Car_Kind();
            if (dr_Car.HasRows)
            {
                while (dr_Car.Read()) 
                {
                    if (dr_Car["car_sch"].ToString().Trim() == "Y" && dr_Car["car_reg_no_1"].ToString().Trim() != "5891") // 스케줄러에 표시할 차량만. 매각X.
                    {
                        if (dr_Car["car_sch"].ToString().Trim() == "Y" && dr_Car["car_reg_no_1"].ToString().Trim() != "2746") // 스케줄러에 표시할 차량만. 매각X.
                        {
                            dImsi = dYYYYMMDD_1;
                            for (int i = 0; i < Int32.Parse(sDay_End); i++)
                            {
                                bImsi_Check = false;
                                sImsi_Reg = dr_Car["car_reg_no_1"].ToString().Trim(); // 차번호
                                sBuy_Date = dr_Car["car_buy_date"].ToString().Trim(); //차량의 구입날짜
                                dateValue = new DateTime(dImsi.Year, dImsi.Month, dImsi.Day);
                                DateTime d1 = DateTime.Parse(sBuy_Date.Substring(0, 4) + "/" + sBuy_Date.Substring(4, 2) + "/" + sBuy_Date.Substring(6, 2));//차의 구입날짜

                                //if (dateValue.ToString("dddd") != "토요일" && dateValue.ToString("dddd") != "일요일")
                                //{
                                //    if (d1 <= dImsi)
                                //    {
                                //        dr_Day = f_sl_cop_car_main.get_Cop_Car_Day(dImsi);
                                //        if (dr_Day.HasRows)
                                //        {
                                //            while (dr_Day.Read())
                                //            {
                                //                if (sImsi_Reg == dr_Day["car_reg_no"].ToString().Trim())
                                //                {
                                //                    bImsi_Check = true;
                                //                    break;
                                //                }
                                //            }
                                //        }
                                //        dr_Day.Close();
                                //        if (bImsi_Check == false)
                                //        {
                                //            f_sl_cop_car_main.save_Cop_Car_Main(dImsi.ToString().Trim().Replace("-", "").Substring(0, 8), sImsi_Reg);
                                //        }
                                //    }
                                //} 

                                if (d1 <= dImsi)
                                {
                                    dr_Day = f_sl_cop_car_main.get_Cop_Car_Day(dImsi);
                                    if (dr_Day.HasRows)
                                    {
                                        while (dr_Day.Read())
                                        {
                                            if (sImsi_Reg == dr_Day["car_reg_no"].ToString().Trim())
                                            {
                                                bImsi_Check = true;
                                                break;
                                            }
                                        }
                                    }
                                    dr_Day.Close();
                                    if (bImsi_Check == false)
                                    {
                                        f_sl_cop_car_main.save_Cop_Car_Main(dImsi.ToString().Trim().Replace("-", "").Substring(0, 8), sImsi_Reg);
                                    }
                                }
                                dImsi = dImsi.AddDays(1); //하루씩 차량검사
                            }
                        } // end if 2746 매각 
                    }// end if 5891 매각
                }
            }
            dr_Car.Close();

            //===== 다시 데이터 가져와서 뿌려주기.
            dr_Main = f_sl_cop_car_main.get_Cop_Car_Main(dYYYYMMDD_1, dYYYYMMDD_2);
            if (dr_Main.HasRows)
            {
                while (dr_Main.Read())
                {
                    //=====
                    sOP_ID=dr_Main["op_id"].ToString().Trim();
                    sOP_Name=dr_Main["op_name"].ToString().Trim();
                    sDest=dr_Main["dest"].ToString().Trim();
                    sW_ID=dr_Main["w_id"].ToString().Trim();
                    sW_DT=dr_Main["w_dt"].ToString().Trim();
                    if (sDest == "") sDest = "목적지 누락";
                    
                    //=====
                    sAppt_Date = dr_Main["op_date"].ToString().Trim();
                    year = Convert.ToInt32(sAppt_Date.Substring(0, 4));
                    month = Convert.ToInt32(sAppt_Date.Substring(4, 2));
                    day = Convert.ToInt32(sAppt_Date.Substring(6, 2));
                    dateValue = new DateTime(year, month, day);
                    string ss = "";
                    //=====
                    appt = sch_1.Storage.CreateAppointment(AppointmentType.Normal);
                    sStart_Date = sAppt_Date.Substring(0, 4) + "/" + sAppt_Date.Substring(4, 2) + "/" + sAppt_Date.Substring(6, 2);
                    sEnd_Date = sAppt_Date.Substring(0, 4) + "/" + sAppt_Date.Substring(4, 2) + "/" + sAppt_Date.Substring(6, 2);
                    appt.Start = Convert.ToDateTime(sStart_Date);
                    appt.End = Convert.ToDateTime(sEnd_Date);

                    //===== ex) 000 외 2명 
                    dr_Sub = f_sl_cop_car_sub.get_Cop_Car_Sub(dr_Main["op_date"].ToString().Trim(), dr_Main["op_date"].ToString().Trim(), "", dr_Main["car_reg_no"].ToString().Trim());
                    iCar_Count = 0;
                    if (sOP_Name != "")
                    {
                        ss = "▣ ";
                    }
                    else
                    {
                        ss = "□ ";
                    }
                    if (dr_Sub.HasRows)
                    {
                        while (dr_Sub.Read()) iCar_Count++;
                    }
                    dr_Sub.Close();

                    if (iCar_Count >= 2)
                    {
                        appt.Subject = ss + dr_Main["car_reg_no"].ToString().Trim() + " : " + sOP_Name + "_" + sDest + " 외 " + (iCar_Count - 1).ToString().Trim();
                    }
                    else if (iCar_Count == 1)
                    {
                        appt.Subject = ss + dr_Main["car_reg_no"].ToString().Trim() + " : " + sOP_Name + "_" + sDest;
                    }
                    else
                    {
                        appt.Subject = ss + dr_Main["car_reg_no"].ToString().Trim() + " : ";
                    }

                    appt.AllDay = true;
                    if (sOP_ID == "" && sOP_Name == "" && sW_ID == "" && sW_DT == "")//&& sDest == ""
                    {
                        appt.Description = "Black";
                    }
                    else
                    {
                        appt.Description = "DogderBlue";
                    }


                    sch_1.Storage.Appointments.Add(appt);
                                     
                }
            }
            dr_Main.Close();

            
        }

        //===== 데이터 배경 빨간색.
        private void sch_1_CustomDrawAppointmentBackground(object sender, CustomDrawObjectEventArgs e)
        {
            //=====
            AppointmentViewInfo viewinfo = e.ObjectInfo as AppointmentViewInfo;

            if (viewinfo.Description == "Black") {
                viewinfo.Appearance.BackColor = Color.Silver;  
            }
            if (viewinfo.Description == "DogderBlue")
            {
                viewinfo.Appearance.BackColor = Color.DodgerBlue;
            }
            viewinfo.Appearance.DrawBackground(e.Cache, e.Bounds);

            e.Handled = true;
        }

        private void sch_1_DoubleClick(object sender, EventArgs e)
        {
            //===== 선택한 날짜 구하기.selectedInterval.start
            string st = this.sch_1.SelectedInterval.Start.ToString(); //2018-11-12 00:00:00
            string ed = this.sch_1.SelectedInterval.End.AddDays(-1).ToString();
            string sToday = Common.GetSystemDate();
            string sSubject = "";
            SqlDataReader dr_1 = null;

            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            if (sch_1.SelectedAppointments.Count > 0)
            {
                sSubject = sch_1.SelectedAppointments[0].Subject.Substring(2,4);
            }
            else
            {
                sSubject = "";
            }

            st = Common.convert_Short_DateTime(st).Substring(0, 8);
            ed = Common.convert_Short_DateTime(ed).Substring(0, 8);

            dr_1 = f_sl_cop_car_main.get_Cop_Car(st, ed, sSubject); 

            if (!dr_1.HasRows) return;

            frmCop_CAR_Input _frm = new frmCop_CAR_Input(dr_1, "scheduler");
            _frm.FormSendEvent += new frmCop_CAR_Input.FormSendDataHandler(Refresh_Frm);
            _frm.Show();

            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        public void Refresh_Frm(object sender)
        {
            cmd_EmptyCar_Click(null, null);
        }

        //====== 데이터 왼쪽 정렬 & 데이터 글자 색상 지정
        private void sch_1_CustomDrawAppointment(object sender, CustomDrawObjectEventArgs e)
        {
            AppointmentViewInfo vi = e.ObjectInfo as AppointmentViewInfo;

            if (vi != null)
            {
                Rectangle r = e.Bounds;
                r.X += 5;
                r.Y += 3;
                if (vi.Appointment.Description == "Black")
                {
                    e.Cache.DrawString(vi.Appointment.Subject, vi.Appearance.Font, new SolidBrush(Color.Black), r, StringFormat.GenericDefault);
                }
                else
                {
                    e.Cache.DrawString(vi.Appointment.Subject, vi.Appearance.Font, new SolidBrush(Color.White), r, StringFormat.GenericDefault);
                }
                e.Handled = true;
            }
        }

        private void sch_1_EditAppointmentFormShowing(object sender, AppointmentFormEventArgs e)
        {
            e.Handled=true;
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            cmd_EmptyCar_Click(null, null);
        }
    }
}