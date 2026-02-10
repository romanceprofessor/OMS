using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using DevExpress.XtraEditors;
using System.IO;
using System.Net.Mime;
using System.Net.Mail;
using System.Net;
namespace OMS.CommonA
{
    class Mail
    {
        public static string Mail_Send_Form_Booking(string sArg_ID, string sArg_PW, string sArg_Sub,
                                                    string sArg_Receiver, string sArg_CC, string sArg_Content1,
                                                    string sArg_Content2, string sArg_Content3, string sArg_Content4,
                                                    string sArg_SHIPPER, string sArg_PIC,
                                                    string sArg_POL_POD, string sArg_Delivery, string sArg_LINE, string sArg_VESSEL_NAME, string sArg_SIZE_QTY,
                                                    string sArg_DOC_TIME, string sArg_ETD, string sArg_ETA, string sArg_Delivery_ETA, 
                                                    string sArg_CARGO_TIME, string sArg_BOOKING_NUMBER, string sArg_DATE,
                                                    string sArg_UP_PLACE, string sArg_UP_ADDR, string sArg_DOWN_PLACE, string sArg_DOWN_ADDR, string sArg_Up_Pick, string sArg_Down_Pick)
        {

            MailMessage mail = new MailMessage();

            mail.From = new MailAddress(sArg_ID, "FORMAN_SYSTEM", System.Text.Encoding.UTF8);
            mail.To.Add(sArg_Receiver);

            //=====
            if (sArg_CC != "")
                mail.CC.Add(sArg_CC);

            mail.Subject = sArg_Sub;
            mail.IsBodyHtml = true;
            mail.Body = "<font size=2 face=Tahoma>" +
                    sArg_Content1 +
            "<br>" + sArg_Content2 +

            "<br><p>SHIPPER : " + sArg_SHIPPER + "<br>" +
            "PIC : " + sArg_PIC + "</p><br>" +

            "<p>" + sArg_Content3 + "</p>" +
            "<p>" + sArg_Content4 + "</p>" +
            "</font>" +
          "<table border=0 cellspacing=0 cellpadding=0 style='width:810px;margin-left:-1.5pt;border-collapse:collapse'>" +

          //=====
          "<tr style='height:24.95pt'>" +
            "<td  nowrap colspan=2 style='width:180px;border-top:windowtext 1.5pt;border-left:windowtext 1.5pt;border-bottom:windowtext 1.0pt;border-right:black 1.0pt;border-style:solid;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma> POL - POD </font>" +
            "</p>" +
            "</td>" +
          "<td  nowrap style='width:250px;border-top:solid windowtext 1.5pt;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
               "<font size=2 face=Tahoma>" + sArg_POL_POD + "</font>" +
            "</p>" +
            "</td>" +
            "<td  nowrap colspan=2 style='width:180px;border-top:solid windowtext 1.5pt;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma> DELIVERY PORT </font>" +
            "</p>" +
            "</td>" +
            "<td width=200 nowrap colspan=2 style='width:200px;border-top:solid windowtext 1.5pt;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.5pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
               "<font size=2 face=Tahoma>" + sArg_Delivery + "</font>" +
            "</p>" +
            "</td>" +
            "</tr>" +
            //=====           

            "<tr style='height:24.95pt'>" +
            "<td width=187 nowrap colspan=2 style='width:140.0pt;border-top:none;border-left:solid windowtext 1.5pt;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + "VESSEL NAME" + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=220 style='width:140.0pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + sArg_VESSEL_NAME + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=187 nowrap colspan=2 style='width:140.0pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + "LINE" + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=200 nowrap colspan=2 style='width:140.0pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.5pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + sArg_LINE + "</font>" +
            "</p>" +
            "</td>" +
            "</tr>" +




            "<tr style='height:24.95pt'>" +
            "<td width=106 nowrap rowspan=2 style='width:79.35pt;border-top:none;border-left:solid windowtext 1.5pt;border-bottom:solid black 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + "CLS TIME" + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=81 nowrap style='width:60.65pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + "DOC" + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=220 nowrap style='width:140.0pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + sArg_DOC_TIME + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=72 nowrap style='width:53.8pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + "ETD" + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=115 nowrap style='width:86.2pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + sArg_ETD + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=68 nowrap style='width:40.95pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + "ETA" + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=132 nowrap style='width:99.05pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.5pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + sArg_ETA + "</font>" +
            "</p>" +
            "</td>" +
            "</tr>" +
            "<tr style='height:24.95pt'>" +
            "<td width=81 nowrap style='width:60.65pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p class=MsoNormal align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + "CARGO" + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=220 nowrap style='width:140.0pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + sArg_CARGO_TIME + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=72 colspan=2 nowrap style='width:53.8pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + "DELIVERY ETA" + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=115 colspan=2 nowrap style='width:86.2pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.5pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + sArg_Delivery_ETA + "</font>" +
            "</p>" +
            "</td>" +
            "</tr>" +
            "<tr style='height:24.95pt'>" +
            "<td width=187 nowrap colspan=2 style='width:140.0pt;border-top:none;border-left:solid windowtext 1.5pt;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + "BOOKING NO." + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=220 style='width:140.0pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + sArg_BOOKING_NUMBER + "</font>" +
            "</p>" +
            "</td>" +
            //"<td width=68 nowrap style='width:40.95pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            //"<p align=center style='text-align:center'>" +
            //"<font size=2 face=Tahoma>" + "SIZE/QTY" + "</font>" +
            //"</p>" +
            //"</td>" +
            //"<td width=132 nowrap style='width:99.05pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.5pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            //"<p align=center style='text-align:center'>" +
            //"<font size=2 face=Tahoma>" + sArg_SIZE_QTY + "</font>" +
            //"</p>" +
            //"</td>" +
            "<td width=187 nowrap colspan=2 style='width:140.0pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + "SIZE/QTY" + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=200 nowrap colspan=2 style='width:140.0pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.5pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + sArg_SIZE_QTY + "</font>" +
            "</p>" +
            "</td>" +
            "</tr>" +
            "<tr style='height:24.95pt'>" +
            "<td width=106 nowrap rowspan=2 style='width:79.35pt;border-top:none;border-left:solid windowtext 1.5pt;border-bottom:solid black 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'> " +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + "UP PLACE" + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=81 nowrap style='width:60.65pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'> " +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + "일시" + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=220 nowrap style='width:140.0pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + sArg_DATE + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=72 nowrap style='width:53.8pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'> " +
            "<p class=MsoNormal align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + "주소" + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=302 colspan=3 style='width:226.2pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.5pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p class=MsoNormal align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + sArg_UP_ADDR + "</font>" +
            "</p>" +
            "</td>" +
            "</tr>" +
            "<tr style='height:24.95pt'>" +
            "<td width=81 nowrap style='width:60.65pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p class=MsoNormal align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + "상차지" + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=220 style='width:140.0pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p class=MsoNormal align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + sArg_UP_PLACE + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=72 nowrap style='width:53.8pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'> " +
            "<p class=MsoNormal align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + "담당자" + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=302 colspan=3 style='width:226.2pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.5pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p class=MsoNormal align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + sArg_Up_Pick + "</font>" +
            "</p> </td> </tr>" +
            "<tr>" +
            "<tr style='height:24.95pt'>" +
            "<td width=106 nowrap rowspan=2 style='width:79.35pt;border-top:none;border-left:solid windowtext 1.5pt;border-bottom:solid black 1.5pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'> " +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + "DOWN PLACE" + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=81 nowrap style='width:60.65pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'> " +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + "일시" + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=220 nowrap style='width:140.0pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma></font>" +
            "</p>" +
            "</td>" +
            "<td width=72 nowrap style='width:53.8pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'> " +
            "<p class=MsoNormal align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + "주소" + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=302 colspan=3 style='width:226.2pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.5pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p class=MsoNormal align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + sArg_DOWN_ADDR + "</font>" +
            "</p>" +
            "</td>" +
            "</tr>" +
            "<tr style='height:24.95pt'>" +
            "<td width=81 nowrap style='width:60.65pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.5pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p class=MsoNormal align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + "하차지" + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=220 style='width:140.0pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.5pt;border-right:solid black 1.0pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p class=MsoNormal align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + sArg_DOWN_PLACE + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=72 nowrap style='width:53.8pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.5pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'> " +
            "<p class=MsoNormal align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + "담당자" + "</font>" +
            "</p>" +
            "</td>" +
            "<td width=302 colspan=3 style='width:226.2pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.5pt;border-right:solid black 1.5pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p class=MsoNormal align=center style='text-align:center'>" +
            "<font size=2 face=Tahoma>" + sArg_Down_Pick + "</font>" +
            "</p> </td> </tr>" +
            "<tr>" +
            "</table>" +
            "<font size=2 face=Tahoma>" +
            "<p> 이 메일 계정은 발송 메일 계정입니다. ( 수신 불가 )" +
            "<br>FORMAN SHIPPING CO.,LTD." +
            "<br>Room 1201, SEOULFOREST-IT VALLEY, 77, SEONGSUIL-RO," +
            "<br>SEONGDONG-GU, SEOUL 04790 KOREA" +
            "<br>TEL : 82-2-775-9550, FAX : 82-2-775-6966" +
            "<br>Website: www.iforman.co.kr" +
            "<br>===============================================" +
            "</font>";


            mail.BodyEncoding = System.Text.Encoding.UTF8;
            mail.SubjectEncoding = System.Text.Encoding.UTF8;            

            //====[2020.10.26 메일플러그 측에서 설정 확인한 내용] - 로그인 정보 없이 전송
            SmtpClient SmtpServer = new SmtpClient("MA35.mailplug.co.kr", 25);
            SmtpServer.DeliveryMethod = SmtpDeliveryMethod.Network;
            //SmtpServer.Credentials = new System.Net.NetworkCredential("FORMAN_SYSTEM@iforman.co.kr", "!FORMAN_SYS");

            try
            {
                //=====
                SmtpServer.Send(mail);
                return "OK";
            }
            catch (SmtpException)
            {
                //=====
                //string temp = string.Format("Error : {0}", e.StatusCode);
                string FAIL = string.Format("{0}", mail.To);
                return FAIL;
            }
            finally
            {
                mail.Dispose();
            }

        }




        public static string Mail_Send_Form_Booking_Air(string sArg_ID, string sArg_PW, string sArg_Sub,
                                                        string sArg_Receiver, string sArg_CC, string sArg_Content1,
                                                        string sArg_Content2, string sArg_Content3, string sArg_Content4,
                                                        string sArg_SHIPPER, string sArg_PIC,
                                                        string sArg_MBL_No, string sArg_HBL_No, string sArg_From_1, string sArg_To_1,
                                                        string sArg_FLT_No_1, string sArg_ETD_1, string sArg_ETA_1, string sArg_From_2, 
                                                        string sArg_To_2, string sArg_FLT_No_2, string sArg_ETD_2, string sArg_ETA_2, 
                                                        string sArg_From_3, string sArg_To_3, string sArg_FLT_No_3, string sArg_ETD_3, 
                                                        string sArg_ETA_3)
        {

            MailMessage mail = new MailMessage();
            string tbl_Content = null;
            string tbl_row_1 = "", tbl_row_2 = "", tbl_row_3 = "";

            if (sArg_From_1 != "")
            {
                tbl_row_1 = "<tr>" +
                                "<td>" + sArg_From_1 + "</td>" +
                                "<td>" + sArg_To_1 + "</td>" +
                                "<td>" + sArg_FLT_No_1 + "</td>" +
                                "<td>" + sArg_ETD_1 + "</td>" +
                                "<td>" + sArg_ETA_1 + "</td>" +
                            "</tr>";
            }

            if (sArg_From_2 != "")
            {
                tbl_row_2 = "<tr>" +
                                "<td>" + sArg_From_2 + "</td>" +
                                "<td>" + sArg_To_2 + "</td>" +
                                "<td>" + sArg_FLT_No_2 + "</td>" +
                                "<td>" + sArg_ETD_2 + "</td>" +
                                "<td>" + sArg_ETA_2 + "</td>" +
                            "</tr>";
            }

            if (sArg_From_3 != "")
            {
                tbl_row_3 = "<tr>" +
                                "<td>" + sArg_From_3 + "</td>" +
                                "<td>" + sArg_To_3 + "</td>" +
                                "<td>" + sArg_FLT_No_3 + "</td>" +
                                "<td>" + sArg_ETD_3 + "</td>" +
                                "<td>" + sArg_ETA_3 + "</td>" +
                            "</tr>";
            }
            tbl_Content = tbl_row_1 + tbl_row_2 + tbl_row_3;

            mail.From = new MailAddress(sArg_ID, "FORMAN_SYSTEM", System.Text.Encoding.UTF8);
            mail.To.Add(sArg_Receiver);

            //=====
            if (sArg_CC != "")
                mail.CC.Add(sArg_CC);

            mail.Subject = sArg_Sub;
            mail.IsBodyHtml = true;
            mail.Body = "<font size=2 face=VERDANA>" +
                    sArg_Content1 +
            "<br>" + sArg_Content2 + "<br><br>" +

            "<p>SHIPPER : " + sArg_SHIPPER + "</p>" +
            "<p>PIC : " + sArg_PIC + "</p><br>" +

            "<br><br><p>" + sArg_Content3 + "</p>" +
            "<p>" + sArg_Content4 + "</p><br><br>" +
            "<style>"+
                "table td{height:20px;border:1px solid #1F497D;text-align:center;font-family:VERDANA;font-size:13px;}" +
                "table td.back{background:#FD6B98;font-weight:bold;}" +
                "p{height:20px;margin:0;padding:0;}" +
            "</style>" +
            
            "<p><b>*FLIGHT SCHEDULE</b></p>"+
            "</font>" +
          "<table border=0 cellspacing=0 cellpadding=0 style='width:650px;border-collapse:collapse;text-align:center;'>" +
            "<colgroup><col width='100px'/><col width='100px'/><col width='150px'/><col width='150px'/><col width='150px'/></colgroup>" +           
            "<tr>" +
                "<td class='back' colspan='2'>MAWB NO.</td>"+
                "<td>" + sArg_MBL_No + "</td>" +
                "<td class='back'>HAWB NO.</td>" +
                "<td>" + sArg_HBL_No + "</td>" +
            "</tr>"+
            "<tr>"+
                "<td class='back'>FROM</td>" +
                "<td class='back'>TO</td>" +
                "<td class='back'>FLT NO</td>" +
                "<td class='back'>ETD</td>" +
                "<td class='back'>ETA</td>" +
            "</tr>"+
            tbl_Content +
          "</table>" +
            "<font size=2 face=VERDANA>" +
            "<p style='font-family:맑은 고딕;'> &nbsp;&nbsp; *상기의 스케줄은 항공사의 사정에 의해 변동될 수 있습니다. </p><br><br><br><br><br>" +
            "<p> 이 메일 계정은 발송 메일 계정입니다. ( 수신 불가 ) </p>" +
            "<br>FORMAN SHIPPING CO.,LTD." +
            "<br>Room 1201, SEOULFOREST-IT VALLEY, 77, SEONGSUIL-RO," +
            "<br>SEONGDONG-GU, SEOUL 04790 KOREA" +
            "<br>TEL : 82-2-775-9550, FAX : 82-2-775-6966" +
            "<br>Website: www.iforman.co.kr" +
            "<br>===============================================" +
            "</font>";


            mail.BodyEncoding = System.Text.Encoding.UTF8;
            mail.SubjectEncoding = System.Text.Encoding.UTF8;

            //====[2020.10.26 메일플러그 측에서 설정 확인한 내용] - 로그인 정보 없이 전송
            SmtpClient SmtpServer = new SmtpClient("MA35.mailplug.co.kr", 25);
            SmtpServer.DeliveryMethod = SmtpDeliveryMethod.Network;
            //SmtpServer.Credentials = new System.Net.NetworkCredential("FORMAN_SYSTEM@iforman.co.kr", "!FORMAN_SYS");

            try
            {
                //=====
                SmtpServer.Send(mail);
                return "OK";
            }
            catch (SmtpException)
            {
                //=====
                //string temp = string.Format("Error : {0}", e.StatusCode);
                string FAIL = string.Format("{0}", mail.To);
                return FAIL;
            }
            finally
            {
                mail.Dispose();
            }

        }


        public static string Mail_Send_Form(string sArg_ID,           string sArg_PW,            string sArg_Sub,
                                            string sArg_Receiver,     string sArg_CC,            string sArg_Content1,
                                            string sArg_Content2,     string sArg_Content3,      string sArg_Content4,
                                            string sArg_Vessel_Title, string sArg_ATA_ATD_Title, string sArg_ATA_ATD,   string sArg_HBL_Title,
                                            string sArg_Departure,    string sArg_HBL_NO,        string sArg_Vessel,    string sArg_POL,
                                            string sArg_POD,          string Cargo_Detail,
                                            string sArg_Advice,       string sArg_Notice,        string sArg_Notice2)
        {

            Attachment inline = new Attachment(@".\IMAGE\logo.jpg");
            inline.ContentDisposition.Inline = true;

            MailMessage mail = new MailMessage();

            mail.From = new MailAddress(sArg_ID, "FORMAN_SYSTEM", System.Text.Encoding.UTF8);
            mail.To.Add(sArg_Receiver);


            //=======
            inline.ContentId = "LOGO";
            inline.ContentType.MediaType = "image/Jpeg";
            //inline.ContentType.Name = Path.GetFileName(attachmentPath);
            mail.Attachments.Add(inline);
            //=======

            if (sArg_CC != "")
                mail.CC.Add(sArg_CC);

            mail.Subject = sArg_Sub;
            mail.IsBodyHtml = true;
            mail.Body = "<font size=2 face=Tahoma>" +
                    sArg_Content1 +
            "<br>"+ sArg_Content2 +
            "<p>" + sArg_Content3 +
            "<p>" + sArg_Content4 +
            "</font>" +
            "<table border=1 width=550 height=400>" +
            "<center>" +
            "<tr> <font size=2 face=Tahoma style=font-weight:bold> <td colspan=2 bgcolor=f9ffc8> " + sArg_Departure + " </font></td></tr>" +
            "<font size=2 face=Tahoma style=font-weight:bold>" +
            "<tr> <td bgcolor=f9ffc8> "+ sArg_HBL_Title +"</td> <td>" + sArg_HBL_NO + "</td> </tr>" +
            "<tr> <td bgcolor=f9ffc8>" + sArg_Vessel_Title + "</td> <td>" + sArg_Vessel + "</td> </tr>" +
            "<tr> <td bgcolor=f9ffc8> POL    </td> <td>" + sArg_POL + "</td> </tr>" +
            "<tr> <td bgcolor=f9ffc8> POD    </td> <td>" + sArg_POD + "</td> </tr>" +
            "<tr> <td bgcolor=f9ffc8> Cargo Detail </td> <td>" + Cargo_Detail + "</td> </tr>" +
            "<tr> <td bgcolor=f9ffc8>" + sArg_ATA_ATD_Title + "</td> <td>" + sArg_ATA_ATD + "</td> </tr>" +
            "<tr> <td colspan=2 bgcolor=f9ffc8> Detail Information </td></tr>" +
            "<tr> <td colspan=2>" + sArg_Advice +
            "</font>" +
            "<p>" +
            "<font size=2 face=Tahoma>" +
            sArg_Notice +
            "<br>" +
            sArg_Notice2 +
            "</font>" +
            "<p>" +
            "<font size=2 face=Tahoma style=font-weight:bold>" +
            "<img width='450' height='60' src='cid:" + inline.ContentId + "'/>" +
            "</td></tr>" +
            "</font>" +
            "</center> " +
            "</table>" +
            "<font size=2 face=Tahoma>" +
            "<p> 이 메일 계정은 발송 메일 계정입니다. ( 수신 불가 )" +
            "<br>FORMAN SHIPPING CO.,LTD." +
            "<br>Room 1201, SEOULFOREST-IT VALLEY, 77, SEONGSUIL-RO," +
            "<br>SEONGDONG-GU, SEOUL 04790 KOREA" +
            "<br>TEL : 82-2-775-9550, FAX : 82-2-775-6966" +
            "<br>Website: www.iforman.co.kr" +
            "<br>===============================================" +
            "</font>";


            mail.BodyEncoding = System.Text.Encoding.UTF8;
            mail.SubjectEncoding = System.Text.Encoding.UTF8;
            //ATT = new Attachment(sAttach);
            //mail.Attachments.Add(ATT);           

            //====[2020.10.26 메일플러그 측에서 설정 확인한 내용] - 로그인 정보 없이 전송
            SmtpClient SmtpServer = new SmtpClient("MA35.mailplug.co.kr", 25);
            SmtpServer.DeliveryMethod = SmtpDeliveryMethod.Network;
            //SmtpServer.Credentials = new System.Net.NetworkCredential("FORMAN_SYSTEM@iforman.co.kr", "!FORMAN_SYS");


            //ATT.Dispose();
            //mail.Dispose();

            //Attachment ATT;
            try
            {
                //=====
                SmtpServer.Send(mail);
                return "OK";
            }
            catch (SmtpException)
            {
                //=====
                //string temp = string.Format("Error : {0}", e.StatusCode);
                string FAIL = string.Format("{0}", mail.To);
                return FAIL;
            }
            finally
            {
                mail.Dispose();
            }

        }
    }


}
