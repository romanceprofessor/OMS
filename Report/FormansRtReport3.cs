using System;
using System.Drawing;
using System.Collections;
using System.ComponentModel;
using DevExpress.XtraReports.UI;
using System.Data;
namespace OMS.Report
{
    public partial class FormanRtReport3 : DevExpress.XtraReports.UI.XtraReport

    {
        public FormanRtReport3()
        {
            InitializeComponent();
            Detail.PageBreak = PageBreak.None;
           
        }
        public void SetDataSource(DataTable dataTable)
        {
            // 리포트의 데이터 소스 설정
            this.DataSource = dataTable;

            // XRTable의 각 셀에 데이터 바인딩 설정
            xrTableCellDate.DataBindings.Add("Text", dataTable, "g_date1"); // 날짜
            xrTableCellUse.DataBindings.Add("Text", dataTable, "g_use1");  // 사용량
            xrTableCellCost.DataBindings.Add("Text", dataTable, "g_cost1"); // 비용
            xrTableCellBill.DataBindings.Add("Text", dataTable, "g_bill1"); // 청구 금액
        }
    }
}
