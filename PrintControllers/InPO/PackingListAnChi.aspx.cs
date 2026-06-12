using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.IO;
using NPOI.HSSF.UserModel;
using NPOI.HPSF;
using NPOI.POIFS.FileSystem;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using System.Data;
using HSSFUtils;
using NPOI.HSSF;
using NPOI.HSSF.Util;
using NPOI.DDF;
using NPOI.HSSF.Model;
using NPOI.HSSF.Record;
using NPOI.HSSF.Record.Aggregates;
using NPOI.HSSF.Record.AutoFilter;
public partial class PrintControllers_PackingListAnChi_Default : System.Web.UI.Page
{
    public LinqDBDataContext db = new LinqDBDataContext();
    private String fmt0 = "#,##0", fmt0i0 = "#,##0.0", fmt0i00 = "#,##0.00", fmt0i000 = "#,##0.000";
    public string logo = "", sothapphan = "", inPDF = "";
    public InfoPrint infoPrint = PrintAnco2.GetInfoPrint();
    public HttpContext context = HttpContext.Current;

    protected void Page_Load(object sender, EventArgs e)
    {
        //try
        {
            var context = HttpContext.Current;
            sothapphan = PrintAnco2.GetDecimal(context.Request.QueryString["stp"], 1);
            string nameTemp = "(PO) PACKINGLIST.xls";
            string nameRpt = "PACKINGLIST-" + DateTime.Now.ToString("ddMMyyyy");

            String c_donhang_id = Request.QueryString["c_donhang_id"];
            //-kiem tra co bao nhieu Khach Hang
            string check_dtkd = String.Format(@"select distinct dh.md_doitackinhdoanh_id
			from c_dongdonhang ddh
			left join c_donhang dh on dh.c_donhang_id = ddh.c_donhang_id
			where N'{0}' like  N'%'+dh.c_donhang_id+'%'
			order by dh.md_doitackinhdoanh_id asc
			", c_donhang_id == null ? "" : c_donhang_id);
            //--
            DataTable dt_ck = mdbc.GetData(check_dtkd);
            if (dt_ck.Rows.Count > 1)
            {
                Response.Write("<h3>Đơn hàng không cùng Khách hàng</h3>");
            }
            else
            {
                decimal total_all = 0;
                string[] c_id = c_donhang_id.Split(',');
                for (int i = 0; i < c_id.Count(); i++)
                {
                    var pTang = (from p in db.c_phidonhangs where p.c_donhang_id.Equals(c_id[i]) && p.phitang.Equals(true) select p.phi).Sum();
                    var pGiam = (from p in db.c_phidonhangs where p.c_donhang_id.Equals(c_id[i]) && p.phitang.Equals(false) select p.phi).Sum();

                    decimal tang, giam;
                    tang = pTang == null ? 0 : pTang.Value;
                    giam = pGiam == null ? 0 : pGiam.Value;

                    decimal total = (decimal)mdbc.ExecuteScalar("select totalamount from c_donhang where c_donhang_id = @c_donhang_id", "@c_donhang_id", c_id[i]);
                    total = total + tang - giam;
                    total_all += total;
                }


                String totalWord = MoneyToWord.ConvertMoneyToText(String.Format("{0:#.00}", total_all)).Replace("Dollars", "").Replace("Cents", "").Replace("Cent", "");
                int j = totalWord.LastIndexOf("and");

                if ((j > 0) && (int.Parse(String.Format("{0:#.00}", total_all).Split('.')[1]) > 0))
                {
                    totalWord = totalWord.Insert(totalWord.Length, "cents");
                }

                //-- Lay sochungtu
                string soct_th = "";
                string count_sct = String.Format(@"select distinct dh.sochungtu
				from c_dongdonhang ddh
				left join c_donhang dh on dh.c_donhang_id = ddh.c_donhang_id
				where N'{0}' like  N'%'+dh.c_donhang_id+'%'
				order by dh.sochungtu asc
				", c_donhang_id == null ? "" : c_donhang_id);
                DataTable dt_ct = mdbc.GetData(count_sct);
                for (int i = 0; i < dt_ct.Rows.Count; i++)
                {
                    if (soct_th == "")
                        soct_th = "AS PER PROFORMA INVOICE NO.: " + dt_ct.Rows[i][0];
                    else
                        soct_th += ", " + dt_ct.Rows[i][0];
                }

                //-- Lay chungloai
                string cl_th = "";
                string count_cl = String.Format(@"select distinct cl.ta_ngan
				from c_dongdonhang ddh
				left join md_sanpham sp on sp.md_sanpham_id = ddh.md_sanpham_id
				left join md_chungloai cl on cl.md_chungloai_id = sp.md_chungloai_id
				left join c_donhang dh on dh.c_donhang_id = ddh.c_donhang_id
				where N'{0}' like  N'%'+dh.c_donhang_id+'%'
				order by cl.ta_ngan asc
				", c_donhang_id == null ? "" : c_donhang_id);
                DataTable dt_cl = mdbc.GetData(count_cl);
                for (int i = 0; i < dt_cl.Rows.Count; i++)
                {
                    if (cl_th == "")
                        cl_th = "" + dt_cl.Rows[i][0];
                    else
                        cl_th += ", " + dt_cl.Rows[i][0];
                }

				String select = String.Format(@"
				select B.*, 
				case when B.sl_inner > 1 then  round((((B.l1+B.w1)*(B.w1 + B.h1) / 5400 ) * B.sl_outer / B.sl_inner ) * B.noofpack + nkg, 2)
						else round(( ((l2+w2)*(w2+h2)) / 5400) * noofpack + nkg, 2)
						end as gkg
				from (
				select
				FORMAT(GETDATE(), 'dd/MM/yyyy') as ngaylap
				, dh.sochungtu
				, dtkd.ten_dtkd
				, dtkd.diachi
				, dtkd.tel
				, dtkd.fax 
				, dh.portdischarge as cang_n
				, cx.ten_cangbien as cang_x
				, FORMAT(dh.shipmenttime, 'dd/MM/yyyy') as shipmenttime
				, pmt.ten_paymentterm
				, sp.ma_sanpham
                , ddh.ma_sanpham_khach as ma_sanpham_khach
				, sp.mota_tiengviet
				, sp.mota_tienganh
				, hs.hscode
				, ddh.soluong
				, ddh.giafob
				, case when ddh.sl_outer = 0 then 0 else (round((ddh.l2 * ddh.h2 * ddh.w2/1000000 * ddh.soluong/ddh.sl_outer), 3)) end as totalcbm
				, dh.discount
				, trl.ten_trongluong
				, ddh.sl_outer
				, ddh.sl_inner
				, dvt_outer.ten_dvt as dvt_outer
				, dvt_inner.ten_dvt as dvt_inner
				, dvt.ten_dvt
				, ddh.l1, ddh.w1, ddh.h1
				, ddh.l2, ddh.w2, ddh.h2, ddh.v2
                , dg.nw1 as nw1, dg.gw1 as gw1
                , CONCAT(ddh.sl_inner,' ' + dvt_inner.ten_dvt) as packing
				, (SELECT dbo.f_convertKgToPounds(sp.trongluong, dh.md_trongluong_id)) as trongluong
				, (SELECT dbo.f_convertKgToPounds(sp.trongluong, dh.md_trongluong_id)) * ddh.soluong as nkg
				, case when ddh.sl_outer = 0 then 0 else round(ddh.soluong/ddh.sl_outer, 1) end as noofpack
				, '{1}' as money
				, '{2}' as sochungtu_th
				, N'{3}' as chungloai_th
				from c_dongdonhang ddh
				left join c_donhang dh on dh.c_donhang_id = ddh.c_donhang_id
				left join md_sanpham sp on sp.md_sanpham_id = ddh.md_sanpham_id
				left join md_hscode hs on hs.md_hscode_id = sp.md_hscode_id
				left join md_doitackinhdoanh dtkd on dtkd.md_doitackinhdoanh_id = dh.md_doitackinhdoanh_id
				left join md_paymentterm pmt on dh.md_paymentterm_id = pmt.md_paymentterm_id
				left join md_cangbien cx on cx.md_cangbien_id = dh.md_cangbien_id
				left join md_donggoi dg on dg.md_donggoi_id = ddh.md_donggoi_id
				left join md_donvitinh dvt_outer on dvt_outer.md_donvitinh_id = dg.dvt_outer
				left join md_donvitinh dvt_inner on dvt_inner.md_donvitinh_id = dg.dvt_inner
				left join md_donvitinhsanpham dvt on dvt.md_donvitinhsanpham_id = sp.md_donvitinhsanpham_id
				left join md_trongluong trl on trl.md_trongluong_id = dh.md_trongluong_id
				where N'{0}' like  N'%'+dh.c_donhang_id+'%'
				
				)B order by B.sochungtu asc, B.ma_sanpham asc
				", c_donhang_id == null ? "" : c_donhang_id, totalWord, soct_th, cl_th.ToUpper());
                string sql = select;

                inPDF = "2";
                var task = new System.Threading.Tasks.Task(() =>
                {
                    viewReport(sql);
                });

                PrintAnco2.exportDataWithType(task, sql, inPDF, nameTemp, nameRpt, ReportViewer1, true);
            }
        }
        //catch (Exception ex)
        {
            //Response.Write(String.Format("<h3>Quá trình chiếc xuất xảy ra lỗi {0}</h3>", ex.Message));
        }
    }

    public void viewReport(String SqlQuery)
    {

    }
}
