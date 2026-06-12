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
public partial class PrintControllers_InvoiceAnChi_Default : System.Web.UI.Page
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
            string nameTemp = "(PO) COMMERCIAL_INVOICE.xls";
            string nameRpt = "COMMERCIAL_INVOICE-" + DateTime.Now.ToString("ddMMyyyy");
            string moc_anchi = "images/more/moc_anchi.jpg";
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
                decimal total_all = 0, total = 0;
                string[] c_id = c_donhang_id.Split(',');
                for (int i = 0; i < c_id.Length; i++)
                {
                    var pTang = (from p in db.c_phidonhangs where p.c_donhang_id.Equals(c_id[i]) && p.phitang.Equals(true) select p.phi).Sum();
                    var pGiam = (from p in db.c_phidonhangs where p.c_donhang_id.Equals(c_id[i]) && p.phitang.Equals(false) select p.phi).Sum();
                    var pdgvc = db.c_donhangs.Where(s => s.c_donhang_id.Equals(c_id[i]) & s.cpdg_vuotchuan != null).ToList().Sum(s => s.cpdg_vuotchuan.GetValueOrDefault(0));
                    decimal tang, giam;
                    tang = pTang == null ? 0 : pTang.Value;
                    giam = pGiam == null ? 0 : pGiam.Value;

                    double totalDB = (double)mdbc.ExecuteScalar(@"
                        declare @discount numeric(18, 6) = isnull((select discount from c_donhang where c_donhang_id = @c_donhang_id), 0)
                        select a.total -
                        cast(a.total * @discount / 100 as decimal(18, 2)) 
                        from (
	                        select sum(amount) as total
	                        from (
		                        select a.hehang, a.amount - round(a.amount * a.discount / 100, 2) as amount
		                        from (
			                        select a.hehang, a.discount, sum(a.amount) as amount
			                        from (
				                        select
					                        dh.soluong * (isnull(dh.giachuan, dh.giafob)) as amount,
					                        isnull(dh.discount, 0) as discount,
					                        isnull(dh.phi, 0) as phi,
					                        SUBSTRING(sp.ma_sanpham,0,3) as hehang
				                        from 
					                        c_dongdonhang dh
					                        left join md_sanpham sp on sp.md_sanpham_id = dh.md_sanpham_id
				                        where 
					                        c_donhang_id = @c_donhang_id
			                        )a
			                        group by hehang, discount
		                        )a
	                        )a
                        )a
                    "
                    , "@c_donhang_id"
                    , c_id[i]);

                    total = (decimal)totalDB;
                    total = total + tang - giam + pdgvc;
                    total_all += total;
                }


                String totalWord = MoneyToWord.ConvertMoneyToText(total_all.ToString()).Replace("Dollars", "");

                int j = totalWord.LastIndexOf("and");

                if (totalWord.Contains("Cents") | totalWord.Contains("Cent"))
                {
                    totalWord = totalWord.Replace("Cents", "").Replace("Cent", "");
                    totalWord = totalWord.Insert(totalWord.Length, "cents");
                }
                else
                {
                    totalWord = totalWord.Replace("Cents", "").Replace("Cent", "");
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
				SELECT B.*
				FROM (select
				FORMAT(GETDATE(), 'dd/MM/yyyy') as ngaylap
				, dh.c_donhang_id
				, dh.sochungtu
                , isnull(dh.cpdg_vuotchuan, 0) as cpdg_vuotchuan
				, dtkd.ten_dtkd
				, dtkd.diachi
				, dtkd.tel
				, dtkd.fax 
				, dh.portdischarge as cang_n
				, cx.ten_cangbien as cang_x
				, FORMAT(dh.shipmenttime, 'dd/MM/yyyy') as shipmenttime
				, pmt.ten_paymentterm
				, sp.ma_sanpham
                , ddh.ma_sanpham_khach
				, sp.mota_tiengviet
				, sp.mota_tienganh
				, ddh.soluong
				, isnull(ddh.giachuan, ddh.giafob) as giafob
                , ddh.discount as disHH
				, dh.totalcbm
                , dh.discount_hehang_value
				, convert(decimal(18,2) ,dh.discount) as discount
				, trl.ten_trongluong
				, dg.sl_outer
				, dg.sl_inner
				, dvt_outer.ten_dvt as dvt_outer
				, dvt_inner.ten_dvt as dvt_inner
				, dvt.ten_dvt
				, ddh.l1, ddh.w1, ddh.h1
				, ddh.l2, ddh.w2, ddh.h2, ddh.v2
				, case when dh.md_trongluong_id is not null then dg.sl_outer * (SELECT dbo.f_convertKgToPounds(sp.trongluong, dh.md_trongluong_id)) else 0 end as n_w_outer
				, case when dh.md_trongluong_id is not null then dg.sl_inner * (SELECT dbo.f_convertKgToPounds(sp.trongluong, dh.md_trongluong_id)) else 0 end as n_w_inner
				, (ddh.l2 + ddh.w2) * (ddh.w2 * ddh.h2) / 5400 as t_thung_outer
				, (ddh.l1 + ddh.w1) * (ddh.w1 * ddh.h1) / 5400 as t_thung_inner
				, '{1}' as money
                , (select 'ANCHI COMPANY LIMITED Account No. : ' + thongtin from md_nganhang where dh.md_nganhang_id = md_nganhang_id) as thongtinnganhang
				, '{2}' as sochungtu_th
				, N'{3}' as chungloai_th
                , '{4}' as picture_anchi
				from c_dongdonhang ddh
				left join c_donhang dh on dh.c_donhang_id = ddh.c_donhang_id
				left join md_sanpham sp on sp.md_sanpham_id = ddh.md_sanpham_id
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
				", c_donhang_id == null ? "" : c_donhang_id, totalWord, soct_th, cl_th.ToUpper(), moc_anchi);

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
