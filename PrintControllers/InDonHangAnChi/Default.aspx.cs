using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using DevExpress.XtraReports.UI;
using System.Data.SqlClient;
using System.Data;
using System.IO;


public partial class PrintControllers_InDonHangAnChi_Default : System.Web.UI.Page
{
    public LinqDBDataContext db = new LinqDBDataContext();
    public string logo = "", sothapphan = "", inPDF = "";
    public InfoPrint infoPrint = PrintAnco2.GetInfoPrint();
    public HttpContext context = HttpContext.Current;
    decimal discountPO = 0;
    string type = "excel";
    string c_donhang_id = "";
    bool poQR = false;
    string tbl = "c_donhang", tblChild = "c_dongdonhang";
    c_donhang dhClone;
    protected void Page_Load(object sender, EventArgs e)
    {
        var context = HttpContext.Current;
        sothapphan = PrintAnco2.GetDecimal(context.Request.QueryString["stp"], 1);
        string nameTemp = "(PO) PROFORMAINVOICE.xls";
        string nameRpt = "PROFORMAINVOICE-" + DateTime.Now.ToString("ddMMyyyy");
        //STT
        c_donhang_id = Request.QueryString["c_donhang_id"];
        type = Request.QueryString["type"];
        var dh = db.c_donhangs.Where(s => s.c_donhang_id == c_donhang_id).FirstOrDefault();
        if (dh == null)
        {
            tbl += "qr";
            tblChild += "qr";
            var dhqr = db.c_donhangqrs.Where(s => s.c_donhangqr_id == c_donhang_id).FirstOrDefault();
            dh = new c_donhang();
            dh.c_donhang_id = dhqr.c_donhangqr_id;
            dh.discount_hehang = dhqr.discount_hehang;
            dh.discount = dhqr.discount;
            dh.phanbodiscount = false;
            dh.discount_hehang_value = dhqr.discount_hehang_value;
            dh.cont20 = dhqr.cont20;
            dh.cont40 = dhqr.cont40;
            dh.cont40hc = dhqr.cont40hc;
            dh.cont45 = dhqr.cont45;
            dh.contle = dhqr.contle;
        }

        dhClone = dh.Clone();

        var helper = new VNN_Helper();
        helper.db = db;
        helper.dh = dhClone;

        discountPO = dh.discount_hehang.GetValueOrDefault(false) ? 0 : dh.discount.GetValueOrDefault(0);
        dh.discount = dh.phanbodiscount.GetValueOrDefault(false) == true ? 0 : dh.discount;
        dh.discount_hehang = dh.phanbodiscount.GetValueOrDefault(false) == true ? false : dh.discount_hehang;
        dh.discount_hehang_value = dh.phanbodiscount.GetValueOrDefault(false) == true ? "" : dh.discount_hehang_value;

        var pTang = (from p in db.c_phidonhangs where p.c_donhang_id.Equals(c_donhang_id) && p.phitang.Equals(true) select p.phi).Sum();
        var pGiam = (from p in db.c_phidonhangs where p.c_donhang_id.Equals(c_donhang_id) && p.phitang.Equals(false) select p.phi).Sum();

        string diengiaicong = "";
        string diengiaitru = "";

        foreach (c_phidonhang phi_1 in db.c_phidonhangs.Where(p => p.c_donhang_id.Equals(c_donhang_id) && p.phitang.Equals(true)))
        {
            // md_doitackinhdoanh dtkd = db.md_doitackinhdoanhs.FirstOrDefault(s => s.md_doitackinhdoanh_id == phi_1.md_doitackinhdoanh_id);
            // diengiaicong += dtkd.ten_dtkd + ", ";
            diengiaicong += phi_1.mota + ", ";
        }
        if (diengiaicong.Length > 0)
        {
            diengiaicong = diengiaicong.Substring(0, diengiaicong.Length - 2);
        }
        foreach (c_phidonhang phi_2 in db.c_phidonhangs.Where(p => p.c_donhang_id.Equals(c_donhang_id) && p.phitang.Equals(false)))
        {
            // md_doitackinhdoanh dtkd = db.md_doitackinhdoanhs.FirstOrDefault(s => s.md_doitackinhdoanh_id == phi_2.md_doitackinhdoanh_id);
            // diengiaitru += dtkd.ten_dtkd + ", ";
            diengiaitru += phi_2.mota + ", ";
        }
        if (diengiaitru.Length > 0)
        {
            diengiaitru = diengiaitru.Substring(0, diengiaitru.Length - 2);
        }

        decimal tang, giam;
        tang = pTang == null ? 0 : pTang.Value;
        giam = pGiam == null ? 0 : pGiam.Value;

        var ddh = (
            from c in db.c_dongdonhangs
            join b in db.md_sanphams on c.md_sanpham_id equals b.md_sanpham_id
            where c.c_donhang_id.Equals(dhClone.c_donhang_id)
            select new VNN_Helper.dongDonHangVNN { c = c, code_cl = b.ma_sanpham.Substring(0, 2) }
        ).ToList();

        #region Tính tổng tiền
        decimal total = helper.layTongGiaTriDonHang(ddh);

        total = total + tang - giam;

        total += ddh.Sum(s => s.c.chiphidonggoi.GetValueOrDefault(0) * s.c.soluong.GetValueOrDefault(0));
        #endregion Tính tổng tiền

        String totalWord = helper.doiTienThanhChu(true, total);

        String no_cont = "";

        if (dh.cont20 != null)
        {
            if (dh.cont20.Value.Equals(0))
            {
                no_cont += "";
            }
            else
            {
                no_cont += String.Format(" {0} x 20\" ", dh.cont20.Value);
            }
        }

        if (dh.cont40 != null)
        {
            if (dh.cont40.Value.Equals(0))
            {
                no_cont += "";
            }
            else
            {
                no_cont += String.Format("+ {0} x 40\" ", dh.cont40.Value);
            }
        }

        if (dh.cont40hc != null)
        {
            if (dh.cont40hc.Value.Equals(0))
            {
                no_cont += "";
            }
            else
            {
                no_cont += String.Format("+ {0} x 40HC ", dh.cont40hc.Value);
            }
        }

        if (dh.cont45 != null)
        {
            if (dh.cont45.Value.Equals(0))
            {
                no_cont += "";
            }
            else
            {
                no_cont += String.Format("+ {0} x 45\" ", dh.cont45.Value);
            }
        }

        if (dh.contle != null)
        {
            if (dh.contle.Value.Equals(0))
            {
                no_cont += "";
            }
            else
            {
                no_cont += String.Format("+ {0} x LCL ", dh.contle.Value);
            }
        }
        if (!no_cont.Equals(""))
        {
            no_cont = no_cont.Substring(1);
        }

        string select = string.Format(@"
             SELECT 
                 B.*
                 , CASE
				     WHEN B.sl_inner = 0
				     THEN B.n_w_inner + B.t_thung_outer

				     WHEN B.dvt_inner like N'%ctn%' and B.dvt_outer like N'%ctn%'
				     THEN B.n_w_master + B.t_thung_outer

				     WHEN B.dvt_inner like N'%ctn%' and B.dvt_outer like N'%pal%'
				     THEN B.g_w_inner + 20

				     WHEN B.dvt_inner like N'%ctn%' and B.dvt_outer like N'%crt%'
				     THEN B.g_w_inner + 5

				     WHEN B.dvt_inner like N'%bun%' and B.dvt_outer like N'%crt%'
				     THEN B.g_w_inner + 5

				     WHEN B.dvt_inner like N'%bun%' and B.dvt_outer like N'%pal%'
				     THEN B.g_w_inner + 20

				     WHEN B.sl_inner = 0 and B.dvt_outer like N'%pal%'
				     THEN B.g_w_inner + 25
				 ELSE 0 END as g_w_master
			 FROM
			 (
                 SELECT 
                     A.*
                     , A.giafob * A.soluong as amount
                     , (select dbo.get_commodity(N'{0}') )  + ' products' as commodity
                     , '{1}' as money
                     , '{4}' as diengiaicong
                     , '{5}' as diengiaitru
                     , isnull('{6}',0) as phicong
                     , isnull('{7}',0) as phitru
                     , N'{8}' as no_cont
                     , (case when isnull(A.phanbodiscount, 0) = 1 then A.discountHHVal else null end) as discountHH
                     , CASE
					     WHEN A.dvt_inner like N'%bun%'
					     THEN A.n_w_inner + 0.5
					     WHEN A.dvt_inner like N'%crt%'  
					     THEN A.n_w_inner + 3
					     WHEN A.dvt_inner like N'%ctn%'  
					     THEN A.n_w_inner + t_thung_inner
					 ELSE 0 END as g_w_inner
                    
				 FROM (
                     select 
						 dh.{9}_id
						 , dh.sochungtu
                         , dh.phanbodiscount
                         , dh.customer_order_no
						 , dtkd.ten_dtkd
                         , dtkd.diachi
                         , dtkd.tel
                         , dtkd.fax
						 , dh.payer
                         , FORMAT(dh.ngaylap, 'dd/MM/yyyy') as ngaylap
						 , sp.ma_sanpham
                         , '' as hinhanh
						 , convert(nvarchar,isnull(ddh.sl_inner, 0)) + ' ' + dvt_inner.ten_dvt as ten_donggoi_inner
						 , convert(nvarchar,isnull(ddh.sl_outer, 0)) + ' ' + dvt_outer.ten_dvt as ten_donggoi_outer
						 , ddh.ma_sanpham_khach
                         , ddh.mota_tienganh
						 , ddh.sl_outer
                         , ddh.sl_inner
						 , (case ddh.sl_outer when 0 then ' ' else (cast(ddh.sl_outer as nvarchar) + ' '+ (select ten_dvt from md_donvitinh where md_donvitinh_id = dg.dvt_outer)) end) as ten_donggoi
						 , ddh.soluong
                         , (case when isnull(dh.discount, 0) > 0 then isnull(dh.discount, 0) else isnull(ddh.discount, 0) end) as discountHHVal
                         , dvt.ten_dvt as dvt_sp
                         , [dbo].[admin_layGiaFOB] (dh.phanbodiscount, dh.discount, dh.dongtienISO, ddh.giafob, ddh.phi, ddh.discount) as giafob
                         , isnull('{2}', 0) as dis
						 , cast('{2}' as decimal(18,6)) as dis1
                         , N'{3}' as discount_hehang_value

                         , isnull(ddh.giachuan, ddh.giafob) as giachuan
                         , isnull(ddh.phi, 0) as phi
						 , sp.l_cm, sp.w_cm, sp.h_cm, sp.l_inch, sp.w_inch, sp.h_inch
                         , FORMAT(dh.shipmenttime, 'dd/MM/yyyy') as shipmenttime
                         , cb.ten_cangbien
                         , pmt.ten_paymentterm
                         , dh.ghichu
                         , ('In favor of ANCHI COMPANY LIMITED Account No. : ' + ngh.thongtin) as mota
						 , ddh.v2 as cbm
                         , (sp.trongluong * ddh.soluong) as trongluong
                         , (case ddh.sl_outer when 0 then 0 else (ddh.soluong / ddh.sl_outer) end ) as ofpack
						 , (case dg.sl_inner when 0 then ' ' else (cast(dg.sl_inner as nvarchar) + ' '+ (select ten_dvt from md_donvitinh where md_donvitinh_id = dg.dvt_inner)) end) as sl_inner_
						 , dh.portdischarge
                         , CASE WHEN dh.hoahong is null THEN 0 ELSE dh.hoahong END as hoahong
						 , (case when md_nguoilienhe_id is null then '' else (select ma_dtkd from md_doitackinhdoanh where md_doitackinhdoanh_id = dh.md_nguoilienhe_id) end) as nguoinhan
						 , ddh.l1, ddh.w1, ddh.h1 , ddh.l2, ddh.w2, ddh.h2, hs.hscode as ma_hscode
						 , dvt_outer.ten_dvt as dvt_outer
						 , dvt_inner.ten_dvt as dvt_inner
						 , (ddh.l2 + ddh.w2) * (ddh.w2 * ddh.h2) / 5400 as t_thung_outer
						 , (ddh.l1 + ddh.w1) * (ddh.w1 * ddh.h1) / 5400 as t_thung_inner
						 , case when dh.md_trongluong_id is not null then dg.sl_outer * sp.trongluong else 0 end as n_w_master
						 , case when dh.md_trongluong_id is not null then dg.sl_inner * sp.trongluong else 0 end as n_w_inner
						 , kt.ten_kichthuoc
                         , tl.ten_trongluong
                         , ddh.barcode
                         , isnull(ddh.chiphidonggoi, 0) as cpdg_vuotchuan
                         , dmhh.ten_danhmuc
                         , hhdq.mota as ttdq
                         , dg.mota as ghichudonggoi
                         , dg.vtdg2
                         , dg.nw2
                         , dg.gw2
					 from
						 {9} dh
						 left join {10} ddh on dh.{9}_id = ddh.{9}_id
						 left join md_doitackinhdoanh dtkd on dh.md_doitackinhdoanh_id = dtkd.md_doitackinhdoanh_id
						 left join md_sanpham sp on ddh.md_sanpham_id = sp.md_sanpham_id
                         left join md_danhmuchanghoa dmhh ON dmhh.md_danhmuchanghoa_id = sp.md_tinhtranghanghoa_id
						 left join md_donggoi dg on ddh.md_donggoi_id = dg.md_donggoi_id
						 left join md_donvitinh dvt_outer on dvt_outer.md_donvitinh_id = dg.dvt_outer
						 left join md_donvitinh dvt_inner on dvt_inner.md_donvitinh_id = dg.dvt_inner				
						 left join md_donvitinhsanpham dvt on sp.md_donvitinhsanpham_id = dvt.md_donvitinhsanpham_id
						 left join md_cangbien cb on dh.md_cangbien_id = cb.md_cangbien_id
						 left join md_paymentterm pmt on dh.md_paymentterm_id = pmt.md_paymentterm_id
						 left join md_nganhang ngh on dh.md_nganhang_id = ngh.md_nganhang_id
						 left join md_kichthuoc kt on dh.md_kichthuoc_id = kt.md_kichthuoc_id
						 left join md_trongluong tl on dh.md_trongluong_id = tl.md_trongluong_id
						 left join md_hscode hs on sp.md_hscode_id = hs.md_hscode_id
                         left join md_hanghoadocquyen hhdq on hhdq.md_sanpham_id = sp.md_sanpham_id and hhdq.md_doitackinhdoanh_id = dtkd.md_doitackinhdoanh_id
                     where 1=1
				 ) A
             ) B
			 where B.{9}_id = N'{0}' 
             order by B.ma_sanpham asc"
            , c_donhang_id == null ? "" : c_donhang_id
            , totalWord
            , dh.discount.GetValueOrDefault(0)
            , dh.discount_hehang_value
            , diengiaicong.Replace("'", "''")
            , diengiaitru.Replace("'", "''")
            , tang
            , giam
            , no_cont
            , tbl
            , tblChild
        );

        //END
        string sql = select;

        inPDF = "2";
        var task = new System.Threading.Tasks.Task(() =>
        {
            viewReport(sql);
        });

        PrintAnco2.exportDataWithType(task, sql, inPDF, nameTemp, nameRpt, ReportViewer1, true);
    }

    public void viewReport(String SqlQuery)
    {
        var tbl = ((DataSet)ReportViewer1.Report.DataSource).Tables[0];
        foreach (DataRow row in tbl.Rows)
        {
            string msp = row["ma_sanpham"].ToString();

            string imgPath = ExcuteSignalRStatic.getImageProduct2(msp);

            row["hinhanh"] = imgPath;
        }
    }

}

