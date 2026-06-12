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


public partial class PrintControllers_InTemBaoBi_Default : System.Web.UI.Page
{
    public string logo = "", sothapphan = "", inPDF = "";
    public InfoPrint infoPrint = PrintAnco2.GetInfoPrint();
    public HttpContext context = HttpContext.Current;

    protected void Page_Load(object sender, EventArgs e)
    {
        var context = HttpContext.Current;
        sothapphan = PrintAnco2.GetDecimal(context.Request.QueryString["stp"], 1);
        string nameTemp = "(NV) Đơn đặt bao bì.xls";
        string nameRpt = "Dondatbaobi-" + DateTime.Now.ToString("ddMMyyyy");
        string sql = CreateSql(context);

        inPDF = "2";
        var task = new System.Threading.Tasks.Task(() =>
        {
            viewReport(sql);
        });

        PrintAnco2.exportDataWithType(task, sql, inPDF, nameTemp, nameRpt, ReportViewer1, true);
    }

    public void viewReport(String SqlQuery)
    {

    }

    public String CreateSql(HttpContext context)
    {
        String id = Context.Request.QueryString["c_danhsachdathang_id"];
        string sql = String.Format(@" select
				dsdh.sochungtu as dcht, dh.sochungtu as so, dtkd.ten_dtkd as doitac_kh, dtk.ten_dtkd as doitac
				, sp.ma_sanpham as ma_sanpham
				, '' as dungcho
				, ddsdh.ma_sanpham_khach as ma_khach
				--, SUBSTRING(ddsdh.mota_tienganh,0,charindex(' - ',ddsdh.mota_tienganh))as mota_tienganh
				--, SUBSTRING(ddsdh.mota_tienganh,charindex(' - ',ddsdh.mota_tienganh) + 3,charindex('Size',ddsdh.mota_tienganh) - 5 - charindex(' - ',ddsdh.mota_tienganh))as mausac
				--, SUBSTRING(ddsdh.mota_tienganh,charindex('- Size',ddsdh.mota_tienganh)+7,len(ddsdh.mota_tienganh)+1)as kichthuoc
                , CASE 
					WHEN ddsdh.mota_tienganh LIKE '% - % - %' THEN 
						CASE 
							WHEN TRIM(SUBSTRING(
									ddsdh.mota_tienganh,
									CHARINDEX(' - ', ddsdh.mota_tienganh, CHARINDEX(' - ', ddsdh.mota_tienganh) + 3) + 3,
									LEN(ddsdh.mota_tienganh)
								 )) = '' THEN ' '
                    
							ELSE 
								 TRIM(SUBSTRING(
									ddsdh.mota_tienganh,
									CHARINDEX(' - ', ddsdh.mota_tienganh, CHARINDEX(' - ', ddsdh.mota_tienganh) + 3) + 3,
									LEN(ddsdh.mota_tienganh)
								 ))
						END
					ELSE ' '
				END AS mausac
				, sp.ma_vach as ma_vach
				, ddsdh.sl_dathang as soluong
				, ddsdh.gianhap
				, (ddsdh.sl_dathang * ddsdh.gianhap) as thanhtien
				, dsdh.huongdanlamhang as huongdan
				, dsdh.huongdanlamhangchung as huongdankhac
				, (case ddsdh.sl_inner when 0 then ' ' else (cast(dg.sl_inner as nvarchar) + ' ' + (select ten_dvt from md_donvitinh where md_donvitinh_id = dg.dvt_inner)) end) as dginner
				, (cast(ddsdh.sl_outer as nvarchar) + ' ' + (select ten_dvt from md_donvitinh where md_donvitinh_id = dg.dvt_outer)) as dgmaster
				, sp.mota as ghichu
                , sp.l_cm as l_cm
                , sp.w_cm as w_cm
                , sp.h_cm as h_cm
                , dg.l1 as l
                , dg.w1 as w1
                , dg.h1 as h1
				from c_danhsachdathang dsdh
				LEFT JOIN c_donhang dh ON dsdh.c_donhang_id = dh.c_donhang_id
				LEFT JOIN md_doitackinhdoanh dtk ON dh.md_doitackinhdoanh_id = dtk.md_doitackinhdoanh_id
				LEFT JOIN md_doitackinhdoanh dtkd ON dsdh.md_doitackinhdoanh_id = dtkd.md_doitackinhdoanh_id
				LEFT JOIN c_dongdsdh ddsdh ON dsdh.c_danhsachdathang_id = ddsdh.c_danhsachdathang_id
				LEFT JOIN md_donggoi dg ON ddsdh.md_donggoi_id = dg.md_donggoi_id
				LEFT JOIN md_sanpham sp ON ddsdh.md_sanpham_id = sp.md_sanpham_id
				LEFT JOIN md_donvitinhsanpham dvt ON sp.md_donvitinhsanpham_id = dvt.md_donvitinhsanpham_id
				WHERE dsdh.c_danhsachdathang_id = N'{0}' order by sp.ma_sanpham asc", id);

        return sql;
    }
}

