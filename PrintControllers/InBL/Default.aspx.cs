using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Linq;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using DevExpress.XtraReports.UI;
using System.IO;
using NPOI.HSSF.UserModel;

public partial class PrintControllers_InBL_Default : System.Web.UI.Page
{
    public LinqDBDataContext db = new LinqDBDataContext();
    public string logo = "", sothapphan = "", inPDF = "";
    public InfoPrint infoPrint = PrintAnco2.GetInfoPrint();
    public HttpContext context = HttpContext.Current;
    protected void Page_Load(object sender, EventArgs e)
    {
        try
        {
            var context = HttpContext.Current;
            sothapphan = PrintAnco2.GetDecimal(context.Request.QueryString["stp"], 1);
            string nameTemp = "(CT) BL.xls";
            string nameRpt = "BL";

            string sql = CreateSql(context);

            inPDF = "2";
            var task = new System.Threading.Tasks.Task(() =>
            {
                viewReport(sql);
            });

            var compineF = Request.QueryString["compineF"];
            nameRpt = string.IsNullOrWhiteSpace(compineF) ? nameRpt + "-" + DateTime.Now.ToString("ddMMyy") : nameRpt;
            PrintAnco2.exportDataWithType(task, sql, inPDF, nameTemp, nameRpt, ReportViewer1, string.IsNullOrWhiteSpace(compineF), !string.IsNullOrWhiteSpace(compineF));
        }
        catch (Exception ex)
        {
            Response.Write(ex + "");
        }
    }

    public void viewReport(String SqlQuery)
    {

    }

    public string CreateSql(HttpContext context)
    {
        String c_packinglist_id = context.Request.QueryString["pklId"];
        String md_doitackinhdoanh_id = Request.QueryString["md_doitackinhdoanh_id"];
        String hangcua = Request.QueryString["hangcua"];
        String noidungNCC1 = "", noidungNCC2 = "", noidungNCC3 = "", noidungNCC = "", noidungDetail = "";
        if (hangcua == "VG")
        {
            noidungNCC1 = "ANCHI COMPANY LIMITED";
            noidungNCC2 = "Km 20, Nguyen Van Linh Commune, Hung Yen Provice, Vietnam";
            noidungNCC3 = "Tel: + 84 - 2213 - 942913   Fax: + 84 - 2213 - 942958";
            noidungNCC = "ANCHI COMPANY LIMITED \nKm 20, Nguyen Van Linh Commune, Hung Yen Provice, Vietnam\nTel: (84-235) 3567393\nFax: (84-235) 3567494";
            noidungDetail = "Đơn vị bán hàng (Seller): CÔNG TY TNHH AN CHI\nMã số thuế (Tax code):  0900209029\nĐịa chỉ (Address)::Km 20, xã Nguyễn Văn Linh, Tỉnh Hưng Yên, Việt Nam";
        }
        else
        {
            noidungNCC1 = "ANCHI COMPANY LIMITED";
            noidungNCC2 = "Km 20, Nguyen Van Linh Commune, Hung Yen Provice, Vietnam";
            noidungNCC3 = "Tel: + 84 - 2213 - 942913   Fax: + 84 - 2213 - 942958";
            noidungNCC = "ANCHI COMPANY LIMITED \nKm 20, Nguyen Van Linh Commune, Hung Yen Provice, Vietnam\nTel: (84-235) 3567393\nFax: (84-235) 3567494";
            noidungDetail = "Đơn vị bán hàng (Seller): CÔNG TY TNHH AN CHI\nMã số thuế (Tax code):  0900209029\nĐịa chỉ (Address)::Km 20, xã Nguyễn Văn Linh, Tỉnh Hưng Yên, Việt Nam";
        }

        String selDH = @"select distinct dh.sochungtu from c_dongpklinv dpkl, c_donhang dh where dpkl.c_donhang_id = dh.c_donhang_id AND dpkl.c_packinginvoice_id = @c_packinginvoice_id";
        DataTable dtDonHang = mdbc.GetData(selDH, "@c_packinginvoice_id", c_packinglist_id);
        String dsDonHang = "";
        foreach (DataRow item in dtDonHang.Rows)
        {
            dsDonHang += String.Format(", {0}", item[0].ToString());
        }

        dsDonHang = dsDonHang.Substring(2);

        String select = string.Format(@"
            select top 1
                *, N'{0}' as dsdonhang, N'{0}' as dsdonhang2
                 , N'{4}' as noidungNCC1 , N'{5}' as noidungNCC2 , N'{6}' as noidungNCC3
                 , N'{7}' as noidungNCC
                 , N'{8}' as noidungDetail
            from 
                dbo.f_taobanginbl('{1}', '{2}', '{3}')",
            dsDonHang,
            c_packinglist_id,
            md_doitackinhdoanh_id,
            hangcua,
            noidungNCC1,
            noidungNCC2,
            noidungNCC3,
            noidungNCC,
            noidungDetail
            );

        return select;
    }
}