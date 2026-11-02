using System;
using System.Configuration;
using System.Data;
using System.Web.UI.WebControls;

namespace WebAppPoliMusicV2
{
    public partial class Song : System.Web.UI.Page
    {
        string strConnString = ConfigurationManager.ConnectionStrings["BDD_PoliMusicConnectionString"].ConnectionString;

        protected void Page_Load(object sender, EventArgs e)
        {
            if (!Page.IsPostBack)
            {
                lblMessage.Text = string.Empty;
                Entities.User user = Session[Util.Constants.USER] as Entities.User;
                lblUser.Text = (user != null ? user.UserName : User.Identity.Name);
                BindGrid();
            }
        }

        private void BindGrid()
        {
            try
            {
                DataTable dtSongs = new BLL.Song(strConnString).Search(txtSearch.Text);
                gvSongs.DataSource = dtSongs;
                gvSongs.DataBind();
            }
            catch (Exception ex)
            {
                lblMessage.Text = "The songs could not be loaded: " + ex.Message;
            }
        }

        protected void btnSearch_Click(object sender, EventArgs e)
        {
            gvSongs.PageIndex = 0;
            BindGrid();
        }

        protected void btnClear_Click(object sender, EventArgs e)
        {
            txtSearch.Text = string.Empty;
            gvSongs.PageIndex = 0;
            BindGrid();
        }

        protected void gvSongs_PageIndexChanging(object sender, GridViewPageEventArgs e)
        {
            gvSongs.PageIndex = e.NewPageIndex;
            BindGrid();
        }
    }
}
