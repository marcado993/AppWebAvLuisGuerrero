using System.Web.Mvc;

namespace WebApiPoliMusicRestXMLV4.Controllers
{
    public class HomeController : Controller
    {
        public ActionResult Index()
        {
            ViewBag.Title = "Home Page";

            return View();
        }
    }
}
