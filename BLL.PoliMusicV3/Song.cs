using System.Data;

namespace BLL.PoliMusicV3
{
    public class Song
    {
        private string strConnectionString;
        public Song(string strConnString)
        {
            strConnectionString = strConnString;
        }

        public DataTable Read()
        {
            return new DAL.PoliMusicV3.Song(strConnectionString).Read();
        }

        public DataTable Search(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                return Read();
            }
            return new DAL.PoliMusicV3.Song(strConnectionString).Search(text.Trim());
        }
    }
}