using System;
using System.Data;

namespace WebAppPoliMusicV2.BLL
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
            return new DAL.Song(strConnectionString).Read();
        }

        public DataTable Search(string text)
        {
            if (text == null || text.Trim() == string.Empty)
            {
                return Read();
            }
            return new DAL.Song(strConnectionString).Search(text.Trim());
        }
    }
}
