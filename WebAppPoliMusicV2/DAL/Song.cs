using System;
using System.Data;
using System.Data.SqlClient;

namespace WebAppPoliMusicV2.DAL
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
            DataTable dtSong = new DataTable();
            using (SqlConnection con = new SqlConnection(strConnectionString))
            {
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.CommandText =
                        "SELECT S.[ID_SONG], S.[SONG_NAME], S.[SONG_PATH], ISNULL(S.[PLAYS], 0) AS [PLAYS], " +
                        "ISNULL(STUFF((SELECT ', ' + A.[ARTIST_NAME] + ISNULL(' ' + A.[ARTIST_LASTNAME], '') " +
                        "FROM [TBL_PLAYER] P INNER JOIN [TBL_ARTIST] A ON A.[ID_ARTIST] = P.[ID_ARTIST] " +
                        "WHERE P.[ID_SONG] = S.[ID_SONG] FOR XML PATH('')), 1, 2, ''), '-') AS [ARTISTS], " +
                        "ISNULL(STUFF((SELECT ', ' + AL.[TITLE_ALBUM] " +
                        "FROM [TBL_TRACKLIST] T INNER JOIN [TBL_ALBUM] AL ON AL.[ID_ALBUM] = T.[ID_ALBUM] " +
                        "WHERE T.[ID_SONG] = S.[ID_SONG] FOR XML PATH('')), 1, 2, ''), '-') AS [ALBUMS] " +
                        "FROM [TBL_SONG] S " +
                        "ORDER BY S.[SONG_NAME]";
                    cmd.Connection = con;
                    using (SqlDataAdapter sda = new SqlDataAdapter(cmd))
                    {
                        sda.Fill(dtSong);
                        return dtSong;
                    }
                }
            }
        }

        public DataTable Search(string text)
        {
            DataTable dtSong = new DataTable();
            using (SqlConnection con = new SqlConnection(strConnectionString))
            {
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.CommandText =
                        "SELECT S.[ID_SONG], S.[SONG_NAME], S.[SONG_PATH], ISNULL(S.[PLAYS], 0) AS [PLAYS], " +
                        "ISNULL(STUFF((SELECT ', ' + A.[ARTIST_NAME] + ISNULL(' ' + A.[ARTIST_LASTNAME], '') " +
                        "FROM [TBL_PLAYER] P INNER JOIN [TBL_ARTIST] A ON A.[ID_ARTIST] = P.[ID_ARTIST] " +
                        "WHERE P.[ID_SONG] = S.[ID_SONG] FOR XML PATH('')), 1, 2, ''), '-') AS [ARTISTS], " +
                        "ISNULL(STUFF((SELECT ', ' + AL.[TITLE_ALBUM] " +
                        "FROM [TBL_TRACKLIST] T INNER JOIN [TBL_ALBUM] AL ON AL.[ID_ALBUM] = T.[ID_ALBUM] " +
                        "WHERE T.[ID_SONG] = S.[ID_SONG] FOR XML PATH('')), 1, 2, ''), '-') AS [ALBUMS] " +
                        "FROM [TBL_SONG] S " +
                        "WHERE S.[SONG_NAME] LIKE @TEXT " +
                        "ORDER BY S.[SONG_NAME]";
                    cmd.Parameters.AddWithValue("@TEXT", "%" + text + "%");
                    cmd.Connection = con;
                    using (SqlDataAdapter sda = new SqlDataAdapter(cmd))
                    {
                        sda.Fill(dtSong);
                        return dtSong;
                    }
                }
            }
        }
    }
}
