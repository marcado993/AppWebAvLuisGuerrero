using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace EntityLayer.PoliMusicV3
{
    public class Song
    {
        public Song() { }
        public Song(int id, string title, string artist, string album, string duration, string fileName)
        {
            ID = id; Title = title; Artist = artist; Album = album; Duration = duration; FileName = fileName;
        }
        public int ID { get; set; }
        public string Title { get; set; }
        public string Artist { get; set; }
        public string Album { get; set; }
        public string Duration { get; set; }
        public string FileName { get; set; }
    }
}