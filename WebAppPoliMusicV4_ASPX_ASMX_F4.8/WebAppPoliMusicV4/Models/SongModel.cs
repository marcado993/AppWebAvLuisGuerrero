namespace WebAppPoliMusicV4.Models
{
    public class SongModel
    {
        // Misma definición que la clase Song de la WebAPI (WebApiPoliMusicRestXMLV4)
        public int Id { get; set; }
        public string Name { get; set; }
        public string Path { get; set; }
        public int? Plays { get; set; }
    }
}
