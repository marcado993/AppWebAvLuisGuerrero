using System;

namespace WebAppPoliMusicV2.Entities
{
    public class User
    {
        public int ID { get; set; }
        public string UserName { get; set; }
        public string Password { get; set; }
        public string Photo { get; set; }
        public string Email { get; set; }
        public string Birthday { get; set; }
        public int UserType { get; set; }

        public User()
        {
        }
    }
}