using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace FilmStudioPracticApp.Models
{
    public class UserSession
    {
        public string Login { get; set; }
        public string Role { get; set; }

        public UserSession(string login, string role)
        {
            Login = login;
            Role = role;
        }
    }
}