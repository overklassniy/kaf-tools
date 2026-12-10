namespace utils
{
    public class Student
    {
        public string Name { set; get; }
        public string Surname { set; get; }
        public string Lastname { set; get; }
        public bool IsHeadman { set; get; } = false;

        /// <summary>
        /// Номер зачётной книжки студента. 0 — номер неизвестен.
        /// </summary>
        /// <remarks>
        /// При получении данных из API внешней системы совпадает с id студента.
        /// </remarks>
        public long RecordBookNumber { set; get; } = 0;

        public string Extainfo { set; get; }

       // public Group Group { set; get; }
    }

    public class Group
    {
        public string Name { set; get; }
        public string StandardName { set; get; }
        public string Direction { set; get; }
        public string StandardDirection { set; get; }
        public List<Student> Students { set; get; } = new List<Student>();

        



    }
    public class GroupList
    {
        public List<Group> Groups { set; get; } = new List<Group>();
    }


    public class Discipline
    {
        public string Name { set; get; }
        public string Stream { set; get;}

        public string Lektor { set; get; }

        public Dictionary <string, string> Practice { set; get; } = new Dictionary<string, string>();
        public Dictionary<string, string> Laboratories { set; get; } = new Dictionary<string, string>();
    }

    public class ScheduleInfo
    {
        public List<Discipline> disciplines { set; get; } = new List<Discipline>();
    }
}