namespace ReplyOnWhatsApp.Setup
{
    /// <summary>What differs between the installers. The rest is compiled from the installer of the first add-in.</summary>
    internal static class Product
    {
        public const string Id = "{F539C00F-F6BD-4212-89B9-A9CB204EC0C9}";
        public const string Name = "RemindOnWhatsApp.Connect";
        public const string Folder = "RemindOnWhatsApp";
        public const string Library = Folder + ".dll";
        public const string Title = "תזכורת לפגישה";
        public const string Description = "פותח צ'אט בוואטסאפ עם תזכורת מוכנה לפגישה";
        /// <summary>Where the button is, after "חפש את הכפתור".</summary>
        public const string Place = "ביומן";
    }
}
