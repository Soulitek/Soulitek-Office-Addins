namespace ReplyOnWhatsApp.Setup
{
    /// <summary>What differs between the installers. The installer of the second add-in has its own copy of this file.</summary>
    internal static class Product
    {
        public const string Id = "{DD2CCC8A-9DD5-459D-A3D3-43CF578321ED}";
        public const string Name = "ReplyOnWhatsApp.Connect";
        public const string Folder = "ReplyOnWhatsApp";
        public const string Library = Folder + ".dll";
        public const string Title = "ענה בוואטסאפ";
        public const string Description = "פותח צ'אט בוואטסאפ עם מי ששלח את המייל";
        /// <summary>Where the button is, after "חפש את הכפתור".</summary>
        public const string Place = "בלשונית \"בית\"";
    }
}
