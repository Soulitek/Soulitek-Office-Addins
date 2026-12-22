using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace ReplyOnWhatsApp
{
    /// <summary>The numbers the user picked or typed, one line per sender: address, tab, number.</summary>
    internal class NumberStore
    {
        private readonly string file;

        public NumberStore(string file) => this.file = file;

        /// <summary>The number for this sender, or null.</summary>
        public string Get(string address) =>
            Read().Where(entry => Same(entry.Key, address)).Select(entry => entry.Value).LastOrDefault();

        public void Set(string address, string number)
        {
            if (string.IsNullOrWhiteSpace(address)) return;
            var others = Read().Where(entry => !Same(entry.Key, address));
            var lines = others.Append(new KeyValuePair<string, string>(address, number)).Select(entry => entry.Key + "\t" + entry.Value).ToArray();
            Directory.CreateDirectory(Path.GetDirectoryName(file));
            File.WriteAllLines(file, lines);
        }

        private List<KeyValuePair<string, string>> Read()
        {
            if (!File.Exists(file)) return new List<KeyValuePair<string, string>>();
            // A line that does not look right is skipped, so one bad line does not lose the rest.
            return File.ReadAllLines(file).Select(line => Regex.Match(line, @"^([^\t]+)\t([0-9]{8,15})$"))
                .Where(match => match.Success)
                .Select(match => new KeyValuePair<string, string>(match.Groups[1].Value, match.Groups[2].Value)).ToList();
        }

        private static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
    }
}
