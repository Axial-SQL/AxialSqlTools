using System;
using System.Collections.Generic;
using System.Linq;

namespace AxialSqlTools
{
    internal sealed class SnippetManagerViewModel
    {
        private List<SnippetItem> items;
        public SnippetItem Original { get; private set; }
        public bool Editing { get; private set; }
        public int Count => items.Count;
        public int Conflicts => items.GroupBy(s => s.Prefix, StringComparer.OrdinalIgnoreCase).Count(g => g.Count() > 1);

        public SnippetManagerViewModel() => Reload();

        public void Reload()
        {
            SnippetService.ReloadSnippets();
            items = SnippetService.GetAllSnippets();
        }

        public List<SnippetItem> Filter(string search)
        {
            bool Match(string value) => (value ?? "").IndexOf(search, StringComparison.OrdinalIgnoreCase) >= 0;
            return items.Where(s => Match(s.Prefix) || Match(s.Description) || Match(s.Body))
                .OrderBy(s => s.Prefix, StringComparer.OrdinalIgnoreCase).ToList();
        }

        public SnippetItem Begin(SnippetItem selected, bool duplicate)
        {
            Original = duplicate ? null : selected;
            Editing = true;
            if (selected == null) return new SnippetItem();
            string prefix = selected.Prefix;
            if (duplicate)
            {
                prefix += "_copy";
                int number = 2;
                while (Exists(prefix)) prefix = selected.Prefix + "_copy" + number++;
            }
            return new SnippetItem(prefix, selected.Description, selected.Body);
        }

        public bool Changed(string prefix, string description, string body) => Editing &&
            (prefix != (Original?.Prefix ?? "") || description != (Original?.Description ?? "") || body != (Original?.Body ?? ""));

        public string Validate(string prefix, string body)
        {
            if (!SnippetService.ValidPrefix(prefix)) return "Enter a prefix without spaces, parentheses, commas or semicolons.";
            if (Exists(prefix)) return "This prefix is already in use. Choose another prefix.";
            if (string.IsNullOrWhiteSpace(body)) return "Enter the SQL for this snippet.";
            return null;
        }

        private bool Exists(string prefix) => items.Any(s => s.Id != Original?.Id &&
            string.Equals(s.Prefix, prefix, StringComparison.OrdinalIgnoreCase));

        public SnippetItem Save(string prefix, string description, string body)
        {
            string error = Validate(prefix, body);
            if (error != null) throw new InvalidOperationException(error);
            var candidate = new SnippetItem(prefix, description, body);
            if (Original == null) SnippetService.AddSnippet(candidate);
            else
            {
                candidate.Id = Original.Id;
                SnippetService.UpdateSnippet(candidate);
            }
            Finish();
            return candidate;
        }

        public void Finish()
        {
            Editing = false;
            Original = null;
            items = SnippetService.GetAllSnippets();
        }
    }
}
