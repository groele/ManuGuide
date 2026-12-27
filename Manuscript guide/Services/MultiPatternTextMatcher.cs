using System;
using System.Collections.Generic;
using System.Threading;

namespace Manuscript_guide.Services
{
    public sealed class MultiPatternTextMatch
    {
        public int Start { get; set; }
        public int Length { get; set; }
        public string Term { get; set; }
    }

    /// <summary>
    /// Aho-Corasick matcher for journal rules, keyword search and marker cleanup.
    /// One immutable trie per search. Suffix hits share terminal nodes, so nested
    /// terms do not replicate output lists across the automaton.
    /// </summary>
    public sealed class MultiPatternTextMatcher
    {
        private readonly Node root;
        private readonly bool caseSensitive;

        private MultiPatternTextMatcher(Node root, bool caseSensitive)
        {
            this.root = root;
            this.caseSensitive = caseSensitive;
        }

        public static MultiPatternTextMatcher Build(IEnumerable<string> terms, bool caseSensitive = true)
            => Build(terms, caseSensitive, CancellationToken.None);

        internal static MultiPatternTextMatcher Build(IEnumerable<string> terms, bool caseSensitive, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var root = new Node();
            var seen = new HashSet<string>(caseSensitive ? StringComparer.Ordinal : StringComparer.OrdinalIgnoreCase);
            foreach (string value in terms ?? Array.Empty<string>())
            {
                token.ThrowIfCancellationRequested();
                string term = value?.Trim();
                if (string.IsNullOrEmpty(term) || !seen.Add(term)) continue;
                Node node = root;
                foreach (char ch in term) node = node.GetOrAdd(Normalize(ch, caseSensitive));
                if (node.Terms == null) node.Terms = new List<string>(1);
                node.Terms.Add(term);
            }

            var queue = new Queue<Node>();
            queue.Enqueue(root);
            int visited = 0;
            while (queue.Count != 0)
            {
                if ((visited++ & 1023) == 0) token.ThrowIfCancellationRequested();
                var parent = queue.Dequeue();
                if (parent.First == null) continue;
                Connect(parent, parent.FirstKey, parent.First);
                if (parent.Others != null)
                    foreach (var edge in parent.Others) Connect(parent, edge.Key, edge.Value);
            }
            return new MultiPatternTextMatcher(root, caseSensitive);

            void Connect(Node parent, char key, Node child)
            {
                Node suffix = parent.Fail;
                while (suffix != null)
                {
                    var candidate = suffix.Lookup(key);
                    if (candidate != null) { suffix = candidate; break; }
                    suffix = suffix.Fail;
                }
                child.Fail = suffix ?? root;
                child.SuffixHit = child.Fail.Terms == null ? child.Fail.SuffixHit : child.Fail;
                queue.Enqueue(child);
            }
        }

        public IEnumerable<MultiPatternTextMatch> FindMatches(
            string text, CancellationToken cancellationToken = default(CancellationToken), int maxMatches = int.MaxValue)
            => FindInRange(text, 0, text?.Length ?? 0, cancellationToken, maxMatches);

        // Each unprotected interval starts at the root. Offsets remain relative to
        // the document without allocating a second string or overlapping windows.
        internal IEnumerable<MultiPatternTextMatch> FindInRange(
            string text, int start, int end, CancellationToken cancellationToken, int maxMatches = int.MaxValue)
        {
            if (string.IsNullOrEmpty(text) || maxMatches <= 0) yield break;
            if (start < 0 || start > end || end > text.Length) throw new ArgumentOutOfRangeException(nameof(start));
            cancellationToken.ThrowIfCancellationRequested();
            int emitted = 0;
            Node node = root;
            for (int i = start; i < end; ++i)
            {
                if ((i & 2047) == 0) cancellationToken.ThrowIfCancellationRequested();
                char key = Normalize(text[i], caseSensitive);
                Node next;
                while ((next = node.Lookup(key)) == null && node != root) node = node.Fail;
                node = next ?? root;
                for (var hit = node.Terms == null ? node.SuffixHit : node; hit != null; hit = hit.SuffixHit)
                {
                    foreach (string term in hit.Terms)
                    {
                        if ((emitted & 255) == 0) cancellationToken.ThrowIfCancellationRequested();
                        yield return new MultiPatternTextMatch { Start = i - term.Length + 1, Length = term.Length, Term = term };
                        if (++emitted >= maxMatches) yield break;
                    }
                }
            }
        }

        private static char Normalize(char character, bool caseSensitive)
            => caseSensitive ? character : char.ToUpperInvariant(character);

        private sealed class Node
        {
            // A long term usually has a single outgoing edge per character.
            // Allocate a dictionary only at forks and an output list only at terminals.
            internal char FirstKey;
            internal Node First, Fail, SuffixHit;
            internal Dictionary<char, Node> Others;
            internal List<string> Terms;

            internal Node Lookup(char key)
            {
                if (key == FirstKey) return First;
                return Others != null && Others.TryGetValue(key, out var child) ? child : null;
            }

            internal Node GetOrAdd(char key)
            {
                if (First == null) { FirstKey = key; return First = new Node(); }
                if (key == FirstKey) return First;
                if (Others == null) Others = new Dictionary<char, Node>();
                if (!Others.TryGetValue(key, out var child)) Others.Add(key, child = new Node());
                return child;
            }
        }
    }
}
