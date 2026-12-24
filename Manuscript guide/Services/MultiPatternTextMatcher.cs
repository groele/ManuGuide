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
    /// A compact Aho-Corasick matcher shared by keyword search and legacy
    /// marker cleanup. Construction is O(total pattern length), while matching
    /// is O(text length + emitted matches) and never rescans the text per term.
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
        {
            var root = new Node();
            var seen = new HashSet<string>(caseSensitive
                ? StringComparer.Ordinal
                : StringComparer.OrdinalIgnoreCase);

            if (terms != null)
            {
                foreach (string rawTerm in terms)
                {
                    string term = (rawTerm ?? string.Empty).Trim();
                    if (term.Length == 0 || !seen.Add(term))
                    {
                        continue;
                    }

                    Node node = root;
                    foreach (char rawCharacter in term)
                    {
                        char character = Normalize(rawCharacter, caseSensitive);
                        if (!node.Next.TryGetValue(character, out Node next))
                        {
                            next = new Node();
                            node.Next[character] = next;
                        }
                        node = next;
                    }

                    node.Outputs.Add(new Output { Term = term, Length = term.Length });
                }
            }

            var queue = new Queue<Node>();
            foreach (Node child in root.Next.Values)
            {
                child.Fail = root;
                queue.Enqueue(child);
            }

            while (queue.Count > 0)
            {
                Node current = queue.Dequeue();
                foreach (KeyValuePair<char, Node> edge in current.Next)
                {
                    char character = edge.Key;
                    Node target = edge.Value;
                    Node fallback = current.Fail;

                    while (fallback != null && fallback != root && !fallback.Next.ContainsKey(character))
                    {
                        fallback = fallback.Fail;
                    }

                    if (fallback != null &&
                        fallback.Next.TryGetValue(character, out Node failTarget) &&
                        !ReferenceEquals(failTarget, target))
                    {
                        target.Fail = failTarget;
                    }
                    else
                    {
                        target.Fail = root;
                    }

                    foreach (Output output in target.Fail.Outputs)
                    {
                        target.Outputs.Add(output);
                    }
                    queue.Enqueue(target);
                }
            }

            return new MultiPatternTextMatcher(root, caseSensitive);
        }

        public IEnumerable<MultiPatternTextMatch> FindMatches(
            string text,
            CancellationToken cancellationToken = default(CancellationToken),
            int maxMatches = int.MaxValue)
        {
            if (string.IsNullOrEmpty(text) || maxMatches <= 0)
            {
                yield break;
            }

            int emitted = 0;
            Node node = root;
            for (int i = 0; i < text.Length; i++)
            {
                if ((i & 2047) == 0)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                }

                char character = Normalize(text[i], caseSensitive);
                while (node != root && !node.Next.ContainsKey(character))
                {
                    node = node.Fail ?? root;
                }

                if (node.Next.TryGetValue(character, out Node next))
                {
                    node = next;
                }

                foreach (Output output in node.Outputs)
                {
                    yield return new MultiPatternTextMatch
                    {
                        Start = i - output.Length + 1,
                        Length = output.Length,
                        Term = output.Term
                    };

                    emitted++;
                    if (emitted >= maxMatches)
                    {
                        yield break;
                    }
                }
            }
        }

        private static char Normalize(char character, bool caseSensitive)
        {
            return caseSensitive ? character : char.ToUpperInvariant(character);
        }

        private sealed class Node
        {
            public Dictionary<char, Node> Next { get; } = new Dictionary<char, Node>();
            public Node Fail { get; set; }
            public List<Output> Outputs { get; } = new List<Output>();
        }

        private sealed class Output
        {
            public string Term { get; set; }
            public int Length { get; set; }
        }
    }
}
