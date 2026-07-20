using System;
using System.Collections.Generic;

namespace Manuscript_guide.Services
{
    /// <summary>
    /// Aho-Corasick 多模式字符串匹配算法实现。
    /// 适用于大型文件/长文本中对成百上千个关键词的单次线性扫描（Single-Pass O(M) 时间复杂度）。
    /// </summary>
    public sealed class AhoCorasickSearcher<TValue>
    {
        private sealed class Node
        {
            public Dictionary<char, Node> Children { get; } = new Dictionary<char, Node>();
            public Node FailureLink { get; set; }
            public List<SearchResult<TValue>> Results { get; } = new List<SearchResult<TValue>>();
        }

        public sealed class SearchResult<T>
        {
            public string Keyword { get; }
            public T Value { get; }
            public int Index { get; set; } // 匹配文本在原文件字符串中的起始位置

            public SearchResult(string keyword, T value, int index = -1)
            {
                Keyword = keyword;
                Value = value;
                Index = index;
            }
        }

        private readonly Node root = new Node();
        private bool isBuilt;

        /// <summary>
        /// 添加待查找的关键词及关联数据
        /// </summary>
        public void Add(string keyword, TValue value)
        {
            if (string.IsNullOrEmpty(keyword)) return;
            if (isBuilt) throw new InvalidOperationException("Aho-Corasick 自动机已构建，无法继续添加词汇。");

            Node current = root;
            foreach (char ch in keyword)
            {
                if (!current.Children.TryGetValue(ch, out Node next))
                {
                    next = new Node();
                    current.Children[ch] = next;
                }
                current = next;
            }
            current.Results.Add(new SearchResult<TValue>(keyword, value));
        }

        /// <summary>
        /// 构建 Failure Link (BFS 广度优先构建自动机跳转节点)
        /// </summary>
        public void Build()
        {
            if (isBuilt) return;

            var queue = new Queue<Node>();

            foreach (var child in root.Children.Values)
            {
                child.FailureLink = root;
                queue.Enqueue(child);
            }

            while (queue.Count > 0)
            {
                Node current = queue.Dequeue();

                foreach (var kvp in current.Children)
                {
                    char key = kvp.Key;
                    Node child = kvp.Value;

                    Node fail = current.FailureLink;
                    while (fail != null && !fail.Children.ContainsKey(key))
                    {
                        fail = fail.FailureLink;
                    }

                    child.FailureLink = fail != null ? fail.Children[key] : root;
                    child.Results.AddRange(child.FailureLink.Results);

                    queue.Enqueue(child);
                }
            }

            isBuilt = true;
        }

        /// <summary>
        /// 对大型字符串进行单次遍历检索 (Single-Pass Scanning)
        /// 时间复杂度: O(N + K)，N 为长文本长度，K 为匹配项总数
        /// </summary>
        public List<SearchResult<TValue>> Search(string text)
        {
            if (!isBuilt) Build();
            var matches = new List<SearchResult<TValue>>();
            if (string.IsNullOrEmpty(text)) return matches;

            Node current = root;
            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];

                while (current != null && !current.Children.ContainsKey(ch))
                {
                    current = current.FailureLink;
                }

                current = current != null ? current.Children[ch] : root;

                if (current.Results.Count > 0)
                {
                    foreach (var res in current.Results)
                    {
                        matches.Add(new SearchResult<TValue>(res.Keyword, res.Value, i - res.Keyword.Length + 1));
                    }
                }
            }

            return matches;
        }
    }
}
