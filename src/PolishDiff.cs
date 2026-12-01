using System;
using System.Collections.Generic;
using System.Globalization;

namespace OfficeAssistant.Four {
    public enum PolishChangeKind { Same, Removed, Added }

    public sealed class PolishChange {
        public PolishChangeKind Kind { get; private set; }
        public string Text { get; private set; }

        internal PolishChange(PolishChangeKind kind, string text) {
            Kind = kind;
            Text = text;
        }
    }

    public sealed class PolishParagraphChange {
        public string Before { get; private set; }
        public string After { get; private set; }
        public int BeforeNumber { get; private set; }
        public int AfterNumber { get; private set; }
        public bool IsUnchanged { get { return Before == After; } }

        internal PolishParagraphChange(string before, string after, int beforeNumber, int afterNumber) {
            Before = before;
            After = after;
            BeforeNumber = beforeNumber;
            AfterNumber = afterNumber;
        }
    }

    public static class PolishDiff {
        public static List<PolishParagraphChange> CompareParagraphs(string before, string after) {
            string[] oldText = Paragraphs(before), newText = Paragraphs(after);
            var rows = new List<PolishParagraphChange>();
            Func<int, int, bool> same = (x, y) => oldText[x] == newText[y];
            int prefix, suffix;
            MatchEnds(oldText.Length, newText.Length, same, out prefix, out suffix);
            for (int i = 0; i < prefix; i++) {
                rows.Add(new PolishParagraphChange(oldText[i], newText[i], i + 1, i + 1));
            }

            int oldEnd = oldText.Length - suffix, newEnd = newText.Length - suffix;
            var matches = FindMatches(oldEnd - prefix, newEnd - prefix, (x, y) => same(x + prefix, y + prefix))
                ?? UniqueParagraphMatches(oldText, newText, prefix, oldEnd, newEnd);
            int oldCursor = prefix, newCursor = prefix;
            foreach (var match in matches) {
                int x = prefix + match.Key, y = prefix + match.Value;
                AddParagraphs(rows, oldText, newText, oldCursor, x, newCursor, y);
                rows.Add(new PolishParagraphChange(oldText[x], newText[y], x + 1, y + 1));
                oldCursor = x + 1;
                newCursor = y + 1;
            }
            AddParagraphs(rows, oldText, newText, oldCursor, oldEnd, newCursor, newEnd);
            AddParagraphs(rows, oldText, newText, oldEnd, oldText.Length, newEnd, newText.Length);
            return rows;
        }

        static string[] Paragraphs(string text) {
            // Separator lines should not pull real text out of alignment.
            return Array.FindAll(TextRules.Newlines(text).Split('\n'), line => !String.IsNullOrWhiteSpace(line));
        }

        static void AddParagraphs(List<PolishParagraphChange> rows, string[] before, string[] after,
            int x, int oldEnd, int y, int newEnd) {
            while (x < oldEnd || y < newEnd) {
                bool hasOld = x < oldEnd, hasNew = y < newEnd;
                rows.Add(new PolishParagraphChange(hasOld ? before[x] : null, hasNew ? after[y] : null,
                    hasOld ? x + 1 : 0, hasNew ? y + 1 : 0));
                if (hasOld) x++;
                if (hasNew) y++;
            }
        }

        static Dictionary<string, int> ParagraphPositions(string[] text, int first, int end) {
            var positions = new Dictionary<string, int>(StringComparer.Ordinal);
            for (int i = first; i < end; i++) positions[text[i]] = positions.ContainsKey(text[i]) ? -1 : i;
            return positions;
        }

        // If the edit budget runs out, keep the longest ordered set of unique
        // unchanged paragraphs instead of treating the whole document as edited.
        static List<KeyValuePair<int, int>> UniqueParagraphMatches(string[] before, string[] after,
            int first, int oldEnd, int newEnd) {
            var oldPositions = ParagraphPositions(before, first, oldEnd);
            var newPositions = ParagraphPositions(after, first, newEnd);
            var candidates = new List<KeyValuePair<int, int>>();
            for (int i = first; i < oldEnd; i++) {
                int position;
                if (oldPositions[before[i]] == i && newPositions.TryGetValue(before[i], out position) && position >= 0)
                    candidates.Add(new KeyValuePair<int, int>(i - first, position - first));
            }

            var tailValues = new List<int>();
            var tailIndices = new int[candidates.Count];
            var previous = new int[candidates.Count];
            for (int i = 0; i < candidates.Count; i++) {
                int value = candidates[i].Value, slot = ~tailValues.BinarySearch(value);
                previous[i] = slot == 0 ? -1 : tailIndices[slot - 1];
                if (slot == tailValues.Count) tailValues.Add(value);
                else tailValues[slot] = value;
                tailIndices[slot] = i;
            }
            var matches = new List<KeyValuePair<int, int>>();
            if (tailValues.Count > 0) {
                for (int i = tailIndices[tailValues.Count - 1]; i >= 0; i = previous[i]) matches.Add(candidates[i]);
                matches.Reverse();
            }
            return matches;
        }

        public static List<PolishChange> Compare(string before, string after) {
            var changes = new List<PolishChange>();
            Append(changes, TextRules.Newlines(before), TextRules.Newlines(after));
            return changes;
        }

        static void Append(List<PolishChange> changes, string before, string after) {
            if (before == after) {
                Add(changes, PolishChangeKind.Same, before);
                return;
            }
            if (before.Length == 0 || after.Length == 0) {
                Add(changes, PolishChangeKind.Removed, before);
                Add(changes, PolishChangeKind.Added, after);
                return;
            }

            int[] oldStarts = Boundaries(before), newStarts = Boundaries(after);
            int oldCount = oldStarts.Length - 1, newCount = newStarts.Length - 1;
            Func<int, int, bool> same = (oldIndex, newIndex) => {
                int length = oldStarts[oldIndex + 1] - oldStarts[oldIndex];
                return length == newStarts[newIndex + 1] - newStarts[newIndex]
                    && String.CompareOrdinal(before, oldStarts[oldIndex], after, newStarts[newIndex], length) == 0;
            };

            int prefix, suffix;
            MatchEnds(oldCount, newCount, same, out prefix, out suffix);
            Add(changes, PolishChangeKind.Same, before.Substring(0, oldStarts[prefix]));

            int oldEnd = oldCount - suffix, newEnd = newCount - suffix;
            var matches = FindMatches(oldEnd - prefix, newEnd - prefix, (x, y) => same(x + prefix, y + prefix))
                ?? new List<KeyValuePair<int, int>>();
            int oldCursor = prefix, newCursor = prefix;
            for (int index = 0; index < matches.Count;) {
                int oldStart = prefix + matches[index].Key, newStart = prefix + matches[index].Value;
                AppendGap(changes, Slice(before, oldStarts, oldCursor, oldStart),
                    Slice(after, newStarts, newCursor, newStart));
                int length = 1;
                while (index + length < matches.Count && matches[index + length].Key == matches[index].Key + length
                    && matches[index + length].Value == matches[index].Value + length) length++;
                Add(changes, PolishChangeKind.Same, Slice(before, oldStarts, oldStart, oldStart + length));
                index += length;
                oldCursor = oldStart + length;
                newCursor = newStart + length;
            }
            AppendGap(changes, Slice(before, oldStarts, oldCursor, oldEnd),
                Slice(after, newStarts, newCursor, newEnd));
            Add(changes, PolishChangeKind.Same, before.Substring(oldStarts[oldEnd]));
        }

        static void MatchEnds(int oldCount, int newCount, Func<int, int, bool> same, out int prefix, out int suffix) {
            prefix = 0;
            suffix = 0;
            while (prefix < oldCount && prefix < newCount && same(prefix, prefix)) prefix++;
            while (suffix < oldCount - prefix && suffix < newCount - prefix
                && same(oldCount - suffix - 1, newCount - suffix - 1)) suffix++;
        }

        static void AppendGap(List<PolishChange> changes, string before, string after) {
            Add(changes, PolishChangeKind.Removed, before);
            Add(changes, PolishChangeKind.Added, after);
        }

        static void Add(List<PolishChange> changes, PolishChangeKind kind, string text) {
            if (text.Length != 0) changes.Add(new PolishChange(kind, text));
        }

        static string Slice(string text, int[] starts, int first, int end) {
            return text.Substring(starts[first], starts[end] - starts[first]);
        }

        static int[] Boundaries(string text) {
            int[] elements = StringInfo.ParseCombiningCharacters(text);
            Array.Resize(ref elements, elements.Length + 1);
            elements[elements.Length - 1] = text.Length;
            return elements;
        }

        // Myers alignment with a fixed edit-distance budget. For heavily rewritten
        // passages, the caller still displays the complete removed and added text.
        static List<KeyValuePair<int, int>> FindMatches(int oldCount, int newCount, Func<int, int, bool> same) {
            const int limit = 128;
            const int center = limit + 1;
            var matches = new List<KeyValuePair<int, int>>();
            if (oldCount == 0 || newCount == 0) return matches;
            if (Math.Abs(oldCount - newCount) > limit) return null;
            var furthest = new int[2 * center + 1];
            var trace = new List<int[]>();
            for (int distance = 0; distance <= limit; distance++) {
                trace.Add((int[])furthest.Clone());
                for (int diagonal = -distance; diagonal <= distance; diagonal += 2) {
                    int previous = PreviousDiagonal(furthest, center, distance, diagonal);
                    int oldIndex = furthest[center + previous] + (previous < diagonal ? 1 : 0);
                    int newIndex = oldIndex - diagonal;
                    while (oldIndex < oldCount && newIndex < newCount && same(oldIndex, newIndex)) {
                        oldIndex++;
                        newIndex++;
                    }
                    furthest[center + diagonal] = oldIndex;
                    if (oldIndex < oldCount || newIndex < newCount) continue;

                    for (int step = distance; step >= 0; step--) {
                        diagonal = oldIndex - newIndex;
                        previous = PreviousDiagonal(trace[step], center, step, diagonal);
                        int oldPrevious = trace[step][center + previous], newPrevious = oldPrevious - previous;
                        while (oldIndex > oldPrevious && newIndex > newPrevious) {
                            matches.Add(new KeyValuePair<int, int>(--oldIndex, --newIndex));
                        }
                        oldIndex = oldPrevious;
                        newIndex = newPrevious;
                    }
                    matches.Reverse();
                    return matches;
                }
            }
            return null;
        }

        static int PreviousDiagonal(int[] furthest, int center, int distance, int diagonal) {
            return diagonal == -distance || (diagonal != distance
                && furthest[center + diagonal - 1] < furthest[center + diagonal + 1])
                ? diagonal + 1 : diagonal - 1;
        }
    }
}
