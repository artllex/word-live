namespace WordLiveBridge;

internal sealed record SyntaxSpan(int Start, int End, int Color, bool Bold, bool Italic, string Kind);

internal static class PythonSyntax
{
    internal static readonly int DefaultColor = Rgb(31, 41, 55);
    internal static readonly int BackgroundColor = Rgb(248, 250, 252);

    private static readonly HashSet<string> Keywords = new(StringComparer.Ordinal)
    {
        "False", "None", "True", "and", "as", "assert", "async", "await", "break", "case", "class",
        "continue", "def", "del", "elif", "else", "except", "finally", "for", "from", "global", "if",
        "import", "in", "is", "lambda", "match", "nonlocal", "not", "or", "pass", "raise", "return",
        "try", "while", "with", "yield",
    };

    private static readonly HashSet<string> Builtins = new(StringComparer.Ordinal)
    {
        "abs", "all", "any", "bin", "bool", "breakpoint", "bytearray", "bytes", "callable", "chr",
        "classmethod", "compile", "complex", "delattr", "dict", "dir", "divmod", "enumerate", "eval",
        "exec", "filter", "float", "format", "frozenset", "getattr", "globals", "hasattr", "hash", "help",
        "hex", "id", "input", "int", "isinstance", "issubclass", "iter", "len", "list", "locals", "map",
        "max", "memoryview", "min", "next", "object", "oct", "open", "ord", "pow", "print", "property",
        "range", "repr", "reversed", "round", "set", "setattr", "slice", "sorted", "staticmethod", "str",
        "sum", "super", "tuple", "type", "vars", "zip", "__import__",
    };

    internal static List<SyntaxSpan> Analyze(string code)
    {
        var spans = new List<SyntaxSpan>();
        var index = 0;
        var expectsDeclaration = false;

        while (index < code.Length)
        {
            var current = code[index];
            if (current == '#')
            {
                var end = index + 1;
                while (end < code.Length && code[end] != '\r') end++;
                spans.Add(new SyntaxSpan(index, end, Rgb(107, 114, 128), false, true, "comment"));
                index = end;
                continue;
            }

            if (current == '\'' || current == '"')
            {
                var end = ScanString(code, index);
                spans.Add(new SyntaxSpan(index, end, Rgb(22, 101, 52), false, false, "string"));
                index = end;
                continue;
            }

            if (current == '@')
            {
                var end = index + 1;
                while (end < code.Length && (IsIdentifierPart(code[end]) || code[end] == '.')) end++;
                spans.Add(new SyntaxSpan(index, end, Rgb(180, 83, 9), false, false, "decorator"));
                index = end;
                continue;
            }

            if (char.IsDigit(current) && (index == 0 || !IsIdentifierPart(code[index - 1])))
            {
                var end = index + 1;
                while (end < code.Length && (char.IsLetterOrDigit(code[end]) || code[end] is '.' or '_' or '+' or '-')) end++;
                spans.Add(new SyntaxSpan(index, end, Rgb(126, 34, 206), false, false, "number"));
                index = end;
                continue;
            }

            if (IsIdentifierStart(current))
            {
                var end = index + 1;
                while (end < code.Length && IsIdentifierPart(code[end])) end++;
                var word = code[index..end];

                if (IsStringPrefix(word) && end < code.Length && (code[end] == '\'' || code[end] == '"'))
                {
                    var stringEnd = ScanString(code, end);
                    spans.Add(new SyntaxSpan(index, stringEnd, Rgb(22, 101, 52), false, false, "string"));
                    index = stringEnd;
                    continue;
                }

                if (expectsDeclaration)
                {
                    spans.Add(new SyntaxSpan(index, end, Rgb(8, 145, 178), true, false, "declaration"));
                    expectsDeclaration = false;
                }
                else if (Keywords.Contains(word))
                {
                    spans.Add(new SyntaxSpan(index, end, Rgb(37, 99, 235), true, false, "keyword"));
                    expectsDeclaration = word is "def" or "class";
                }
                else if (Builtins.Contains(word))
                {
                    spans.Add(new SyntaxSpan(index, end, Rgb(14, 116, 144), false, false, "builtin"));
                }

                index = end;
                continue;
            }

            if (!char.IsWhiteSpace(current) && current != '(')
            {
                expectsDeclaration = false;
            }
            index++;
        }

        return spans;
    }

    private static int ScanString(string code, int quoteIndex)
    {
        var quote = code[quoteIndex];
        var triple = quoteIndex + 2 < code.Length && code[quoteIndex + 1] == quote && code[quoteIndex + 2] == quote;
        var index = quoteIndex + (triple ? 3 : 1);

        while (index < code.Length)
        {
            if (code[index] == '\\')
            {
                index = Math.Min(code.Length, index + 2);
                continue;
            }

            if (triple)
            {
                if (index + 2 < code.Length && code[index] == quote && code[index + 1] == quote && code[index + 2] == quote)
                {
                    return index + 3;
                }
            }
            else if (code[index] == quote)
            {
                return index + 1;
            }
            else if (code[index] == '\r')
            {
                return index;
            }
            index++;
        }

        return code.Length;
    }

    private static bool IsIdentifierStart(char value) => value == '_' || char.IsLetter(value);
    private static bool IsIdentifierPart(char value) => value == '_' || char.IsLetterOrDigit(value);

    private static bool IsStringPrefix(string value)
    {
        if (value.Length is < 1 or > 3) return false;
        foreach (var character in value)
        {
            if ("rRuUbBfF".IndexOf(character) < 0) return false;
        }
        return true;
    }

    internal static int Rgb(int red, int green, int blue) => red + (green << 8) + (blue << 16);
}
