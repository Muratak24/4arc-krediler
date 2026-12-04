using System.Text;

namespace PaymentPlanScript.Services.Script;

// Retina'da script dms-api'nin şablon motoruyla (Text kipi) LOAN_PAYMENT_PLAN_SCRIPT şablonundan üretiliyordu.
// Şablonun gövdesi bayt bayt Templates/payment-plan-script.sql.tpl'de. Bu sınıf motorun yalnız bu şablonun
// kullandığı kısmını taşır:
//   {{ X }} / {{ r.X }}                        değer olduğu gibi yazılır (Text kipinde kodlama yok)
//   {{#each r in Rows}} … {{/each}}            $last döngü değişkeni
//   {{#if A != ''}} … {{#else}} … {{/if}}      ve {{#if $last}}
//   {{~ … }} / {{ … ~}}                        komşu metnin boşluğunu (satır sonu dahil) yer
//   tek başına satırda duran çıktısız etiket   satırı kırpılır
// Etiket ayırma ve boşluk kuralları dms Infra/Templating/Parsing/TemplateLexer.cs ile aynıdır.
internal static class PaymentPlanScriptRenderer
{
    private const string ResourceName = "PaymentPlanScript.Templates.payment-plan-script.sql.tpl";

    private static readonly Lazy<string> TemplateBody = new(() => LoadTemplate(ResourceName));
    private static readonly Lazy<List<Node>> CompiledTemplate = new(() => Parse(Tokenize(TemplateBody.Value)));

    public static string Template => TemplateBody.Value;

    public static string Render(IReadOnlyDictionary<string, object?> model)
    {
        StringBuilder output = new();
        Scope scope = new(model, null);
        RenderNodes(CompiledTemplate.Value, scope, output);
        return output.ToString();
    }

    internal static string Render(string template, IReadOnlyDictionary<string, object?> model)
    {
        StringBuilder output = new();
        RenderNodes(Parse(Tokenize(template)), new Scope(model, null), output);
        return output.ToString();
    }

    // Gömülü başka bir şablonu (örn. KMH faiz oranı script'i) aynı motorla işler.
    internal static string RenderResource(string resourceName, IReadOnlyDictionary<string, object?> model)
    {
        return Render(LoadTemplate(resourceName), model);
    }

    internal static string LoadTemplate(string resourceName)
    {
        using Stream stream = typeof(PaymentPlanScriptRenderer).Assembly.GetManifestResourceStream(resourceName)
            ?? throw new InvalidOperationException($"Gömülü şablon bulunamadı: {resourceName}");
        using StreamReader reader = new(stream, new UTF8Encoding(false), detectEncodingFromByteOrderMarks: false);
        return reader.ReadToEnd();
    }

    // ── Lexer ────────────────────────────────────────────────────────────────────────────────────────

    private enum TokenKind
    {
        Text,
        Output,
        Directive,
        Close
    }

    private sealed class Token(TokenKind kind, string text, string? name = null)
    {
        public TokenKind Kind { get; } = kind;

        public string Text { get; set; } = text;

        public string? Name { get; } = name;

        public bool TrimBefore { get; set; }

        public bool TrimAfter { get; set; }

        public bool IsNonEmitting => Kind is TokenKind.Directive or TokenKind.Close;
    }

    private static List<Token> Tokenize(string template)
    {
        List<Token> tokens = [];
        StringBuilder text = new();
        int position = 0;

        while (position < template.Length)
        {
            if (!template.AsSpan(position).StartsWith("{{"))
            {
                text.Append(template[position]);
                position++;
                continue;
            }

            if (template.AsSpan(position).StartsWith("{{!--"))
            {
                throw new InvalidOperationException("Şablonda yorum desteklenmiyor.");
            }

            FlushText(tokens, text);
            tokens.Add(ReadTag(template, ref position));
        }

        FlushText(tokens, text);
        ApplyWhitespaceControl(tokens);
        return tokens;
    }

    private static void FlushText(List<Token> tokens, StringBuilder text)
    {
        if (text.Length == 0)
        {
            return;
        }

        tokens.Add(new Token(TokenKind.Text, text.ToString()));
        text.Clear();
    }

    private static Token ReadTag(string template, ref int position)
    {
        position += 2;

        bool trimBefore = position < template.Length && template[position] == '~';
        if (trimBefore)
        {
            position++;
        }

        int contentStart = position;
        int contentEnd = -1;
        bool trimAfter = false;

        while (position < template.Length)
        {
            if (template.AsSpan(position).StartsWith("}}"))
            {
                contentEnd = position;
                if (contentEnd > contentStart && template[contentEnd - 1] == '~')
                {
                    trimAfter = true;
                    contentEnd--;
                }

                position += 2;
                break;
            }

            position++;
        }

        if (contentEnd < 0)
        {
            throw new InvalidOperationException("'{{' kapatılmamış — '}}' bekleniyordu.");
        }

        string content = template.Substring(contentStart, contentEnd - contentStart).Trim();
        Token token = Classify(content);
        token.TrimBefore = trimBefore;
        token.TrimAfter = trimAfter;
        return token;
    }

    private static Token Classify(string content)
    {
        if (content.Length == 0)
        {
            throw new InvalidOperationException("Boş '{{}}' etiketi.");
        }

        if (content[0] == '/')
        {
            return new Token(TokenKind.Close, string.Empty, content[1..].Trim().ToLowerInvariant());
        }

        if (content[0] != '#')
        {
            return new Token(TokenKind.Output, content);
        }

        string body = content[1..].TrimStart();
        int split = 0;
        while (split < body.Length && !char.IsWhiteSpace(body[split]))
        {
            split++;
        }

        string directive = body[..split].ToLowerInvariant();
        if (directive is not ("if" or "else" or "each"))
        {
            throw new InvalidOperationException($"Desteklenmeyen şablon direktifi: #{directive}");
        }

        return new Token(TokenKind.Directive, body[split..].Trim(), directive);
    }

    // İki mekanizma, bu sırayla: (1) tek başına satırda duran çıktısız direktifin satırı kırpılır,
    // (2) açık `~` her iki yandaki boşluğu (satır sonu dahil) yer ve (1)'i ezer.
    private static void ApplyWhitespaceControl(List<Token> tokens)
    {
        for (int i = 0; i < tokens.Count; i++)
        {
            Token token = tokens[i];

            if (token.TrimBefore && i > 0 && tokens[i - 1].Kind == TokenKind.Text)
            {
                tokens[i - 1].Text = tokens[i - 1].Text.TrimEnd();
            }

            if (token.TrimAfter && i + 1 < tokens.Count && tokens[i + 1].Kind == TokenKind.Text)
            {
                tokens[i + 1].Text = tokens[i + 1].Text.TrimStart();
            }

            if (!token.TrimBefore && !token.TrimAfter && token.IsNonEmitting && IsStandalone(tokens, i))
            {
                TrimStandaloneLine(tokens, i);
            }
        }
    }

    private static bool IsStandalone(List<Token> tokens, int index)
    {
        Token? before = index > 0 ? tokens[index - 1] : null;
        Token? after = index + 1 < tokens.Count ? tokens[index + 1] : null;

        bool leftClear = before is null || (before.Kind == TokenKind.Text && EndsWithBlankToLineStart(before.Text));
        bool rightClear = after is null || (after.Kind == TokenKind.Text && StartsWithBlankToLineEnd(after.Text));
        return leftClear && rightClear;
    }

    private static bool EndsWithBlankToLineStart(string text)
    {
        for (int i = text.Length - 1; i >= 0; i--)
        {
            if (text[i] == '\n')
            {
                return true;
            }

            if (!char.IsWhiteSpace(text[i]))
            {
                return false;
            }
        }

        return true;
    }

    private static bool StartsWithBlankToLineEnd(string text)
    {
        for (int i = 0; i < text.Length; i++)
        {
            if (text[i] == '\n')
            {
                return true;
            }

            if (!char.IsWhiteSpace(text[i]))
            {
                return false;
            }
        }

        return true;
    }

    private static void TrimStandaloneLine(List<Token> tokens, int index)
    {
        if (index > 0 && tokens[index - 1].Kind == TokenKind.Text)
        {
            string text = tokens[index - 1].Text;
            int end = text.Length;
            while (end > 0 && (text[end - 1] == ' ' || text[end - 1] == '\t'))
            {
                end--;
            }

            tokens[index - 1].Text = text[..end];
        }

        if (index + 1 < tokens.Count && tokens[index + 1].Kind == TokenKind.Text)
        {
            string text = tokens[index + 1].Text;
            int i = 0;
            while (i < text.Length && (text[i] == ' ' || text[i] == '\t'))
            {
                i++;
            }

            if (i < text.Length && text[i] == '\r')
            {
                i++;
            }

            if (i < text.Length && text[i] == '\n')
            {
                tokens[index + 1].Text = text[(i + 1)..];
            }
        }
    }

    // ── Parser ───────────────────────────────────────────────────────────────────────────────────────

    private abstract record Node;

    private sealed record TextNode(string Text) : Node;

    private sealed record OutputNode(string Path) : Node;

    private sealed record IfNode(string Condition, List<Node> Then, List<Node> Else) : Node;

    private sealed record EachNode(string Variable, string Source, List<Node> Body) : Node;

    private static List<Node> Parse(List<Token> tokens)
    {
        int index = 0;
        List<Node> nodes = ParseBlock(tokens, ref index, null, out string? terminator);
        if (terminator is not null)
        {
            throw new InvalidOperationException($"Beklenmeyen kapanış: {terminator}");
        }

        return nodes;
    }

    private static List<Node> ParseBlock(List<Token> tokens, ref int index, string? closing, out string? terminator)
    {
        List<Node> nodes = [];
        while (index < tokens.Count)
        {
            Token token = tokens[index++];
            switch (token.Kind)
            {
                case TokenKind.Text:
                    if (token.Text.Length > 0)
                    {
                        nodes.Add(new TextNode(token.Text));
                    }

                    break;
                case TokenKind.Output:
                    nodes.Add(new OutputNode(token.Text));
                    break;
                case TokenKind.Close:
                    if (token.Name != closing)
                    {
                        throw new InvalidOperationException($"'{{{{/{token.Name}}}}}' beklenmiyordu.");
                    }

                    terminator = token.Name;
                    return nodes;
                case TokenKind.Directive when token.Name == "else":
                    if (closing != "if")
                    {
                        throw new InvalidOperationException("'{{#else}}' yalnız #if içinde olabilir.");
                    }

                    terminator = "else";
                    return nodes;
                case TokenKind.Directive when token.Name == "if":
                    List<Node> then = ParseBlock(tokens, ref index, "if", out string? end);
                    List<Node> otherwise = end == "else" ? ParseBlock(tokens, ref index, "if", out _) : [];
                    nodes.Add(new IfNode(token.Text, then, otherwise));
                    break;
                case TokenKind.Directive when token.Name == "each":
                    string[] parts = token.Text.Split(' ', StringSplitOptions.RemoveEmptyEntries);
                    if (parts.Length != 3 || parts[1] != "in")
                    {
                        throw new InvalidOperationException($"Desteklenmeyen #each biçimi: {token.Text}");
                    }

                    nodes.Add(new EachNode(parts[0], parts[2], ParseBlock(tokens, ref index, "each", out _)));
                    break;
            }
        }

        if (closing is not null)
        {
            throw new InvalidOperationException($"'{{{{#{closing}}}}}' kapatılmamış.");
        }

        terminator = null;
        return nodes;
    }

    // ── Renderer ─────────────────────────────────────────────────────────────────────────────────────

    private sealed class Scope(IReadOnlyDictionary<string, object?> values, Scope? parent)
    {
        public object? Resolve(string name)
        {
            if (values.TryGetValue(name, out object? value))
            {
                return value;
            }

            return parent is not null ? parent.Resolve(name) : throw new InvalidOperationException($"Şablon değişkeni bulunamadı: {name}");
        }
    }

    private static void RenderNodes(List<Node> nodes, Scope scope, StringBuilder output)
    {
        foreach (Node node in nodes)
        {
            switch (node)
            {
                case TextNode text:
                    output.Append(text.Text);
                    break;
                case OutputNode value:
                    output.Append(Convert.ToString(ResolvePath(value.Path, scope), System.Globalization.CultureInfo.InvariantCulture));
                    break;
                case IfNode condition:
                    RenderNodes(Evaluate(condition.Condition, scope) ? condition.Then : condition.Else, scope, output);
                    break;
                case EachNode each:
                    IReadOnlyList<IReadOnlyDictionary<string, object?>> items = ResolvePath(each.Source, scope) as IReadOnlyList<IReadOnlyDictionary<string, object?>>
                        ?? throw new InvalidOperationException($"'{each.Source}' bir liste değil.");
                    for (int i = 0; i < items.Count; i++)
                    {
                        Dictionary<string, object?> frame = new()
                        {
                            [each.Variable] = items[i],
                            ["$last"] = i == items.Count - 1
                        };
                        RenderNodes(each.Body, new Scope(frame, scope), output);
                    }

                    break;
            }
        }
    }

    private static bool Evaluate(string condition, Scope scope)
    {
        const string NotEmpty = "!= ''";
        if (condition.EndsWith(NotEmpty, StringComparison.Ordinal))
        {
            string path = condition[..^NotEmpty.Length].Trim();
            return !string.Equals(Convert.ToString(ResolvePath(path, scope), System.Globalization.CultureInfo.InvariantCulture), string.Empty, StringComparison.Ordinal);
        }

        return ResolvePath(condition, scope) is true;
    }

    private static object? ResolvePath(string path, Scope scope)
    {
        string[] parts = path.Split('.');
        object? value = scope.Resolve(parts[0]);
        for (int i = 1; i < parts.Length; i++)
        {
            value = value is IReadOnlyDictionary<string, object?> map && map.TryGetValue(parts[i], out object? member)
                ? member
                : throw new InvalidOperationException($"Şablon değişkeni bulunamadı: {path}");
        }

        return value;
    }
}
