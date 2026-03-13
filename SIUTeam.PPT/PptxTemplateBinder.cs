using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Packaging;
using DrawText = DocumentFormat.OpenXml.Drawing.Text;

namespace SIUTeam.PPT;

/// <summary>
/// Options governing how the template binder resolves placeholders.
/// </summary>
public sealed class PptxTemplateBindOptions
{
    /// <summary>
    /// When <c>true</c> (default), any unresolved placeholder throws
    /// <see cref="PptxOperationException"/> with code TEMPLATE_UNRESOLVED_PLACEHOLDER.
    /// </summary>
    public bool StrictMode { get; init; } = true;

    /// <summary>
    /// When <c>false</c> and <see cref="StrictMode"/> is <c>false</c>, unresolved
    /// placeholders are left as-is in the output. When <c>true</c>, they are removed.
    /// </summary>
    public bool RemoveUnresolvedPlaceholders { get; init; }
}

/// <summary>
/// Scans all <c>A.Text</c> nodes across every slide and resolves <c>{{key}}</c>
/// placeholders against the provided data model.
/// <para>
/// MVP scope: single-run placeholders only. Placeholders split across multiple
/// DrawingML runs within one paragraph are not resolved in this version.
/// </para>
/// </summary>
internal static class TemplateBinderEngine
{
    private const string BindOperation = "BindTemplate";

    // Matches {{identifier}} and {{dotted.path}} tokens.
    private static readonly Regex PlaceholderRegex =
        new(@"\{\{([a-zA-Z_][a-zA-Z0-9_.]*)\}\}", RegexOptions.Compiled);

    // Matches {{#each key}}...{{/each}} blocks in a single text node.
    private static readonly Regex EachBlockRegex =
        new(@"\{\{#each\s+([a-zA-Z_][a-zA-Z0-9_.]*)\}\}(.*?)\{\{/each\}\}", RegexOptions.Compiled | RegexOptions.Singleline);

    // Matches {{#if key}}...{{/if}} blocks in a single text node.
    private static readonly Regex IfBlockRegex =
        new(@"\{\{#if\s+([a-zA-Z_][a-zA-Z0-9_.]*)\}\}(.*?)\{\{/if\}\}", RegexOptions.Compiled | RegexOptions.Singleline);

    internal static void Bind(PresentationPart presentationPart, object data, PptxTemplateBindOptions options)
    {
        foreach (var slidePart in presentationPart.SlideParts)
        {
            BindSlidePart(slidePart, data, options);
        }
    }

    // ── Per-slide binding ─────────────────────────────────────────────────────

    private static void BindSlidePart(SlidePart slidePart, object data, PptxTemplateBindOptions options)
    {
        var slide = slidePart.Slide ?? throw new PptxOperationException(
            BindOperation,
            "Slide content is not initialized.",
            detailCode: "TEMPLATE_SLIDE_NOT_INITIALIZED");

        var textNodes = slide.Descendants<DrawText>().ToList();
        bool modified = false;

        foreach (var node in textNodes)
        {
            var original = node.Text;
            if (original is null || !original.Contains("{{"))
                continue;

            string replaced = ResolveTemplateText(original, data, data, options);

            if (replaced != original)
            {
                node.Text = replaced;
                modified = true;
            }
        }

        if (modified)
            slidePart.Slide.Save();
    }

    private static string ResolveTemplateText(string input, object? context, object rootData, PptxTemplateBindOptions options)
    {
        var withEach = ResolveEachBlocks(input, context, rootData, options);
        var withConditionals = ResolveIfBlocks(withEach, context, rootData, options);
        return ResolvePlaceholders(withConditionals, context, rootData, options);
    }

    private static string ResolveEachBlocks(string input, object? context, object rootData, PptxTemplateBindOptions options)
    {
        var current = input;

        while (true)
        {
            var next = EachBlockRegex.Replace(current, match =>
            {
                var key = match.Groups[1].Value;
                var body = match.Groups[2].Value;

                if (!TryResolveWithFallback(context, rootData, key, out var resolved))
                {
                    if (options.StrictMode)
                    {
                        throw new PptxOperationException(
                            BindOperation,
                            $"Template repeat '{{{{#each {key}}}}}' could not be resolved. " +
                            "No matching key found in the data model.",
                            detailCode: "TEMPLATE_UNRESOLVED_PLACEHOLDER",
                            targetName: key);
                    }

                    return options.RemoveUnresolvedPlaceholders ? string.Empty : match.Value;
                }

                if (resolved is string)
                {
                    if (options.StrictMode)
                    {
                        throw new PptxOperationException(
                            BindOperation,
                            $"Template repeat '{{{{#each {key}}}}}' requires an enumerable value.",
                            detailCode: "TEMPLATE_EACH_NOT_ENUMERABLE",
                            targetName: key);
                    }

                    return options.RemoveUnresolvedPlaceholders ? string.Empty : match.Value;
                }

                if (resolved is not System.Collections.IEnumerable sequence)
                {
                    if (options.StrictMode)
                    {
                        throw new PptxOperationException(
                            BindOperation,
                            $"Template repeat '{{{{#each {key}}}}}' requires an enumerable value.",
                            detailCode: "TEMPLATE_EACH_NOT_ENUMERABLE",
                            targetName: key);
                    }

                    return options.RemoveUnresolvedPlaceholders ? string.Empty : match.Value;
                }

                var sb = new StringBuilder();
                foreach (var item in sequence)
                {
                    sb.Append(ResolveTemplateText(body, item, rootData, options));
                }

                return sb.ToString();
            });

            if (next == current)
            {
                return current;
            }

            current = next;
        }
    }

    private static string ResolveIfBlocks(string input, object? context, object rootData, PptxTemplateBindOptions options)
    {
        var current = input;

        // Repeat to support multiple blocks in the same text node.
        while (true)
        {
            var next = IfBlockRegex.Replace(current, match =>
            {
                var key = match.Groups[1].Value;
                var body = match.Groups[2].Value;

                if (!TryResolveWithFallback(context, rootData, key, out var resolved))
                {
                    if (options.StrictMode)
                    {
                        throw new PptxOperationException(
                            BindOperation,
                            $"Template condition '{{{{#if {key}}}}}' could not be resolved. " +
                            "No matching key found in the data model.",
                            detailCode: "TEMPLATE_UNRESOLVED_PLACEHOLDER",
                            targetName: key);
                    }

                    return options.RemoveUnresolvedPlaceholders ? string.Empty : match.Value;
                }

                if (!IsTruthy(resolved))
                {
                    return string.Empty;
                }

                return ResolveTemplateText(body, context, rootData, options);
            });

            if (next == current)
            {
                return current;
            }

            current = next;
        }
    }

    private static string ResolvePlaceholders(string input, object? context, object rootData, PptxTemplateBindOptions options)
    {
        return PlaceholderRegex.Replace(input, match =>
        {
            var key = match.Groups[1].Value;
            if (TryResolveWithFallback(context, rootData, key, out var value))
            {
                return value?.ToString() ?? string.Empty;
            }

            if (options.StrictMode)
            {
                throw new PptxOperationException(
                    BindOperation,
                    $"Template placeholder '{{{{{key}}}}}' could not be resolved. " +
                    "No matching key found in the data model.",
                    detailCode: "TEMPLATE_UNRESOLVED_PLACEHOLDER",
                    targetName: key);
            }

            return options.RemoveUnresolvedPlaceholders ? string.Empty : match.Value;
        });
    }

    private static bool TryResolveWithFallback(object? context, object rootData, string key, out object? value)
    {
        if (string.Equals(key, "this", StringComparison.OrdinalIgnoreCase))
        {
            value = context;
            return context is not null;
        }

        if (TryResolvePathObject(context, key, out value))
        {
            return true;
        }

        if (!ReferenceEquals(context, rootData) && TryResolvePathObject(rootData, key, out value))
        {
            return true;
        }

        value = null;
        return false;
    }

    private static bool TryResolvePathObject(object? current, string path, out object? value)
    {
        value = null;
        if (current is null)
        {
            return false;
        }

        object? resolved = current;
        foreach (var segment in path.Split('.', StringSplitOptions.RemoveEmptyEntries))
        {
            if (!TryResolveSegmentValue(resolved, segment, out resolved))
            {
                return false;
            }
        }

        value = resolved;
        return true;
    }

    private static bool TryResolveSegmentValue(object? current, string segment, out object? value)
    {
        value = null;
        if (current is null)
        {
            return false;
        }

        if (current is IDictionary<string, object?> objectDictionary &&
            objectDictionary.TryGetValue(segment, out value))
        {
            return true;
        }

        if (current is IDictionary<string, string> stringDictionary &&
            stringDictionary.TryGetValue(segment, out var stringValue))
        {
            value = stringValue;
            return true;
        }

        if (current is System.Collections.IDictionary dictionary)
        {
            foreach (System.Collections.DictionaryEntry entry in dictionary)
            {
                if (entry.Key is string key && string.Equals(key, segment, StringComparison.OrdinalIgnoreCase))
                {
                    value = entry.Value;
                    return true;
                }
            }
        }

        var property = current.GetType().GetProperties(BindingFlags.Public | BindingFlags.Instance)
            .FirstOrDefault(p => p.CanRead && string.Equals(p.Name, segment, StringComparison.OrdinalIgnoreCase));

        if (property is null)
        {
            return false;
        }

        value = property.GetValue(current);
        return true;
    }

    private static bool IsTruthy(object? value)
    {
        return value switch
        {
            null => false,
            bool b => b,
            string s => !string.IsNullOrWhiteSpace(s),
            sbyte n => n != 0,
            byte n => n != 0,
            short n => n != 0,
            ushort n => n != 0,
            int n => n != 0,
            uint n => n != 0,
            long n => n != 0,
            ulong n => n != 0,
            float n => Math.Abs(n) > float.Epsilon,
            double n => Math.Abs(n) > double.Epsilon,
            decimal n => n != 0,
            System.Collections.IEnumerable e => e.GetEnumerator().MoveNext(),
            _ => true,
        };
    }
}
