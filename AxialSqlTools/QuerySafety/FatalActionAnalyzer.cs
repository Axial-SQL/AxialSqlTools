using Microsoft.SqlServer.TransactSql.ScriptDom;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace AxialSqlTools.QuerySafety
{
    internal sealed class FatalAction
    {
        public string Operation { get; set; }
        public string Target { get; set; }
        public int Line { get; set; }
    }

    internal sealed class FatalActionAnalysis
    {
        public List<FatalAction> Actions { get; } = new List<FatalAction>();
        public string Limitation { get; set; }

        // Let SSMS report parse errors unless the analyzer also detected a destructive action.
        public bool RequiresConfirmation => Actions.Count != 0;
    }

    internal static class FatalActionAnalyzer
    {
        internal static FatalActionAnalysis Analyze(string sql)
        {
            var result = new FatalActionAnalysis();
            if (string.IsNullOrWhiteSpace(sql)) return result;

            var parser = new TSql170Parser(true);
            var batch = new List<TSqlParserToken>();
            int goLine = 0;
            foreach (var token in QueryTokens(parser, sql, result))
            {
                // Only a lexer-recognized GO ends a batch. A later lexical error can otherwise
                // cause Parse(TextReader) to discard the entire script, including earlier batches.
                if (token.TokenType == TSqlTokenType.Go || token.TokenType == TSqlTokenType.EndOfFile)
                {
                    if (batch.Count != 0) AnalyzeBatch(parser, batch, token, result);
                    batch.Clear();
                    goLine = token.Line;
                    continue;
                }

                // SSMS executes GO n repeatedly. Inspect the preceding batch just once.
                bool repeat = token.Line == goLine && (token.TokenType == TSqlTokenType.Integer ||
                    token.Text.StartsWith("$(", StringComparison.Ordinal));
                goLine = 0;
                if (!repeat) batch.Add(token);
            }
            return result;
        }

        private static void AnalyzeBatch(TSqlParser parser, List<TSqlParserToken> batch, TSqlParserToken end,
            FatalActionAnalysis result)
        {
            // The token-list overload needs an EOF. Keep the original editor coordinates.
            batch.Add(new TSqlParserToken(TSqlTokenType.EndOfFile, end.Offset, "", end.Line, end.Column));
            int priorCount = result.Actions.Count;
            var fragment = parser.Parse(batch, out var errors);
            fragment?.Accept(new ActionVisitor(result));
            if (errors.Count != 0) MarkPartial(result, errors[0].Line);

            // SQLCMD can supply a complete statement or a clause like SET $(Assignments).
            // Inspect only gaps in the parse tree. Errors elsewhere must not turn a parsed,
            // filtered statement or a procedure body into a warning.
            if (result.Limitation != null && result.Actions.Count == priorCount && batch.Any(IsVariable))
                CheckSqlCmdStatements(batch, fragment as TSqlScript, result);
        }

        private static bool IsVariable(TSqlParserToken token) =>
            token.TokenType == TSqlTokenType.Identifier && token.Text.Contains("$(");

        private static void CheckSqlCmdStatements(List<TSqlParserToken> batch, TSqlScript script, FatalActionAnalysis result)
        {
            var parsed = new Dictionary<int, int>();
            if (script != null)
                foreach (var statement in script.Batches.SelectMany(b => b.Statements))
                    parsed[statement.FirstTokenIndex] = statement.LastTokenIndex;

            for (int i = 0; i < batch.Count - 1; i++)
            {
                var first = batch[i];
                // A standalone variable can parse as an implicit EXEC.
                if (IsVariable(first) && first.Text.StartsWith("$(", StringComparison.Ordinal))
                    result.Actions.Add(new FatalAction { Operation = "Unresolved SQLCMD command",
                        Target = first.Text, Line = first.Line });
                if (parsed.TryGetValue(i, out int last) && last >= i)
                {
                    i = last;
                    continue;
                }

                bool dml = first.TokenType == TSqlTokenType.Update || first.TokenType == TSqlTokenType.Delete ||
                    first.TokenType == TSqlTokenType.Truncate;
                // A WHERE inside a subquery does not restrict the outer UPDATE or DELETE.
                int depth = 0;
                bool variable = false, filtered = false;
                for (; i < batch.Count - 1 && batch[i].TokenType != TSqlTokenType.Semicolon; i++)
                {
                    var token = batch[i];
                    if (token.TokenType == TSqlTokenType.LeftParenthesis) depth++;
                    if (token.TokenType == TSqlTokenType.RightParenthesis) depth--;
                    if (token.TokenType == TSqlTokenType.Where && depth == 0) filtered = true;
                    if (IsVariable(token)) variable = true;
                }
                if (dml && variable && !filtered)
                    result.Actions.Add(new FatalAction { Operation = "Possible " + first.Text.ToUpperInvariant(),
                        Target = "Review SQLCMD substitution", Line = first.Line });
            }
        }

        private static IEnumerable<TSqlParserToken> QueryTokens(TSqlParser parser, string sql, FatalActionAnalysis result)
        {
            // A variable can be part of an identifier (dbo.Log_$(Year)). Give the lexer
            // one identifier, then restore its spelling for alias resolution and display.
            string source = sql.IndexOf("$(", StringComparison.Ordinal) < 0 ? sql :
                Regex.Replace(sql, @"\$\([\w.-]+\)", m => new string('_', m.Length));

            using (var reader = new ScriptReader(source))
            {
                foreach (var token in reader.Tokens(parser, result))
                {
                    if (token.TokenType != TSqlTokenType.EndOfFile)
                    {
                        if (!ReferenceEquals(source, sql) && string.CompareOrdinal(sql, token.Offset, token.Text, 0, token.Text.Length) != 0)
                            token.Text = sql.Substring(token.Offset, token.Text.Length);
                        if (token.TokenType == TSqlTokenType.SqlCommandIdentifier) token.TokenType = TSqlTokenType.Identifier;
                        if (token.Text.Contains("$(")) MarkPartial(result, token.Line, true);
                    }
                    yield return token;
                }
            }
        }

        // ScriptDom reads ahead. Reposition without copying the rest of the script on each error.
        private sealed class ScriptReader : TextReader
        {
            private const int UnexpectedCharacter = 46010;
            private static readonly char[] LineBreaks = { '\r', '\n' };
            private readonly string text;
            private int position;
            internal ScriptReader(string text) { this.text = text; }
            public override int Peek() => position < text.Length ? text[position] : -1;
            public override int Read() => position < text.Length ? text[position++] : -1;

            internal IEnumerable<TSqlParserToken> Tokens(TSqlParser parser, FatalActionAnalysis result)
            {
                int offset = 0, line = 1, column = 1, lastSqlLine = 0, commandLine = 0;
                while (offset <= text.Length)
                {
                    position = offset;
                    var tokens = parser.GetTokenStream(this, out var errors, offset, line, column);
                    bool restart = false;
                    foreach (var token in tokens)
                    {
                        var type = token.TokenType;
                        if (type == TSqlTokenType.EndOfFile)
                        {
                            // An unterminated token leaves the final batch incomplete.
                            if (errors.Count == 0) yield return token;
                            break;
                        }
                        if (type == TSqlTokenType.WhiteSpace) continue;
                        if (token.Line == commandLine)
                        {
                            // A quote in a directive argument must not swallow later SQL.
                            int newline = token.Text.IndexOfAny(LineBreaks);
                            if (newline < 0) continue;
                            offset = token.Offset + newline;
                            line = token.Line;
                            column = token.Column + newline;
                            restart = true;
                            break;
                        }
                        if (type == TSqlTokenType.SingleLineComment || type == TSqlTokenType.MultilineComment) continue;
                        if (token.Line != lastSqlLine && IsDirective(token))
                        {
                            commandLine = token.Line;
                            MarkPartial(result, token.Line, true);
                            continue;
                        }
                        lastSqlLine = token.Line;
                        yield return token;
                    }
                    if (restart) continue;
                    if (errors.Count == 0) yield break;

                    var first = errors[0];
                    MarkPartial(result, first.Line);
                    if (first.Offset < offset || first.Offset >= text.Length) yield break;
                    if (first.Line == commandLine)
                    {
                        // A path such as :connect Server\Instance can stop the T-SQL lexer.
                        offset = text.IndexOfAny(LineBreaks, first.Offset);
                        if (offset < 0) offset = text.Length;
                        if (offset == first.Offset) yield break;
                    }
                    else
                    {
                        // Resume only after an unexpected character. Never restart inside an
                        // unterminated string, comment or quoted identifier.
                        if (first.Number != UnexpectedCharacter) yield break;
                        offset = first.Offset + 1;
                        while (offset < text.Length && text[offset] == text[first.Offset]) offset++;
                    }
                    line = first.Line;
                    column = first.Column + offset - first.Offset;
                }
            }

            // Inspect only visible SQL. Never execute a directive or read external files.
            private bool IsDirective(TSqlParserToken token) => token.TokenType == TSqlTokenType.Colon ||
                (token.TokenType == TSqlTokenType.Bang && token.Offset + 1 < text.Length && text[token.Offset + 1] == '!');
        }

        private static void MarkPartial(FatalActionAnalysis result, int line, bool sqlCmd = false)
        {
            if (result.Limitation != null) return;
            string cause = sqlCmd ? "SQLCMD commands or variables" : "SQL syntax or unsupported syntax";
            result.Limitation = "The query could not be fully checked (" + cause + " near line " + line +
                "). Review it before running. Repeat approval is unavailable for this execution.";
        }

        private sealed class ActionVisitor : TSqlFragmentVisitor
        {
            private readonly FatalActionAnalysis result;
            internal ActionVisitor(FatalActionAnalysis result) { this.result = result; }

            public override void ExplicitVisit(UpdateStatement node)
            {
                var spec = node.UpdateSpecification;
                if (spec.WhereClause == null && !IsTemporary(spec.Target, spec.FromClause, node.WithCtesAndXmlNamespaces))
                    Add("UPDATE without WHERE", spec.Target, node.StartLine);
            }

            public override void ExplicitVisit(DeleteStatement node)
            {
                var spec = node.DeleteSpecification;
                if (spec.WhereClause == null && !IsTemporary(spec.Target, spec.FromClause, node.WithCtesAndXmlNamespaces))
                    Add("DELETE without WHERE", spec.Target, node.StartLine);
            }

            public override void ExplicitVisit(TruncateTableStatement node)
            {
                if (!IsTempName(node.TableName))
                    result.Actions.Add(new FatalAction { Operation = "TRUNCATE TABLE", Target = Name(node.TableName), Line = node.StartLine });
            }

            // Defining a module does not execute its body. EXEC and dynamic SQL are not expanded.
            public override void ExplicitVisit(CreateProcedureStatement node) { }
            public override void ExplicitVisit(AlterProcedureStatement node) { }
            public override void ExplicitVisit(CreateOrAlterProcedureStatement node) { }
            public override void ExplicitVisit(CreateFunctionStatement node) { }
            public override void ExplicitVisit(AlterFunctionStatement node) { }
            public override void ExplicitVisit(CreateOrAlterFunctionStatement node) { }
            public override void ExplicitVisit(CreateTriggerStatement node) { }
            public override void ExplicitVisit(AlterTriggerStatement node) { }
            public override void ExplicitVisit(CreateOrAlterTriggerStatement node) { }

            private void Add(string operation, TableReference target, int line)
            {
                var named = target as NamedTableReference;
                result.Actions.Add(new FatalAction { Operation = operation, Target = named == null ? "Target in query" : Name(named.SchemaObject), Line = line });
            }
        }

        private static string Name(SchemaObjectName name) => name == null ? "Target in query" :
            string.Join(".", name.Identifiers.Select(i => "[" + i.Value.Replace("]", "]]") + "]"));

        private static bool IsTempName(SchemaObjectName name) => name?.BaseIdentifier?.Value.StartsWith("#", StringComparison.Ordinal) == true;

        private static bool IsTemporary(TableReference target, FromClause from, WithCtesAndXmlNamespaces ctes)
        {
            var named = target as NamedTableReference;
            if (named?.SchemaObject?.Identifiers.Count == 1 && from != null)
            {
                // Only aliases in the outer FROM can identify the DML target. Never use aliases from a subquery.
                string name = named.SchemaObject.BaseIdentifier.Value;
                var matches = Sources(from).OfType<TableReferenceWithAlias>()
                    .Where(t => string.Equals(t.Alias?.Value, name, StringComparison.OrdinalIgnoreCase)).ToList();
                if (matches.Count != 0)
                    return matches.Count == 1 && string.Equals(matches[0].Alias.Value, name, StringComparison.Ordinal) &&
                        IsTemporarySource(matches[0], ctes, new HashSet<string>(StringComparer.OrdinalIgnoreCase));
            }
            return IsTemporarySource(target, ctes, new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        }

        private static bool IsTemporarySource(TableReference source, WithCtesAndXmlNamespaces ctes, HashSet<string> visiting)
        {
            if (source is VariableTableReference) return true;
            if (source is QueryDerivedTable derived) return IsTemporaryQuery(derived.QueryExpression, ctes, visiting);
            if (!(source is NamedTableReference named)) return false;
            if (named.SchemaObject?.Identifiers.Count == 1 && ctes != null)
            {
                string name = named.SchemaObject.BaseIdentifier.Value;
                var matches = ctes.CommonTableExpressions.Where(c => string.Equals(c.ExpressionName.Value, name, StringComparison.OrdinalIgnoreCase)).ToList();
                if (matches.Count != 0)
                {
                    // Without the database collation, a case-only match cannot prove the target is temporary.
                    if (matches.Count != 1 || matches[0].ExpressionName.Value != name || !visiting.Add(name)) return false;
                    bool temporary = IsTemporaryQuery(matches[0].QueryExpression, ctes, visiting);
                    visiting.Remove(name);
                    return temporary;
                }
            }
            return IsTempName(named.SchemaObject);
        }

        private static bool IsTemporaryQuery(QueryExpression query, WithCtesAndXmlNamespaces ctes, HashSet<string> visiting)
        {
            if (query is QueryParenthesisExpression parenthesis) return IsTemporaryQuery(parenthesis.QueryExpression, ctes, visiting);
            if (query is BinaryQueryExpression binary)
                return IsTemporaryQuery(binary.FirstQueryExpression, ctes, visiting) && IsTemporaryQuery(binary.SecondQueryExpression, ctes, visiting);
            if (!(query is QuerySpecification spec) || spec.FromClause == null) return false;
            var sources = Sources(spec.FromClause).ToList();
            return sources.Count > 0 && sources.All(s => IsTemporarySource(s, ctes, visiting));
        }

        private static IEnumerable<TableReference> Sources(FromClause from) => from.TableReferences.SelectMany(Leaves);
        private static IEnumerable<TableReference> Leaves(TableReference table)
        {
            if (table is JoinTableReference join)
                return Leaves(join.FirstTableReference).Concat(Leaves(join.SecondTableReference));
            if (table is JoinParenthesisTableReference parenthesis) return Leaves(parenthesis.Join);
            return new[] { table };
        }
    }
}
