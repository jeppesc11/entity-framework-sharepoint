using System.Diagnostics.CodeAnalysis;
using System.Linq.Expressions;
using System.Runtime.CompilerServices;

namespace SharePoint.Lists.Querying;

/// <summary>
/// An expression as an error shows it: as .NET prints it, but an object that stands in it by its type. .NET has the object print itself, and a record prints all that
/// it holds, which may be personal. A filter in a method of a class holds <c>this</c>.
/// </summary>
internal static class ExpressionText
{
    /// <exception cref="InsufficientExecutionStackException">It is nested deeper than the stack is. To print it would end the process.</exception>
    public static string Of(Expression expression) => new ObjectsByType().Visit(expression).ToString();

    private sealed class ObjectsByType : ExpressionVisitor
    {
        [return: NotNullIfNotNull(nameof(node))]
        public override Expression? Visit(Expression? node)
        {
            RuntimeHelpers.EnsureSufficientExecutionStack();
            return base.Visit(node);
        }

        protected override Expression VisitConstant(ConstantExpression node) =>
            node.Value is { } value && !CanBeWritten(value) ? new ObjectOfType(node.Type, value.GetType()) : node;

        /// <summary>One of somebody else's prints itself, and need not have parts to look through.</summary>
        protected override Expression VisitExtension(Expression node) => node;

        /// <summary>Whether C# has a way to write a value in the code of an expression, so that a developer may have. A date it has none for.</summary>
        private static bool CanBeWritten(object value) =>
            value is Type || Type.GetTypeCode(value.GetType()) is not (TypeCode.Object or TypeCode.DateTime or TypeCode.DBNull);
    }

    /// <summary>What stands for an object, as .NET shows one that has no text of its own.</summary>
    private sealed class ObjectOfType(Type type, Type of) : Expression
    {
        public override ExpressionType NodeType => ExpressionType.Extension;

        /// <summary>As what the expression reads it.</summary>
        public override Type Type => type;

        public override string ToString() => $"value({of})";
    }
}
