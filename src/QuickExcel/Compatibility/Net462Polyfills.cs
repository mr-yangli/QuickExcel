// net462 分支专用：C# 11 required / init / 范围运算符、以及 .NET Core 起才有的
// KeyValuePair.Deconstruct 的编译期/轻量 BCL 补丁。这些类型在 net5+ 由运行时提供；
// net462 上必须自行声明，否则编译器报 CS0518 / CS0656 / CS8129。

namespace System.Runtime.CompilerServices
{
    /// <summary>init-only setter 的标记类型（net5+ 内置）。</summary>
    internal sealed class IsExternalInit
    {
        private IsExternalInit() { }
    }

    /// <summary>required 成员的标记类型（net7+ 内置）。</summary>
    [AttributeUsage(AttributeTargets.Class | AttributeTargets.Struct | AttributeTargets.Field | AttributeTargets.Property,
        AllowMultiple = false, Inherited = false)]
    internal sealed class RequiredMemberAttribute : Attribute
    {
        public RequiredMemberAttribute() { }
    }

    /// <summary>编译器用来标注需要特性支持的成员（net7+ 内置）。</summary>
    [AttributeUsage(AttributeTargets.All, AllowMultiple = true, Inherited = false)]
    internal sealed class CompilerFeatureRequiredAttribute : Attribute
    {
        public const string RefStructs = "RefStructs";
        public const string RequiredMembers = "RequiredMembers";

        public CompilerFeatureRequiredAttribute(string featureName) => FeatureName = featureName;

        public string FeatureName { get; }

        public bool IsOptional { get; init; }
    }
}

namespace System
{
    // 范围运算符（x[1..]、x[^1]）在 net462 没有运行时类型。编译器只需要这些成员
    // 即可把范围降级成 Substring / Span.Slice。负数表示从末尾计数（-1 => ^1）。
    internal readonly struct Index : IEquatable<Index>
    {
        private readonly int _value;

        public Index(int value, bool fromEnd) => _value = fromEnd ? (value == 0 ? -1 : -value) : value;

        public int Value => _value < 0 ? -_value : _value;
        public bool IsFromEnd => _value < 0;

        public static Index Start => new(0, false);
        public static Index End => new(0, true);

        public static Index FromStart(int value) => value < 0 ? throw new ArgumentOutOfRangeException(nameof(value)) : new(value, false);
        public static Index FromEnd(int value) => value < 0 ? throw new ArgumentOutOfRangeException(nameof(value)) : new(value, true);

        public static implicit operator Index(int value) => FromStart(value);

        public int GetOffset(int length)
        {
            int offset = _value;
            if (IsFromEnd) offset += length + 1;
            if (offset < 0) throw new ArgumentOutOfRangeException(nameof(length));
            return offset;
        }

        public bool Equals(Index other) => _value == other._value;
        public override bool Equals(object? obj) => obj is Index other && Equals(other);
        public override int GetHashCode() => _value;
        public override string ToString() => IsFromEnd ? "^" + Value.ToString() : Value.ToString();
    }

    internal readonly struct Range : IEquatable<Range>
    {
        public Index Start { get; }
        public Index End { get; }

        public Range(Index start, Index end)
        {
            Start = start;
            End = end;
        }

        public static Range All => new(Index.Start, Index.End);
        public static Range StartAt(Index start) => new(start, Index.End);
        public static Range EndAt(Index end) => new(Index.Start, end);

        public bool Equals(Range other) => Start.Equals(other.Start) && End.Equals(other.End);
        public override bool Equals(object? obj) => obj is Range other && Equals(other);
        public override int GetHashCode() => unchecked((Start.GetHashCode() * 397) ^ End.GetHashCode());
        public override string ToString() => Start.ToString() + ".." + End.ToString();
    }
}

namespace System.Collections.Generic
{
    // KeyValuePair<,>.Deconstruct 是 .NET Core 2.0+ 才有的扩展方法。
    internal static class KeyValuePairDeconstructExtensions
    {
        public static void Deconstruct<TKey, TValue>(this KeyValuePair<TKey, TValue> pair, out TKey key, out TValue value)
        {
            key = pair.Key;
            value = pair.Value;
        }
    }
}
