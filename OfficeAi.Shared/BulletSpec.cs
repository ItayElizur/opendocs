using System;

namespace OfficeAi.Shared
{
    public enum BulletKind { Unchanged, None, Bullet, Numbered }

    public enum NumberStyle { Arabic, AlphaLower, AlphaUpper, RomanLower, RomanUpper }

    // PowerPoint's bulleted / bulletStyle / numberStyle / startAt arguments, validated without COM so it can be unit tested.
    public readonly struct BulletSpec
    {
        public BulletKind Kind { get; }
        public NumberStyle Style { get; }
        public int StartAt { get; }

        private BulletSpec(BulletKind kind, NumberStyle style, int startAt) { Kind = kind; Style = style; StartAt = startAt; }

        // bulletStyle wins over bulleted. numberStyle and startAt are only valid for a numbered list.
        public static BulletSpec Parse(string bulletStyle, bool? bulleted, string numberStyle, int? startAt)
        {
            BulletKind kind;
            if (string.IsNullOrEmpty(bulletStyle))
                kind = bulleted == null ? BulletKind.Unchanged : bulleted.Value ? BulletKind.Bullet : BulletKind.None;
            else switch (bulletStyle)
            {
                case "none": kind = BulletKind.None; break;
                case "bullet": kind = BulletKind.Bullet; break;
                case "numbered": kind = BulletKind.Numbered; break;
                default: throw new ArgumentException("bulletStyle must be one of: none, bullet, numbered (got \"" + bulletStyle + "\").");
            }

            bool hasNumberStyle = !string.IsNullOrEmpty(numberStyle);
            if (kind != BulletKind.Numbered)
            {
                if (hasNumberStyle || startAt != null)
                    throw new ArgumentException("numberStyle and startAt only apply with bulletStyle \"numbered\".");
                return new BulletSpec(kind, NumberStyle.Arabic, 1);
            }

            NumberStyle style;
            switch (hasNumberStyle ? numberStyle : "arabic")
            {
                case "arabic": style = NumberStyle.Arabic; break;
                case "alphaLower": style = NumberStyle.AlphaLower; break;
                case "alphaUpper": style = NumberStyle.AlphaUpper; break;
                case "romanLower": style = NumberStyle.RomanLower; break;
                case "romanUpper": style = NumberStyle.RomanUpper; break;
                default: throw new ArgumentException("numberStyle must be one of: arabic, alphaLower, alphaUpper, romanLower, romanUpper (got \"" + numberStyle + "\").");
            }
            int start = startAt ?? 1;
            if (start < 1) throw new ArgumentException("startAt must be an integer >= 1 (got " + start + ").");
            return new BulletSpec(kind, style, start);
        }
    }
}
