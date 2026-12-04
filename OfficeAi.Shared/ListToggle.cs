namespace OfficeAi.Shared
{
    public enum ListWant { Bullet, Number }
    public enum ListStep { None, Apply, RemoveThenApply }

    /// <summary>
    /// Word's ListFormat.ApplyBulletDefault/ApplyNumberDefault TOGGLE: on a paragraph that
    /// already inherited the same list they remove it. This decides what to call instead.
    /// </summary>
    public static class ListToggle
    {
        // currentListType is WdListType: 0 none, 2 bullet, 3 simple numbering, others other kinds.
        public static ListStep Decide(int currentListType, ListWant want)
        {
            int wanted = want == ListWant.Bullet ? 2 : 3;
            if (currentListType == wanted) return ListStep.None;
            return currentListType == 0 ? ListStep.Apply : ListStep.RemoveThenApply;
        }
    }
}
