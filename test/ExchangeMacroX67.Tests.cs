using System;
using System.Collections.Generic;

public static class ExchangeMacroX67Tests
{
    public static int Run()
    {
        var first = new Item(1);
        var duplicate = new Item(1);
        var second = new Item(2);
        var group = new Group(3);
        group.SubPlacements = new object[] { first, second, group };
        var result = new List<object>();
        Exchange_Macro_X67_Module.Collect(new object[] { group, duplicate, null },
            typeof(Group), result, new HashSet<object>());
        if (result.Count != 3 || !object.ReferenceEquals(result[0], group) ||
            !object.ReferenceEquals(result[1], first) || !object.ReferenceEquals(result[2], second))
            throw new Exception("Nested and duplicate macro objects were not collected correctly.");

        var items = new object[2000];
        for (int i = 0; i < items.Length; i++) items[i] = new Item(i);
        Item.Comparisons = 0;
        result.Clear();
        Exchange_Macro_X67_Module.Collect(items, typeof(Group), result, new HashSet<object>());
        if (result.Count != items.Length || Item.Comparisons > items.Length)
            throw new Exception("Macro traversal must avoid quadratic duplicate comparisons.");

        Console.WriteLine("PASS: macro traversal deduplication and linear lookup.");
        return 0;
    }

    public class Item
    {
        private readonly int id;
        public static int Comparisons;
        public Item(int id) { this.id = id; }
        public override int GetHashCode() { return id; }
        public override bool Equals(object obj)
        {
            Comparisons++;
            var other = obj as Item;
            return other != null && id == other.id;
        }
    }

    public sealed class Group : Item
    {
        public Group(int id) : base(id) { }
        public object[] SubPlacements { get; set; }
    }
}
