using System.Collections.Generic;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace FocusCell.Tests
{
    [TestClass]
    public class SheetColorsTests
    {
        private const string Book = @"C:\Data\Report.xlsx";
        private readonly Dictionary<string, string[]> _saved = new Dictionary<string, string[]>();

        private SheetColors NewColors() => new SheetColors((book, lines) => _saved[book] = lines);

        [TestMethod]
        public void Set_OnlyThatSheet()
        {
            var c = NewColors();
            c.Set(Book, true, "Sales", 0xE81123);
            Assert.AreEqual(0xE81123, c.Get(Book, "Sales"));
            Assert.AreEqual(0xE81123, c.Get(Book.ToUpperInvariant(), "SALES"), "paths and sheet names ignore case");
            Assert.AreEqual(SheetColors.None, c.Get(Book, "Costs"));
            CollectionAssert.AreEqual(new[] { "Sales\tE81123" }, _saved[Book]);
        }

        [TestMethod]
        public void Remove_LastColor_RemovesTheWorkbook()
        {
            var c = NewColors();
            c.Set(Book, true, "Sales", 0x0078D4);
            c.Set(Book, true, "Sales", SheetColors.None);
            Assert.AreEqual(SheetColors.None, c.Get(Book, "Sales"));
            Assert.AreEqual(0, _saved[Book].Length);
        }

        [TestMethod]
        public void Unsaved_KeptInMemoryOnly()
        {
            var c = NewColors();
            c.Set("Book1", false, "Sheet1", 0x00B24D);
            Assert.AreEqual(0x00B24D, c.Get("Book1", "Sheet1"));
            Assert.IsFalse(_saved.ContainsKey("Book1"));
        }

        [TestMethod]
        public void SaveAs_UnsavedColorsMoveToTheFile()
        {
            var c = NewColors();
            c.Set("Book1", false, "Sheet1", 0x8764B8);
            c.CopyOnSaveAs("Book1", false, Book);
            Assert.AreEqual(0x8764B8, c.Get(Book, "Sheet1"));
            Assert.AreEqual(SheetColors.None, c.Get("Book1", "Sheet1"));
            CollectionAssert.AreEqual(new[] { "Sheet1\t8764B8" }, _saved[Book]);
        }

        [TestMethod]
        public void Parse_SheetNameWithTabLikeText_AndBadLines()
        {
            var sheets = SheetColors.Parse(new[] { "Q1 sales\tFF8C00", "broken", "\tFFFFFF", "Odd\tZZZ" });
            Assert.AreEqual(1, sheets.Count);
            Assert.AreEqual(0xFF8C00, sheets["q1 SALES"]);
        }
    }
}
