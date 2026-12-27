using System.Collections.Generic;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace FocusCell.Tests
{
    [TestClass]
    public class ExclusionsTests
    {
        private const string Book = @"C:\Data\Report.xlsx";
        private readonly Dictionary<string, string[]> _saved = new Dictionary<string, string[]>();

        private Exclusions NewList() => new Exclusions((book, sheets) => _saved[book] = sheets);

        [TestMethod]
        public void SheetOff_OnlyThatSheet()
        {
            var x = NewList();
            x.SetSheetOff(Book, true, "Sales", true);
            Assert.IsTrue(x.IsOff(Book, "Sales"));
            Assert.IsTrue(x.IsOff(Book.ToUpperInvariant(), "SALES"), "paths and sheet names ignore case");
            Assert.IsFalse(x.IsOff(Book, "Costs"));
            CollectionAssert.AreEqual(new[] { "Sales" }, _saved[Book]);
        }

        [TestMethod]
        public void WorkbookOff_EverySheet()
        {
            var x = NewList();
            x.SetWorkbookOff(Book, true, true);
            Assert.IsTrue(x.IsOff(Book, "Anything"));
            Assert.IsTrue(x.IsWorkbookOff(Book));
            Assert.IsFalse(x.IsSheetOff(Book, "Anything"));
        }

        [TestMethod]
        public void TurnBackOn_RemovesTheStoredValue()
        {
            var x = NewList();
            x.SetSheetOff(Book, true, "Sales", true);
            x.SetSheetOff(Book, true, "Sales", false);
            Assert.IsFalse(x.IsOff(Book, "Sales"));
            Assert.AreEqual(0, _saved[Book].Length);
        }

        [TestMethod]
        public void UnsavedWorkbook_KeptInMemoryOnly()
        {
            var x = NewList();
            x.SetSheetOff("Book1", false, "Sheet1", true);
            Assert.IsTrue(x.IsOff("Book1", "Sheet1"));
            Assert.AreEqual(0, _saved.Count);
        }

        [TestMethod]
        public void SaveAs_UnsavedListMovesToTheFile()
        {
            var x = NewList();
            x.SetSheetOff("Book1", false, "Sheet1", true);
            x.CopyOnSaveAs("Book1", false, Book);
            Assert.IsTrue(x.IsOff(Book, "Sheet1"));
            Assert.IsFalse(x.IsOff("Book1", "Sheet1"));
            CollectionAssert.AreEqual(new[] { "Sheet1" }, _saved[Book]);
        }

        [TestMethod]
        public void SaveAs_SavedFileKeepsItsOwnList()
        {
            var x = NewList();
            x.SetWorkbookOff(Book, true, true);
            x.CopyOnSaveAs(Book, true, @"C:\Data\Copy.xlsx");
            Assert.IsTrue(x.IsWorkbookOff(Book));
            Assert.IsTrue(x.IsWorkbookOff(@"C:\Data\Copy.xlsx"));
        }

        [TestMethod]
        public void PlainSave_ChangesNothing()
        {
            var x = NewList();
            x.SetSheetOff(Book, true, "Sales", true);
            _saved.Clear();
            x.CopyOnSaveAs(Book, true, Book);
            Assert.AreEqual(0, _saved.Count);
            Assert.IsTrue(x.IsOff(Book, "Sales"));
        }
    }
}
