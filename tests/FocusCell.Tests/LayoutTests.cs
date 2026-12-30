using Microsoft.VisualStudio.TestTools.UnitTesting;
using static FocusCell.NativeMethods;

namespace FocusCell.Tests
{
    [TestClass]
    public class LayoutTests
    {
        // A grid like Excel 365 at 100%: client 0..2560 x 249..1378, row headers 26 px wide,
        // column headers 20 px high.
        private static readonly RECT Client = new RECT(0, 249, 2560, 1378);
        private static readonly RECT Area = new RECT(26, 269, 2560, 1378);

        private static void AreEqual(RECT expected, RECT actual) =>
            Assert.AreEqual((expected.Left, expected.Top, expected.Right, expected.Bottom),
                (actual.Left, actual.Top, actual.Right, actual.Bottom));

        [TestMethod]
        public void Split_CellOnScreen_FourBandsAroundTheCell()
        {
            var b = Layout.Split(Area, 282, 346, true, 489, 509, true);
            AreEqual(new RECT(26, 489, 282, 509), b.Left);
            AreEqual(new RECT(346, 489, 2560, 509), b.Right);
            AreEqual(new RECT(282, 269, 346, 489), b.Top);
            AreEqual(new RECT(282, 509, 346, 1378), b.Bottom);
        }

        [TestMethod]
        public void Split_ColumnScrolledAway_RowIsOneBand()
        {
            var b = Layout.Split(Area, 0, 0, false, 489, 509, true);
            AreEqual(new RECT(26, 489, 2560, 509), b.Left);
            Assert.IsTrue(b.Right.IsEmpty && b.Top.IsEmpty && b.Bottom.IsEmpty);
        }

        [TestMethod]
        public void Split_RowScrolledAway_ColumnIsOneBand()
        {
            var b = Layout.Split(Area, 282, 346, true, 0, 0, false);
            AreEqual(new RECT(282, 269, 346, 1378), b.Top);
            Assert.IsTrue(b.Left.IsEmpty && b.Right.IsEmpty && b.Bottom.IsEmpty);
        }

        [TestMethod]
        public void Split_CellPartlyUnderHeaders_IsClippedToTheArea()
        {
            // A wide merged cell starting left of the visible columns.
            var b = Layout.Split(Area, -100, 90, true, 489, 509, true);
            Assert.IsTrue(b.Left.IsEmpty);
            AreEqual(new RECT(90, 489, 2560, 509), b.Right);
            AreEqual(new RECT(26, 269, 90, 489), b.Top);
        }

        [TestMethod]
        public void Split_CellEntirelyOutsideTheArea_CountsAsNotShown()
        {
            var b = Layout.Split(Area, 2600, 2700, true, 489, 509, true);
            AreEqual(new RECT(26, 489, 2560, 509), b.Left);
            Assert.IsTrue(b.Top.IsEmpty && b.Bottom.IsEmpty && b.Right.IsEmpty);
        }

        [TestMethod]
        public void Mirror_MeasuredRightToLeftSheet()
        {
            // E12 is reported at 282..346 and drawn at 2214..2278 on a right-to-left sheet.
            AreEqual(new RECT(2214, 489, 2278, 509), Layout.Mirror(new RECT(282, 489, 346, 509), 2560));
        }

        [TestMethod]
        public void Mirror_Twice_GivesTheOriginal()
        {
            var r = new RECT(10, 20, 300, 40);
            AreEqual(r, Layout.Mirror(Layout.Mirror(r, 1234), 1234));
        }

        [TestMethod]
        public void ClipToScrollBar_VerticalOnTheRight()
        {
            // Measured: bar 2541..2558 x 249..1349, frame 3 px; cells end at 2538 and 1346.
            var cells = Layout.ClipToScrollBar(Area, Client, new RECT(2541, 249, 2558, 1349), 3);
            AreEqual(new RECT(26, 269, 2538, 1346), cells);
        }

        [TestMethod]
        public void ClipToScrollBar_VerticalOnTheLeft_ForRightToLeft()
        {
            var mirrored = Layout.Mirror(Area, 2560);
            var cells = Layout.ClipToScrollBar(mirrored, Client, new RECT(2, 249, 19, 1349), 3);
            AreEqual(new RECT(22, 269, 2534, 1346), cells);
        }

        [TestMethod]
        public void ClipToScrollBar_Horizontal_CutsTheBottom()
        {
            var cells = Layout.ClipToScrollBar(Area, Client, new RECT(1555, 1353, 2541, 1370), 3);
            AreEqual(new RECT(26, 269, 2560, 1350), cells);
        }

        [TestMethod]
        public void ClipToScrollBar_BarOfAnotherWindow_IsIgnored()
        {
            var cells = Layout.ClipToScrollBar(Area, Client, new RECT(3000, 249, 3017, 1349), 3);
            AreEqual(Area, cells);
        }

        [TestMethod]
        public void Place_RightToLeft_MirrorsAndClips()
        {
            var b = Layout.Split(Area, 282, 346, true, 489, 509, true);
            var cells = Layout.ClipToScrollBar(Layout.Mirror(Area, 2560), Client, new RECT(2, 249, 19, 1349), 3);
            var placed = Layout.Place(b, true, 2560, cells);
            AreEqual(new RECT(2278, 489, 2534, 509), placed.Left);   // row towards the row headers
            AreEqual(new RECT(22, 489, 2214, 509), placed.Right);    // row towards the scroll bar
            AreEqual(new RECT(2214, 509, 2278, 1346), placed.Bottom);
        }

        [TestMethod]
        public void Place_EmptyBandStaysEmpty()
        {
            var b = Layout.Split(Area, 0, 0, false, 489, 509, true);
            var placed = Layout.Place(b, false, 2560, Area);
            Assert.IsTrue(placed.Top.IsEmpty && placed.Bottom.IsEmpty && placed.Right.IsEmpty);
        }

        [TestMethod]
        public void Intersect_NoOverlap_IsEmpty()
        {
            Assert.IsTrue(new RECT(0, 0, 10, 10).Intersect(new RECT(20, 20, 30, 30)).IsEmpty);
        }

        [TestMethod]
        public void Split_CellOnScreen_RowColumnAndCell()
        {
            var b = Layout.Split(Area, 282, 346, true, 489, 509, true);
            AreEqual(new RECT(26, 489, 2560, 509), b.Row);
            AreEqual(new RECT(282, 269, 346, 1378), b.Column);
            AreEqual(new RECT(282, 489, 346, 509), b.Cell);
        }

        [TestMethod]
        public void Split_ColumnScrolledAway_NoCell()
        {
            var b = Layout.Split(Area, 0, 0, false, 489, 509, true);
            AreEqual(new RECT(26, 489, 2560, 509), b.Row);
            Assert.IsTrue(b.Column.IsEmpty);
            Assert.IsTrue(b.Cell.IsEmpty);
        }

        [TestMethod]
        public void Place_RightToLeft_MirrorsTheCell()
        {
            var b = Layout.Split(Area, 282, 346, true, 489, 509, true);
            int axis = Client.Left + Client.Right;
            var placed = Layout.Place(b, true, axis, Layout.Mirror(Area, axis));
            AreEqual(new RECT(2214, 489, 2278, 509), placed.Cell);
            AreEqual(new RECT(0, 489, 2534, 509), placed.Row);
        }

        [TestMethod]
        public void Lines_RowAndColumn_TwoStripsEachInsideTheEdges()
        {
            var l = Layout.Lines(new RECT(26, 489, 2560, 509), new RECT(282, 269, 346, 1378), 2);
            AreEqual(new RECT(26, 489, 2560, 491), l[0]);
            AreEqual(new RECT(26, 507, 2560, 509), l[1]);
            AreEqual(new RECT(282, 269, 284, 1378), l[2]);
            AreEqual(new RECT(344, 269, 346, 1378), l[3]);
        }

        [TestMethod]
        public void Lines_OnlyRow_NoColumnLines()
        {
            var l = Layout.Lines(new RECT(26, 489, 2560, 509), default, 2);
            Assert.IsFalse(l[0].IsEmpty);
            Assert.IsTrue(l[2].IsEmpty && l[3].IsEmpty);
        }

        [TestMethod]
        public void Lines_ThinRow_StripsDoNotOverlap()
        {
            var l = Layout.Lines(new RECT(0, 100, 50, 103), default, 2);
            AreEqual(new RECT(0, 100, 50, 101), l[0]);
            AreEqual(new RECT(0, 102, 50, 103), l[1]);
        }

        [TestMethod]
        public void Edges_Cell_FourStripsInsideWithoutOverlap()
        {
            var e = Layout.Edges(new RECT(282, 489, 346, 509), 2);
            AreEqual(new RECT(282, 489, 346, 491), e[0]);
            AreEqual(new RECT(282, 507, 346, 509), e[1]);
            AreEqual(new RECT(282, 491, 284, 507), e[2]);
            AreEqual(new RECT(344, 491, 346, 507), e[3]);
        }

        [TestMethod]
        public void Edges_EmptyCell_NothingDrawn()
        {
            foreach (var r in Layout.Edges(default, 2)) Assert.IsTrue(r.IsEmpty);
        }

        [TestMethod]
        public void Headings_LeftToRight_LetterAboveAndNumberLeft()
        {
            var b = Layout.Place(Layout.Split(Area, 282, 346, true, 489, 509, true), false, 0, Area);
            b = Layout.Headings(b, Client, false);
            AreEqual(new RECT(282, 249, 346, 269), b.ColumnHeading);
            AreEqual(new RECT(0, 489, 26, 509), b.RowHeading);
        }

        [TestMethod]
        public void Headings_RightToLeft_NumberOnTheRight()
        {
            int axis = Client.Left + Client.Right;
            var b = Layout.Place(Layout.Split(Area, 282, 346, true, 489, 509, true), true, axis, Layout.Mirror(Area, axis));
            b = Layout.Headings(b, Client, true);
            AreEqual(new RECT(2214, 249, 2278, 269), b.ColumnHeading);
            AreEqual(new RECT(2534, 489, 2560, 509), b.RowHeading);
        }

        [TestMethod]
        public void Headings_Hidden_NothingDrawn()
        {
            var area = new RECT(0, 249, 2560, 1378); // no headings: the cells start at the window edge
            var b = Layout.Place(Layout.Split(area, 282, 346, true, 489, 509, true), false, 0, area);
            b = Layout.Headings(b, Client, false);
            Assert.IsTrue(b.ColumnHeading.IsEmpty);
            Assert.IsTrue(b.RowHeading.IsEmpty);
        }

        [TestMethod]
        public void Headings_DataOnly_ReachTheCellsAreaNotTheBand()
        {
            // The bands stop at the data (columns from x=154, rows from y=309), the headings do not.
            var data = new RECT(154, 309, 2560, 1378);
            var b = Layout.Place(Layout.Split(data, 282, 346, true, 489, 509, true), false, 0, Area);
            b = Layout.Headings(b, Client, false);
            AreEqual(new RECT(154, 489, 282, 509), b.Left);
            AreEqual(new RECT(282, 249, 346, 269), b.ColumnHeading);
            AreEqual(new RECT(0, 489, 26, 509), b.RowHeading);
        }

        [TestMethod]
        public void Dim_BothShown_FourCornersOutsideTheCross()
        {
            var b = Layout.Place(Layout.Split(Area, 282, 346, true, 489, 509, true), false, 0, Area);
            RECT[] parts = Layout.Dim(b.Area, b.Row, b.Column);
            AreEqual(new RECT(26, 269, 282, 489), parts[0]);
            AreEqual(new RECT(346, 269, 2560, 489), parts[1]);
            AreEqual(new RECT(26, 509, 282, 1378), parts[2]);
            AreEqual(new RECT(346, 509, 2560, 1378), parts[3]);
        }

        [TestMethod]
        public void Dim_RowOnly_AboveAndBelow()
        {
            var b = Layout.Place(Layout.Split(Area, 282, 346, true, 489, 509, true), false, 0, Area);
            RECT[] parts = Layout.Dim(b.Area, b.Row, default);
            AreEqual(new RECT(26, 269, 2560, 489), parts[0]);
            AreEqual(new RECT(26, 509, 2560, 1378), parts[1]);
            Assert.IsTrue(parts[2].IsEmpty && parts[3].IsEmpty);
        }

        [TestMethod]
        public void Dim_CellInTheFirstColumn_NoEmptyCorners()
        {
            var b = Layout.Place(Layout.Split(Area, 26, 90, true, 489, 509, true), false, 0, Area);
            RECT[] parts = Layout.Dim(b.Area, b.Row, b.Column);
            Assert.IsTrue(parts[0].IsEmpty && parts[2].IsEmpty, "nothing left of the first column");
            AreEqual(new RECT(90, 269, 2560, 489), parts[1]);
        }

        [TestMethod]
        public void Dim_NothingOnScreen_NothingDimmed()
        {
            foreach (var r in Layout.Dim(Area, default, default)) Assert.IsTrue(r.IsEmpty);
        }

        [TestMethod]
        public void Inflate_GrowsEverySide()
        {
            AreEqual(new RECT(272, 479, 356, 519), Layout.Inflate(new RECT(282, 489, 346, 509), 10));
        }

        [TestMethod]
        public void Headings_ColumnScrolledAway_OnlyRowNumber()
        {
            var b = Layout.Place(Layout.Split(Area, 0, 0, false, 489, 509, true), false, 0, Area);
            b = Layout.Headings(b, Client, false);
            Assert.IsTrue(b.ColumnHeading.IsEmpty);
            AreEqual(new RECT(0, 489, 26, 509), b.RowHeading);
        }

        // The cell at 282..346 x 489..509, as Split and Place leave it.
        private static Bands CellBands() => Layout.Place(Layout.Split(Area, 282, 346, true, 489, 509, true), false, 0, Area);

        [TestMethod]
        public void ColumnLabel_AtTheTopOfTheColumn()
        {
            AreEqual(new RECT(286, 273, 366, 293), Layout.ColumnLabel(CellBands(), 80, 20, 4, false));
        }

        [TestMethod]
        public void ColumnLabel_RightToLeft_AlignsWithTheColumnsRightEdge()
        {
            AreEqual(new RECT(262, 273, 342, 293), Layout.ColumnLabel(CellBands(), 80, 20, 4, true));
        }

        [TestMethod]
        public void ColumnLabel_OverTheCell_GoesJustBelowIt()
        {
            var b = Layout.Place(Layout.Split(Area, 282, 346, true, 269, 289, true), false, 0, Area);
            AreEqual(new RECT(286, 293, 366, 313), Layout.ColumnLabel(b, 80, 20, 4, false));
        }

        [TestMethod]
        public void ColumnLabel_OverTheCellAtTheBottom_GoesJustAboveIt()
        {
            var b = Layout.Place(Layout.Split(Area, 282, 346, true, 1358, 1378, true), false, 0, Area);
            // The column band reaches up from the cell; the label at its top does not touch the cell.
            AreEqual(new RECT(286, 273, 366, 293), Layout.ColumnLabel(b, 80, 20, 4, false));
            var tall = Layout.Place(Layout.Split(new RECT(26, 269, 2560, 300), 282, 346, true, 275, 295, true), false, 0, new RECT(26, 269, 2560, 300));
            AreEqual(new RECT(286, 269, 366, 289), Layout.ColumnLabel(tall, 80, 20, 4, false));
        }

        [TestMethod]
        public void RowLabel_AtTheStartOfTheRow_Centered()
        {
            AreEqual(new RECT(30, 487, 130, 511), Layout.RowLabel(CellBands(), 100, 24, 4, false));
        }

        [TestMethod]
        public void RowLabel_OverTheCell_GoesJustPastIt()
        {
            var b = Layout.Place(Layout.Split(Area, 26, 90, true, 489, 509, true), false, 0, Area);
            AreEqual(new RECT(94, 487, 194, 511), Layout.RowLabel(b, 100, 24, 4, false));
        }

        [TestMethod]
        public void RowLabel_OverTheCellAtTheRightEdge_GoesJustBeforeIt()
        {
            var b = Layout.Place(Layout.Split(Area, 2500, 2560, true, 489, 509, true), false, 0, Area);
            // Starts at the row's left edge, far from the cell: no overlap, stays there.
            AreEqual(new RECT(30, 487, 130, 511), Layout.RowLabel(b, 100, 24, 4, false));
            var narrow = new RECT(26, 269, 140, 1378);
            var n = Layout.Place(Layout.Split(narrow, 40, 120, true, 489, 509, true), false, 0, narrow);
            AreEqual(new RECT(26, 487, 126, 511), Layout.RowLabel(n, 100, 24, 4, false));
        }

        [TestMethod]
        public void RowLabel_RightToLeft_StartsAtTheRight()
        {
            AreEqual(new RECT(2456, 487, 2556, 511), Layout.RowLabel(CellBands(), 100, 24, 4, true));
        }

        [TestMethod]
        public void Labels_BandOffScreen_Empty()
        {
            var b = Layout.Place(Layout.Split(Area, 0, 0, false, 489, 509, true), false, 0, Area);
            Assert.IsTrue(Layout.ColumnLabel(b, 80, 20, 4, false).IsEmpty);
            Assert.IsFalse(Layout.RowLabel(b, 80, 20, 4, false).IsEmpty);
        }

        [TestMethod]
        public void ColumnLabel_PastTheRightEdge_SlidesBackIn()
        {
            var b = Layout.Place(Layout.Split(Area, 2500, 2560, true, 489, 509, true), false, 0, Area);
            AreEqual(new RECT(2480, 273, 2560, 293), Layout.ColumnLabel(b, 80, 20, 4, false));
        }
    }
}
