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
    }
}
