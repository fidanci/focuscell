using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace FocusCell.Tests
{
    [TestClass]
    public class StringsTests
    {
        [DataTestMethod]
        [DataRow(1033, "en-us")]
        [DataRow(1055, "tr-tr")]
        [DataRow(1031, "de-de")]
        [DataRow(2070, "pt-pt")]
        [DataRow(1046, "pt-br")]
        [DataRow(1028, "zh-tw")]
        [DataRow(2052, "zh-cn")]
        [DataRow(2051, "ca-es-valencia")]
        [DataRow(10266, "sr-cyrl-rs")]
        [DataRow(9242, "sr-latn-rs")]
        [DataRow(1164, "prs-af")]
        [DataRow(1123, "ps-af")]
        [DataRow(1034, "es-es")]      // Spanish, traditional sort (older Office)
        [DataRow(11274, "es-es")]     // Spanish (Argentina): same language, preferred region
        [DataRow(3081, "en-us")]      // English (Australia)
        [DataRow(2060, "fr-fr")]      // French (Belgium)
        [DataRow(4122, "en-us")]      // Croatian (Bosnia): Croatian/Serbian/Bosnian are never guessed
        [DataRow(99999, "en-us")]
        public void FromLcid_PicksCatalogLanguage(int lcid, string expected) =>
            Assert.AreEqual(expected, Strings.FromLcid(lcid));

        [TestMethod]
        public void Table_EveryLanguageHasEveryText()
        {
            int count = Strings.Table["en-us"].Length;
            Assert.AreEqual(105, Strings.Table.Count);
            foreach (var pair in Strings.Table)
            {
                Assert.AreEqual(count, pair.Value.Length, pair.Key);
                CollectionAssert.AllItemsAreNotNull(pair.Value, pair.Key);
                Assert.IsTrue(pair.Value.All(s => s.Trim().Length > 0), pair.Key);
            }
        }

        [TestMethod]
        public void Lcids_PointAtTableLanguages() =>
            Assert.IsTrue(Strings.Lcids.Values.All(Strings.Table.ContainsKey));
    }
}
