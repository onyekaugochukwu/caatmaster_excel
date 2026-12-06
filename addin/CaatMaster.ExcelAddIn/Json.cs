using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Web.Script.Serialization;

namespace CaatMaster.ExcelAddIn
{
    /// <summary>
    /// JSON via the .NET Framework's built-in JavaScriptSerializer, plus small
    /// helpers for reading the loosely typed objects it returns
    /// (Dictionary&lt;string, object&gt;, object[], int/decimal, string, bool, null).
    /// </summary>
    internal static class Json
    {
        private static JavaScriptSerializer NewSerializer() =>
            new JavaScriptSerializer { MaxJsonLength = int.MaxValue, RecursionLimit = 512 };

        public static string Serialize(object value) => NewSerializer().Serialize(value);

        public static object Parse(string json) => NewSerializer().DeserializeObject(json);

        public static Dictionary<string, object> Obj(object o) => o as Dictionary<string, object>;

        public static object[] Arr(object o)
        {
            if (o == null) return new object[0];
            if (o is object[] a) return a;
            if (o is ArrayList list) return list.ToArray();
            return new[] { o };
        }

        public static object Get(Dictionary<string, object> d, string key) =>
            d != null && d.TryGetValue(key, out var v) ? v : null;

        public static string Str(Dictionary<string, object> d, string key, string fallback = "") =>
            Get(d, key) is object v ? Convert.ToString(v, CultureInfo.InvariantCulture) : fallback;

        public static int Int(Dictionary<string, object> d, string key, int fallback = 0) =>
            Get(d, key) is object v ? Convert.ToInt32(v, CultureInfo.InvariantCulture) : fallback;

        public static double Num(object v) => Convert.ToDouble(v, CultureInfo.InvariantCulture);

        public static bool Bool(Dictionary<string, object> d, string key, bool fallback = false) =>
            Get(d, key) is bool b ? b : fallback;

        public static IEnumerable<Dictionary<string, object>> Objects(object arr)
        {
            foreach (var item in Arr(arr))
            {
                if (item is Dictionary<string, object> d) yield return d;
            }
        }
    }
}
