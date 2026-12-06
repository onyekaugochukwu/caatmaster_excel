using System;
using System.Collections.Generic;
using ExcelDna.Integration;

namespace CaatMaster.ExcelAddIn
{
    /// <summary>
    /// Worksheet functions. These run inside Excel's recalculation, possibly on
    /// several threads at once, so they are computed natively in C# (no engine
    /// round-trip) and must be thread-safe and side-effect free.
    /// </summary>
    public static class Functions
    {
        [ExcelFunction(Name = "CAAT.BENFORD_MAD", Category = "CaatMaster", IsThreadSafe = true,
            Description = "Mean absolute deviation of a range's leading digits from Benford's Law (Nigrini). Lower is closer.")]
        public static object BenfordMad(
            [ExcelArgument(Name = "values", Description = "Range of amounts")] object[,] values,
            [ExcelArgument(Name = "digits", Description = "1 = first digit (default), 2 = first two digits")] object digits,
            [ExcelArgument(Name = "min_value", Description = "Ignore absolute values below this (default 10)")] object minValue)
        {
            try
            {
                var r = BenfordMath.Compute(Flatten(values), AsInt(digits, 1), AsDouble(minValue, 10));
                if (r.N == 0) return ExcelError.ExcelErrorNA;
                return r.Mad;
            }
            catch (ArgumentException) { return ExcelError.ExcelErrorValue; }
        }

        [ExcelFunction(Name = "CAAT.BENFORD_CONFORMITY", Category = "CaatMaster", IsThreadSafe = true,
            Description = "Nigrini conformity verdict for a range: Close, Acceptable, Marginally acceptable or Nonconformity.")]
        public static object BenfordConformity(object[,] values, object digits, object minValue)
        {
            try
            {
                var r = BenfordMath.Compute(Flatten(values), AsInt(digits, 1), AsDouble(minValue, 10));
                return r.N == 0 ? (object)ExcelError.ExcelErrorNA : r.Conformity;
            }
            catch (ArgumentException) { return ExcelError.ExcelErrorValue; }
        }

        [ExcelFunction(Name = "CAAT.VERSION", Category = "CaatMaster", Description = "CaatMaster add-in version.")]
        public static string Version() => typeof(Functions).Assembly.GetName().Version.ToString();

        private static IEnumerable<double> Flatten(object[,] values)
        {
            foreach (var v in values)
            {
                if (v is double d) yield return d;
            }
        }

        private static int AsInt(object o, int fallback) =>
            o is double d ? (int)d : fallback;   // ExcelMissing / ExcelEmpty -> fallback

        private static double AsDouble(object o, double fallback) =>
            o is double d ? d : fallback;
    }

    /// <summary>Same statistics as the engine's benford.summarize, in C#.</summary>
    public static class BenfordMath
    {
        public sealed class Result
        {
            public int N;
            public double Mad;
            public string Conformity;
            public int[] Counts;
        }

        public static Result Compute(IEnumerable<double> values, int digits, double minValue)
        {
            if (digits != 1 && digits != 2) throw new ArgumentException("digits must be 1 or 2");
            int lo = digits == 1 ? 1 : 10, hi = digits == 1 ? 9 : 99;
            var counts = new int[hi + 1];
            int n = 0;
            foreach (var v in values)
            {
                var a = Math.Abs(v);
                if (double.IsNaN(a) || double.IsInfinity(a) || a == 0 || a < minValue) continue;
                var exp = Math.Floor(Math.Log10(a));
                var scaled = a / Math.Pow(10, exp - (digits - 1));   // e.g. 4950000 -> 4.95 (1 digit) or 49.5 (2)
                var lead = (int)Math.Floor(scaled + 1e-9);
                if (lead < lo || lead > hi) continue;
                counts[lead]++;
                n++;
            }
            double sum = 0;
            for (int d = lo; d <= hi; d++)
            {
                var expected = Math.Log10(1 + 1.0 / d);
                var actual = n == 0 ? 0 : (double)counts[d] / n;
                sum += Math.Abs(actual - expected);
            }
            var mad = n == 0 ? 0 : sum / (hi - lo + 1);
            return new Result { N = n, Mad = Math.Round(mad, 5), Conformity = Verdict(mad, digits), Counts = counts };
        }

        public static string Verdict(double mad, int digits)
        {
            var t = digits == 1 ? new[] { 0.006, 0.012, 0.015 } : new[] { 0.0012, 0.0018, 0.0022 };
            if (mad <= t[0]) return "Close conformity";
            if (mad <= t[1]) return "Acceptable conformity";
            if (mad <= t[2]) return "Marginally acceptable conformity";
            return "Nonconformity";
        }
    }
}
