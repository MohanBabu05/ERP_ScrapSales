using System;
using System.Collections;
using System.Globalization;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using CrystalReportService.Services.Exceptions;

namespace CrystalReportService.Helpers
{
    /// <summary>
    /// Binds request parameters to a report's parameter fields GENERICALLY: it reads
    /// what parameters the report actually declares, then supplies values from the
    /// request. It never hardcodes a parameter name. Handles String/Number/Currency/
    /// Date/DateTime/Time/Boolean, nullable/optional, and multi-value parameters.
    /// </summary>
    public static class CrystalParameterBinder
    {
        public static void Bind(ReportDocument report, IDictionary requestParameters)
        {
            foreach (ParameterFieldDefinition def in report.DataDefinition.ParameterFields)
            {
                // Skip linked subreport parameters — the engine fills those from the
                // main report; supplying them directly throws.
                if (def.IsLinked())
                    continue;

                var value = Lookup(requestParameters, def.Name);

                if (value == null)
                {
                    if (def.HasCurrentValue || def.DefaultValues.Count > 0)
                        continue; // report supplies its own default
                    throw CrystalRenderException.MissingParameter(def.Name);
                }

                var values = new ParameterValues();
                if (value is IEnumerable enumerable && !(value is string))
                {
                    foreach (var item in enumerable)
                        values.Add(Discrete(def, item));
                }
                else
                {
                    values.Add(Discrete(def, value));
                }

                def.ApplyCurrentValues(values);
            }
        }

        /// <summary>Case-insensitive lookup that tolerates the leading '@' on either side.</summary>
        private static object Lookup(IDictionary parameters, string reportParamName)
        {
            if (parameters == null) return null;

            foreach (DictionaryEntry entry in parameters)
            {
                var key = entry.Key as string;
                if (key == null) continue;
                if (NamesMatch(key, reportParamName))
                    return entry.Value;
            }
            return null;
        }

        private static bool NamesMatch(string a, string b)
        {
            return string.Equals(a.TrimStart('@'), b.TrimStart('@'), StringComparison.OrdinalIgnoreCase);
        }

        private static ParameterDiscreteValue Discrete(ParameterFieldDefinition def, object raw)
        {
            return new ParameterDiscreteValue { Value = Convert(def, raw) };
        }

        /// <summary>Convert the raw JSON value to the CLR type the parameter expects.</summary>
        private static object Convert(ParameterFieldDefinition def, object raw)
        {
            if (raw == null)
                throw CrystalRenderException.MissingParameter(def.Name);

            var s = raw as string;
            try
            {
                switch (def.ParameterValueKind)
                {
                    case ParameterValueKind.StringParameter:
                        return raw.ToString();

                    case ParameterValueKind.NumberParameter:
                        return s != null
                            ? double.Parse(s, CultureInfo.InvariantCulture)
                            : System.Convert.ToDouble(raw, CultureInfo.InvariantCulture);

                    case ParameterValueKind.CurrencyParameter:
                        return s != null
                            ? decimal.Parse(s, CultureInfo.InvariantCulture)
                            : System.Convert.ToDecimal(raw, CultureInfo.InvariantCulture);

                    case ParameterValueKind.BooleanParameter:
                        return s != null
                            ? bool.Parse(s)
                            : System.Convert.ToBoolean(raw, CultureInfo.InvariantCulture);

                    case ParameterValueKind.DateParameter:
                    case ParameterValueKind.DateTimeParameter:
                    case ParameterValueKind.TimeParameter:
                        return s != null
                            ? DateTime.Parse(s, CultureInfo.InvariantCulture, DateTimeStyles.None)
                            : System.Convert.ToDateTime(raw, CultureInfo.InvariantCulture);

                    default:
                        return raw.ToString();
                }
            }
            catch (Exception ex) when (ex is FormatException || ex is InvalidCastException || ex is OverflowException)
            {
                throw CrystalRenderException.InvalidParameter(def.Name,
                    $"could not convert '{raw}' to {def.ParameterValueKind}.");
            }
        }
    }
}
