using System;
using System.Globalization;
using OutlookOof.Core.Model;

namespace OutlookOof.Core.Text
{
    /// <summary>
    /// Remplace les jetons d'un message d'absence par les valeurs de l'occurrence.
    /// Jetons : {name} {start} {end} {startDate} {endDate} {startTime} {endTime} {startDay} {endDay}
    /// </summary>
    public static class MessageFormatter
    {
        public static string Format(string template, Occurrence occurrence, TimeZoneInfo timeZone, CultureInfo culture)
        {
            if (string.IsNullOrEmpty(template) || occurrence == null) return template ?? "";

            var start = TimeZoneInfo.ConvertTime(occurrence.Start, timeZone);
            var end = TimeZoneInfo.ConvertTime(occurrence.End, timeZone);

            var text = template;
            text = text.Replace("{name}", occurrence.Rule.Name ?? "");
            text = text.Replace("{start}", start.ToString("dddd dd MMMM yyyy HH:mm", culture));
            text = text.Replace("{end}", end.ToString("dddd dd MMMM yyyy HH:mm", culture));
            text = text.Replace("{startDate}", start.ToString("dd/MM/yyyy", culture));
            text = text.Replace("{endDate}", end.ToString("dd/MM/yyyy", culture));
            text = text.Replace("{startTime}", start.ToString("HH:mm", culture));
            text = text.Replace("{endTime}", end.ToString("HH:mm", culture));
            text = text.Replace("{startDay}", start.ToString("dddd", culture));
            text = text.Replace("{endDay}", end.ToString("dddd", culture));
            return text;
        }
    }
}
