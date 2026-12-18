using System;
using System.Globalization;
using OutlookOof.Core.Model;
using OutlookOof.Core.Recurrence;
using OutlookOof.Core.Security;
using OutlookOof.Core.Storage;
using OutlookOof.Core.Text;
using Xunit;

namespace OutlookOof.Tests
{
    public class MessageAndStorageTests
    {
        private static readonly TimeZoneInfo Paris =
            TimeZoneInfo.FindSystemTimeZoneById("Romance Standard Time");

        private static Occurrence SampleOccurrence()
        {
            var rule = new OofRule
            {
                Name = "Jeudi apres-midi",
                InternalMessage = "Bonjour,\nJe suis absent jusqu'au {end}.",
                ExternalMessage = "Hello,\nI am out of the office until {endDate} {endTime}.",
                Schedule = new ScheduleSpec { Kind = ScheduleKind.Once, Start = new DateTime(2026, 12, 17, 13, 0, 0), End = new DateTime(2026, 12, 17, 18, 0, 0) }
            };
            var occs = RecurrenceEngine.Expand(new[] { rule }, new DateTimeOffset(2026, 12, 17, 0, 0, 0, TimeSpan.Zero), new DateTimeOffset(2026, 12, 18, 0, 0, 0, TimeSpan.Zero), Paris);
            return occs[0];
        }

        [Fact]
        public void MessageFormatter_replaces_tokens_in_local_time()
        {
            var occ = SampleOccurrence();
            var text = MessageFormatter.Format(occ.Rule.InternalMessage, occ, Paris, CultureInfo.GetCultureInfo("fr-FR"));
            Assert.Contains("jeudi 17 décembre 2026 18:00", text);
            Assert.DoesNotContain("{end}", text);
        }

        [Fact]
        public void Fingerprint_is_stable_across_line_endings_and_trailing_spaces()
        {
            var a = OofFingerprint.Compute("Bonjour\r\nAbsent  \r\n", "Hello", ExternalAudience.All);
            var b = OofFingerprint.Compute("Bonjour\nAbsent\n", "Hello", ExternalAudience.All);
            Assert.Equal(a, b);

            var differentAudience = OofFingerprint.Compute("Bonjour\nAbsent\n", "Hello", ExternalAudience.Contacts);
            Assert.NotEqual(a, differentAudience);
        }

        [Fact]
        public void RulesFile_round_trips_with_camel_case_and_string_enums()
        {
            var file = new RulesFile();
            file.Rules.Add(new OofRule
            {
                Name = "Test",
                InternalMessage = "int",
                ExternalMessage = "ext",
                ExternalAudience = ExternalAudience.Contacts,
                Schedule = new ScheduleSpec
                {
                    Kind = ScheduleKind.Weekly,
                    Days = { DayOfWeek.Thursday },
                    StartTime = "13:00",
                    EndTime = "18:00"
                }
            });

            var json = JsonStore.Serialize(file);
            Assert.Contains("\"kind\": \"weekly\"", json);
            Assert.Contains("\"externalAudience\": \"contacts\"", json);
            Assert.Contains("\"days\": [", json);
            Assert.Contains("\"thursday\"", json);

            var back = JsonStore.Deserialize<RulesFile>(json);
            Assert.Single(back.Rules);
            Assert.Equal(ScheduleKind.Weekly, back.Rules[0].Schedule.Kind);
            Assert.Equal(ExternalAudience.Contacts, back.Rules[0].ExternalAudience);
            Assert.Equal(DayOfWeek.Thursday, back.Rules[0].Schedule.Days[0]);
        }

        [Fact]
        public void Default_settings_use_stored_credentials_for_hosted_exchange()
        {
            var settings = new AppSettings();
            Assert.False(settings.UseDefaultCredentials);
            Assert.Equal("Exchange2010_SP1", settings.RequestServerVersion);
            Assert.Equal("Romance Standard Time", settings.TimeZoneId);
            Assert.True(settings.UseSystemProxy);
        }

        [Fact]
        public void Validator_reports_missing_fields_and_bad_ranges()
        {
            var bad = new OofRule
            {
                Name = "",
                InternalMessage = "",
                ExternalMessage = "",
                Priority = 99999,
                Schedule = new ScheduleSpec { Kind = ScheduleKind.Once, Start = new DateTime(2026, 1, 2), End = new DateTime(2026, 1, 1) }
            };
            var errors = RuleValidator.Validate(bad);
            Assert.Contains(errors, e => e.Contains("nom"));
            Assert.Contains(errors, e => e.Contains("interne"));
            Assert.Contains(errors, e => e.Contains("fin"));
        }
    }
}
