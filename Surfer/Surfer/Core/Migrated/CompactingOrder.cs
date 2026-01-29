
using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public class CompactingOrderLogic
    {
        private const int MAX_RANGES = 10;
        private const int MAX_GROUPS = 4;
        
        private string _defCompactJingleCommand;
        private string _defCommonSettingsSelector;
        
        public class TimeRange
        {
            public string Start { get; set; }
            public string End { get; set; }
        }
        
        public class GroupOrder
        {
            public int Group1 { get; set; }
            public int Group2 { get; set; }
            public int Group3 { get; set; }
            public int Group4 { get; set; }
        }
        
        public class CompactingRule
        {
            public TimeRange Range { get; set; }
            public GroupOrder Order { get; set; }
        }

        public List<string> GetTimeRangeStartOptions()
        {
            var options = new List<string> { "-" };
            for (int hour = 0; hour < 24; hour++)
            {
                options.Add($"{hour:D2}:00");
                options.Add($"{hour:D2}:30");
            }
            return options;
        }

        public List<string> GetTimeRangeEndOptions()
        {
            var options = new List<string> { "-" };
            for (int hour = 0; hour < 24; hour++)
            {
                options.Add($"{hour:D2}:29");
                options.Add($"{hour:D2}:59");
            }
            return options;
        }

        public Dictionary<int, string> GetGroupOptions()
        {
            return new Dictionary<int, string>
            {
                { 0, "-" },
                { 1, "1. csoport" },
                { 2, "2. csoport" },
                { 3, "3. csoport" },
                { 4, "4. csoport" }
            };
        }

        public List<CompactingRule> ExtractCompactJingleCommand(string command)
        {
            var rules = new List<CompactingRule>();
            
            if (string.IsNullOrEmpty(command))
                return rules;

            try
            {
                var commandArray = command.Split('|');
                
                foreach (var commandLine in commandArray)
                {
                    if (string.IsNullOrEmpty(commandLine))
                        continue;

                    var parts = commandLine.Split('_');
                    if (parts.Length != 2)
                        continue;

                    var rangeParts = parts[0].Split('~');
                    var orderParts = parts[1].Split('~');

                    if (rangeParts.Length != 2 || orderParts.Length != 4)
                        continue;

                    var rule = new CompactingRule
                    {
                        Range = new TimeRange
                        {
                            Start = FormatTime(rangeParts[0]),
                            End = FormatTime(rangeParts[1])
                        },
                        Order = new GroupOrder
                        {
                            Group1 = CheckLongNumeric(orderParts[0]),
                            Group2 = CheckLongNumeric(orderParts[1]),
                            Group3 = CheckLongNumeric(orderParts[2]),
                            Group4 = CheckLongNumeric(orderParts[3])
                        }
                    };

                    rules.Add(rule);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"ExtractCompactJingleCommand: {ex.Message}");
            }

            return rules;
        }

        public string CreateCompactJingleCommand(List<CompactingRule> rules)
        {
            try
            {
                var commandLines = new List<string>();

                foreach (var rule in rules)
                {
                    if (rule?.Range == null || rule.Order == null)
                        continue;

                    string rangeStart = rule.Range.Start?.Replace(":", "") ?? "";
                    string rangeEnd = rule.Range.End?.Replace(":", "") ?? "";

                    if (!CheckIfAllComponentsAreSet(
                        rangeStart.Length > 2,
                        rangeEnd.Length > 2,
                        rule.Order.Group1 > 0,
                        rule.Order.Group2 > 0,
                        rule.Order.Group3 > 0,
                        rule.Order.Group4 > 0))
                    {
                        return null;
                    }

                    if (!string.IsNullOrEmpty(rangeStart))
                    {
                        commandLines.Add($"{rangeStart}~{rangeEnd}_{rule.Order.Group1}~{rule.Order.Group2}~{rule.Order.Group3}~{rule.Order.Group4}");
                    }
                }

                return string.Join("|", commandLines);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CreateCompactJingleCommand: {ex.Message}");
                return null;
            }
        }

        private bool CheckIfAllComponentsAreSet(bool rangeStart, bool rangeEnd, 
            bool order1, bool order2, bool order3, bool order4)
        {
            return (rangeStart && rangeEnd && order1 && order2 && order3 && order4) ||
                   (!rangeStart && !rangeEnd && !order1 && !order2 && !order3 && !order4);
        }

        private string FormatTime(string time)
        {
            if (string.IsNullOrEmpty(time) || time.Length < 4)
                return time;

            return $"{time.Substring(0, 2)}:{time.Substring(2, 2)}";
        }

        private int CheckLongNumeric(string value)
        {
            if (int.TryParse(value, out int result))
                return result;
            return 0;
        }

        public void SaveCompactJingleCommand(string command, string settingsSelector)
        {
            try
            {
                WriteINI("Compacting", "OrderCommand", command, settingsSelector);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"SaveCompactJingleCommand: {ex.Message}");
            }
        }

        private void WriteINI(string section, string key, string value, string selector)
        {
            // INI írás implementációja - placeholder
        }

        private void ErrorLogWrite(string level, string message)
        {
            // Hibakezelés implementációja - placeholder
            System.Diagnostics.Debug.WriteLine($"{level}: {message}");
        }
    }
}

