using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace XlHub.Services
{
    internal sealed class ShapeTextFitSummary
    {
        private readonly List<string> _messages = new List<string>();

        public int Scanned { get; set; }

        public int ResizedWidth { get; set; }

        public int ResizedHeightFallback { get; set; }

        public int Skipped { get; set; }

        public int Failed { get; set; }

        public IReadOnlyList<string> Messages => _messages;

        public void AddMessage(string message)
        {
            if (!string.IsNullOrWhiteSpace(message))
            {
                _messages.Add(message.Trim());
            }
        }

        public string BuildDisplayText()
        {
            var hasIssues = Failed > 0 || _messages.Count > 0;
            var builder = new StringBuilder();
            builder.AppendLine(hasIssues
                ? "Fit Shape Text finished with some issues."
                : "Fit Shape Text completed.");
            builder.AppendLine();
            builder.AppendLine($"Scanned: {Scanned}");
            builder.AppendLine($"Width resized: {ResizedWidth}");
            builder.AppendLine($"Height fallback: {ResizedHeightFallback}");

            if (Skipped > 0 || hasIssues)
            {
                builder.AppendLine($"Skipped: {Skipped}");
            }

            if (Failed > 0)
            {
                builder.AppendLine($"Failed: {Failed}");
            }

            if (_messages.Count > 0)
            {
                builder.AppendLine();
                builder.AppendLine("Details:");

                foreach (var message in _messages.Take(8))
                {
                    builder.AppendLine($"- {message}");
                }

                if (_messages.Count > 8)
                {
                    builder.AppendLine($"- ... and {_messages.Count - 8} more");
                }
            }

            return builder.ToString().TrimEnd();
        }
    }
}
