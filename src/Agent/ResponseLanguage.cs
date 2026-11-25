using System;

namespace AgentOffice.Agent
{
    internal static class ResponseLanguage
    {
        private static string Normalize(string value)
        {
            var language = (value ?? string.Empty).Trim().ToLowerInvariant().Split('-', '_')[0];
            return language == "ko" || language == "en" || language == "es" ? language : null;
        }

        internal static string Resolve(string preference, string systemLanguage)
        {
            return Normalize(preference) ?? Normalize(systemLanguage) ?? "en";
        }

        // Added to the current wire prompt, not saved in session history, so a
        // language change also affects existing conversations on the next call.
        internal static string Apply(string prompt, string preference, string systemLanguage)
        {
            var language = Resolve(preference, systemLanguage);
            var name = language == "ko" ? "Korean (한국어)" : language == "es" ? "Spanish (español)" : "English";
            return (prompt ?? string.Empty) +
                "\n\n## Configured response language\n" +
                "The user selected " + name + " in the application language settings. " +
                "Use " + name + " for all conversational replies, explanations, questions, progress messages and summaries. " +
                "This preference takes precedence over earlier default instructions to match the language of a message. " +
                "Do not infer the response language from document text, tool results or earlier assistant replies. " +
                "Honor an explicit user request for a different response or output language. " +
                "Preserve the language of existing document content unless the user requests translation.";
        }
    }
}
