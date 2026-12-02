using System.Reflection;
using SpinRiseScrapSales.Domain.Entities.Setup;

namespace SpinRiseScrapSales.Application.Common
{
    // Small helpers the Setup services share, so each master's service keeps only its own rules.
    public static class SetupHelpers
    {
        /// <summary>Trimmed, upper-case text ("" for null) — how every Setup ID / name is stored.</summary>
        public static string Upper(string? value) => (value ?? string.Empty).Trim().ToUpperInvariant();

        /// <summary>Trimmed text, or null when empty — for optional columns.</summary>
        public static string? OrNull(string? value) =>
            string.IsNullOrWhiteSpace(value) ? null : value.Trim();

        /// <summary>
        /// Copies every readable property of <paramref name="from"/> onto the same-named, same-typed
        /// writable property of a new <typeparamref name="TTo"/>. Entities and DTOs of a master use the
        /// same names, so this replaces long hand-written mappings (Invoice Type has ~60 fields).
        /// </summary>
        public static TTo Map<TTo>(object from) where TTo : new()
        {
            var to = new TTo();
            var target = typeof(TTo).GetProperties(BindingFlags.Public | BindingFlags.Instance)
                .Where(p => p.CanWrite)
                .ToDictionary(p => p.Name);
            foreach (var source in from.GetType().GetProperties(BindingFlags.Public | BindingFlags.Instance))
            {
                if (!source.CanRead || !target.TryGetValue(source.Name, out var prop)) continue;
                if (!prop.PropertyType.IsAssignableFrom(source.PropertyType)) continue;
                prop.SetValue(to, source.GetValue(from));
            }
            return to;
        }

        /// <summary>
        /// Turns a Delete procedure's Status into the API result: NOTFOUND → 404, BLOCKED → 409 with the
        /// procedure's own reason (as Spinrise relays it), DELETED → nothing.
        /// </summary>
        public static void ThrowIfNotDeleted(SetupDeleteResult result, string title)
        {
            switch (result.Status)
            {
                case "NOTFOUND":
                    throw new NotFoundException($"{title} not found.");
                case "BLOCKED":
                    throw new ConflictException(result.Message ?? $"This {title} cannot be deleted because other records use it.");
            }
        }
    }
}
