namespace ExcelReader.Core.Parser
{
    /// <summary>
    /// Maps a property to a worksheet column by header name. Apply more than once to accept alternate
    /// header spellings for the same property.
    /// </summary>
    [AttributeUsage(AttributeTargets.Property, AllowMultiple = true, Inherited = true)]
    public sealed class ExcelColumnAttribute : Attribute
    {
        /// <summary>The header name this attribute matches.</summary>
        public string Name { get; }

        /// <summary>
        /// The column's width in characters (0 to 255) when an <c>ExcelRecordLayout</c> writes it; 0, the default, leaves
        /// the width alone. On a property with several attributes, the first width set counts. Parsing ignores it.
        /// </summary>
        public double Width { get; set; }

        /// <summary>Creates an attribute that maps the property to the column with the given header name.</summary>
        public ExcelColumnAttribute(string name)
        {
            ArgumentNullException.ThrowIfNull(name);
            Name = name;
        }
    }
}
