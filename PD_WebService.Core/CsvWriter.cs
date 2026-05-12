using System;
using System.Globalization;
using System.IO;

namespace PD_WebService.Core
{
    internal class CsvWriter
    {
        private StreamWriter writer;
        private CultureInfo invariantCulture;

        public CsvWriter(StreamWriter writer, CultureInfo invariantCulture)
        {
            this.writer = writer;
            this.invariantCulture = invariantCulture;
        }
    }
}