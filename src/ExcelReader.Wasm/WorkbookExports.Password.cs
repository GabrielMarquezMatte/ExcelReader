using System.Runtime.InteropServices.JavaScript;
using ExcelReader.Core.Reader;

namespace ExcelReader.Wasm
{
    /// <summary>What the build for js/wasm-password has instead of the writer.</summary>
    public static partial class WorkbookExports
    {
        private const int Opened = 0;
        private const int PasswordRequired = 1;
        private const int PasswordIncorrect = 2;

        /// <summary>Opens the worker's workbook with a password, which a workbook that is not encrypted ignores.</summary>
        /// <param name="data">The file.</param>
        /// <param name="format">The format name of js/index.d.ts.</param>
        /// <param name="options">The numbers <see cref="Open"/> takes.</param>
        /// <param name="password">The password.</param>
        /// <returns>0 when it opened, 1 when it needs a password and 2 when this one is wrong.</returns>
        [JSExport("openEncrypted")]
        public static int OpenEncrypted(byte[] data, string format, double[] options, string password)
        {
            try
            {
                _workbook = Excel.Open(data, ParseFormat(format), ToReaderOptions(options) with { Password = password });
                return Opened;
            }
            catch (ExcelEncryptionException exception) when (exception.Reason == ExcelEncryptionReason.PasswordRequired)
            {
                return PasswordRequired;
            }
            catch (ExcelEncryptionException exception) when (exception.Reason == ExcelEncryptionReason.PasswordIncorrect)
            {
                return PasswordIncorrect;
            }
        }

        /// <summary>Encrypts an XLSX or XLSB file.</summary>
        [JSExport("encrypt")]
        public static byte[] Encrypt(byte[] package, string password)
        {
            using var input = new MemoryStream(package);
            using var output = new MemoryStream();
            Excel.EncryptPackage(input, output, password);
            return output.ToArray();
        }
    }
}
