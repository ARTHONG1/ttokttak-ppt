using System;
using System.Linq;
using System.Text;
#if NET10_0_OR_GREATER
using serializer = System.Text.Json.JsonSerializer;
#else
using System.Web.Script.Serialization;
#endif
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

internal static class OpenXmlCheck
{
    public static int Main(string[] args)
    {
        Console.OutputEncoding = new UTF8Encoding(false);
        try
        {
            var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
            validator.MaxNumberOfErrors = 1001;
#if !NET10_0_OR_GREATER
            var serializer = new JavaScriptSerializer { MaxJsonLength = 16777216 };
#endif
            foreach (var path in args)
            using (var doc = PresentationDocument.Open(path, false))
            {
                var errors = validator.Validate(doc).Select(e => new {
                    id = e.Id, description = e.Description,
                    part = e.Part == null ? "" : e.Part.Uri.ToString(),
                    xpath = e.Path == null ? "" : e.Path.XPath
                }).ToArray();
                if (errors.Length > 1000)
                    throw new InvalidOperationException("More than 1000 SDK errors. Comparison incomplete.");
                Console.WriteLine(serializer.Serialize(errors));
            }
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine(ex.GetType().Name + ": " + ex.Message);
            return 1;
        }
    }
}
