using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using PdfSharp.Fonts;


namespace RecorderTeams
{
    public class SimpleFontResolver : IFontResolver
    {
        public byte[] GetFont(string faceName)
        {
            switch (faceName)
            {
                case "Arial#":
                    return File.ReadAllBytes("arial.ttf");
                case "Arial#b":
                    return File.ReadAllBytes("arialbd.ttf");
                case "Arial#i":
                    return File.ReadAllBytes("ariali.ttf");
                case "Arial#bi":
                    return File.ReadAllBytes("arialbi.ttf");
                default:
                    throw new InvalidOperationException($"Font {faceName} not found.");
            }
        }

        public FontResolverInfo ResolveTypeface(string familyName, bool isBold, bool isItalic)
        {
            if (familyName.Equals("Arial", StringComparison.OrdinalIgnoreCase))
            {
                if (isBold && isItalic)
                    return new FontResolverInfo("Arial#bi");
                if (isBold)
                    return new FontResolverInfo("Arial#b");
                if (isItalic)
                    return new FontResolverInfo("Arial#i");
                return new FontResolverInfo("Arial#");
            }

            // fallback
            return new FontResolverInfo("Arial#");
        }
    }
}
