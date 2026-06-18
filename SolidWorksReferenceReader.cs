using System;
using System.Collections.Generic;
using System.IO;

public static class SolidWorksReferenceReader
{
    public static string[] GetAssemblyReferences(string assemblyPath, bool includeParts, bool includeSubassemblies, bool visible)
    {
        var results = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);
        dynamic sw = null;
        dynamic model = null;

        try
        {
            var appType = Type.GetTypeFromProgID("SldWorks.Application");
            if (appType == null)
            {
                throw new InvalidOperationException("Could not find SldWorks.Application ProgID.");
            }

            sw = Activator.CreateInstance(appType);
            sw.Visible = visible;

            int errors = 0;
            int warnings = 0;
            model = sw.OpenDoc6(
                assemblyPath,
                2,
                1,
                "",
                ref errors,
                ref warnings);

            if (model == null)
            {
                throw new InvalidOperationException("OpenDoc6 failed. Errors=" + errors + " Warnings=" + warnings);
            }

            dynamic assembly = model;

            try
            {
                assembly.ResolveAllLightWeightComponents(true);
            }
            catch
            {
            }

            object componentsObject = assembly.GetComponents(false);
            object[] components = componentsObject as object[];
            if (components == null)
            {
                return new string[0];
            }

            foreach (object item in components)
            {
                if (item == null)
                {
                    continue;
                }

                dynamic component = item;

                try
                {
                    if (component.IsSuppressed())
                    {
                        continue;
                    }
                }
                catch
                {
                }

                string path = "";
                try
                {
                    path = component.GetPathName();
                }
                catch
                {
                }

                if (string.IsNullOrWhiteSpace(path))
                {
                    continue;
                }

                string extension = Path.GetExtension(path).ToUpperInvariant();
                if ((extension == ".SLDPRT" && includeParts) || (extension == ".SLDASM" && includeSubassemblies))
                {
                    results.Add(path);
                }
            }

            return new List<string>(results).ToArray();
        }
        finally
        {
            if (sw != null && !string.IsNullOrWhiteSpace(assemblyPath))
            {
                try
                {
                    sw.CloseDoc(Path.GetFileName(assemblyPath));
                }
                catch
                {
                }
            }
        }
    }
}
