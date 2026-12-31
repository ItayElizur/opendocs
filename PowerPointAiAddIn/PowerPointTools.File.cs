using System;
using System.Text.Json;
using OfficeAi.Shared;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PowerPointAiAddIn
{
    public static partial class PowerPointTools
    {
        // save: the flow lives in OfficeAi.Shared.SaveTool. See PowerPointTools.File.cs.md.
        private static ToolResult SavePresentation(JsonElement input)
        {
            var pres = ActivePresentation;
            return SaveTool.Run(input, pres.Path, () => pres.Save(), ShowSaveAsDialog, () => ActivePresentation.FullName);
        }

        // PowerPoint's Application.Dialogs is an untyped object with no built-in dialog list (Word and Excel have
        // WdWordDialog / XlBuiltInDialog), so use FileDialog. Show() only picks the file (-1 confirmed, 0 cancelled);
        // Execute() performs the actual SaveAs with the chosen name and format.
        private static bool ShowSaveAsDialog()
        {
            ActivePresentation.Windows[1].Activate(); // the dialog saves whichever presentation is in front
            Office.FileDialog dlg = Globals.ThisAddIn.Application.FileDialog[Office.MsoFileDialogType.msoFileDialogSaveAs];
            if (dlg.Show() == 0) return false;
            dlg.Execute();
            return true;
        }

        // insert_skill_template: a skill's .pptx slides inserted into THIS presentation (Slides.InsertFromFile; the file
        // is never opened for editing). The slides take this presentation's design. See PowerPointTools.File.cs.md.
        private static ToolResult InsertSkillTemplate(JsonElement input)
        {
            string full;
            ToolResult bad;
            if (!SkillCatalog.ResolveFile(SkillCatalog.For("PowerPointAiAddIn"), input, "insert_skill_template", ".pptx", out full, out bad)) return bad;
            PowerPoint.Slides slides = ActivePresentation.Slides;
            int after = Math.Max(0, Math.Min(ToolArgs.OptionalInt(input, "position", slides.Count), slides.Count));
            int inserted = slides.InsertFromFile(full, after);
            return new ToolResult
            {
                Output = "Inserted " + inserted + " slide(s) from the template after slide " + after + " of the open presentation, using this presentation's design (unsaved until the user saves)." + " The inserted content is example material from the skill: keep its structure and formatting, but do not copy its example-specific facts, names or figures; replace them with the user's own content.",
                Mutated = true,
                Summary = "insert_skill_template",
            };
        }

        // apply_theme: restyles the WHOLE deck, either from a design already in the presentation (designName) or from a
        // skill's .thmx/.potx/.pptx (skill + path, same checks as insert_skill_template). See PowerPointTools.File.cs.md.
        private static string Opt(JsonElement input, string name)
        {
            JsonElement v;
            return input.TryGetProperty(name, out v) && v.ValueKind == JsonValueKind.String && v.GetString().Length > 0 ? v.GetString() : null;
        }

        private static ToolResult ThemeError(string msg)
        {
            return new ToolResult { Output = "apply_theme: " + msg, IsError = true, Summary = "apply_theme" };
        }

        private static System.Collections.Generic.List<string> DesignNames(PowerPoint.Presentation pres)
        {
            var names = new System.Collections.Generic.List<string>();
            foreach (PowerPoint.Design d in pres.Designs) names.Add("\"" + d.Name + "\"");
            return names;
        }

        // Moves the chosen slides (all when chosen is empty) to the layout of the same name in target; a slide with no match stays.
        private static void MoveToDesign(PowerPoint.Presentation pres, PowerPoint.Design target, System.Collections.Generic.List<int> chosen,
            System.Collections.Generic.List<int> moved, System.Collections.Generic.List<int> left)
        {
            // Known limitation: layouts match by exact name only (owner decision), so a theme that names its layouts differently leaves slides alone; untested (needs live COM).
            foreach (PowerPoint.Slide slide in pres.Slides)
            {
                int n = slide.SlideIndex;
                PowerPoint.CustomLayout match = null;
                if (chosen.Count == 0 || chosen.Contains(n))
                {
                    string layoutName = slide.CustomLayout.Name;
                    foreach (PowerPoint.CustomLayout l in target.SlideMaster.CustomLayouts)
                        if (l.Name == layoutName) { match = l; break; }
                }
                if (match == null) { left.Add(n); continue; }
                slide.CustomLayout = match;
                moved.Add(n);
            }
        }

        // Office's own theme files: the install's "Document Themes 16" (next to the Office16 folder that Application.Path names),
        // then the per-user folder. Top level only, .thmx only; the model never supplies a path.
        private static System.Collections.Generic.List<string> OfficeThemeFiles()
        {
            string app = Globals.ThisAddIn.Application.Path;
            var files = new System.Collections.Generic.List<string>();
            foreach (string dir in new[] { System.IO.Path.Combine(app, "..", "Document Themes 16"), System.IO.Path.Combine(app, "Document Themes 16"),
                System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Microsoft", "Templates", "Document Themes") })
            {
                try { if (System.IO.Directory.Exists(dir)) files.AddRange(System.IO.Directory.GetFiles(dir, "*.thmx")); }
                catch (Exception ex) { DebugLog.WriteException("OfficeThemeFiles " + dir, ex); }
            }
            return files;
        }

        // list_themes (read-only): what apply_theme can take as designName and officeTheme.
        private static ToolResult ListThemes()
        {
            PowerPoint.Presentation pres = ActivePresentation;
            var inDeck = new System.Collections.Generic.HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (PowerPoint.Design d in pres.Designs) inDeck.Add(d.Name);
            var office = new System.Collections.Generic.List<string>();
            foreach (string n in OfficeThemes.Names(OfficeThemeFiles())) office.Add(n + (inDeck.Contains(n) ? " (already in the deck)" : ""));
            return new ToolResult
            {
                Output = "Designs in this presentation (apply_theme designName): " + string.Join(", ", DesignNames(pres)) + ".\nOffice's own installed themes (apply_theme officeTheme, exact name): " + (office.Count == 0 ? "none found" : string.Join(", ", office))
                    + ".\nTheme files of skills (.thmx/.potx/.pptx) are listed by the skill tools: load_skill shows a skill's files, read_skill_file describes one.",
            };
        }

        private static ToolResult ApplyTheme(JsonElement input)
        {
            PowerPoint.Presentation pres = ActivePresentation;
            string designName = Opt(input, "designName");
            string skill = Opt(input, "skill");
            string officeTheme = Opt(input, "officeTheme");
            if (designName == null && skill == null && officeTheme == null) return ThemeError("give one of designName, officeTheme, or skill + path. Call list_themes first to see the names.");
            if ((designName != null ? 1 : 0) + (skill != null ? 1 : 0) + (officeTheme != null ? 1 : 0) > 1) return ThemeError("give exactly one of designName, officeTheme, or skill + path.");
            System.Collections.Generic.List<int> chosen;
            string argError;
            if (!SlideSelection.TryParse(input, pres.Slides.Count, out chosen, out argError)) return ThemeError(argError);

            // followMasterBackground (default true): slides the theme restyles go back to the theme's own background. A
            // slide that set its own (set_slide background) otherwise keeps it and hides the theme; false leaves those alone.
            bool followMaster = true;
            if (input.TryGetProperty("followMasterBackground", out var fmb))
            {
                if (fmb.ValueKind != JsonValueKind.True && fmb.ValueKind != JsonValueKind.False) return ThemeError("followMasterBackground must be true or false.");
                followMaster = fmb.ValueKind == JsonValueKind.True;
            }

            var moved = new System.Collections.Generic.List<int>();
            var left = new System.Collections.Generic.List<int>();
            string source, how;
            bool designAdded = false;
            if (designName != null)
            {
                PowerPoint.Design target = null;
                foreach (PowerPoint.Design d in pres.Designs)
                    if (string.Equals(d.Name, designName, StringComparison.OrdinalIgnoreCase)) { target = d; break; }
                if (target == null) return ThemeError("no design named '" + designName + "'. This presentation has: " + string.Join(", ", DesignNames(pres)) + ".");
                MoveToDesign(pres, target, chosen, moved, left);
                source = "the design \"" + target.Name + "\" already in the presentation";
                how = "each slide moved to that design's layout of the same name";
            }
            else
            {
                string full;
                if (officeTheme != null)
                {
                    string nameError = OfficeThemes.CheckName(officeTheme);
                    if (nameError != null) return ThemeError(nameError);
                    full = OfficeThemes.Pick(officeTheme, OfficeThemeFiles());
                    if (full == null) return ThemeError("Office has no installed theme named '" + officeTheme + "' (exact name needed; call list_themes to see them).");
                }
                else
                {
                    ToolResult bad;
                    if (!SkillCatalog.ResolveFile(SkillCatalog.For("PowerPointAiAddIn"), input, "apply_theme", null, out full, out bad)) return bad;
                    if (!SkillOfficeFile.IsThemeFile(full)) return ThemeError("'" + System.IO.Path.GetFileName(full) + "' is not a .thmx, .potx or .pptx file.");
                }
                string unsafeFile = SkillOfficeFile.Check(full);
                if (unsafeFile != null) return ThemeError(unsafeFile);
                source = (officeTheme != null ? "Office's theme " : "the file ") + System.IO.Path.GetFileName(full);
                if (chosen.Count == 0)
                {
                    if (string.Equals(System.IO.Path.GetExtension(full), ".thmx", StringComparison.OrdinalIgnoreCase)) pres.ApplyTheme(full); else pres.ApplyTemplate(full);
                    for (int i = 1; i <= pres.Slides.Count; i++) moved.Add(i);
                    how = "Presentation.ApplyTheme/ApplyTemplate, which replaces the slide master and layouts";
                }
                else
                {
                    // A subset: load the file as an extra design (Designs.Load) and move the chosen slides to its same-named layouts.
                    // Smaller and safer than Slide.ApplyTemplate (also in the PIA), which may add a design per call; the loaded design stays in the deck.
                    // Reuse a design loaded by an earlier call so repeated subset applies do not pile up copies. Matched on the file name
                    // (a loaded design is expected to take it; NOT VERIFIED live), so a deck's own design of that name is reused too.
                    string fileTheme = System.IO.Path.GetFileNameWithoutExtension(full);
                    PowerPoint.Design loaded = null;
                    foreach (PowerPoint.Design d in pres.Designs)
                        if (string.Equals(d.Name, fileTheme, StringComparison.OrdinalIgnoreCase)) { loaded = d; break; }
                    if (loaded == null) { loaded = pres.Designs.Load(full, pres.Designs.Count + 1); designAdded = true; }
                    MoveToDesign(pres, loaded, chosen, moved, left);
                    how = (designAdded ? "the file loaded as an extra design (Designs.Load; the deck now holds it even if no slide moved)" : "the design from that file, already in the deck, reused") + ", the chosen slides moved to its layout of the same name";
                }
            }
            var bgReset = new System.Collections.Generic.List<int>();
            var bgOwn = new System.Collections.Generic.List<int>();
            foreach (int n in moved)
            {
                PowerPoint.Slide s = pres.Slides[n];
                if (s.FollowMasterBackground == Microsoft.Office.Core.MsoTriState.msoTrue) continue;
                if (followMaster) { s.FollowMasterBackground = Microsoft.Office.Core.MsoTriState.msoTrue; bgReset.Add(n); }
                else bgOwn.Add(n);
            }
            return new ToolResult
            {
                Output = "Applied the theme from " + source + " (" + how + "). Restyled slide(s): " + (moved.Count == 0 ? "none" : string.Join(", ", moved)) + "."
                    + (left.Count > 0 ? " Left alone: " + string.Join(", ", left) + " (not chosen, or no layout of their name in the new design; fix with set_slide)" + "." : "")
                    + " Colors, fonts and layouts come from the new theme"
                    + (bgReset.Count > 0 ? "; slide(s) " + string.Join(", ", bgReset) + " had their own background and now follow the theme's (followMasterBackground)" : "")
                    + (bgOwn.Count > 0 ? "; slide(s) " + string.Join(", ", bgOwn) + " keep their own background, so the theme's is NOT visible there (call again with followMasterBackground true, or set_slide background \"master\")" : "")
                    + ". Text with its own color or font set earlier keeps it. With the whole deck the master and layouts may be replaced, so master elements from edit_master_element and custom layouts may be gone, and text may reflow. Call read_slide on a few slides to check."
                    + " Unsaved until the user saves; undo_last_action may reverse it (NOT VERIFIED against live PowerPoint).",
                Mutated = moved.Count > 0 || designAdded,
                Summary = "apply_theme",
            };
        }
    }
}
