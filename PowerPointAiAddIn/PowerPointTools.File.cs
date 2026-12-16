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

        private static ToolResult ApplyTheme(JsonElement input)
        {
            PowerPoint.Presentation pres = ActivePresentation;
            string designName = Opt(input, "designName");
            string skill = Opt(input, "skill");
            if ((designName != null) == (skill != null))
                return new ToolResult { Output = "apply_theme: give either designName (a design already in the presentation) or skill + path (a theme file of a skill), not both and not neither.", IsError = true, Summary = "apply_theme" };

            string source;
            if (designName != null)
            {
                PowerPoint.Design target = null;
                foreach (PowerPoint.Design d in pres.Designs)
                    if (string.Equals(d.Name, designName, StringComparison.OrdinalIgnoreCase)) { target = d; break; }
                if (target == null)
                {
                    var names = new System.Collections.Generic.List<string>();
                    foreach (PowerPoint.Design d in pres.Designs) names.Add("\"" + d.Name + "\"");
                    return new ToolResult { Output = "apply_theme: no design named '" + designName + "'. This presentation has: " + string.Join(", ", names) + ".", IsError = true, Summary = "apply_theme" };
                }
                // Keep each slide on the layout of the same name; one with no match keeps its layout (and so its old design).
                int moved = 0;
                var kept = new System.Collections.Generic.List<int>();
                foreach (PowerPoint.Slide slide in pres.Slides)
                {
                    PowerPoint.CustomLayout match = null;
                    foreach (PowerPoint.CustomLayout l in target.SlideMaster.CustomLayouts)
                        if (l.Name == slide.CustomLayout.Name) { match = l; break; }
                    if (match == null) { kept.Add(slide.SlideIndex); continue; }
                    slide.CustomLayout = match;
                    moved++;
                }
                source = "the design \"" + target.Name + "\" already in the presentation: " + moved + " slide(s) moved to its layout of the same name" + (kept.Count > 0 ? ", slide(s) " + string.Join(", ", kept) + " left in their old design because the new one has no layout of their name (fix them with set_slide)" : "");
            }
            else
            {
                string full;
                ToolResult bad;
                if (!SkillCatalog.ResolveFile(SkillCatalog.For("PowerPointAiAddIn"), input, "apply_theme", null, out full, out bad)) return bad;
                if (!SkillOfficeFile.IsThemeFile(full))
                    return new ToolResult { Output = "apply_theme: '" + System.IO.Path.GetFileName(full) + "' is not a .thmx, .potx or .pptx file.", IsError = true, Summary = "apply_theme" };
                string unsafeFile = SkillOfficeFile.Check(full);
                if (unsafeFile != null) return new ToolResult { Output = "apply_theme: " + unsafeFile, IsError = true, Summary = "apply_theme" };
                if (string.Equals(System.IO.Path.GetExtension(full), ".thmx", StringComparison.OrdinalIgnoreCase)) pres.ApplyTheme(full); else pres.ApplyTemplate(full);
                source = "the file " + System.IO.Path.GetFileName(full);
            }
            return new ToolResult
            {
                Output = "Applied the theme from " + source + ". All " + pres.Slides.Count + " existing slide(s) were restyled (colors, fonts, backgrounds and layouts come from the new theme), and the slide master and layouts may have been replaced: "
                    + "elements added with edit_master_element and custom layouts may be gone, and text may reflow. Call read_slide on a few slides to check. Unsaved until the user saves; undo_last_action may reverse it (not verified).",
                Mutated = true,
                Summary = "apply_theme",
            };
        }
    }
}
