# SKILL.md frontmatter fixtures

The cases `SkillCatalog.Parse` must agree on with the skill server's TypeScript port
(ItayElizur/opendocs-skill-server, `test/fixtures/frontmatter/`). Both sides read every `*.md` here and compare the
result with `expected.json`:

- an accepted case has `name`, `description`, `argumentHint`, `modelInvocable`, `userInvocable` and `body` (the
  instructions after the frontmatter, trimmed);
- a refused case has `error`, the exact message;
- `dir` is the skill's folder name, used when the frontmatter has no `name`. Without it, the folder name is the file
  name without `.md`.

Change a case here first, then copy the folder to the server repo. `.gitattributes` keeps the files byte-exact
(`bom-crlf.md` needs its CRLF line endings and BOM).
