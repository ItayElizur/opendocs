# PowerPointTools.Images.cs

## `CropImage`

Approximation, documented deliberately: fractions are applied against
the shape's CURRENT on-slide size, not the original uncropped source
image - classic Interop has no reliable "natural size" property once a
picture has already been resized/cropped on the slide. Correct for a
freshly-inserted, never-before-cropped picture; imprecise under
repeated crop calls on the same shape.

## `ViewSlide`

- **1280 px on the long side.** Enough to read slide text and see spacing, about 1,200 visual tokens for a 16:9 slide by
  Claude's published formula (28 px patches), and under the size at which providers scale a picture down.
- **PNG, or JPEG when the PNG is over 1 MB.** PNG keeps small text sharp and is small for flat slides; a slide full of photos
  is several MB as PNG, and every request in the run resends the pictures still in the conversation.
- **A temp file, deleted at once.** `Slide.Export` can only write to disk. The picture is not stored anywhere else.
- **The slide size decides the shape.** The export takes explicit pixels and would stretch a 4:3 or portrait deck if they did
  not match, so `GeometryUtil.FitLongEdge` works them out from `PageSetup`.
