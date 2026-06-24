# Layout Schema

Use JSON with slide-level settings and an `elements` array.

```json
{
  "slide": {
    "width": 13.333,
    "height": 7.5,
    "background": "#ffffff"
  },
  "units": "px",
  "elements": [
    {
      "type": "rect",
      "x": 80,
      "y": 80,
      "w": 1120,
      "h": 520,
      "fill": "#f7f8fa",
      "line": "#d9dde5",
      "radius": 0
    },
    {
      "type": "text",
      "x": 120,
      "y": 100,
      "w": 720,
      "h": 64,
      "text": "Editable slide title",
      "fontSize": 30,
      "fontFace": "Aptos Display",
      "color": "#172033",
      "bold": true,
      "align": "left",
      "valign": "top"
    },
    {
      "type": "line",
      "x": 120,
      "y": 180,
      "w": 640,
      "h": 0,
      "line": "#4b74ff",
      "lineWidth": 2
    },
    {
      "type": "image",
      "path": "logo.png",
      "x": 1080,
      "y": 80,
      "w": 80,
      "h": 80
    }
  ]
}
```

## Units

- `units: "px"` means coordinates are in source-image pixels. The script scales them to the PPTX slide.
- `units: "in"` means coordinates are already PowerPoint inches.
- If omitted, `px` is used.

## Element Types

- `text`: editable text box.
- `rect`: editable rectangle.
- `roundRect`: editable rounded rectangle.
- `ellipse`: editable oval.
- `line`: editable line from `(x, y)` to `(x + w, y + h)`.
- `image`: raster image region or external image file.

## Common Properties

- Position: `x`, `y`, `w`, `h`.
- Colors: `fill`, `line`, `color` as `#rrggbb`.
- Transparency: `transparency` from `0` to `100`.
- Rotation: `rotate` in degrees.

## Text Properties

- `text`, `fontSize`, `fontFace`, `color`, `bold`, `italic`.
- `align`: `left`, `center`, `right`.
- `valign`: `top`, `mid`, `bottom`.
- `margin`: number in points.
- `fit`: set to `shrink` for long labels.

## Image Properties

- `path`: file path, resolved relative to the layout JSON file first.
- `crop`: optional object with source pixel coordinates: `{ "x": 0, "y": 0, "w": 200, "h": 100 }`.
- Cropped image regions are exported to an `assets` folder beside the output PPTX.
