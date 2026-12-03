# md2pptx

You write the deck in Markdown with [Marp](https://marp.app/) and get .PDF or event .PPTX version. A colleague who only has PowerPoint can present that deck, but they cannot change a date, a name, or a bullet, because the pdf and powerpoint slides are rendered images. `md2pptx` writes a PowerPoint file made of real text boxes, shapes, and pictures.

Give it the Markdown. Marp Core turns the Markdown into HTML and CSS. Chrome lays that page out. Instead of printing, this tool reads each box, color, and image from that layout and places the same thing on a slide.

```bash
node src/cli.js deck.md
```

That writes `deck.pptx` next to the Markdown. Open it in PowerPoint and edit the text. Speaker notes in HTML comments are copied onto the slides. The people you send it to do not need Marp or this tool. `npx md2pptx deck.md` runs the same command.

The other direction reads a PowerPoint file and writes back the Marp Markdown:

```bash
node src/cli.js deck.pptx
```

That writes `deck.md` beside the PowerPoint file. Titles, lists, pictures, speaker notes, and a slide background come back as Markdown. Pictures are saved in a folder next to the Markdown.

`examples/deck.md` is a small deck you can convert.

## Install

```bash
npm install
```

Conversion needs Node, the packages from `npm install`, and Google Chrome (or set `CHROME_PATH` to another Chrome-compatible browser).

## What your peer can change

- When a slide has one heading at its highest level (`#`, or `##` when the slide has no `#`), that heading is the slide title.
- The rest of the slide text is one text box: paragraphs, quotes, code, and lists. Bold, inline code, and syntax colors stay formatted runs. Each list item is a paragraph, and Enter adds another item. A `<br>` tag becomes a line break; two in a row leave a blank line.
- Code-block backgrounds and quote bars are shapes. Bullets and numbers are PowerPoint list formatting.
- Photos and charts stay images. A sized background such as `![bg right 100%]` keeps the picture's ratio, and `![bg right:40%]` keeps the column crop.
- Speaker notes from the Markdown are in the PowerPoint notes pane.
- The slide size matches the theme. A default Marp deck is 13.333 by 7.5 inches, the same as a widescreen PowerPoint slide.
- The file has the standard slide layouts, including Title Slide, Title and Content, and Blank. Each slide starts on Blank, so the text stays in the measured boxes. Another layout uses that layout's title and body boxes, and the font size stays.

`default`, `gaia`, and `uncover` are built in. A custom theme is a CSS file whose first comment is `/* @theme name */`, selected in the deck with `theme: name`. A `.css` file next to the Markdown is picked up when its `@theme` name matches. Otherwise pass it, the same way Marp CLI does:

```bash
node src/cli.js deck.md --theme-set themes/brand.css
```

`--theme-set` also accepts a folder of theme CSS files, and you can pass it more than once. A file that only adds classes, such as `.big-centered`, is drawn on top of `default`, so the built-in colors, type, and slide size stay. A theme that styles `section`, or that imports another theme, is used as written. Extra rules in the deck's `style:` section still apply on top.

## Limits

- A class from the style section applies to the element that uses it. `section.classname` also styles an element with that class, including its font size and alignment. A tag that is not an HTML element, such as `<HTML Title>`, is written as that text. Other raw HTML is included only with `--html`.
- Marp draws San Francisco and a monospace face. PowerPoint gets Arial and Consolas, which ship with PowerPoint.
- The slide title is its own text box. Every other paragraph, heading, quote, list, and code block on that slide shares one text box.
- Math is flattened to a picture. Other drawing follows the boxes Chrome produced.
- Positioning follows the layout Chrome gives Marp. A line can sit about a point above or below that layout.
- A PowerPoint file read back keeps the text, lists, pictures, notes, and slide background. A quote comes back as a paragraph, and a single word's color is not kept.

## Options

```text
node src/cli.js DECK.md [-o DECK.pptx] [--html] [--theme-set theme.css] [--sans Arial] [--mono Consolas]
node src/cli.js DECK.pptx [-o DECK.md]
```

`--sans` and `--mono` change the fonts written into the file. Line spacing is tuned for Arial and Consolas. Another font still works, but lines may not land in quite the same place.
