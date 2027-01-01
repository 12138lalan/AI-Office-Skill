# Sources and attribution

Swarm Office uses the following MIT components. Their copyright and permission notices are retained alongside the code.

| Upstream revision | Included components | Use |
| --- | --- | --- |
| [yb2460/harness-anything at e1924f8](https://github.com/yb2460/harness-anything/tree/e1924f8499ad6aaa11c579d5492205cfaa89c5d6/cli_anything/wps/core) · [MIT](scripts/vendor/LICENSE-harness) | `scripts/vendor/{writer,impress,calc}.py` | Unmodified document, slide and cell builders. The output adapter writes OOXML directly. |
| [currenttime/swarm-video-skill at 81f59ee](https://github.com/currenttime/swarm-video-skill/tree/81f59ee91bc71c38a87a2be89c4ee8b2a43a81d2) · [MIT](scripts/vendor/LICENSE-swarm) | `scripts/vendor/panels.py`, `scripts/vendor/crew.json` | Original panel scheduler plus an extract of `assets/choreography.json` with color, size, rounded phase and the first six click timestamps per cursor. Events are remapped to slide elements. |

[Swarm Cursors](https://github.com/DhvanilPatel/swarm-cursors) inspired the visual idea. No source code, artwork, audio or browser extension from that project is included.

The runtime libraries in [requirements.txt](requirements.txt) are installed separately. MP4 generation uses the FFmpeg executable selected by [imageio-ffmpeg](https://github.com/imageio/imageio-ffmpeg). This repository does not redistribute FFmpeg, system fonts, Office applications or Remotion. The sample uses fictional data and programmatically drawn artwork.
