# iPiBot

AutoHotkey (v1.1) scripts that run iPi Mocap Studio 4 unattended. They batch the slow, click-heavy parts of markerless motion capture for a gait study: multi-pass body tracking, reading out the fitted body model, and exporting joint data for every pass.

## Scripts

| Script | What it does |
| :-- | :-- |
| `TrackSubjects.ahk` | For each `.iPiVideo` recording, creates a project, loads the subject's `.iPiActor` file, waits for ground-plane detection and sets jitter removal. It then reads the walking passes listed in a matching `.tps` file (one `start,end` frame pair per line). For each pass it sets the region of interest, fits the torso first, then the arms and legs, and tracks backward and forward from the middle of the pass before refining. An `ExitApp` after ground-plane detection, kept from step-by-step testing, stops the script there; remove it to run the full sequence. |
| `ExtractActorParams.ahk` | Opens each `.iPiMotion` project and reads the actor's gender and body-dimension sliders (height, BMI, limb lengths and so on) into `ActorParams.csv`. |
| `ExportData.ahk` | Opens each `.iPiMotion` project, loads a biomechanics export profile, and exports every take. It writes one CSV per session with a `Pass` column, plus `nPasses.csv` with the take count per file. The take count is read from the screen with Capture2Text. |

`environment.yml` sets up a small Python environment (OpenCV, NumPy, SciPy, Pillow) for the image-template helpers.

## Setup

- Windows at 1920x1080 and 100% scaling. Click positions and on-screen text templates assume this layout, with the parameter panel docked on the right.
- iPi Mocap Studio 4 installed in its default location.
- An `include` folder next to the scripts containing `functions.ahk` (shared helpers such as `returnCmd`) and `Capture2Text\Capture2Text_CLI.exe`.
- For `ExtractActorParams.ahk`, the `slider.png` and `bubble.png` templates next to the script.
- For `ExportData.ahk`, an `export.iPiBiomech` profile next to the script. The scripts copy the `.iPiMotion` files from `..\tracked files` by default; change `inputDir` at the top of each script.