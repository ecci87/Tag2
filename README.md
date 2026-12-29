# Tag2 – Media Captioning Tool

A lightweight, browser-based tool for browsing images and videos and managing captions, metadata sidecars, masks, and lightweight editing tasks for AI datasets. Most useful for LoRA-style captioning and dataset cleanup before training.
Supports Ollama auto captioning using a check-per-caption approach instead of unrestricted free-text generation, leading to more precise training-friendly tags.
Built with **FastAPI** and a single-page HTML frontend.

## Features

- Fast non-interrupted browsing of images and videos from any server local folder
- Thumbnail grid with adjustable sizes plus `VID`, `TXT`, `M`, and `AR` badges
- Zoomable image preview and video preview with timeline tools
- Predefined caption tags (per-folder configurable)
- Free-text captions
- Batch toggle captions across multiple selected media files
- Metadata tab for editing `.meta.json` sidecars per file or as sparse batch updates across a multi-selection
- Auto captioning with Ollama by checking media against the predefined captions
- Video auto captioning by sampling representative frames from each clip and sending them to the vision model
- Aspect ratio checking in the thumbnail grid against the configured allowed ratios
- Real image cropping with aspect-ratio snapping and reversible undo while the server is running
- Direct image edit mode for image files, with undo/redo/reset and save-back-to-source
- Grayscale mask editing for image files and video key frames
- Latent mask preview with configurable base size, divider, noise timestep, signal stats, and a signal probe rectangle for checking retained detail
- Queued video crop and clip jobs with ffmpeg
- GIF-to-MP4 conversion jobs for selected GIF files
- Editable video training preset library with per-folder profile selection for model families such as WAN, LTX, Hunyuan, or custom setups
- In-preview video training guidance showing target clip length, recommended range, current selection length, preferred extensions, and profile notes
- Folder cloning for the whole dataset or just the current multi-selection, including captions, masks, and per-folder config
- Duplicate-image workflow that also carries caption and mask sidecars
- Drag-and-drop upload queue for adding images and videos into the loaded folder
- Caption files saved as `.txt` alongside each media file
- Metadata files saved as `.meta.json` alongside each media file
- Complex filtering logic for the dataset based on the captions and other attributes

## Training targets and sample checks

Choose **Shared**, **Z-Image Base**, **Z-Image Turbo**, or **MiniMax H3 Image** above the thumbnail grid. The target stays in the browser tab. Switching reloads the editor to isolate its history and caches. Shared edits the usual files. With a target selected, each image inherits its shared caption, metadata and mask independently until saved. The grid header shows which files override the shared versions. Video annotations, caption preset definitions and source pixels remain shared.

For `photo.jpg`, a saved MiniMax H3 Image override lives in `.tag2/mmh3i/photo.jpg.txt`, `.tag2/mmh3i/photo.jpg.mask.png` or `.tag2/mmh3i/photo.jpg.meta.json` beside the source. An explicitly empty caption or metadata object clears the inherited value. To resume inheritance, remove only the relevant override and reload. Include hidden `.tag2` directories when copying to Spark. Use `tag2_profile: mmh3i`, `zib` or `zit` on each matching AI Toolkit dataset. Leave the key out to train on shared files. The model architecture is configured separately.

Hover or click the triangle on a thumbnail for details. Amber means a warning, pale yellow means review. Select **flagged** to filter. In **Settings → Warnings**, search by name or group and enable or disable individual warnings. Save to apply to all targets, including imported reports. This does not change preflight checks during training. Live checks use saved files and the selected image target. The MiniMax H3 Image metadata panel also previews the six-level schedule as you type. Use **Report…** to view the YAML-specific checks from AI Toolkit's `dataset-preflight.txt` as a static snapshot. Reports match by filename and immediate parent folder across Windows and Spark. Use distinct folder names for repeated filenames. Click **Report ×** to return to live checks.

**Fix…** previews repairs for current live warnings. Use **Fix this sample…** in a warning to restrict the selection. Stop training before applying changes. Tag2 can correct the extension of a local still image without re-encoding it, remove a leading UTF-8 BOM from a caption and fix an unambiguous `photo.meta.json` name. It checks for collisions and moves dependent files across profiles. Links in local sample and variant metadata follow renamed targets and library images. Check external references and manifests separately. Resume training from a checkpoint after the repair so the trainer scans the updated folder.

### MiniMax H3 Image preview

Select **Target model → MiniMax H3 Image** above the grid. Under **Metadata**, edit Min t or Max t to see the eligible noise levels. Alternatively, choose **First** and **Last** to set the bounds or **All** to clear them. For the standard six levels, Min t 15 with Max t blank allows H0–H5. Raising Min t to 56 removes H5. Max t 999 removes full noise, so leave it blank to keep H0. If no level fits, the nearest level is highlighted. A job may further limit sampling.

Use **Mask → Latent Preview** with **H3 bucket estimate** enabled. Set **Res.** to the training resolution (1024 in the example job). The estimate uses 32-pixel alignment and a latent divisor of 16. Inspect **Clean**, then H5 and H4 to see how quickly small features disappear. Preview buttons never change the sample's training bounds. The RGB approximation cannot predict exact VAE features or random crops.

**Show contours** draws the source edges over the active mask, even with noise enabled. The Detail and Guard overlays keep half of the source image visible at zero. **Show Mask** displays actual mask values. Neither the contours nor the display opacity affect exported pixels or signal measurements.

### Preserve with a fixed LoRA checkpoint

Select **Mask → Preserve**. Paint white to suppress the training target there and match an earlier LoRA at sufficiently high noise. Black leaves normal training unchanged. Gray blends between the two. The mask appears at half opacity over the original. Use **Show Mask** to check the stored values.

On video, use **+** on the timeline to create a key at the current source frame. Each mask stays unchanged until the next key or the end of the video. With keys at frames 8 and 24, the first mask applies to frames 8–23 and the second from frame 24 onward. Before the first key Preserve is off. To end preservation, add a black key. Between keys you edit the preceding key. Weight and Preserve have independent timelines.

The matching trainer samples only the active mask. When several frames share a temporal latent, it uses the mask at the last sampled source frame in that group. A short key between two sampled times can be skipped.

Image masks use `.tag2/shared/photo.jpg.preserve.png` or the selected profile. Video keys are shared across profiles, e.g. `clip.mp4.preserve.mask.f000024.png`. Copy the keys with the original clip. Recheck timing if you cut or retime a video.

In **Latent Preview** the Preserve row shows the teacher coefficient for white at the current noise level. Expand it to match your job settings. These controls are local estimates. Enable the teacher in the matching AI Toolkit fork under the existing `train` block.

```yaml
preservation_teacher:
  source: lora
  path: "/path/to/frozen-checkpoint.safetensors"
  strength: 0.3
  min_sigma: 0.35
  fade_in: 0.2
```

Use the same LoRA architecture, rank and scale. The checkpoint must be accessible to the trainer. Without this block the masks are ignored. Set `preserve_masks: false` on individual datasets to opt out.

## Caption and reference variants

Select one image and click **+ Variant** above References. Tag2 saves pending caption edits and copies the current caption and ordered references. Change just the wording, remove all references for a text-only variant, or drop different images. Switch between the tabs to edit each pairing in the usual caption editor. The original image, masks, split, origin and sample settings are shared. **Delete** removes only the selected extra variant.

**Random** is the default. The trainer picks one eligible variant for each draw of the target. For weights 2, 1, 1 the chances are 50%, 25%, 25% before dataset filters. **Separate Samples** (`variant_mode: expand`) schedules each eligible variant as an individual training sample, with its weight multiplying the target's sampling frequency. Zero disables a variant. A trainer-level `variant_mode` can override the mode for the whole dataset.

The original still uses its ordinary caption file and `references` field. The active metadata sidecar stores an optional `variant_weight` for the original, `variant_mode` and an array of **additional** `variants` with `id`, `caption`, `references` and `weight`. Use the matching AI Toolkit fork for training. Enable `sample_references` to use image inputs. Set `require_references` to false for mixed text and edit examples. A fixed text cache can pin an inline choice such as `{lying|reclining}` to one wording. Use separate variants to cycle through complete cached captions.

## Image references and crop variants

1. Select one target image. Drop PNG, JPEG or WebP files from your computer onto **References** or use **+ Add**. Tag2 copies the original bytes into `.references/` beside the target and reuses identical imports. Use **Library** to reuse them on other targets. The number under each preview counts local uses for the current profile.
2. Drag the cards into input order or drop a file on a card to replace it. Click **Picture 1** to insert `<Picture 1>` at the cursor. Recheck the caption after reordering. **Compare** opens the target, its mask selector, the sources with individual zoom and the caption. **REF** filters the grid. Unlinking leaves library files in place.
3. **Metadata** records the origin ID, split, scale, concepts and detail visibility. Assign one split per origin before cropping. For a variant, right-drag in the normal image preview and choose **Save as variant…** before applying the crop or leaving the image. The target and target masks use the same rectangle. Check **Crop aligned Picture …** only for pixel-aligned, same-size inputs. This creates a separate cropped copy for the active profile. All other references retain their own framing. Review the copied caption and visibility.
4. Open **Mask** for any target, with or without references. Switching roles saves the current mask and resets undo history. All roles share the same brush, noise, grid and signal probe controls. **Weight** is the ordinary grayscale training mask. Use **Detail** for a visible region, and **Guard** to exclude an area from teacher preservation. **Detail → Guard** expands the saved detail with optional feathering in source pixels. The two optional masks live in `.tag2/shared/` or the active profile as `photo.jpg.detail.png` and `photo.jpg.guard.png`.

For example, the shared file `photo.jpg.meta.json` or the active profile's `.tag2/mmh3i/photo.jpg.meta.json` can contain

```json
{"references":[".references/front-83bd.png",".references/side-5c01.jpg"],"origin_id":"scene-17","split":"train","scale_label":"medium","concepts":["vase"],"detail_visible":true}
```

Paths are relative to the **target image**, including for profile overrides. Copy both hidden folders with your dataset. Dragging a grid item or choosing a file from an external server folder links it directly. Direct links depend on the source remaining in place. A regular grid image can still be a training target. Set **Metadata → Sampling Frequency** to zero to use it only as input.

In the matching AI Toolkit fork set `sample_references: true`, `sample_split: train` and batch size 1. Use `require_references: true` for edit-only datasets and set the matching `tag2_profile` when needed. The split field only filters training when the trainer is configured to use it.

## Editing And Workflow Notes

- Double-click a thumbnail to reveal that file in the OS file manager.
- Double-click the `TXT` badge to open the caption sidecar directly in the default OS application.
- Double-click the preview panel to reset zoom.
- Video masking is key-frame based. The `+` button in the video toolbar adds a new key-frame mask at the current frame.
- The metadata panel supports `seed`, `min_t`, `max_t`, `sampling_frequency`, `caption_dropout_enabled`, and `caption_dropout_caption` fields, which is useful for per-sample training schedules and sample-specific caption dropout stored in `.meta.json` sidecars.
- Video training presets are edited as JSON in Settings and then selected per folder. The active profile drives the clip hints shown beside each video preview.

## Ollama Notes

- Use a multimodal vision model such as `llava`.
- Video auto captioning does not send the raw video file to Ollama. Tag2 samples a small set of representative frames from each clip and sends those frames as the vision input.
- ffmpeg and ffprobe must be available for video previews, thumbnails, clipping, GIF conversion, video editing, and video auto captioning.

## Quick Start

### Windows

```
run.bat
```

### Linux / macOS

```bash
chmod +x run.sh
./run.sh
```

The scripts automatically create a Python virtual environment and install dependencies. Once running, open **http://localhost:8899** in your browser.

### Manual Setup

```bash
python -m venv venv
source venv/bin/activate   # or venv\Scripts\activate on Windows
pip install -r requirements.txt
python server.py
```

### Custom Port

```bash
python server.py 9000
```

### Local HTTPS

For local encrypted traffic, add certificate paths to `config.json`:

```json
{
	"https_certfile": "certs/localhost.pem",
	"https_keyfile": "certs/localhost-key.pem",
	"https_port": 8900,
	"remote_http_mode": "redirect-to-https"
}
```

Relative paths are resolved from the project folder. If both files exist, the server keeps normal HTTP on the current port and also starts HTTPS on `https_port`.

- Same computer: keep using normal HTTP on the current port, for example `http://localhost:8899`
- Different computer: use HTTPS on the configured HTTPS port, for example `https://your-pc:8900`
- Remote HTTP policy:
	`redirect-to-https` redirects other computers from HTTP to HTTPS
	`block` rejects HTTP from other computers
	`allow` leaves remote HTTP enabled

Changing these network settings requires a server restart.

If you use UFW on Linux, allow only the HTTPS port from your LAN, for example:

```bash
sudo ufw allow from 192.168.0.0/16 to any port 8900 proto tcp
```

For a trusted local certificate, `mkcert` is the easiest option:

```bash
mkcert -install
mkcert -cert-file certs/localhost.pem -key-file certs/localhost-key.pem localhost 127.0.0.1 ::1
```

## Requirements

- Python 3.10+
- Dependencies: FastAPI, Uvicorn, Pillow
- `ffmpeg` and `ffprobe` for video thumbnails, preview extraction, clipping, crop jobs, GIF conversion, and video-related editing

## Configuration

On first use, a `config.json` file is created automatically to store:

- your last opened folder
- per-folder sentence presets
- editable video training preset library and the per-folder selected video profile
- Ollama connection and prompt settings
- ffmpeg path and video processing settings
- configured aspect ratios and mask latent preview presets

This file is gitignored.

## License

MIT
