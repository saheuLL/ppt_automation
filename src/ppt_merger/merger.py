"""PowerPoint COM merge (Windows + PowerPoint required)."""
from __future__ import annotations

import tempfile
from pathlib import Path

MSO_FILL_SOLID = 1


def _copy_slide_background(src_slide, dst_slide, tmp: Path, tag: str) -> None:
    """Re-apply a slide-level background that InsertFromFile / Design assignment drops.

    Solid colors are copied exactly. Pictures/textures/gradients can't be read via COM,
    so the source slide is exported with all shapes and master shapes hidden, and that
    image is used as the destination background.
    """
    if src_slide.FollowMasterBackground:
        return  # background comes from the master, already cloned

    dst_slide.FollowMasterBackground = False
    fill = src_slide.Background.Fill
    if fill.Type == MSO_FILL_SOLID:
        dst_slide.Background.Fill.Solid()
        dst_slide.Background.Fill.ForeColor.RGB = fill.ForeColor.RGB
        return

    width = int(src_slide.Parent.PageSetup.SlideWidth * 2)
    height = int(src_slide.Parent.PageSetup.SlideHeight * 2)
    hidden = []
    for shp in src_slide.Shapes:
        if shp.Visible:
            shp.Visible = False
            hidden.append(shp)
    master_shapes = src_slide.DisplayMasterShapes
    src_slide.DisplayMasterShapes = False
    png = tmp / f"bg_{tag}.png"
    try:
        src_slide.Export(str(png), "PNG", width, height)
    finally:
        src_slide.DisplayMasterShapes = master_shapes
        for shp in hidden:
            shp.Visible = True
    dst_slide.Background.Fill.UserPicture(str(png))


def _fix_text_boxes(src_slide, dst_slide) -> None:
    """Undo unwanted line wraps caused by slide-size scaling.

    On resize PowerPoint scales box width and font size but not the inner margins,
    so the usable text width shrinks more than the text does. Fix in two steps:
    1) scale margins by the same ratio; 2) if a box still has more lines than the
    source, turn word wrap off so it stays on the original line count.
    """
    ratio = dst_slide.Parent.PageSetup.SlideWidth / src_slide.Parent.PageSetup.SlideWidth
    resized = abs(ratio - 1) > 0.001
    if not resized:
        return

    for j in range(1, min(src_slide.Shapes.Count, dst_slide.Shapes.Count) + 1):
        s_shp, d_shp = src_slide.Shapes(j), dst_slide.Shapes(j)
        if not (s_shp.HasTextFrame and d_shp.HasTextFrame and d_shp.TextFrame.HasText):
            continue
        tf = d_shp.TextFrame
        src_tf = s_shp.TextFrame
        tf.MarginLeft = src_tf.MarginLeft * ratio
        tf.MarginRight = src_tf.MarginRight * ratio
        tf.MarginTop = src_tf.MarginTop * ratio
        tf.MarginBottom = src_tf.MarginBottom * ratio
        if tf.WordWrap and tf.TextRange.Lines().Count > src_tf.TextRange.Lines().Count:
            tf.WordWrap = False


def merge(base: Path, sources: list[Path], output: Path | None = None, log=print) -> None:
    """Keep only slide 1 of base, append each source whole, keeping source formatting.

    output=None: overwrite base in place (name unchanged; a backup `<name>.bak.pptx`
    is written first and deleted automatically if Save succeeds).
    output given: save the result as a new file.
    """
    import shutil

    import win32com.client  # imported lazily so the rest is testable without pywin32

    in_place = output is None
    backup: Path | None = None
    if in_place:
        backup = base.with_name(f"{base.stem}.bak{base.suffix}")
        shutil.copy2(base, backup)
        log(f"백업 생성: {backup.name}")

    log(f"베이스 열기: {base.name}")
    app = win32com.client.Dispatch("PowerPoint.Application")
    base_pres = app.Presentations.Open(str(base.resolve()), WithWindow=False)
    saved = False
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp = Path(tmpdir)
        try:
            # Delete from the end so indexes stay valid
            for i in range(base_pres.Slides.Count, 1, -1):
                base_pres.Slides(i).Delete()
            log("베이스: 1번 슬라이드만 남김")

            for n, src_path in enumerate(sources):
                log(f"[{n + 1}/{len(sources)}] 붙이는 중: {src_path.name}")
                start = base_pres.Slides.Count
                base_pres.Slides.InsertFromFile(str(src_path.resolve()), start)
                end = base_pres.Slides.Count
                log(f"    슬라이드 {end - start}장 추가")

                src = app.Presentations.Open(
                    str(src_path.resolve()), ReadOnly=True, WithWindow=False
                )
                try:
                    # Each source slide may use a different master: clone per slide's own design
                    cloned = {}  # source design index -> cloned design in base
                    for k in range(1, src.Slides.Count + 1):
                        target = start + k  # inserted slide number in base
                        if target > end:
                            break
                        src_slide = src.Slides(k)
                        idx = src_slide.Design.Index
                        if idx not in cloned:
                            cloned[idx] = base_pres.Designs.Clone(src_slide.Design)
                        dst_slide = base_pres.Slides(target)
                        dst_slide.Design = cloned[idx]
                        # Design assignment resets slide-level backgrounds -> restore them
                        _copy_slide_background(src_slide, dst_slide, tmp, f"{n}_{k}")
                        _fix_text_boxes(src_slide, dst_slide)
                finally:
                    src.Close()

            log("저장 중...")
            if in_place:
                base_pres.Save()
                saved = True
                log(f"저장 완료: {base}")
            else:
                base_pres.SaveAs(str(output.resolve()))
                saved = True
                log(f"저장 완료: {output}")
        finally:
            base_pres.Close()
            if in_place and backup is not None:
                if saved and backup.exists():
                    backup.unlink()
                    log(f"백업 자동 삭제: {backup.name}")
                elif not saved and backup.exists():
                    log(f"오류로 백업 유지: {backup.name}")
