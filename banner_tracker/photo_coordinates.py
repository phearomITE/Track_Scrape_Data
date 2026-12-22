"""Read printed decimal-degree GPS watermarks locally using Windows OCR."""
import io
import re

from PIL import Image, ImageOps

PAIR = re.compile(r"(?<!\d)(\d{1,2}\.\d{4,8})\s*[°ºo?P]?\s*N\s*[,;\s]+(\d{2,3}\.\d{4,8})\s*[°ºo?P]?\s*E\b", re.I)


async def photo_coordinates(data, resolver):
    from winsdk.windows.globalization import Language
    from winsdk.windows.graphics.imaging import BitmapDecoder
    from winsdk.windows.media.ocr import OcrEngine
    from winsdk.windows.storage.streams import DataWriter, InMemoryRandomAccessStream

    engine = OcrEngine.try_create_from_language(Language("en-US")) or OcrEngine.try_create_from_user_profile_languages()
    if engine is None:
        raise RuntimeError("Install a Windows OCR language pack to read coordinate watermarks.")
    with Image.open(io.BytesIO(data)) as source:
        image = ImageOps.exif_transpose(source).convert("RGB")
    w, h = image.size
    for crop in [image.crop((0, int(h * .62), w, h)), image]:
        scale = min(3, OcrEngine.max_image_dimension / max(crop.size))
        resized = crop.resize(tuple(max(1, round(d * scale)) for d in crop.size), Image.Resampling.LANCZOS)
        buf = io.BytesIO()
        resized.save(buf, format="PNG")
        stream = InMemoryRandomAccessStream()
        writer = DataWriter(stream)
        writer.write_bytes(buf.getvalue())
        await writer.store_async()
        writer.detach_stream()
        stream.seek(0)
        decoder = await BitmapDecoder.create_async(stream)
        bitmap = await decoder.get_software_bitmap_async()
        result = await engine.recognize_async(bitmap)
        # OCR may return the latitude and longitude as separate visual lines;
        # search the complete recognized text so the pair can cross line breaks.
        recognized = " ".join(line.text for line in result.lines)
        match = PAIR.search(recognized)
        if match:
            pair = tuple(map(float, match.groups()))
            if resolver.resolve(*pair):
                return pair
    return None


