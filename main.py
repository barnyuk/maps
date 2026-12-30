import io
from pathlib import Path
from typing import List, Tuple, Optional

import openpyxl
from PIL import Image
from staticmap import StaticMap, CircleMarker
from docx import Document
from docx.shared import Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH


Coord = Tuple[float, float]


class ExcelCoordinateReader:

    def __init__(self, lat_col: int = 3, lon_col: int = 4):
        self.lat_col = lat_col
        self.lon_col = lon_col

    def read(self, file_path: str | Path, sheet_name: Optional[str] = None) -> List[Coord]:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        sheet = wb[sheet_name] if sheet_name else wb.active

        coordinates: List[Coord] = []
        for row in sheet.iter_rows(values_only=True):
            if not row or len(row) <= max(self.lat_col, self.lon_col):
                continue

            raw_lat = row[self.lat_col]
            raw_lon = row[self.lon_col]

            if raw_lat is None or raw_lon is None:
                continue

            try:
                lat = float(str(raw_lat).replace(",", "."))
                lon = float(str(raw_lon).replace(",", "."))
                coordinates.append((lon, lat))
            except ValueError:
                continue

        return coordinates


class MapImageGenerator:

    def __init__(self, width: int = 800, height: int = 600, marker_color: str = "#FF0000", marker_size: int = 6):
        self.width = width
        self.height = height
        self.marker_color = marker_color
        self.marker_size = marker_size

        self._osm_url = "/".join([
            "https:/",
            "tile." + "openstreetmap.de",
            "{z}",
            "{x}",
            "{y}.png",
        ])


        self._esri_url = "/".join([
            "https:/",
            "server." + "arcgisonline.com",
            "ArcGIS",
            "rest",
            "services",
            "World_Street_Map",
            "MapServer",
            "tile",
            "{z}",
            "{y}",
            "{x}",
        ])

    def render(self, coordinates: List[Coord], provider: str = "osm") -> Image.Image:
        if not coordinates:
            raise ValueError("Список координат пуст. Невозможно построить карту.")

        if provider == "osm":
            m = StaticMap(
                self.width,
                self.height,
                url_template=self._osm_url,
            )

            m.user_agent = "Mozilla/5.0 (X11; Linux x86_64) MapReportGenerator/1.0"
        else:
            m = StaticMap(
                self.width,
                self.height,
                url_template=self._esri_url,
            )

        for point in coordinates:
            m.add_marker(CircleMarker(point, self.marker_color, self.marker_size))

        return m.render()


class WordReportBuilder:

    def __init__(self, template_path: Optional[str | Path] = None):
        self.doc = Document(str(template_path)) if template_path else Document()

    def add_map_image(
        self,
        pil_image: Image.Image,
        width_cm: float = 15.0,
        caption: Optional[str] = None
    ) -> None:
        stream = io.BytesIO()
        pil_image.save(stream, format="PNG")
        stream.seek(0)

        img_paragraph = self.doc.add_paragraph()
        img_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = img_paragraph.add_run()
        run.add_picture(stream, width=Cm(width_cm))

        if caption:
            cap_paragraph = self.doc.add_paragraph(caption)
            cap_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

    def save(self, output_path: str | Path) -> None:
        self.doc.save(str(output_path))


class MapReportService:

    def __init__(
        self,
        reader: Optional[ExcelCoordinateReader] = None,
        generator: Optional[MapImageGenerator] = None
    ):
        self.reader = reader or ExcelCoordinateReader()
        self.generator = generator or MapImageGenerator()

    def create_report(
        self,
        excel_path: str | Path,
        output_docx_path: str | Path,
        template_docx_path: Optional[str | Path] = None,
        provider: str = "osm",
        caption: str = "Рисунок 1 — Карта точек маршрута"
    ) -> int:
        coords = self.reader.read(excel_path)
        if not coords:
            raise RuntimeError(f"Не удалось найти валидные координаты в файле {excel_path}")

        try:
            map_img = self.generator.render(coords, provider=provider)
        except Exception:
            if provider == "osm":
                map_img = self.generator.render(coords, provider="esri")
            else:
                raise

        report = WordReportBuilder(template_path=template_docx_path)
        report.add_map_image(map_img, width_cm=15.0, caption=caption)
        report.save(output_docx_path)

        return len(coords)



if __name__ == "__main__":
    service = MapReportService()

    points_count = service.create_report(
        excel_path="/home/barnyuk/maps/Пример.xlsx",
        output_docx_path="protocol_report.docx",
        provider="osm",
        caption="Рисунок 1 — Схема расположения точек замеров"
    )

    print(f"На карту нанесено точек: {points_count}. Документ сохранен.")
