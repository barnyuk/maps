import io
import random
from dataclasses import dataclass
from pathlib import Path
from typing import List, Tuple, Optional, Dict

import openpyxl
from PIL import Image, ImageColor
from staticmap import StaticMap, CircleMarker
from docx import Document
from docx.shared import Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH


# Псевдоним типа для координат: (долгота, широта)
Coord = Tuple[float, float]

# Палитра из 4 базовых цветов
PALETTE_4_COLORS: Dict[int, str] = {
    1: "#FF0000",  # 1 - красный
    2: "#FF8800",  # 2 - оранжевый
    3: "#00AA00",  # 3 - зеленый
    4: "#0066FF",  # 4 - синий
}

MARKER_COLORS: Dict[str, str] = {
    "red": "#FF0000",
    "красный": "#FF0000",
    "orange": "#FF8800",
    "оранжевый": "#FF8800",
    "green": "#00AA00",
    "зеленый": "#00AA00",
    "зелёный": "#00AA00",
    "blue": "#0066FF",
    "синий": "#0066FF",
}


@dataclass
class MapPoint:
    """Модель точки на карте с координатами и цветом."""
    lon: float
    lat: float
    color: Optional[str] = None

    @property
    def coord(self) -> Coord:
        return (self.lon, self.lat)


class ExcelCoordinateReader:
    """Отвечает за извлечение координат из Excel-файлов (.xlsx)."""

    def __init__(self, lat_col: int = 3, lon_col: int = 4):
        """
        :param lat_col: Индекс столбца широты (с 0). По умолчанию 3 (столбец D).
        :param lon_col: Индекс столбца долготы (с 0). По умолчанию 4 (столбец E).
        """
        self.lat_col = lat_col
        self.lon_col = lon_col

    def read(self, file_path: str | Path, sheet_name: Optional[str] = None) -> List[MapPoint]:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        sheet = wb[sheet_name] if sheet_name else wb.active

        points: List[MapPoint] = []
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
                points.append(MapPoint(lon=lon, lat=lat))
            except ValueError:
                continue

        return points


class MapImageGenerator:
    """Отвечает за отрисовку статической карты с улицами по списку точек."""

    def __init__(self, width: int = 800, height: int = 600, marker_color: str = "#FF0000", marker_size: int = 6):
        self.width = width
        self.height = height
        self.default_marker_color = marker_color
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

    def _resolve_color(self, point_color: Optional[str], fallback_color: Optional[str] = None) -> str:
        """Возвращает валидный HEX-цвет для маркера."""
        fallback = MARKER_COLORS.get((fallback_color or "").lower().strip(), self.default_marker_color)
        if not point_color:
            return fallback

        clean = point_color.lower().strip()
        if clean in MARKER_COLORS:
            return MARKER_COLORS[clean]

        try:
            ImageColor.getrgb(clean)
            return clean
        except ValueError:
            return fallback

    def render(
        self,
        points: List[MapPoint],
        provider: str = "osm",
        default_color: Optional[str] = None,
        random_colors: bool = True
    ) -> Image.Image:
        if not points:
            raise ValueError("Список точек пуст. Невозможно построить карту.")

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

        palette_values = list(PALETTE_4_COLORS.values())

        for pt in points:
            if random_colors and not pt.color:
                # Случайный выбор одного из 4 цветов (1-красный, 2-оранжевый, 3-зеленый, 4-синий)
                final_color = random.choice(palette_values)
            else:
                final_color = self._resolve_color(pt.color, fallback_color=default_color)

            m.add_marker(CircleMarker(pt.coord, final_color, self.marker_size))

        return m.render()


class WordReportBuilder:
    """Отвечает за создание или дополнение Word-документа и вставку PIL-изображений."""

    def __init__(self, template_path: Optional[str | Path] = None):
        self.doc = Document(str(template_path)) if template_path else Document()

    def add_map_image(
        self,
        pil_image: Image.Image,
        width_cm: float = 10.0,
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
    """Фасад, объединяющий чтение данных, генерацию карты и сборку отчета."""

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
        caption: str = "Рисунок 1 — Карта точек маршрута",
        image_width_cm: float = 10.0,
        default_marker_color: str = "red",
        random_colors: bool = True
    ) -> int:
        # 1. Получаем координаты точек
        points = self.reader.read(excel_path)
        if not points:
            raise RuntimeError(f"Не удалось найти валидные координаты в файле {excel_path}")

        # 2. Генерируем картинку
        try:
            map_img = self.generator.render(
                points,
                provider=provider,
                default_color=default_marker_color,
                random_colors=random_colors
            )
        except Exception:
            if provider == "osm":
                map_img = self.generator.render(
                    points,
                    provider="esri",
                    default_color=default_marker_color,
                    random_colors=random_colors
                )
            else:
                raise

        # 3. Вставляем в Word и сохраняем
        report = WordReportBuilder(template_path=template_docx_path)
        report.add_map_image(map_img, width_cm=image_width_cm, caption=caption)
        report.save(output_docx_path)

        return len(points)


# --- Пример использования ---
if __name__ == "__main__":
    reader = ExcelCoordinateReader(lat_col=3, lon_col=4)
    service = MapReportService(reader=reader)

    points_count = service.create_report(
        excel_path="/home/barnyuk/maps/Пример.xlsx",
        output_docx_path="protocol_report.docx",
        provider="osm",
        caption="Рисунок 1 — Схема расположения точек замеров",
        image_width_cm=10.0,
        random_colors=True  # True — случайный цвет из 4 для каждой точки; False — один цвет для всех
    )

    print(f"Готово! На карту нанесено точек: {points_count}. Документ сохранен.")

