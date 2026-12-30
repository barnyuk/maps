import pandas as pd
import numpy as np

inp = "Пример.xlsx"
out = "Пример_grid50.xlsx"

df = pd.read_excel(inp, sheet_name="Лист1")

lat_col = "Y"
lon_col = "X"

lat = df[lat_col].astype(float)
lon = df[lon_col].astype(float)

min_lat = lat.min()
min_lon = lon.min()

step_m = 10000
m_per_deg_lat = 111320.0

# Чтобы размер ячейки по долготе был не больше 50 м,
# используем минимальную широту — там м/градус по долготе максимальный.
m_per_deg_lon = 111320.0 * np.cos(np.deg2rad(min_lat))

dlat = step_m / m_per_deg_lat
dlon = step_m / m_per_deg_lon

row = np.floor((lat - min_lat) / dlat).astype("Int64")
col = np.floor((lon - min_lon) / dlon).astype("Int64")

df["cell_row"] = row + 1
df["cell_col"] = col + 1
df["cell_id"] = df["cell_row"].astype(str) + "_" + df["cell_col"].astype(str)

df["cell_center_Y"] = min_lat + (row + 0.5) * dlat
df["cell_center_X"] = min_lon + (col + 0.5) * dlon
df["cell_size_m"] = step_m

df.to_excel(out, index=False)
print("Сохранено:", out)