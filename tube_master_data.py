# Client tube master — OD (mm): (ID, Area mm2, Weight kg/m, Rate Factor)
TUBE_MASTER_DATA: dict[int, tuple[float, float, float, float]] = {
    40: (34, 348.54, 0.94, 2.67),
    50: (44, 442.74, 1.20, 3.65),
    60: (54, 536.94, 1.45, 1.11),
    70: (64, 631.14, 1.70, 2.98),
    80: (74, 725.34, 1.96, 2.98),
    90: (84, 819.54, 2.21, 2.98),
    100: (94, 913.74, 2.47, 2.98),
    110: (104, 1007.94, 2.72, 2.98),
    120: (114, 1102.14, 2.98, 2.98),
    130: (124, 1196.34, 3.23, 2.98),
    142: (136, 1309.38, 3.54, 2.98),
    155: (148, 1664.99, 4.50, 2.98),
    169: (162, 1818.85, 4.91, 2.98),
    183: (176, 1972.71, 5.33, 2.93),
    198: (190, 2436.64, 6.58, 2.93),
    214: (206, 2637.60, 7.12, 2.93),
    230: (222, 2838.56, 7.66, 2.93),
    246: (238, 3039.52, 8.21, 1.49),
    262: (254, 3240.48, 8.75, 1.80),
}

# Standard telescopic progression (all client tube ODs in order)
TUBE_PROGRESSION = sorted(TUBE_MASTER_DATA.keys())

# Material rate Rs/kg derived from rate factor (configurable in master)
MATERIAL_RATE_PER_KG = 100.0
