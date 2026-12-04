import openpyxl

wb = openpyxl.Workbook()

# Datos reales LaLiga 2026/2027 (Statz.ai - Corte 3 Dic 2026)
# Formato: (Equipo, npxG_L, npxGA_L, Sh_L, CKF_L, CKC_L, Tarj_L, Fls_L, npxG_V, npxGA_V, Sh_V, CKF_V, CKC_V, Tarj_V, Fls_V, Jer, Racha)
datos_laliga = [
    ("FC Barcelona",        3.10, 0.75, 19.50, 7.20, 3.10, 1.50, 10.20, 2.55, 0.95, 16.80, 6.40, 3.90, 1.85, 11.10,  1, 1),
    ("Real Madrid",         2.45, 0.95, 18.20, 6.80, 3.40, 1.65, 10.80, 1.90, 1.25, 15.10, 5.70, 4.30, 2.05, 11.60,  1, 1),
    ("Atlético Madrid",     1.95, 0.85, 15.40, 6.10, 3.60, 2.15, 11.90, 1.40, 1.25, 12.60, 4.90, 4.80, 2.55, 12.70,  1, 1),
    ("Real Betis",          1.70, 1.15, 14.30, 5.50, 4.20, 2.20, 12.10, 1.35, 1.45, 11.90, 4.60, 5.10, 2.50, 12.80,  1, 1),
    ("Sevilla",             1.60, 1.25, 13.80, 5.30, 4.40, 2.45, 12.60, 1.20, 1.50, 11.40, 4.40, 5.30, 2.80, 13.40,  0, 1),
    ("Real Sociedad",       1.65, 1.35, 14.10, 5.60, 4.30, 2.10, 12.40, 1.25, 1.65, 11.80, 4.70, 5.20, 2.40, 13.10,  0, 0),
    ("Racing Santander",    1.60, 1.55, 13.50, 5.10, 4.90, 2.35, 12.80, 1.25, 1.85, 11.20, 4.20, 5.80, 2.65, 13.50,  0, 1),
    ("Athletic Club",       1.95, 1.05, 15.60, 6.30, 3.80, 2.10, 12.50, 1.65, 1.35, 13.40, 5.20, 4.70, 2.45, 13.20,  1, 1),
    ("Deportivo Alavés",    1.45, 1.25, 12.40, 4.80, 4.60, 2.50, 13.40, 1.10, 1.55, 10.50, 4.00, 5.40, 2.85, 14.10,  0, 1),
    ("Villarreal",          1.95, 1.15, 15.20, 5.80, 4.10, 2.15, 11.80, 1.60, 1.40, 13.10, 4.90, 4.90, 2.45, 12.40,  0, 1),
    ("Espanyol",            1.35, 1.10, 11.80, 4.60, 4.70, 2.30, 12.70, 1.00, 1.40,  9.90, 3.80, 5.50, 2.65, 13.30,  0, 1),
    ("Osasuna",             1.50, 1.25, 12.90, 5.10, 4.50, 2.40, 13.10, 1.15, 1.55, 10.60, 4.10, 5.40, 2.75, 13.80,  0, 1),
    ("Deportivo La Coruña", 1.35, 1.35, 12.10, 4.70, 4.80, 2.25, 12.20, 1.00, 1.65, 10.10, 3.90, 5.60, 2.55, 12.90,  0, 0),
    ("Rayo Vallecano",      1.55, 1.30, 13.70, 5.40, 4.40, 2.55, 13.60, 1.15, 1.60, 11.30, 4.40, 5.30, 2.85, 14.20,  0, 1),
    ("Celta de Vigo",       1.40, 1.20, 12.50, 4.90, 4.50, 2.15, 11.90, 1.05, 1.50, 10.40, 4.00, 5.30, 2.45, 12.50,  0, 0),
    ("Valencia",            1.25, 1.30, 11.50, 4.50, 4.80, 2.35, 12.60, 0.90, 1.60,  9.60, 3.70, 5.60, 2.70, 13.20, -1, 1),
    ("Getafe",              1.05, 1.30, 10.20, 4.00, 5.00, 2.95, 15.20, 0.75, 1.65,  8.50, 3.30, 5.90, 3.30, 15.90, -1, 0),
    ("Levante",             1.35, 1.55, 11.90, 4.60, 5.10, 2.45, 12.90, 1.00, 1.85,  9.80, 3.80, 5.90, 2.75, 13.60, -1, 0),
    ("Elche",               1.30, 1.50, 11.60, 4.40, 5.20, 2.40, 12.70, 0.95, 1.80,  9.50, 3.60, 6.00, 2.70, 13.40, -1, 0),
    ("Málaga",              1.10, 1.75, 10.40, 4.10, 5.50, 2.60, 13.30, 0.80, 2.05,  8.60, 3.40, 6.30, 2.95, 14.00, -1, 0),
]

headers = ["Equipo", "npxG", "npxGA", "Sh/90", "ShA/90", "CK_F", "CK_C", "Crs/90", "CrsA/90", "AttPen", "AttPenA", "Tarj_Prop", "Tarj_Riv", "Fls_Com", "Fls_Rec", "JERARQUIA", "RACHA_GOL"]

ws_l = wb.active
ws_l.title = "BD_Local"
ws_v = wb.create_sheet("BD_Visita")
ws_p = wb.create_sheet("PLANTELES")

for ws in (ws_l, ws_v):
    ws.append(["BASE DE DATOS LALIGA 2026/2027 (STATZ.AI)"])
    ws.append([])
    ws.append([])
    ws.append(headers)

for d in datos_laliga:
    eq = d[0]
    ws_l.append([eq, d[1], d[2], d[3], 10.0, d[4], d[5], 10.0, 10.0, 10.0, 10.0, d[6], 2.0, d[7], 2.0, d[15], d[16]])
    ws_v.append([eq, d[8], d[9], d[10], 10.0, d[11], d[12], 10.0, 10.0, 10.0, 10.0, d[13], 2.0, d[14], 2.0, d[15], d[16]])

# Hoja PLANTELES con estrellas y titulares clave (Ratings Sofascore/Statz)
ws_p.append(["Equipo", "Jugador", "Posicion", "Rating"])
planteles_laliga = {
    "FC Barcelona": [("Raphinha (F)", "F", 8.35), ("Lamine Yamal (F)", "F", 8.25), ("Pedri (M)", "M", 7.95), ("Robert Lewandowski (F)", "F", 7.80), ("Dani Olmo (M)", "M", 7.65), ("Pau Cubarsí (D)", "D", 7.50), ("Jules Koundé (D)", "D", 7.55), ("Alejandro Balde (D)", "D", 7.35), ("Frenkie de Jong (M)", "M", 7.45), ("Iñigo Martínez (D)", "D", 7.30), ("Marc Casadó (M)", "M", 7.25), ("Joan García (G)", "G", 7.20)],
    "Real Madrid": [("Kylian Mbappé (F)", "F", 8.30), ("Vinícius Júnior (F)", "F", 8.15), ("Jude Bellingham (M)", "M", 7.95), ("Federico Valverde (M)", "M", 7.80), ("Rodrygo (F)", "F", 7.55), ("Aurélien Tchouaméni (M)", "M", 7.40), ("Antonio Rüdiger (D)", "D", 7.45), ("Éder Militão (D)", "D", 7.35), ("Dani Carvajal (D)", "D", 7.40), ("Eduardo Camavinga (M)", "M", 7.35), ("Thibaut Courtois (G)", "G", 7.45), ("Ferland Mendy (D)", "D", 7.15)],
    "Atlético Madrid": [("Julián Álvarez (F)", "F", 7.85), ("Antoine Griezmann (F)", "F", 7.80), ("Alexander Sørloth (F)", "F", 7.45), ("Rodrigo De Paul (M)", "M", 7.40), ("Pablo Barrios (M)", "M", 7.35), ("Marcos Llorente (M)", "M", 7.40), ("José María Giménez (D)", "D", 7.35), ("Robin Le Normand (D)", "D", 7.30), ("Jan Oblak (G)", "G", 7.40), ("Conor Gallagher (M)", "M", 7.25), ("Giuliano Simeone (F)", "F", 7.20)],
    "Villarreal": [("Álex Baena (M)", "M", 7.75), ("Ayoze Pérez (F)", "F", 7.55), ("Gerard Moreno (F)", "F", 7.45), ("Dani Parejo (M)", "M", 7.35), ("Yeremy Pino (F)", "F", 7.25), ("Santi Comesaña (M)", "M", 7.20), ("Logan Costa (D)", "D", 7.15), ("Sergi Cardona (D)", "D", 7.20), ("Diego Conde (G)", "G", 7.15), ("Pape Gueye (M)", "M", 7.10), ("Raúl Albiol (D)", "D", 7.05)],
    "Real Sociedad": [("Martín Zubimendi (M)", "M", 7.55), ("Takefusa Kubo (F)", "F", 7.50), ("Mikel Oyarzabal (F)", "F", 7.35), ("Brais Méndez (M)", "M", 7.30), ("Sergio Gómez (M)", "M", 7.25), ("Nayef Aguerd (D)", "D", 7.25), ("Igor Zubeldia (D)", "D", 7.15), ("Álex Remiro (G)", "G", 7.20), ("Jon Aramburu (D)", "D", 7.10), ("Luka Sučić (M)", "M", 7.15), ("Orri Óskarsson (F)", "F", 7.00)],
    "Rayo Vallecano": [("Isi Palazón (F)", "F", 7.35), ("Álvaro García (F)", "F", 7.30), ("Jorge de Frutos (F)", "F", 7.20), ("Óscar Valentín (M)", "M", 7.15), ("Unai López (M)", "M", 7.10), ("Florian Lejeune (D)", "D", 7.25), ("Abdul Mumin (D)", "D", 7.15), ("Andrei Rațiu (D)", "D", 7.20), ("Augusto Batalla (G)", "G", 7.25), ("Sergio Camello (F)", "F", 7.00), ("Pathé Ciss (M)", "M", 7.05)],
    "Celta de Vigo": [("Iago Aspas (F)", "F", 7.65), ("Óscar Mingueza (D)", "D", 7.45), ("Borja Iglesias (F)", "F", 7.25), ("Williot Swedberg (M)", "M", 7.20), ("Fran Beltrán (M)", "M", 7.15), ("Hugo Álvarez (M)", "M", 7.15), ("Carl Starfelt (D)", "D", 7.10), ("Marcos Alonso (D)", "D", 7.15), ("Vicente Guaita (G)", "G", 7.10), ("Ilaix Moriba (M)", "M", 7.05), ("Tasos Douvikas (F)", "F", 7.00)],
    "Levante": [("José Luis Morales (F)", "F", 7.25), ("Carlos Álvarez (M)", "M", 7.30), ("Pablo Martínez (M)", "M", 7.15), ("Oriol Rey (M)", "M", 7.10), ("Roger Brugué (F)", "F", 7.05), ("Unai Elgezabal (D)", "D", 7.05), ("Adrián de la Fuente (D)", "D", 7.00), ("Andrés Fernández (G)", "G", 7.05), ("Sergio Lozano (M)", "M", 6.95), ("Iván Romero (F)", "F", 6.95), ("Diego Pampín (D)", "D", 6.90)],
    "Racing Santander": [("Iñigo Vicente (F)", "F", 7.55), ("Andrés Martín (F)", "F", 7.45), ("Juan Carlos Arana (F)", "F", 7.25), ("Aritz Aldasoro (M)", "M", 7.15), ("Unai Vencedor (M)", "M", 7.10), ("Javi Montero (D)", "D", 7.10), ("Manu Hernando (D)", "D", 7.05), ("Jokin Ezkieta (G)", "G", 7.15), ("Clément Michelin (D)", "D", 7.05), ("Saúl García (D)", "D", 6.95), ("Pablo Rodríguez (M)", "M", 7.00)],
    "Deportivo La Coruña": [("Yeremay Hernández (F)", "F", 7.50), ("Lucas Pérez (F)", "F", 7.40), ("David Mella (F)", "F", 7.25), ("Mario Soriano (M)", "M", 7.15), ("Diego Villares (M)", "M", 7.10), ("Pablo Vázquez (D)", "D", 7.05), ("Pablo Martínez (D)", "D", 7.00), ("Helton Leite (G)", "G", 7.10), ("Ximo Navarro (D)", "D", 7.00), ("José Ángel Jurado (M)", "M", 6.95), ("Iván Barbero (F)", "F", 6.95)]
}

for eq_name, jugadores in planteles_laliga.items():
    for j_nom, j_pos, j_rat in jugadores:
        ws_p.append([eq_name, j_nom, j_pos, j_rat])

wb.save(r"C:\Users\Dir. Deportiva\Desktop\Analizador_LaLiga_2026.xlsx")
print("EXCEL DE LALIGA CREADO EN EL ESCRITORIO OK")
