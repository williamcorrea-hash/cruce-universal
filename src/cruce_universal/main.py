import argparse
import os
import re
from pathlib import Path

import pandas as pd
from thefuzz import fuzz, process


def crear_plantilla(ruta: str) -> None:
    ruta_path = Path(ruta)
    ruta_path.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(ruta_path, engine="openpyxl") as writer:
        pd.DataFrame({
            "Pestaña / Tema": [
                "1. Origen", "2. Catalogo", "3. Reglas", "4. Mandatorios",
                "5. Lista_negra", "6. Config", "Tip Regex (4 números)",
                "Tip Regex (Letras + Números)",
            ],
            "¿Para qué sirve y cómo se usa?": [
                "Pega aquí los textos sucios que quieres cruzar. El script llenará las columnas de resultados automáticamente.",
                "Pega aquí tu lista maestra de opciones correctas y limpias (tu catálogo oficial).",
                "Escribe palabras que estorban y quieres borrar antes de cruzar (ej. SUCURSAL, FARMACIA, DE CV).",
                "Cruces directos. Si dice X, crúzalo siempre con Y al 100% de seguridad.",
                "Cruces prohibidos. Evita que X se cruce por error con Y.",
                "Ajusta el umbral de acierto y la fórmula Regex para extraer códigos de las sucursales.",
                "Si el código de tienda tiene 4 números, ve a Config y usa el Regex: (\\d{4})",
                "Si el código empieza con MX y tiene 3 números, ve a Config y usa el Regex: (MX\\d{3})",
            ],
        }).to_excel(writer, sheet_name="Instrucciones", index=False)

        pd.DataFrame({
            "Texto_Origen": ["FARMACIA BENAVIDES HOMERO", "EJEMPLO NO CRUZABLE", "BENAVIDES BARRAGAN 2"],
            "Match_Catalogo": ["", "", ""],
            "Similitud_%": ["", "", ""],
            "Tipo_de_Cruce": ["", "", ""],
        }).to_excel(writer, sheet_name="Origen", index=False)

        pd.DataFrame({"Texto_Catalogo": ["SUCURSAL HOMERO N001", "SUCURSAL BARRAGAN OFICIAL"]}).to_excel(
            writer, sheet_name="Catalogo", index=False
        )
        pd.DataFrame({
            "Palabra_o_Frase": ["FARMACIAS", "FARMACIA", "BENAVIDES", "SUC.", "SUCURSAL", "S A B DE C V"],
            "Reemplazar_Por": ["", "", "", "", "", ""],
        }).to_excel(writer, sheet_name="Reglas", index=False)
        pd.DataFrame({"From": ["BENAVIDES BARRAGAN 2"], "To": ["SUCURSAL BARRAGAN OFICIAL"]}).to_excel(
            writer, sheet_name="Mandatorios", index=False
        )
        pd.DataFrame({"From": ["EJEMPLO NO CRUZABLE"], "To": ["SUCURSAL HOMERO N001"]}).to_excel(
            writer, sheet_name="Lista_negra", index=False
        )
        pd.DataFrame({"Parametro": ["Umbral_Fuzzy", "Regex_Extraer_Codigo"], "Valor": [40, r"([A-Za-z]\d{3})"]}).to_excel(
            writer, sheet_name="Config", index=False
        )


def cargar_configuracion(df_config: pd.DataFrame):
    config_dict = dict(zip(df_config["Parametro"], df_config["Valor"]))
    umbral = int(config_dict.get("Umbral_Fuzzy", 40))
    regex_codigo_str = str(config_dict.get("Regex_Extraer_Codigo", ""))
    regex_codigo = re.compile(regex_codigo_str) if regex_codigo_str and regex_codigo_str != "nan" else None
    return umbral, regex_codigo


def ejecutar_cruce(ruta_excel: str, salida: str | None = None) -> Path:
    ruta_excel_path = Path(ruta_excel)
    if not ruta_excel_path.exists():
        crear_plantilla(str(ruta_excel_path))
        print(f"Plantilla creada en: {ruta_excel_path}")
        print("Llénala con tus datos y vuelve a ejecutar el comando.")
        return ruta_excel_path

    xls = pd.ExcelFile(ruta_excel_path)
    df_origen = pd.read_excel(xls, sheet_name="Origen")
    df_catalogo = pd.read_excel(xls, sheet_name="Catalogo")
    df_reglas = pd.read_excel(xls, sheet_name="Reglas")
    df_mandatorios = pd.read_excel(xls, sheet_name="Mandatorios")
    df_lista_negra = pd.read_excel(xls, sheet_name="Lista_negra")
    df_config = pd.read_excel(xls, sheet_name="Config")

    umbral, regex_codigo = cargar_configuracion(df_config)

    def extraer_codigo(texto):
        if not regex_codigo or pd.isna(texto):
            return None
        match = regex_codigo.search(str(texto))
        return match.group(1).upper() if match else None

    reglas_limpieza = []
    for _, row in df_reglas.iterrows():
        if "Palabra_o_Frase" in df_reglas.columns and pd.notna(row.get("Palabra_o_Frase")):
            palabra_normal = str(row["Palabra_o_Frase"]).strip()
            reemplazo = str(row["Reemplazar_Por"]) if pd.notna(row.get("Reemplazar_Por")) else ""
            patron_seguro = r"(?<!\w)" + re.escape(palabra_normal) + r"(?!\w)"
            reglas_limpieza.append((patron_seguro, reemplazo))
        elif "Buscar_Regex" in df_reglas.columns and pd.notna(row.get("Buscar_Regex")):
            patron = str(row["Buscar_Regex"])
            reemplazo = str(row["Reemplazar_Por"]) if pd.notna(row.get("Reemplazar_Por")) else ""
            reglas_limpieza.append((patron, reemplazo))

    def limpiar_texto(texto):
        if pd.isna(texto):
            return ""
        texto = str(texto).upper()
        if regex_codigo:
            texto = regex_codigo.sub("", texto)
        for patron, reemplazo in reglas_limpieza:
            texto = re.sub(patron, reemplazo, texto, flags=re.IGNORECASE)
        texto = re.sub(r"[^A-Z0-9\sÁÉÍÓÚÑ]", " ", texto)
        texto = re.sub(r"\s+", " ", texto).strip()
        return texto

    mandatorios_dict = {
        str(row["From"]).strip().upper(): str(row["To"]).strip()
        for _, row in df_mandatorios.iterrows()
        if pd.notna(row.get("From")) and pd.notna(row.get("To"))
    }
    lista_negra_set = {
        (str(row["From"]).strip().upper(), str(row["To"]).strip().upper())
        for _, row in df_lista_negra.iterrows()
        if pd.notna(row.get("From")) and pd.notna(row.get("To"))
    }

    df_catalogo["Codigo_Extracted"] = df_catalogo["Texto_Catalogo"].apply(extraer_codigo)
    df_catalogo["Nombre_Limpio"] = df_catalogo["Texto_Catalogo"].apply(limpiar_texto)
    dict_codigos_cat = dict(zip(df_catalogo["Codigo_Extracted"], df_catalogo["Texto_Catalogo"]))
    dict_codigos_cat.pop(None, None)

    resultados, scores, tipos = [], [], []

    for _, row in df_origen.iterrows():
        texto_origen = row.get("Texto_Origen")
        if pd.isna(texto_origen):
            resultados.append(""); scores.append(""); tipos.append("")
            continue

        f_check = str(texto_origen).strip().upper()
        match_final, score_final, tipo_cruce = None, "", ""

        if f_check in mandatorios_dict:
            match_final, score_final, tipo_cruce = mandatorios_dict[f_check], 100, "MANDATORIO"
        else:
            codigo_origen = extraer_codigo(texto_origen)
            texto_limpio_origen = limpiar_texto(texto_origen)

            if codigo_origen and codigo_origen in dict_codigos_cat:
                candidato_codigo = dict_codigos_cat[codigo_origen]
                if (f_check, str(candidato_codigo).strip().upper()) not in lista_negra_set:
                    match_final, score_final, tipo_cruce = candidato_codigo, 100, "POR CÓDIGO"

            if not match_final and texto_limpio_origen:
                mejores_matches = process.extract(
                    query=texto_limpio_origen,
                    choices=df_catalogo["Nombre_Limpio"].tolist(),
                    scorer=fuzz.token_set_ratio,
                    limit=5,
                )
                for texto_candidato, score_candidato in mejores_matches:
                    if score_candidato < umbral:
                        break
                    fila_match = df_catalogo[df_catalogo["Nombre_Limpio"] == texto_candidato].iloc[0]
                    sucursal_candidata = fila_match["Texto_Catalogo"]
                    if (f_check, str(sucursal_candidata).strip().upper()) not in lista_negra_set:
                        match_final, score_final, tipo_cruce = sucursal_candidata, score_candidato, "FUZZY MATCH"
                        break

        resultados.append(match_final or "")
        scores.append(score_final if match_final else "")
        tipos.append(tipo_cruce if match_final else "")

    df_origen["Match_Catalogo"] = resultados
    df_origen["Similitud_%"] = scores
    df_origen["Tipo_de_Cruce"] = tipos

    salida_path = Path(salida) if salida else ruta_excel_path.with_name(ruta_excel_path.stem + "_resultado.xlsx")
    with pd.ExcelWriter(salida_path, engine="openpyxl") as writer:
        pd.read_excel(xls, sheet_name="Instrucciones").to_excel(writer, sheet_name="Instrucciones", index=False)
        df_origen.to_excel(writer, sheet_name="Origen", index=False)
        df_catalogo[["Texto_Catalogo"]].to_excel(writer, sheet_name="Catalogo", index=False)
        df_reglas.to_excel(writer, sheet_name="Reglas", index=False)
        df_mandatorios.to_excel(writer, sheet_name="Mandatorios", index=False)
        df_lista_negra.to_excel(writer, sheet_name="Lista_negra", index=False)
        df_config.to_excel(writer, sheet_name="Config", index=False)

    print(f"Cruce completado. Archivo generado: {salida_path}")
    return salida_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Cruce universal de textos contra catálogo usando reglas, códigos y fuzzy matching.")
    parser.add_argument("--excel", default=os.getenv("CRUCE_EXCEL", "Cruce_Universal.xlsx"), help="Ruta del archivo Excel maestro.")
    parser.add_argument("--salida", default=None, help="Ruta opcional del archivo de resultados.")
    args = parser.parse_args()
    ejecutar_cruce(args.excel, args.salida)


if __name__ == "__main__":
    main()
