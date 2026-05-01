    def crear_honorario_esperado(self):
        columnas_base = [
        "intermediario",
        "codigo_asesor",
        "prima_recaudada",
        "total_honorario",
        "honorario_positivo",
        "honorario_negativo",
        "iva",
        "rte_iva",
        "rte_fte",
        "rte_ica",
        "total",
        "categoria",
        "fecha_inicio_corte",
        "fecha_fin_corte",
        ]

        columnas_valor = [
        "prima_recaudada",
        "total_honorario",
        "honorario_positivo",
        "honorario_negativo",
        "iva",
        "rte_iva",
        "rte_fte",
        "rte_ica",
        "total",
        ]

        def calcular_fecha_pago(fecha_fin_corte):
            if pd.isna(fecha_fin_corte):
                return pd.NaT

            anio = fecha_fin_corte.year
            mes = fecha_fin_corte.month
            dia_fin = fecha_fin_corte.day

            if dia_fin <= 15:
                dia_pago = 15
            else:
                ultimo_dia_mes = calendar.monthrange(anio, mes)[1]
                dia_pago = min(30, ultimo_dia_mes)

            return pd.Timestamp(year=anio, month=mes, day=dia_pago)

        ruta_carpeta_entrada = self.ruta_carpeta_principal_Honorarios_esperado


        ruta_entrada = ruta_carpeta_entrada / "2026.xlsx"
        
        ruta_salida_carpeta = self.ruta_carpeta_output_Honorario_esperado

        ruta_salida_archivo = ruta_salida_carpeta / "Honorario esperado.xlsx"

        if not ruta_carpeta_entrada.exists():
            ruta_carpeta_entrada.mkdir(parents=True, exist_ok=True)

        if not ruta_salida_carpeta.exists():
                ruta_salida_carpeta.mkdir(parents=True, exist_ok=True)

        if not ruta_entrada.exists():
            columnas_vacias = ["promotora", "codigo_asesor", "categoria", "fecha_inicio_corte", "fecha_fin_corte", "fecha_pago", "tipo", "valor"]
            pd.DataFrame(columns=columnas_vacias).to_excel(ruta_salida_archivo, index=False)
            return

        if not ruta_entrada.exists():
            if not ruta_salida_carpeta.exists():
                ruta_salida_carpeta.mkdir(parents=True, exist_ok=True)

            columnas_vacias = [
                "promotora",
                "codigo_asesor",
                "categoria",
                "fecha_inicio_corte",
                "fecha_fin_corte",
                "fecha_pago",
                "tipo",
                "valor",
            ]

            df_vacio = pd.DataFrame(columns=columnas_vacias)
            df_vacio.to_excel(ruta_salida_archivo, index=False)

            if ruta_salida_archivo.exists():
                print(f"✅ No existe el archivo de entrada: {ruta_entrada}. Se creó archivo vacío: {ruta_salida_archivo}")
            else:
                print(f"❌ Se intentó crear archivo vacío en {ruta_salida_archivo}, pero no se encontró después del guardado.")
            return

        if not ruta_salida_carpeta.exists():
            ruta_salida_carpeta.mkdir(parents=True, exist_ok=True)

        df = pd.read_excel(ruta_entrada)
        print(f"✅ Honorario esperado leído: {self.promotora} | Filas originales: {len(df)}")
        columnas_faltantes = [col for col in columnas_base if col not in df.columns]
        if columnas_faltantes:
            raise ValueError(f"Faltan columnas: {columnas_faltantes}")

        df = df[columnas_base].copy()
        df = df.rename(columns={"intermediario": "promotora"})

        df["fecha_inicio_corte"] = pd.to_datetime(df["fecha_inicio_corte"], errors="coerce")
        df["fecha_fin_corte"] = pd.to_datetime(df["fecha_fin_corte"], errors="coerce")

        for col in columnas_valor:
            df[col] = pd.to_numeric(df[col], errors="coerce")

        df["promotora"] = df["promotora"].astype(str).str.strip()
        df["codigo_asesor"] = df["codigo_asesor"].astype(str).str.strip()
        df["categoria"] = df["categoria"].astype(str).str.strip()

        df["fecha_pago"] = df["fecha_fin_corte"].apply(calcular_fecha_pago)

        df_final = df.melt(
        id_vars=[
        "promotora",
        "codigo_asesor",
        "categoria",
        "fecha_inicio_corte",
        "fecha_fin_corte",
        "fecha_pago",
        ],
        value_vars=columnas_valor,
        var_name="tipo",
        value_name="valor",
        )

        df_final = df_final.dropna(
        subset=["fecha_inicio_corte", "fecha_fin_corte", "fecha_pago", "valor"]
        )

        df_final.to_excel(ruta_salida_archivo, index=False)
        print(f"✅ Honorario esperado creado: {self.promotora} | Filas finales: {len(df_final)} | Archivo: {ruta_salida_archivo}")