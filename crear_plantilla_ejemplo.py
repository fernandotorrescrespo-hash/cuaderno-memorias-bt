"""Genera plantillas/memoria_ejemplo.docx, una plantilla mínima y genérica
para probar el cuaderno sin datos de ninguna empresa ni proyecto real.

Cada ingeniería debe sustituirla por su propia memoria tipo, manteniendo
los marcadores {{...}} que figuran en preguntas.json.
"""
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

OUT = Path(__file__).resolve().parent / "plantillas" / "memoria_ejemplo.docx"


def main() -> None:
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(9)

    def p(text: str) -> None:
        par = doc.add_paragraph(text)
        par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    def h(text: str) -> None:
        par = doc.add_paragraph()
        par.add_run(text).bold = True

    h("{{TÍTULO DEL PROYECTO}}")
    p("Expediente: {{Nº EXPEDIENTE}}")
    h("1. TITULAR")
    p("Titular: {{TITULAR}}. CIF: {{CIF TITULAR}}. Domicilio: {{DOMICILIO TITULAR}}, "
      "{{POBLACIÓN TITULAR}} ({{PROVINCIA TITULAR}}), CP {{CP TITULAR}}.")
    h("2. EMPLAZAMIENTO")
    p("La instalación se ubica en {{DIRECCION OBRA}}, {{MUNICIPIO OBRA}} ({{PROVINCIA OBRA}}), CP {{CP OBRA}}.")
    h("3. OBJETO")
    p("{{OBJETO DEL PROYECTO}}")
    h("4. ANTECEDENTES")
    p("{{PENDIENTE DE DEFINICIÓN ANTECEDENTES / MOTIVACION}}")
    h("5. SUMINISTRO")
    p("Compañía suministradora: {{COMPAÑÍA SUMINISTRADORA}}. Tipo de suministro: {{Tipo de Suministro MT/BT}}.")
    p("{{ORIGEN INSTALACION MT/BT}}")
    p("Sección de la derivación individual: {{Sección DI}}.")
    h("6. RED DE TIERRAS (ITC-BT-18 e ITC-BT-24)")
    p("Se dispone un conductor de cobre desnudo de {{Metros cable cu}} m y {{Nº de picas}} picas. "
      "Para una resistividad del terreno de 150 Ω·m:")
    p("Rcable = 2 x (150/L)")
    p("∑ 1/Rpica = n x (1/75)")
    p("(1/Rt) = (1/Rpicas) + (1/Rcable)")
    p("Puesto que el diferencial de mayor sensibilidad es de {{IΔ máx CGBT}} A, se obtiene una tensión de contacto de:")
    p("V = I · R =")
    p("Valor, que es inferior a los 24V.")
    doc.save(OUT)
    print(f"Plantilla creada: {OUT}")


if __name__ == "__main__":
    main()
