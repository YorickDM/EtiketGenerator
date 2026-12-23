import streamlit as st
import re
from io import BytesIO
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import csv


def parse_ranges(range_str):
    parts = re.split(r",\s*", range_str)
    result = []
    for part in parts:
        if "-" in part:
            try:
                start, end = map(int, part.split("-"))
                result.extend([n for n in range(start, end + 1) if n > 0])
            except ValueError:
                pass
        else:
            try:
                n = int(part)
                if n > 0:
                    result.append(n)
            except ValueError:
                pass
    return result


def set_cell_spacing(paragraph, afstand_voor=None):
    p = paragraph._element
    pPr = p.get_or_add_pPr()

    spacing = OxmlElement('w:spacing')
    spacing.set(qn('w:before'), str(afstand_voor) if afstand_voor is not None else "0")
    spacing.set(qn('w:after'), "0")
    spacing.set(qn('w:line'), "240")
    spacing.set(qn('w:lineRule'), "auto")
    pPr.append(spacing)

    ind = OxmlElement('w:ind')
    ind.set(qn('w:left'), "0")
    ind.set(qn('w:firstLine'), "0")
    pPr.append(ind)


def create_docx_table(labels):
    doc = Document()
    section = doc.sections[0]
    section.page_width = Inches(8.27)
    section.page_height = Inches(11.69)
    section.top_margin = Inches(0.08)
    section.bottom_margin = Inches(0)
    section.left_margin = Inches(0.39)
    section.right_margin = Inches(0.39)

    def add_label_table(label_block):
        table = doc.add_table(rows=9, cols=3)
        tbl = table._tbl
        tblPr = tbl.tblPr
        tblCellMar = OxmlElement('w:tblCellMar')
        for side in ['left', 'right']:
            mar = OxmlElement(f'w:{side}')
            mar.set(qn('w:w'), '15')
            mar.set(qn('w:type'), 'dxa')
            tblCellMar.append(mar)
        for side in ['top', 'bottom']:
            mar = OxmlElement(f'w:{side}')
            mar.set(qn('w:w'), '0')
            mar.set(qn('w:type'), 'dxa')
            tblCellMar.append(mar)
        tblPr.append(tblCellMar)

        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False

        widths = [Inches(2.4805), Inches(2.4805), Inches(2.4805)]
        for row in table.rows:
            row.height = Inches(1.26)
            row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
            for i, cell in enumerate(row.cells):
                cell.width = widths[i]
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                if cell.paragraphs:
                    p = cell.paragraphs[0]._element
                    p.getparent().remove(p)

        idx = 0
        for row in table.rows:
            for cell in row.cells:
                if idx < len(label_block):
                    content = label_block[idx]
                    for i, line in enumerate(content):
                        if line.strip():
                            para = cell.add_paragraph()
                            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            run = para.add_run(line)
                            run.font.name = 'Arial'
                            run.font.size = Pt(10)

                            # Vette regels:
                            is_toegangsnummer = i == 1
                            is_inventarisregel = "Inventaris" in line or i == len(content) - 1

                            if is_toegangsnummer or is_inventarisregel:
                                run.bold = True
                                run.font.size = Pt(12)

                            para.paragraph_format.space_after = Pt(0)
                            para.paragraph_format.line_spacing_rule = 1
                            spacing_before = 226 if i == 0 else None
                            set_cell_spacing(para, afstand_voor=spacing_before)
                    idx += 1

    for i in range(0, len(labels), 27):
        label_block = labels[i:i + 27]
        add_label_table(label_block)
        if i + 27 < len(labels):
            doc.add_page_break()

    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer


def split_title(titel, max_len=35):
    words = titel.split()
    lines = []
    current_line = ""
    for word in words:
        if len(current_line + " " + word) < max_len:
            current_line = (current_line + " " + word).strip()
        else:
            lines.append(current_line)
            current_line = word
    if current_line:
        lines.append(current_line)
    return lines[:2]  # maximaal 2 regels


def generate_box_labels(titel, nummer, groepen):
    labels = []
    for groep in groepen:
        if not groep.strip():
            continue
        gesplitste_titel = split_title(titel)
        labels.append([
            "Stadsarchief Amsterdam",
            f"{nummer}",
            *gesplitste_titel,
            groep.strip()
        ])
    return create_docx_table(labels)


def load_toegangstitels(csv_path="ToegangenLijst.csv"):
    mapping = {}
    try:
        with open(csv_path, newline='', encoding='utf-8-sig') as f:
            reader = csv.DictReader(f)
            for row in reader:
                nummer = row.get("toegangsnummer")
                titel = row.get("titel")
                if nummer and titel:
                    mapping[nummer.strip()] = titel.strip()
    except Exception as e:
        print("CSV leesfout:", e)
    return mapping


TOEGANGSTITELS = load_toegangstitels()


def toon_voettekst():
    # Alleen vaste HTML gebruiken. De klikken blijven in de browser.
    st.html("""
        <style>
          #etiket-auteur {
            border: 0; padding: 0; background: none; font: inherit; color: inherit;
            cursor: pointer; user-select: none; touch-action: manipulation;
          }
          #etiket-vondst {
            position: fixed; bottom: 1.5rem; left: 50%; transform: translateX(-50%);
            z-index: 9999; pointer-events: none; width: max-content;
            max-width: 90vw; padding: .8rem 1.2rem; border-radius: .6rem;
            white-space: pre-line; color: #fff9e9; background: #193a36; box-shadow: 0 4px 20px #0003;
          }
          #etiket-vondst:empty { display: none; }
          .etiket-confetti {
            position: fixed; top: -14px; width: 7px; height: 12px;
            z-index: 9998; pointer-events: none;
          }
        </style>
        <h5>Made by <button id="etiket-auteur" type="button">Yorick de Man</button> V0.5</h5>
        <div id="etiket-vondst" role="status"></div>
        <script>
        (() => {
          const footer = document.currentScript.parentElement;
          const naam = footer.querySelector("#etiket-auteur");
          const melding = footer.querySelector("#etiket-vondst");
          let klikken = 0, timer;
          naam.onclick = () => {
            if (++klikken < 5) return;
            klikken = 0;
            melding.textContent = "📦 Doos 5 geopend!\\nHier liggen de vrije uurtjes van Yorick.";
            clearTimeout(timer);
            timer = setTimeout(() => melding.replaceChildren(), 5000);

            if (matchMedia("(prefers-reduced-motion: reduce)").matches) return;
            const kleuren = ["#ff595e", "#ffca3a", "#18b693", "#448aff", "#ab77ed"];
            for (let i = 0; i < 80; i++) {
              const stukje = document.createElement("span");
              stukje.className = "etiket-confetti";
              stukje.style.left = Math.random() * 100 + "vw";
              stukje.style.background = kleuren[i % kleuren.length];
              document.body.append(stukje);
              const drift = Math.random() * 180 - 90;
              const val = stukje.animate([
                { transform: "translate(0, 0) rotate(0)" },
                { transform: `translate(${drift}px, 110vh) rotate(720deg)` }
              ], { duration: 1600 + Math.random() * 1300, delay: Math.random() * 500 });
              val.onfinish = () => stukje.remove();
            }
          };
        })();
        </script>
    """, unsafe_allow_javascript=True)
    st.caption("Met plezier gemaakt in de vrije uurtjes.")


def main():
    st.title("📋 Stadsarchief Label Generator")

    option = st.radio("Wat wil je doen?", [
        "📁 Omslagetiketten maken",
        "📦 Doosetiketten maken"
    ])

    if option == "📁 Omslagetiketten maken":
        multi_ui = st.toggle("Meerdere toegangen toevoegen?", value=False)

        if not multi_ui:
            if 'vorige_enkel_toegang' not in st.session_state:
                st.session_state['vorige_enkel_toegang'] = ''
            if 'invoer_enkel' not in st.session_state:
                st.session_state['invoer_enkel'] = ''

            toegangsnummer = st.text_input("Toegangsnummer", "")
            if toegangsnummer != st.session_state['vorige_enkel_toegang']:
                st.session_state['invoer_enkel'] = ''

            titel_default = TOEGANGSTITELS.get(toegangsnummer.strip(), "")
            titel = st.text_input("Archiefnaam", titel_default)

            # ✅ Min inventarisnummer is nu 1 (en defaults zijn geldig)
            van = st.number_input("Inventarisnummer vanaf", min_value=1, value=1)
            tot = st.number_input("Inventarisnummer t/m", min_value=1, value=1)

            # ✅ Voorkom lege ranges / rare input
            if tot < van:
                st.warning("⚠️ 'Inventarisnummer t/m' moet groter dan of gelijk zijn aan 'vanaf'.")
                st.stop()

            a_nummers_input = st.text_input("A-nummers (optioneel, bijv. 68A, 99B)", "")

            inventarisnummers = [str(n) for n in range(int(van), int(tot) + 1)]
            if a_nummers_input.strip():
                extra = [x.strip() for x in a_nummers_input.split(',') if x.strip()]
                inventarisnummers.extend(extra)

            if st.button("🎫 Genereer etiketten (.docx)"):
                labels = []
                for num in inventarisnummers:
                    gesplitste_titel = split_title(titel)
                    labels.append([
                        "Stadsarchief Amsterdam",
                        f"{toegangsnummer}",
                        *gesplitste_titel,
                        f"{str(num)}"
                    ])

                docx_file = create_docx_table(labels)
                st.download_button(
                    "⬇️ Download als DOCX",
                    docx_file,
                    file_name="omslagetiketten" + toegangsnummer + ".docx"
                )

            st.session_state['vorige_enkel_toegang'] = toegangsnummer

        else:
            st.subheader("Meerdere toegangen invoeren")

            if "omslagen" not in st.session_state:
                st.session_state["omslagen"] = []

            if "prev_omslag_toegang" not in st.session_state:
                st.session_state["prev_omslag_toegang"] = ""

            toegang_nmr = st.text_input("Toegangsnummer", "")

            # ✅ Reset defaults naar geldige waarden (>= 1)
            if toegang_nmr != st.session_state["prev_omslag_toegang"]:
                st.session_state["van_multi"] = 1
                st.session_state["tot_multi"] = 1
                st.session_state["a_multi"] = ""
                st.session_state["prev_omslag_toegang"] = toegang_nmr

            toegang_titel_default = TOEGANGSTITELS.get(toegang_nmr.strip(), "")

            with st.form("omslag_form"):
                toegang_titel = st.text_input("Archiefnaam", toegang_titel_default)

                # ✅ Clamp oude session_state waarden (als er nog 0 in zit van eerdere sessie)
                van_default = max(1, int(st.session_state.get("van_multi", 1)))
                tot_default = max(1, int(st.session_state.get("tot_multi", 1)))

                van = st.number_input(
                    "Inventarisnummer vanaf",
                    min_value=1,
                    value=van_default,
                    key="van_multi"
                )
                tot = st.number_input(
                    "Inventarisnummer t/m",
                    min_value=1,
                    value=tot_default,
                    key="tot_multi"
                )

                # ✅ Voorkom lege ranges / rare input
                if tot < van:
                    st.warning("⚠️ 'Inventarisnummer t/m' moet groter dan of gelijk zijn aan 'vanaf'.")
                    st.stop()

                a_nummers_input = st.text_input(
                    "A-nummers (optioneel, bijv. 68A, 99B)",
                    value=st.session_state.get("a_multi", ""),
                    key="a_multi"
                )

                toevoegen = st.form_submit_button("➕ Voeg toe aan lijst")

                if toevoegen and toegang_nmr:
                    nummers = [str(n) for n in range(int(van), int(tot) + 1)]
                    if a_nummers_input.strip():
                        extra = [x.strip() for x in a_nummers_input.split(',') if x.strip()]
                        nummers.extend(extra)

                    st.session_state["omslagen"].append({
                        "toegangsnummer": toegang_nmr,
                        "titel": toegang_titel,
                        "nummers": nummers
                    })

            if st.session_state["omslagen"]:
                st.write("### Toegevoegde etiketten")
                for i, omslag in enumerate(st.session_state["omslagen"]):
                    st.write(f"{i + 1}. {omslag['toegangsnummer']} - {omslag['titel']}: {', '.join(omslag['nummers'])}")

                if st.button("🎫 Genereer alle etiketten (.docx)"):
                    labels = []
                    for omslag in st.session_state["omslagen"]:
                        for num in omslag["nummers"]:
                            labels.append([
                                "Stadsarchief Amsterdam",
                                omslag["toegangsnummer"],
                                omslag["titel"],
                                str(num)
                            ])
                    docx_file = create_docx_table(labels)
                    st.download_button("⬇️ Download als DOCX", docx_file, file_name="omslagetiketten_meerdere.docx")

                if st.button("🗑️ Verwijder alles"):
                    st.session_state["omslagen"] = []

    elif option == "📦 Doosetiketten maken":
        multi_ui = st.toggle("Meerdere toegangen toevoegen?", value=False)

        if not multi_ui:
            if 'vorige_toegang' not in st.session_state:
                st.session_state['vorige_toegang'] = ''
            if 'invoer_veld' not in st.session_state:
                st.session_state['invoer_veld'] = ''

            ToegangsNmr = st.text_input("Toegangsnummer", "")
            if ToegangsNmr != st.session_state['vorige_toegang']:
                st.session_state['invoer_veld'] = ''

            naam_default = TOEGANGSTITELS.get(ToegangsNmr.strip(), "")
            naam = st.text_input("Archiefnaam", naam_default)

            invoer = st.text_area(
                "Inventarisnummers (Scheid etiketten met een nieuwe regel, gebruik ',' voor losse nummers en '-' voor reeksen)",
                value=st.session_state.get('invoer_veld', ""),
                key="invoer_veld"
            )

            if st.button("📦 Genereer doosetiketten (.docx)"):
                groups = [grp.strip() for grp in invoer.strip().split("\n") if grp.strip()]
                if not groups:
                    st.warning("⚠️ Vul minstens één inventarisgroep in.")
                else:
                    docx_file = generate_box_labels(naam, ToegangsNmr, groups)
                    st.download_button("⬇️ Download als DOCX", docx_file, file_name="doosetiketten" + ToegangsNmr + ".docx")

            st.session_state['vorige_toegang'] = ToegangsNmr

        else:
            st.subheader("Meerdere toegangen invoeren")

            if 'toegangen' not in st.session_state:
                st.session_state['toegangen'] = []

            if "prev_toegang_nmr" not in st.session_state:
                st.session_state["prev_toegang_nmr"] = ""

            toegang_nmr = st.text_input("Toegangsnummer", "")

            if toegang_nmr != st.session_state["prev_toegang_nmr"]:
                st.session_state["invoer_multi"] = ""
                st.session_state["prev_toegang_nmr"] = toegang_nmr

            toegang_titel_default = TOEGANGSTITELS.get(toegang_nmr.strip(), "")

            with st.form(key="doosetiket_form"):
                toegang_titel = st.text_input("Archiefnaam", toegang_titel_default)

                invoer = st.text_area(
                    "Inventarisnummers (Scheid etiketten met een nieuwe regel, gebruik ',' voor losse nummers en '-' voor reeksen)",
                    value=st.session_state.get("invoer_multi", ""),
                    key="invoer_multi"
                )

                toevoegen = st.form_submit_button("➕ Voeg toe aan lijst")

                if toevoegen and toegang_nmr and invoer:
                    groups = [grp.strip() for grp in invoer.strip().split("\n") if grp.strip()]
                    st.session_state["toegangen"].append((toegang_titel, toegang_nmr, groups))
                    del st.session_state["invoer_multi"]
                    st.rerun()

            if st.session_state['toegangen']:
                col1, col2 = st.columns(2)
                with col1:
                    if st.button("🗑️ Lijst leegmaken"):
                        st.session_state['toegangen'] = []
                        st.rerun()
                with col2:
                    if st.button("📦 Genereer gecombineerde doosetiketten (.docx)"):
                        alle_labels = []
                        for titel, nummer, groepen in st.session_state['toegangen']:
                            for groep in groepen:
                                label = [
                                    "Stadsarchief Amsterdam",
                                    f"{nummer}".strip(),
                                    f"{titel}".strip(),
                                    f"{groep.strip()}"
                                ]
                                alle_labels.append(label)

                        docx_file = create_docx_table(alle_labels)
                        st.download_button("⬇️ Download gecombineerde DOCX", docx_file, file_name="doosetiketten_gecombineerd.docx")

                st.markdown("### Toegevoegde etiketten")
                for i, (titel, nummer, groepen) in enumerate(st.session_state['toegangen']):
                    st.markdown(f"**{nummer} - {titel}**")
                    st.markdown("<ul>" + "".join([f"<li>{g}</li>" for g in groepen]) + "</ul>", unsafe_allow_html=True)

    toon_voettekst()


if __name__ == "__main__":
    main()
