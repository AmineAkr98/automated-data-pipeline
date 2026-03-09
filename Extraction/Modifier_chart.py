import json
import sys
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.dml.color import RGBColor
import win32com.client
import os
from lxml import etree
def set_chart_percentage_format(chart):
    try:
        chart_xml = chart._chartSpace
        CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
        q = "{" + CHART_NS + "}"

        
        for dPt in chart_xml.findall('.//' + q + 'dPt'):
            numFmt = dPt.find(q + 'numFmt')
            if numFmt is not None:
                numFmt.getparent().remove(numFmt)

        
        for ax in chart_xml.findall('.//' + q + 'valAx'):
            numFmt = ax.find(q + 'numFmt')
            if numFmt is None:
                numFmt = etree.SubElement(ax, q + 'numFmt')
            numFmt.set('formatCode', '0.0%')
            numFmt.set('sourceLinked', '0')

        
        for plot in chart.plots:
            for series in plot.series:
                ser_xml = series._ser
                dLbls = ser_xml.find('.//' + q + 'dLbls')
                if dLbls is not None:
                    numFmt = dLbls.find(q + 'numFmt')
                    if numFmt is None:
                        numFmt = etree.SubElement(dLbls, q + 'numFmt')
                    numFmt.set('formatCode', '0.0%')
                    numFmt.set('sourceLinked', '0')

    except Exception as e:
        print("Erreur lors de l'application du format % :", e)



if len(sys.argv) != 3:
    print("Usage: python Modifier_chart.py <pptx_path> <json_path>")
    sys.exit(1)

pptx_path = sys.argv[1]
json_path = sys.argv[2]

def update_chart_and_text_from_json(pptx_path, json_path):
    print(" Démarrage du script...")

    try:
        prs = Presentation(pptx_path)
        print(f" PowerPoint chargé : {pptx_path}")
    except Exception as e:
        print(f" Erreur lors du chargement PowerPoint : {e}")
        return

    try:
        with open(json_path, "r", encoding="utf-8") as f:
            data = json.load(f)
            print(" Données JSON chargées :", data)
    except Exception as e:
        print(f" Erreur lors du chargement JSON : {e}")
        return

    nom_graphe = data.get("nom_graphe", "").lower()
    categories = data.get("categories", [])
    series = data.get("series", [])
    texte_analyse = data.get("texte_analyse", "")
    titre = data.get("titre", "") 
    grand = data.get("grand", "") 
    grand1 = data.get("grand_titre_prefixe", "")
    variation_list = data.get("variation", [])
    total_list = data.get("total", [])

    graph_found = False
    analyse_found = False
    variation_found = False
    total_found = False
    graphs_percentage = ["pib", "chomage", "inflation"]

    for slide_index, slide in enumerate(prs.slides, start=1):
        print(f" Slide {slide_index}")

        for shape in slide.shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.CHART and nom_graphe in shape.name.lower():
                print(f" Graphique trouvé : {shape.name}")
                chart = shape.chart
                chart_data = CategoryChartData()
                chart_data.categories = categories
                for serie in series:
                    name = serie.get("name", "")
                    raw_values = serie.get("values", [])
                    cleaned_values = []

                    for val in raw_values:
                        if isinstance(val, str) and "%" in val:
                            try:
                                val_num = float(val.replace("%", "").replace(",", ".")) / 100
                                cleaned_values.append(round(val_num, 4)) 
                            except:
                                cleaned_values.append(0.0)
                        else:
                            try:
                                cleaned_values.append(round(float(val), 4))
                            except:
                                cleaned_values.append(0.0)

                    chart_data.add_series(name, cleaned_values)

                chart.replace_data(chart_data)
                if nom_graphe in graphs_percentage:
                    print(" Application du format % au graphique...")
                    for plot in chart.plots:
                        for series in plot.series:
                            series.has_data_labels = True
                            series.data_labels.show_value = True
                    set_chart_percentage_format(chart)
                graph_found = True

        for shape in slide.shapes:
            if shape.has_text_frame and f"analyse_{nom_graphe}" in shape.name.lower():
                print(f" Zone d'analyse trouvée : {shape.name}")
                lignes = [l.strip() for l in texte_analyse.split("\n") if l.strip()]
                shape.text_frame.clear()  

                for i, ligne in enumerate(lignes):
                    if i == 0:
                        p = shape.text_frame.paragraphs[0]  
                    else:
                        p = shape.text_frame.add_paragraph() 

                    p.text = f"• {ligne}"
                    p.font.size = Pt(8.5)
                    p.font.name = "Trebuchet MS"

                    try:
                        p._element.set('spell', '0')
                        p._element.set('grammar', '0')
                    except Exception:
                        pass

                analyse_found = True


                try:
                    p._element.set('spell', '0')
                    p._element.set('grammar', '0')
                    print(" Correction automatique désactivée pour cette zone")
                except Exception as e:
                    print(f" Impossible de désactiver la correction automatique : {e}")
                
                analyse_found = True



        for shape in slide.shapes:
            if shape.has_text_frame and f"titre_{nom_graphe}" == shape.name.lower():
                print(f" Zone sous-titre trouvée : {shape.name}")
                shape.text_frame.clear()
                p = shape.text_frame.paragraphs[0]
                p.text = titre  
                p.font.size = Pt(11)  
                p.font.name = "Trebuchet MS"
                p.font.color.rgb = RGBColor(0, 102, 204)
                try:
                    p._element.set('spell', '0')
                    p._element.set('grammar', '0')
                    print(" Correction automatique désactivée pour le sous-titre")
                except Exception as e:
                    print(f" Impossible de désactiver la correction automatique : {e}")
                    
        for shape in slide.shapes:
            if shape.has_text_frame and f"grand_{nom_graphe}" == shape.name.lower():
                print(f" Zone sous-titre trouvée : {shape.name}")
                shape.text_frame.clear()

                
                p = shape.text_frame.paragraphs[0]

                
                prefixe = grand1
                run_prefix = p.add_run()
                run_prefix.text = prefixe
                run_prefix.font.size = Pt(15)
                run_prefix.font.name = "Trebuchet MS"
                run_prefix.font.color.rgb = RGBColor(0, 112, 192)   

                
                run_main = p.add_run()
                run_main.text = grand   
                run_main.font.size = Pt(15)
                run_main.font.name = "Trebuchet MS"
                run_main.font.color.rgb = RGBColor(128, 128, 128)   

                
                try:
                    p._element.set('spell', '0')
                    p._element.set('grammar', '0')
                except:
                    pass

        for var in variation_list:
            cat_key = var.get("categorie", "").replace(" ", "_").lower()
            texte = var.get("texte", "")
            forme_name = f"variation_{nom_graphe}_{cat_key}"

            for shape in slide.shapes:
                if shape.has_text_frame and shape.name.lower() == forme_name:
                    print(f" Zone variation trouvée : {shape.name}")
                    shape.text_frame.clear()
                    p = shape.text_frame.paragraphs[0]
                    run = p.add_run()
                    run.text = texte
                    run.font.size = Pt(7.8)
                    run.font.name = "Trebuchet MS"
                    run.font.color.rgb = RGBColor(0, 0, 0)
                    run.font.bold = True
                    variation_found = True


        for var in total_list:
            cat_key = var.get("categorie", "").replace(" ", "_").lower()
            texte = var.get("texte", "")
            forme_name = f"total_{nom_graphe}_{cat_key}"

            for shape in slide.shapes:
                if shape.has_text_frame and shape.name.lower() == forme_name:
                    print(f" Zone total trouvée : {shape.name}")
                    shape.text_frame.clear()
                    p = shape.text_frame.paragraphs[0]
                    run = p.add_run()
                    run.text = texte
                    run.font.size = Pt(7.8)
                    run.font.name = "Trebuchet MS"
                    run.font.color.rgb = RGBColor(0, 0, 0)
                    run.font.bold = True
                    total_found = True

    if not graph_found:
        print(f" Aucune forme de graphique contenant '{nom_graphe}' n'a été trouvée.")
    if not analyse_found:
        print(f" Aucune zone de texte contenant 'analyse_{nom_graphe}' n'a été trouvée.")
    if not variation_found:
        print(f" Aucune zone de texte contenant 'variation_{nom_graphe}_...' n'a été trouvée.")
    if not total_found:
        print(f" Aucune zone de texte contenant 'total_{nom_graphe}_...' n'a été trouvée.")

    try:
        prs.save(pptx_path)
        print(f" PowerPoint sauvegardé dans : {pptx_path}")
    except Exception as e:
        print(f" Erreur lors de la sauvegarde : {e}")

def close_open_pptx(pptx_path):
    ppt_app = win32com.client.Dispatch("PowerPoint.Application")
    ppt_app.Visible = True
    pptx_path_abs = os.path.abspath(pptx_path)
    for pres in ppt_app.Presentations:
        if os.path.abspath(pres.FullName) == pptx_path_abs:
            print(f"Le fichier {pptx_path} est déjà ouvert dans PowerPoint. Sauvegarde et fermeture en cours...")
            pres.Save()  
            pres.Close()  
            print("Fichier fermé. Le script peut maintenant le modifier.")
            break

if __name__ == "__main__":
    close_open_pptx(pptx_path)
    update_chart_and_text_from_json(pptx_path, json_path)
