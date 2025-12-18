from django.shortcuts import render
from django.http import HttpResponse
from io import BytesIO
from playwright.sync_api import sync_playwright, TimeoutError
from bs4 import BeautifulSoup
import pandas as pd
import time
import re
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference

# Lista de categorías (dinámica: usuario elige)
CATEGORIES = [
    {"name": "Carnes", "url": "https://www.pidecolanta.com/carnes"},
    {"name": "Leches Líquidas", "url": "https://www.pidecolanta.com/leches-liquidas"},
    {"name": "Quesos", "url": "https://www.pidecolanta.com/quesos"},
    {"name": "Combos especiales y anchetas navideñas", "url": "https://www.pidecolanta.com/combos-especiales-y-anchetas-navidenas"},
    {"name": "Bebidas no Lácteas", "url": "https://www.pidecolanta.com/bebidas-no-lacteas"},
    {"name": "Concentrados", "url": "https://www.pidecolanta.com/concentrados"},
    {"name": "Carnes Frías", "url": "https://www.pidecolanta.com/carne-fria"},
    {"name": "Energía y Bienestar", "url": "https://www.pidecolanta.com/energia-y-bienestar"},
    {"name": "Cremas y Mantequillas", "url": "https://www.pidecolanta.com/grasas"},
    {"name": "Helado", "url": "https://www.pidecolanta.com/helados"},
    {"name": "Yogur y Yagur", "url": "https://www.pidecolanta.com/leches-cultivadas"},
    {"name": "Postres Lácteos", "url": "https://www.pidecolanta.com/postres-lacteos"},
    {"name": "Postres no Lácteos", "url": "https://www.pidecolanta.com/postres-no-lacteos"},
    {"name": "Leche en Polvo", "url": "https://www.pidecolanta.com/pulverizados"},
    {"name": "Refrescos Lácteos", "url": "https://www.pidecolanta.com/refrescos-lacteos"},
    {"name": "Promos y destacados", "url": "https://www.pidecolanta.com/promos-y-destacados-en-pidecolanta"},
    {"name": "Mercado", "url": "https://www.pidecolanta.com/mercado"},
    {"name": "Rancho y Licores", "url": "https://www.pidecolanta.com/rancho-y-licores"},
    {"name": "Combos Especiales", "url": "https://www.pidecolanta.com/combos-especiales"},
    {"name": "Nuevos productos", "url": "https://www.pidecolanta.com/newproducts"},
]

def scraper_view(request):
    if request.method == 'POST':
        selected_cats = request.POST.getlist('categories')  # Lista de nombres seleccionados
        if not selected_cats:
            return render(request, 'scraper/index.html', {'categories': CATEGORIES, 'error': 'Selecciona al menos una categoría'})
        
        # Filtrar categorías seleccionadas
        selected = [cat for cat in CATEGORIES if cat['name'] in selected_cats]
        
        # Correr scraper
        all_products = run_scraper(selected)
        
        if not all_products:
            return render(request, 'scraper/index.html', {'categories': CATEGORIES, 'error': 'No se extrajeron productos'})
        
        # Generar Excel bonito
        excel_file = generate_excel(all_products)
        
        # Descargar
        response = HttpResponse(excel_file, content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
        response['Content-Disposition'] = 'attachment; filename=productos_colanta.xlsx'
        return response
    
    # GET: Mostrar form
    return render(request, 'scraper/index.html', {'categories': CATEGORIES})

def run_scraper(selected_cats):
    all_products = []
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)  # Cambia a True cuando esté listo
        context = browser.new_context(
            viewport={"width": 1920, "height": 1080},
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/143.0.0.0 Safari/537.36"
        )
        context.add_init_script("Object.defineProperty(navigator, 'webdriver', {get: () => false});")
        
        page = context.new_page()
        
        # Minimiza la ventana para que no moleste
        try:
            page.minimize()
        except:
            pass  # Si falla, continúa

        
        # Aquí solo usamos las categorías seleccionadas
        for cat in selected_cats:
            print(f"\n→ Scraping: {cat['name']} ({cat['url']})")
            
            def load_page(url, wait_for_pager=True):
                try:
                    page.goto(url, wait_until="networkidle", timeout=60000)
                    time.sleep(6)
                    
                    for _ in range(5):
                        page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
                        time.sleep(4)
                    
                    if wait_for_pager:
                        try:
                            page.wait_for_selector(".pager", timeout=15000)
                        except TimeoutError:
                            pass
                    return True
                except TimeoutError:
                    print("   Timeout leve. Continuando...")
                    return True
                except Exception as e:
                    print(f"   Error grave: {e}")
                    return False
            
            # Página 1
            if not load_page(cat['url'], wait_for_pager=True):
                continue
            
            soup = BeautifulSoup(page.content(), 'html.parser')
            
            pager = soup.find(class_=re.compile(r'pager', re.I))
            max_pages = 1
            if pager:
                text = pager.get_text(strip=True)
                match = re.search(r'Página \d+ de (\d+)', text)
                if match:
                    max_pages = int(match.group(1))
                else:
                    links = pager.find_all('a', href=re.compile(r'pagenumber=\d+'))
                    if links:
                        nums = [int(re.search(r'pagenumber=(\d+)', a['href']).group(1)) for a in links]
                        max_pages = max(nums) if nums else 1
            
            print(f"   Total páginas detectadas: {max_pages}")
            
            for pagenum in range(1, max_pages + 1):
                if pagenum > 1:
                    pag_url = f"{cat['url']}?pagenumber={pagenum}&viewmode=grid&orderby=0&pagesize=12"
                    print(f"     → Página {pagenum}/{max_pages}: {pag_url}")
                    load_page(pag_url, wait_for_pager=(pagenum < max_pages))
                
                time.sleep(3)
                
                soup = BeautifulSoup(page.content(), 'html.parser')
                items = soup.find_all('div', class_='item-box')
                print(f"     Encontrados {len(items)} productos en página {pagenum}")
                
                for item in items:
                    details = item.find('div', class_='details')
                    if not details: continue
                    
                    title_tag = details.find('h2', class_='product-title-truncate')
                    if not title_tag: continue
                    a = title_tag.find('a')
                    if not a: continue
                    
                    title = a.get_text(strip=True)
                    link = "https://www.pidecolanta.com" + a['href']
                    
                    old_price = details.find('div', class_='non-discounted-price')
                    old_price = old_price.find('span').get_text(strip=True) if old_price else ""
                    
                    actual_price = details.find('span', class_='price actual-price')
                    actual_price = actual_price.get_text(strip=True).replace("Ahora:", "").strip() if actual_price else ""
                    
                    pum = details.find('div', class_='base-price-pangv')
                    pum = pum.get_text(strip=True) if pum else ""
                    
                    all_products.append({
                        "categoria": cat['name'],
                        "producto": title,
                        "link": link,
                        "precio_antes": old_price,
                        "precio_actual": actual_price,
                        "precio_por_unidad": pum
                    })
                
                time.sleep(5)
            
            time.sleep(8)

        browser.close()  # ← Este close debe estar indentado correctamente (fuera del for cat)
    return all_products

def generate_excel(products):
    # Crear DataFrame con nombres de columnas bonitos
    df = pd.DataFrame(products)
    
    # Renombrar columnas para que queden claras y profesionales
    df = df.rename(columns={
        'categoria': 'Categoría',
        'producto': 'Nombre del Producto',
        'link': 'Enlace al Producto',
        'precio_antes': 'Precio Anterior',
        'precio_actual': 'Precio Actual',
        'precio_por_unidad': 'Precio por Unidad (PUM)'
    })
    
    df = df.sort_values(by=['Categoría', 'Nombre del Producto'])
    
    # Análisis: conteo y promedio
    analysis = df.groupby('Categoría').agg(
        productos=('Nombre del Producto', 'count'),
        precio_promedio_actual=('Precio Actual', lambda x: pd.to_numeric(x.str.replace('$', '').str.replace('.', '').str.replace(',', '.'), errors='coerce').mean()),
        precio_promedio_anterior=('Precio Anterior', lambda x: pd.to_numeric(x.str.replace('$', '').str.replace('.', '').str.replace(',', '.'), errors='coerce').mean())
    ).round(2).reset_index()
    
    analysis = analysis.rename(columns={
        'productos': 'Cantidad de Productos',
        'precio_promedio_actual': 'Precio Promedio Actual ($)',
        'precio_promedio_anterior': 'Precio Promedio Anterior ($)'
    })
    
    # Crear Excel bonito
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='Datos', index=False)
        analysis.to_excel(writer, sheet_name='Análisis', index=False)
        
        wb = writer.book
        ws_data = wb['Datos']
        ws_analysis = wb['Análisis']
        
        # Estilos para hoja "Datos"
        from openpyxl.styles import Font, PatternFill, Alignment
        
        header_fill = PatternFill(start_color="58AB01", end_color="58AB01", fill_type="solid")  # Verde Colanta
        header_font = Font(bold=True, color="FFFFFF")
        
        for cell in ws_data[1]:  # Primera fila (encabezados)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # Ajustar ancho de columnas
        column_widths = {'A': 30, 'B': 60, 'C': 80, 'D': 20, 'E': 20, 'F': 30}
        for col, width in column_widths.items():
            ws_data.column_dimensions[col].width = width
        
        # Filtros automáticos y congelar encabezado
        ws_data.auto_filter.ref = ws_data.dimensions
        ws_data.freeze_panes = 'A2'
        
        # Estilos para hoja "Análisis"
        for cell in ws_analysis[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")
        
        # Gráfica de cantidad por categoría
        from openpyxl.chart import BarChart, Reference
        
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = "Cantidad de Productos por Categoría"
        chart.y_axis.title = 'Número de Productos'
        chart.x_axis.title = 'Categoría'
        
        data = Reference(ws_analysis, min_col=2, min_row=1, max_row=len(analysis)+1, max_col=2)
        cats = Reference(ws_analysis, min_col=1, min_row=2, max_row=len(analysis)+1)
        
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.shape = 4
        ws_analysis.add_chart(chart, "E2")
    
    output.seek(0)
    return output.getvalue()
