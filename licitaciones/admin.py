import csv
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from django import forms
from django.urls import path
from django.contrib import admin
from django.http import HttpResponse
from django.utils.html import format_html
from import_export.admin import ImportExportModelAdmin
from import_export import resources, fields
from import_export.widgets import ForeignKeyWidget, DateWidget
from django.contrib import messages
from django.shortcuts import redirect, render
from django.core.mail import send_mail
from django.conf import settings
from django.utils import timezone
from django.utils.safestring import mark_safe
from .models import ConfiguracionEmail
from django.core.mail import get_connection
from django.core.mail import EmailMultiAlternatives
from .models import EscanerKardex
from django.http import HttpResponseRedirect
from django.urls import reverse
from .models import HistorialPrecio
from django.template.loader import render_to_string
from django.utils.html import strip_tags
from decimal import Decimal
from datetime import date
import re

from .models import (
    OrdenCompra, PartidaCompra, Inventario, DocumentoOrdenCompra,
    CatalogoMedicamento, EstatusProcedimiento, Empresa, SocioComercial,
    Licitacion, PartidaRequerimiento, RegistroUbicacion, Contrato,
    FianzaContrato, ClaveContrato, OrdenSuministro, RemisionEntrega,
    EntradaAlmacen, Almacen, TraspasoIntercompany, PartidaOrden,
    Cotizacion, PartidaCotizacion, PedidoDirecto, DEPENDENCIAS_MAESTRAS, PerfilEquipo
)

@admin.action(description='📥 Descargar seleccionados a Excel (CSV)')
def exportar_a_csv(modeladmin, request, queryset):
    response = HttpResponse(content_type='text/csv')
    response['Content-Disposition'] = 'attachment; filename="reporte_erp.csv"'
    response.write(u'\ufeff'.encode('utf8'))
    writer = csv.writer(response)
    campos = [field.name for field in modeladmin.model._meta.fields]
    writer.writerow(campos)
    for objeto in queryset:
        writer.writerow([getattr(objeto, campo) for campo in campos])
    return response

# ==========================================
# ⚙️ FUNCIÓN AUXILIAR: AUTO-AJUSTE DE EXCEL
# ==========================================
def ajustar_columnas_excel(ws):
    from openpyxl.utils import get_column_letter
    for col in ws.columns:
        max_length = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                if cell.value: max_length = max(max_length, len(str(cell.value)))
            except: pass
        ws.column_dimensions[col_letter].width = min(max_length + 2, 55) # Ajuste con tope

# ==========================================
# 📊 MOTOR UNIFICADO 1: ANÁLISIS COMERCIAL (SÁBANA GENERAL)
# ==========================================
@admin.action(description='📊 Descargar Análisis Comercial (Sábana General)')
def exportar_analisis_unificado(modeladmin, request, queryset):
    from .models import CatalogoMedicamento, HistorialPrecio
    from django.db.models import Min
    response = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    es_individual = queryset.count() == 1
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sábana General"

    font_cabecera = Font(bold=True, color="000000")
    fill_cabecera = PatternFill("solid", fgColor="D9D9D9")
    fill_datos_grales = PatternFill("solid", fgColor="EFEFEF")
    alineacion_centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
    alineacion_izq = Alignment(horizontal="left", vertical="center", wrap_text=True)
    borde_delgado = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    formato_moneda = '"$"#,##0.00'

    if es_individual:
        obj = queryset.first()
        es_licitacion = hasattr(obj, 'num_procedimiento')
        
        folio = getattr(obj, 'num_procedimiento', getattr(obj, 'folio', 'S/D'))
        empresa = obj.empresa.nombre if getattr(obj, 'empresa', None) else 'S/D'
        cliente = obj.get_dependencia_display() if es_licitacion else (obj.razon_social or "S/D")
        
        f_pub = obj.fecha_publicacion.strftime('%d/%m/%Y %H:%M') if es_licitacion and getattr(obj, 'fecha_publicacion', None) else 'N/A'
        f_ape = obj.fecha_apertura.strftime('%d/%m/%Y %H:%M') if getattr(obj, 'fecha_apertura', None) else 'N/A'
        f_jun = obj.fecha_junta.strftime('%d/%m/%Y %H:%M') if es_licitacion and getattr(obj, 'fecha_junta', None) else 'N/A'
        f_fal = obj.fecha_fallo.strftime('%d/%m/%Y %H:%M') if es_licitacion and getattr(obj, 'fecha_fallo', None) else 'N/A'

        response['Content-Disposition'] = f'attachment; filename="Sabana_General_{folio}.xlsx"'

        # BLOQUE 1: Expediente, Empresa y Dependencia
        ws.append(['', 'NÚMERO DE PROCEDIMIENTO', 'EMPRESA PARTICIPANTE', 'DEPENDENCIA', 'OBSERVACIONES'])
        ws.append(['', folio, empresa, cliente, ''])
        ws.append([])
        
        # BLOQUE 2: Fechas
        ws.append(['', 'FECHA DE PUBLICACIÓN', 'JUNTA DE ACLARACIONES', 'APERTURA DE PROPUESTAS', 'ACTO DE FALLO'])
        ws.append(['', f_pub, f_jun, f_ape, f_fal])
        ws.append([])
        ws.append([])

        # Formato de los Bloques 1 y 2
        for r in [1, 4]:
            for c in [2, 3, 4, 5]:
                celda = ws.cell(row=r, column=c)
                celda.font = font_cabecera
                celda.fill = fill_datos_grales
                celda.alignment = alineacion_centro
                celda.border = borde_delgado
        for r in [2, 5]:
            for c in [2, 3, 4, 5]:
                celda = ws.cell(row=r, column=c)
                celda.alignment = alineacion_centro
                celda.border = borde_delgado
    else:
        response['Content-Disposition'] = 'attachment; filename="Sabana_General_Masiva.xlsx"'

    # ENCABEZADOS TABLA SÁBANA GENERAL
    encabezados = [
        'PARTIDA', 'CLAVE', 'Descripción (completa)', 'denominacion_generica', 'denominacion_distintiva', 
        'Socio Comercial', 'CANTIDAD MÍNIMA', 'CANTIDAD MÁXIMA', 'PRECIO UNITARIO', 'IMPORTE MÁXIMO', 'RESULTADO'
    ]
    ws.append(encabezados)
    fila_encabezados = ws.max_row

    for col_num in range(1, len(encabezados) + 1):
        celda = ws.cell(row=fila_encabezados, column=col_num)
        celda.font = font_cabecera
        celda.fill = fill_cabecera
        celda.alignment = alineacion_centro
        celda.border = borde_delgado

    for obj in queryset:
        es_licitacion = hasattr(obj, 'num_procedimiento')
        partidas = obj.partidas.all() if es_licitacion else obj.partidas_cotizacion.all()
        
        for i, p in enumerate(partidas, 1):
            med_original = p.medicamento
            cant_min = getattr(p, 'cantidad_minima', 0)
            cant_max = getattr(p, 'cantidad_maxima', getattr(p, 'cantidad', 0))
            resultado = getattr(p, 'resultado', 'Pendiente') if es_licitacion else (obj.get_estatus_display() if hasattr(obj, 'get_estatus_display') else 'Pendiente')
            
            # 🧠 IA: Obtenemos el precio histórico más bajo
            precio_hist_min = 0.0
            if med_original:
                min_aggr = HistorialPrecio.objects.filter(medicamento__clave_sector=med_original.clave_sector).aggregate(Min('precio'))
                precio_hist_min = float(min_aggr['precio__min'] or 0.0)

            importe_max_calculado = cant_max * precio_hist_min

            if med_original:
                meds_relacionados = CatalogoMedicamento.objects.filter(clave_sector=med_original.clave_sector)
                if not meds_relacionados.exists(): meds_relacionados = [med_original]
                    
                for med in meds_relacionados:
                    socio = med.socio_contacto.nombre if med.socio_contacto else 'Sin Laboratorio'
                    ws.append([
                        getattr(p, 'numero_partida', i), med.clave_sector, med.descripcion, 
                        med.denominacion_generica, med.denominacion_distintiva or '', 
                        socio, cant_min, cant_max, precio_hist_min, importe_max_calculado, resultado
                    ])
                    r = ws.max_row
                    for c in range(1, len(encabezados) + 1):
                        celda = ws.cell(row=r, column=c)
                        celda.border = borde_delgado
                        celda.alignment = alineacion_centro
                        if c in [9, 10]: celda.number_format = formato_moneda
                        if c in [3, 4, 5]: celda.alignment = alineacion_izq
            else:
                ws.append([
                    getattr(p, 'numero_partida', i), getattr(p, 'clave_historica', 'S/C'), 'Pendiente Registro', 
                    'Pendiente Registro', '', 'Sin Laboratorio', cant_min, cant_max, 
                    0.0, 0.0, resultado
                ])
                r = ws.max_row
                for c in range(1, len(encabezados) + 1):
                    celda = ws.cell(row=r, column=c)
                    celda.border = borde_delgado
                    celda.alignment = alineacion_centro
                    if c in [9, 10]: celda.number_format = formato_moneda
                    if c in [3, 4, 5]: celda.alignment = alineacion_izq

    ajustar_columnas_excel(ws)
    wb.save(response)
    return response

# ==========================================
# 🏭 MOTOR UNIFICADO 2: REPORTE POR SOCIO COMERCIAL (SÁBANA SOCIOS)
# ==========================================
@admin.action(description='🏭 Descargar Reporte Agrupado por Socios (Unificado)')
def exportar_socios_unificado(modeladmin, request, queryset):
    from django.db.models import Min
    from .models import CatalogoMedicamento, Inventario, HistorialPrecio
    response = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    es_individual = queryset.count() == 1
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sábana Socios Comerciales"

    font_cabecera = Font(bold=True, color="000000")
    fill_cabecera = PatternFill("solid", fgColor="D9D9D9")
    fill_datos_grales = PatternFill("solid", fgColor="EFEFEF")
    font_subtotal = Font(bold=True, italic=True)
    fill_subtotal = PatternFill("solid", fgColor="F2F2F2")
    alineacion_centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
    alineacion_izq = Alignment(horizontal="left", vertical="center", wrap_text=True)
    borde_delgado = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    formato_moneda = '"$"#,##0.00'

    if es_individual:
        obj = queryset.first()
        es_licitacion = hasattr(obj, 'num_procedimiento')
        
        folio = getattr(obj, 'num_procedimiento', getattr(obj, 'folio', 'S/D'))
        empresa = obj.empresa.nombre if getattr(obj, 'empresa', None) else 'S/D'
        cliente = obj.get_dependencia_display() if es_licitacion else (obj.razon_social or "S/D")
        
        f_pub = obj.fecha_publicacion.strftime('%d/%m/%Y %H:%M') if es_licitacion and getattr(obj, 'fecha_publicacion', None) else 'N/A'
        f_ape = obj.fecha_apertura.strftime('%d/%m/%Y %H:%M') if getattr(obj, 'fecha_apertura', None) else 'N/A'
        f_jun = obj.fecha_junta.strftime('%d/%m/%Y %H:%M') if es_licitacion and getattr(obj, 'fecha_junta', None) else 'N/A'
        f_fal = obj.fecha_fallo.strftime('%d/%m/%Y %H:%M') if es_licitacion and getattr(obj, 'fecha_fallo', None) else 'N/A'

        response['Content-Disposition'] = f'attachment; filename="Sabana_Socios_{folio}.xlsx"'

        # BLOQUE 1: Expediente, Empresa y Dependencia
        ws.append(['', 'NÚMERO DE PROCEDIMIENTO', 'EMPRESA PARTICIPANTE', 'DEPENDENCIA', 'OBSERVACIONES'])
        ws.append(['', folio, empresa, cliente, ''])
        ws.append([])
        
        # BLOQUE 2: Fechas
        ws.append(['', 'FECHA DE PUBLICACIÓN', 'JUNTA DE ACLARACIONES', 'APERTURA DE PROPUESTAS', 'ACTO DE FALLO'])
        ws.append(['', f_pub, f_jun, f_ape, f_fal])
        ws.append([])
        ws.append([])

        for r in [1, 4]:
            for c in [2, 3, 4, 5]:
                celda = ws.cell(row=r, column=c)
                celda.font = font_cabecera
                celda.fill = fill_datos_grales
                celda.alignment = alineacion_centro
                celda.border = borde_delgado
        for r in [2, 5]:
            for c in [2, 3, 4, 5]:
                celda = ws.cell(row=r, column=c)
                celda.alignment = alineacion_centro
                celda.border = borde_delgado
    else:
        response['Content-Disposition'] = 'attachment; filename="Sabana_Socios_Global.xlsx"'

    # ENCABEZADOS TABLA SÁBANA SOCIOS
    encabezados = [
        'Socio Comercial', 'Partida', 'Clave', 'Descripcion (completa)', 'denominacion_generica', 
        'denominacion_distintiva', 'fabricante', 'rfc_fabricante', 'pais_fabricacion', 
        'num_registro_sanitario', 'num_prorroga', 'codigo_barras', 'fecha_expedicion', 'fecha_vigencia', 
        'CANTIDAD MÍNIMA', 'CANTIDAD MÁXIMA', 'Piezas en inventario', 'Ubicación del Inventario', 
        '$ referencia', 'precio costo', 'precio unitario', 'IMPORTE MÁXIMO'
    ]
    ws.append(encabezados)
    fila_encabezados = ws.max_row
    
    for col_num in range(1, len(encabezados) + 1):
        celda = ws.cell(row=fila_encabezados, column=col_num)
        celda.font = font_cabecera
        celda.fill = fill_cabecera
        celda.alignment = alineacion_centro
        celda.border = borde_delgado

    filas = []
    for obj in queryset:
        es_licitacion = hasattr(obj, 'num_procedimiento')
        partidas = obj.partidas.all() if es_licitacion else obj.partidas_cotizacion.all()
        
        for i, p in enumerate(partidas, 1):
            med_original = p.medicamento
            cant_min = getattr(p, 'cantidad_minima', 0)
            cant_max = getattr(p, 'cantidad_maxima', getattr(p, 'cantidad', 0))
            precio = float(getattr(p, 'precio', getattr(p, 'precio_unitario', 0)))
            costo = float(getattr(p, 'costo', 0))
            num_partida = getattr(p, 'numero_partida', i)
            
            precio_hist_min = 0.0
            if med_original:
                min_aggr = HistorialPrecio.objects.filter(medicamento__clave_sector=med_original.clave_sector).aggregate(Min('precio'))
                precio_hist_min = float(min_aggr['precio__min'] or 0.0)
            
            importe_max_calculado = cant_max * (precio if precio > 0 else precio_hist_min)
            
            if med_original:
                meds_relacionados = CatalogoMedicamento.objects.filter(clave_sector=med_original.clave_sector)
                if not meds_relacionados.exists(): meds_relacionados = [med_original]
                    
                for med in meds_relacionados:
                    socio = med.socio_contacto.nombre if med.socio_contacto else 'Sin Laboratorio'
                    stock_disp = Inventario.objects.filter(medicamento=med, cantidad_disponible__gt=0).select_related('almacen')
                    total_piezas = sum(item.cantidad_disponible for item in stock_disp)
                    texto_ubic = " | ".join([f"{item.almacen.nombre if item.almacen else 'Bodega'} ({item.cantidad_disponible})" for item in stock_disp]) if stock_disp else "Sin Inventario"

                    filas.append([
                        socio, num_partida, med.clave_sector, med.descripcion, med.denominacion_generica, 
                        med.denominacion_distintiva or '', med.fabricante or '', med.rfc_fabricante or '', 
                        med.pais_fabricacion or '', med.num_registro_sanitario or '', med.num_prorroga or '', 
                        med.codigo_barras or '', med.fecha_expedicion.strftime('%Y-%m-%d') if med.fecha_expedicion else '', 
                        med.fecha_vigencia.strftime('%Y-%m-%d') if med.fecha_vigencia else '', 
                        cant_min, cant_max, total_piezas, texto_ubic, 
                        precio_hist_min, costo, precio, importe_max_calculado
                    ])
            else:
                filas.append([
                    'Sin Laboratorio', num_partida, getattr(p, 'clave_historica', 'S/C'), 'Pendiente Registro', 'Pendiente Registro', 
                    '', '', '', '', '', '', '', '', '', 
                    cant_min, cant_max, 0, 'N/A', 
                    0.0, costo, precio, 0.0
                ])
                
    filas.sort(key=lambda x: str(x[0])) 
    
    current_fab = None
    subtotal_importe = 0
    total_cols = len(encabezados)
    
    for fila in filas:
        fab = fila[0]
        if current_fab != fab:
            if current_fab is not None:
                r = ['' for _ in range(total_cols)]
                r[0] = f'Total {current_fab}'
                r[total_cols-1] = subtotal_importe
                ws.append(r)
                fila_subtotal = ws.max_row
                for c in range(1, total_cols + 1): 
                    ws.cell(row=fila_subtotal, column=c).fill = fill_subtotal
                    ws.cell(row=fila_subtotal, column=c).font = font_subtotal
                    ws.cell(row=fila_subtotal, column=c).border = borde_delgado
                ws.cell(row=fila_subtotal, column=total_cols).number_format = formato_moneda
            
            current_fab = fab
            subtotal_importe = 0
            
        subtotal_importe += fila[total_cols-1] 
        ws.append(fila)
        fila_actual = ws.max_row
        
        for c in range(1, total_cols + 1):
            celda = ws.cell(row=fila_actual, column=c)
            celda.border = borde_delgado
            if c in [19, 20, 21, 22]: celda.number_format = formato_moneda
            if c in [4, 5, 6, 7]: celda.alignment = alineacion_izq

    if current_fab is not None:
        r = ['' for _ in range(total_cols)]
        r[0] = f'Total {current_fab}'
        r[total_cols-1] = subtotal_importe
        ws.append(r)
        fila_subtotal = ws.max_row
        for c in range(1, total_cols + 1):
            ws.cell(row=fila_subtotal, column=c).fill = fill_subtotal
            ws.cell(row=fila_subtotal, column=c).font = font_subtotal
            ws.cell(row=fila_subtotal, column=c).border = borde_delgado
        ws.cell(row=fila_subtotal, column=total_cols).number_format = formato_moneda

    ajustar_columnas_excel(ws)
    wb.save(response)
    return response

# ==========================================
# --- CLASES DEL ADMIN ---
# ==========================================
class SocioComercialWidget(ForeignKeyWidget):
    def clean(self, value, row=None, **kwargs):
        if not value or str(value).strip() in ['#N/A', 'N/A', 'NA', '']:
            return None
        nombre_socio = str(value).strip()
        socio, created = self.model.objects.get_or_create(
            nombre=nombre_socio,
            defaults={'correos': 'pendiente@actualizar.com'}
        )
        return socio

class CatalogoMedicamentoResource(resources.ModelResource):
    socio_contacto = fields.Field(
        column_name='socio_contacto',
        attribute='socio_contacto',
        widget=SocioComercialWidget(SocioComercial, field='nombre')
    )
    fecha_expedicion = fields.Field(
        column_name='fecha_expedicion',
        attribute='fecha_expedicion',
        widget=DateWidget(format='%Y-%m-%d')
    )
    fecha_vigencia = fields.Field(
        column_name='fecha_vigencia',
        attribute='fecha_vigencia',
        widget=DateWidget(format='%Y-%m-%d')
    )

    class Meta:
        model = CatalogoMedicamento
        fields = (
            'id', 'clave_sector', 'descripcion', 'denominacion_generica', 
            'denominacion_distintiva', 'fabricante', 'socio_contacto', 
            'rfc_fabricante', 'pais_fabricacion', 'num_registro_sanitario', 
            'num_prorroga', 'codigo_barras', 'fecha_expedicion', 'fecha_vigencia'
        )
        
# 👇 ESTA ES LA MAGIA DEL INVENTARIO 👇
    def before_import_row(self, row, **kwargs):
        # 1. Si tipo_producto está vacío
        val_tipo = str(row.get('tipo_producto', '')).strip()
        if not val_tipo or val_tipo.upper() in ['N/A', 'NONE', 'NULL']:
            row['tipo_producto'] = 'COMERCIAL'

        # 2. Si la fecha de caducidad está vacía
        val_fecha = str(row.get('fecha_caducidad', '')).strip()
        if not val_fecha or val_fecha.upper() in ['N/A', 'NONE', 'NULL', 'S/F']:
            row['fecha_caducidad'] = '2030-12-31'


class SemaforoVigenciaFilter(admin.SimpleListFilter):
    title = 'Vigencia de Registro (Semáforo)'
    parameter_name = 'semaforo_vigencia'

    def lookups(self, request, model_admin):
        return (
            ('rojo', '🔴 Vencidos'),
            ('amarillo', '🟡 Por Vencer (≤ 90 días)'),
            ('verde', '🟢 Vigentes (> 90 días)'),
        )

    def queryset(self, request, queryset):
        hoy = timezone.now().date()
        import datetime
        limite_90 = hoy + datetime.timedelta(days=90)
        
        if self.value() == 'rojo':
            return queryset.filter(fecha_vigencia__lt=hoy)
        if self.value() == 'amarillo':
            return queryset.filter(fecha_vigencia__gte=hoy, fecha_vigencia__lte=limite_90)
        if self.value() == 'verde':
            return queryset.filter(fecha_vigencia__gt=limite_90)
        return queryset

class CatalogoMedicamentoAdmin(ImportExportModelAdmin): 
    resource_class = CatalogoMedicamentoResource
    list_per_page = 30
    search_fields = ['clave_sector', 'denominacion_distintiva', 'denominacion_generica', 'socio_contacto__nombre', 'fabricante']
    list_filter = ('socio_contacto', 'fabricante', SemaforoVigenciaFilter)
    
    list_display = (
        'clave_sector', 
        'descripcion_corta', 
        'denominacion_generica', 
        'denominacion_distintiva',
        'socio_contacto', 
        'fabricante', 
        'registro_sanitario_formato',
        'fecha_expedicion',
        'semaforo_vigencia_display' 
    )

    # ==========================================
    # 👇 INICIO DEL DOCTOR IA (CLÍNICA DE DATOS) 👇
    # ==========================================
    def get_urls(self):
        from django.urls import path
        urls = super().get_urls()
        custom_urls = [
            path('clinica-discrepancias/', self.admin_site.admin_view(self.clinica_discrepancias_view), name='clinica_discrepancias')
        ]
        return custom_urls + urls

    def clinica_discrepancias_view(self, request):
        from django.db.models import Count, Q
        from django.shortcuts import render, redirect
        from django.contrib import messages
        from .models import CatalogoMedicamento

        # -----------------------------------------------------
        # 💉 ZONA DE QUIRÓFANO (Cuando le das clic a un botón para sanar)
        # -----------------------------------------------------
        if request.method == 'POST':
            accion = request.POST.get('accion')
            
            # 1. Unificar Discrepancias
            if accion == 'unificar_descripcion':
                clave_a_arreglar = request.POST.get('clave')
                id_ganador = request.POST.get('variante_ganadora')
                if clave_a_arreglar and id_ganador:
                    ganador = CatalogoMedicamento.objects.get(id=id_ganador)
                    CatalogoMedicamento.objects.filter(clave_sector=clave_a_arreglar).update(
                        descripcion=ganador.descripcion,
                        denominacion_generica=ganador.denominacion_generica
                    )
                    messages.success(request, f"¡Cirugía Exitosa! Clave {clave_a_arreglar} unificada.")
            
            # 2. Amputar .00 extra
            elif accion == 'arreglar_clave_larga':
                id_med = request.POST.get('id_medicamento')
                nueva_clave = request.POST.get('nueva_clave', '').strip()
                med = CatalogoMedicamento.objects.get(id=id_med)

                import re
                patron = re.compile(r'^(\d{3}\.\d{3}\.\d{4}\.\d{2}|060\.\d{3}\.\d{4})$')

                if patron.match(nueva_clave):
                    med.clave_sector = nueva_clave
                    med.save()
                    messages.success(request, f"¡Clave reparada exitosamente! Ahora es {med.clave_sector}")
                else:
                    messages.error(request, f"🛑 Error: La clave '{nueva_clave}' no cumple el formato estricto a 12 dígitos (XXX.XXX.XXXX.XX). Intenta de nuevo.")

            
            # 3. Purificar Denominación Genérica
            elif accion == 'limpiar_generico':
                id_med = request.POST.get('id_medicamento')
                nuevo_nombre = request.POST.get('nuevo_generico')
                med = CatalogoMedicamento.objects.get(id=id_med)
                med.denominacion_generica = nuevo_nombre.strip()
                med.save()
                messages.success(request, f"¡Denominación genérica purificada para la clave {med.clave_sector}!")

            # 4. Arreglar Columnas Invertidas (Clave 5 digitos <-> Descripción)
            elif accion == 'invertir_columnas':
                id_med = request.POST.get('id_medicamento')
                med = CatalogoMedicamento.objects.get(id=id_med)
                
                verdadera_clave = med.descripcion.strip()
                texto_basura = med.clave_sector
                
                med.clave_sector = verdadera_clave
                med.descripcion = f"⚠️ PENDIENTE (Antes era: {texto_basura})"
                med.denominacion_generica = "⚠️ PENDIENTE"
                med.save()
                messages.success(request, f"¡Trasplante exitoso! La clave oficial ahora es {med.clave_sector}")

            return redirect('admin:clinica_discrepancias')

        # -----------------------------------------------------
        # 🔍 ZONA DE DIAGNÓSTICO (El Doctor IA analizando)
        # -----------------------------------------------------
        
        # SÍNTOMA 1: Discrepancias de texto en la misma clave
        claves_agrupadas = CatalogoMedicamento.objects.values('clave_sector').annotate(
            num_desc=Count('descripcion', distinct=True)
        ).filter(num_desc__gt=1, clave_sector__isnull=False).exclude(clave_sector='')
        
        discrepancias = []
        for item in claves_agrupadas:
            clave = item['clave_sector']
            variantes = CatalogoMedicamento.objects.filter(clave_sector=clave)
            discrepancias.append({'clave': clave, 'variantes': variantes})

        # SÍNTOMA 2: Claves mutantes (Ya no solo .00.00, sino CUALQUIERA de más de 15 caracteres)
        from django.db.models.functions import Length
        import re
        claves_largas = CatalogoMedicamento.objects.annotate(clave_len=Length('clave_sector')).filter(clave_len__gt=15)

        for med in claves_largas:
            # La IA busca si dentro de la basura existe una clave real escondida
            match = re.search(r'(\d{3}\.\d{3}\.\d{4}\.\d{2})', med.clave_sector)
            if match:
                med.sugerencia_ia = match.group(1) # Extrae solo los 12 dígitos limpios
            else:
                med.sugerencia_ia = "" # Lo deja en blanco para que tú lo llenes manualmente

        # SÍNTOMA 3: Genéricos que empiezan con número
        genericos_numeros = CatalogoMedicamento.objects.filter(denominacion_generica__regex=r'^[0-9]')

        # SÍNTOMA 4: Genéricos obesos (Tienen descripción completa)
        genericos_sucios = CatalogoMedicamento.objects.filter(
            Q(denominacion_generica__icontains=' mg') |
            Q(denominacion_generica__icontains=' ml') |
            Q(denominacion_generica__icontains=' envase') |
            Q(denominacion_generica__icontains=' solucion') |
            Q(denominacion_generica__icontains=' solución') |
            Q(denominacion_generica__icontains=' inyectable') |
            Q(denominacion_generica__icontains=' tableta')
        ).exclude(denominacion_generica__regex=r'^[0-9]')[:30] # Limitamos a 30 por página para no saturar
        
        # 🧠 La IA genera sugerencias para extraer solo el principio activo
        for g in genericos_sucios:
            sugerencia = g.denominacion_generica.split('.')[0]
            if len(sugerencia) == len(g.denominacion_generica):
                for palabra in [' Solución', ' Tableta', ' Envase', ' Inyectable', ' Cápsula']:
                    if palabra.lower() in sugerencia.lower():
                        import re
                        sugerencia = re.split(palabra, sugerencia, flags=re.IGNORECASE)[0]
                        break
            g.sugerencia_ia = sugerencia.strip() + "."

        # SÍNTOMA 5: Columnas Invertidas (Claves de 5 dígitos y descripción con formato de clave)
        claves_invertidas = CatalogoMedicamento.objects.filter(
            clave_sector__regex=r'^\d{4,6}$', # La clave tiene 4 a 6 números pelones
            descripcion__regex=r'^\d{3}\.\d{3}\.\d{4}\.\d{2}$' # La descripción trae la clave real
        )

        context = {
            'title': '🏥 Clínica de Datos (Doctor IA)',
            'discrepancias': discrepancias,
            'claves_largas': claves_largas,
            'genericos_numeros': genericos_numeros,
            'genericos_sucios': genericos_sucios,
            'claves_invertidas': claves_invertidas,
            'opts': self.model._meta,
        }
        return render(request, 'admin/licitaciones/catalogomedicamento/clinica.html', context)
    # ==========================================
    # 👆 FIN DEL DOCTOR IA 👆
    # ==========================================

    def registro_sanitario_formato(self, obj):
        return obj.num_registro_sanitario
    registro_sanitario_formato.short_description = "Reg. Sanitario"
    
    def descripcion_corta(self, obj):
        if obj.descripcion and len(obj.descripcion) > 35:
            return f"{obj.descripcion[:35]}..."
        return obj.descripcion
    descripcion_corta.short_description = "Descripción"

    def semaforo_vigencia_display(self, obj):
        if not obj.fecha_vigencia:
            return mark_safe('<span style="color: #999;">Sin Fecha</span>') 
            
        hoy = timezone.now().date()
        dias_restantes = (obj.fecha_vigencia - hoy).days
        fecha_str = obj.fecha_vigencia.strftime('%d/%m/%Y')
        
        if dias_restantes < 0:
            return format_html('<span style="background-color: #dc3545; color: white; padding: 4px 8px; border-radius: 4px; font-weight: bold; font-size: 11px;">🔴 Venció ({})</span>', fecha_str)
        elif dias_restantes <= 90:
            return format_html('<span style="background-color: #f39c12; color: white; padding: 4px 8px; border-radius: 4px; font-weight: bold; font-size: 11px;">🟡 Por Vencer ({})</span>', fecha_str)
        else:
            return format_html('<span style="color: #28a745; font-weight: bold;">🟢 {}</span>', fecha_str)
            
    semaforo_vigencia_display.short_description = "Vigencia Reg."
    semaforo_vigencia_display.admin_order_field = 'fecha_vigencia'

@admin.register(RegistroUbicacion)
class RegistroUbicacionAdmin(admin.ModelAdmin):
    list_display = ('usuario', 'fecha_hora', 'latitud', 'longitud', 'ver_en_mapa')
    list_filter = ('usuario', 'fecha_hora')

    def changelist_view(self, request, extra_context=None):
        if not request.user.is_superuser:
            return redirect('/ubicacion/registrar/')
        return super().changelist_view(request, extra_context=extra_context)

    def add_view(self, request, form_url='', extra_context=None):
        return redirect('/ubicacion/registrar/')

    def ver_en_mapa(self, obj):
        if obj.latitud and obj.longitud:
            url = f"https://www.google.com/maps?q={obj.latitud},{obj.longitud}"
            return format_html(
                '<a href="{}" target="_blank" style="background:#16a34a; color:#fff; padding:5px 10px; border-radius:6px; text-decoration:none; font-weight:600;">🗺️ Ver en Google Maps</a>',
                url
            )
        return "-"
    ver_en_mapa.short_description = "Google Maps"

@admin.register(Almacen)
class AlmacenAdmin(admin.ModelAdmin):
    list_display = ('nombre', 'descripcion')
    search_fields = ('nombre',)

class LicitacionForm(forms.ModelForm):
    pegar_excel = forms.CharField(label="📥 Carga Masiva (Pegar desde Excel)", required=False, widget=forms.Textarea(attrs={'rows': 6, 'placeholder': 'Ejemplo:\n1\t010.000.4434.00\t500\t1000'}), help_text="NUEVO FORMATO: Solo 3 o 4 columnas: PARTIDA | CLAVE | (OPCIONAL: PIEZAS MIN) | PIEZAS MAX.")
    fecha_publicacion = forms.DateTimeField(label="Fecha y hora de publicación", required=False, widget=forms.DateTimeInput(format='%Y-%m-%dT%H:%M', attrs={'type': 'datetime-local'}))
    fecha_apertura = forms.DateTimeField(label="Fecha y hora de apertura", required=False, widget=forms.DateTimeInput(format='%Y-%m-%dT%H:%M', attrs={'type': 'datetime-local'}))
    fecha_junta = forms.DateTimeField(label="Fecha y hora de junta de aclaraciones", required=False, widget=forms.DateTimeInput(format='%Y-%m-%dT%H:%M', attrs={'type': 'datetime-local'}))
    fecha_fallo = forms.DateTimeField(label="Fecha y hora del acto del Fallo", required=False, widget=forms.DateTimeInput(format='%Y-%m-%dT%H:%M', attrs={'type': 'datetime-local'}))
    class Meta:
        model = Licitacion
        fields = '__all__'

class PartidaRequerimientoInline(admin.TabularInline):
    model = PartidaRequerimiento
    extra = 0
    fields = (
        'numero_partida',
        'medicamento_compacto',
        'cantidad_minima',
        'cantidad_maxima',
        'porcentaje_asignacion',
        'cantidad_minima_asignada',
        'cantidad_maxima_asignada',
        'precio',
        'resultado',
        'motivo_perdida',
    )
    readonly_fields = ('medicamento_compacto',)
    ordering = ['numero_partida']

    def medicamento_compacto(self, obj):
        if not obj or not obj.medicamento:
            return "-"
        med = obj.medicamento
        marca = med.denominacion_distintiva or "Genérico"
        lab = med.fabricante or "Sin Lab"
        url_editar = reverse('admin:editar_marca_lab_partida', args=[med.id])
        return format_html(
            '<div style="display:flex; align-items:center; justify-content:space-between; gap:8px; max-width:360px;">'
            '<span style="font-size:12px; line-height:1.3;">'
            '<b>{}</b> | Marca: {} | Lab: {}'
            '</span>'
            '<a href="{}" onclick="window.open(this.href, \'edit_med\', \'width=460,height=340,resizable=yes\'); return false;" '
            'style="background:#0071e3; color:#fff; padding:3px 9px; border-radius:5px; font-size:11px; font-weight:600; text-decoration:none; white-space:nowrap;">'
            'Editar</a>'
            '</div>',
            med.clave_sector, marca, lab, url_editar
        )
    medicamento_compacto.short_description = "Medicamento"

    def get_readonly_fields(self, request, obj=None):
        base = ('medicamento_compacto',)
        if not request.user.is_superuser:
            return base + ('cantidad_minima', 'cantidad_maxima', 'licitacion')
        return base

from .models import DocumentoBaseLicitacion, DocumentoBaseCotizacion, DocumentoContrato

class MultipleFileInput(forms.ClearableFileInput):
    allow_multiple_selected = True

class MultipleFileField(forms.FileField):
    def __init__(self, *args, **kwargs):
        kwargs.setdefault("widget", MultipleFileInput(attrs={'multiple': True}))
        super().__init__(*args, **kwargs)

    def clean(self, data, initial=None):
        single_file_clean = super().clean
        if isinstance(data, (list, tuple)):
            return [single_file_clean(d, initial) for d in data]
        return [single_file_clean(data, initial)] if data else []

class LicitacionAdminForm(forms.ModelForm):
    archivos_bases = MultipleFileField(
        required=False,
        label="📂 Subir múltiples documentos (Bases, Junta, Formatos...)",
        help_text="Selecciona todos los archivos juntos con Ctrl + A o manteniendo Ctrl."
    )
    class Meta:
        model = Licitacion
        fields = '__all__'

class CotizacionAdminForm(forms.ModelForm):
    archivos_bases = MultipleFileField(
        required=False,
        label="📂 Subir múltiples Bases a la vez (Amazon S3)",
        help_text="Puedes seleccionar 15 o más archivos juntos manteniendo presionado Ctrl o Shift."
    )
    class Meta:
        model = Cotizacion
        fields = '__all__'

class DocumentoBaseLicitacionInline(admin.TabularInline):
    model = DocumentoBaseLicitacion
    extra = 0
    fields = ('carpeta', 'archivo', 'descripcion')
    template = 'admin/bases_s3_inline.html'

class DocumentoBaseCotizacionInline(admin.TabularInline):
    model = DocumentoBaseCotizacion
    extra = 1
    fields = ('archivo', 'descripcion')
    template = 'admin/bases_s3_inline.html'



from django.contrib import messages
from django.utils.safestring import mark_safe
from django.urls import reverse

def _notificar_coincidencia_popup(request, tipo_destino, coincidencias):
    """
    Muestra un pop-up emergente cuando las partidas (clave + piezas)
    coinciden entre Licitaciones y Cotizaciones/Ventas Directas.
    """
    if not coincidencias:
        return

    items_html = ""
    for obj_id, folio, claves_lista in coincidencias:
        if tipo_destino == 'cotizacion':
            url = reverse('admin:licitaciones_cotizacion_change', args=[obj_id])
            etiqueta = "Cotización / Venta Directa"
        else:
            url = reverse('admin:licitaciones_licitacion_change', args=[obj_id])
            etiqueta = "Licitación"

        claves_txt = ", ".join(claves_lista[:5])
        if len(claves_lista) > 5:
            claves_txt += f" (+{len(claves_lista) - 5} más)"

        items_html += f"""
        <div style="background:#f8fafc; border:1px solid #cbd5e1; border-radius:8px; padding:12px; margin-bottom:10px; text-align:left;">
            <div style="font-weight:700; color:#0f172a; font-size:15px;">📌 {etiqueta}: {folio}</div>
            <div style="font-size:13px; color:#475569; margin:4px 0 10px;">Claves coincidentes: <strong>{claves_txt}</strong></div>
            <a href="{url}" style="display:inline-block; background:#2563eb; color:#fff; padding:7px 14px; border-radius:6px; text-decoration:none; font-weight:600; font-size:13px;">
                🔗 Ir al evento {folio}
            </a>
        </div>
        """

    titulo_origen = "Cotizaciones y Ventas Directas" if tipo_destino == 'cotizacion' else "Licitaciones"
    modal_html = f"""
    <div id="popup-coincidencia-erp" style="position:fixed; top:0; left:0; width:100%; height:100%; background:rgba(15,23,42,0.65); z-index:99999; display:flex; align-items:center; justify-content:center; padding:16px;">
        <div style="background:#fff; border-radius:14px; max-width:520px; width:100%; padding:24px; box-shadow:0 20px 50px rgba(0,0,0,0.3); font-family:sans-serif; text-align:center;">
            <div style="font-size:34px; margin-bottom:6px;">⚠️</div>
            <h3 style="margin:0 0 8px; color:#b45309; font-size:19px;">Coincidencia Detectada</h3>
            <p style="margin:0 0 16px; color:#334155; font-size:14px;">
                Las partidas que cargaste coinciden (misma clave y piezas) con el siguiente evento en <strong>{titulo_origen}</strong>:
            </p>
            <div style="max-height:260px; overflow-y:auto;">{items_html}</div>
            <button type="button" onclick="document.getElementById('popup-coincidencia-erp').remove();"
                style="margin-top:12px; background:#0f172a; color:#fff; border:none; padding:10px 24px; border-radius:8px; font-size:14px; font-weight:600; cursor:pointer;">
                Aceptar
            </button>
        </div>
    </div>
    """
    messages.warning(request, mark_safe(modal_html))

# =========================================================================
# 🍏 MAGIA AURA PRO EN EL ADMIN DE LICITACIONES
# =========================================================================
@admin.register(Licitacion)
class LicitacionAdmin(admin.ModelAdmin):
    form = LicitacionAdminForm
    list_per_page = 30
    form = LicitacionForm 
    
    # 👇 ESTO CONECTA EL PANEL LATERAL (DRAWER) CON EL DISEÑO AURA PRO 👇
    change_list_template = "admin/licitaciones/licitacion/change_list_aura.html"
    
    # 🎯 COLUMNAS QUE SE MOSTRARÁN EN LA LISTA Y SE ENVIARÁN AL DRAWER
    list_display = ('num_procedimiento', 'dependencia_real_visual', 'estatus_color', 'apertura_semaforo', 'fecha_fallo', 'notificar_whatsapp_btn')
    
    search_fields = ['num_procedimiento', 'dependencia']
    inlines = [PartidaRequerimientoInline, DocumentoBaseLicitacionInline]
    
    actions = [exportar_a_csv, exportar_analisis_unificado, exportar_socios_unificado]
    change_form_template = "admin/licitaciones/licitacion/change_form.html"

    # Propiedad segura por si no han actualizado models.py con `dependencia_real`
    def dependencia_real_visual(self, obj):
        if hasattr(obj, 'otra_dependencia') and obj.otra_dependencia: return obj.otra_dependencia
        return obj.get_dependencia_display() if obj.dependencia else "S/D"
    dependencia_real_visual.short_description = "Dependencia"

    def estatus_color(self, obj):
        if not obj.estatus: return "-"
        estado = obj.estatus.estado.upper()
        if estado == 'EN_PROCESO': color_fondo = '#0071e3' # Apple Blue
        elif estado == 'ADJUDICADO': color_fondo = '#1e833f' # Green
        elif estado == 'PERDIDO': color_fondo = '#d9201e' # Red
        else: color_fondo = '#86868b' # Gray
        return format_html('<span style="color: white; background-color: {}; padding: 4px 8px; border-radius: 6px; font-weight: bold; font-size: 11px;">{}</span>', color_fondo, estado)
    estatus_color.short_description = 'Estatus'

    def apertura_semaforo(self, obj):
        if not obj.fecha_apertura: 
            return format_html('<span style="color: #aaa;">{}</span>', 'Sin fecha')
            
        hoy = timezone.now().date()
        dias_faltantes = (obj.fecha_apertura.date() - hoy).days
        
        if dias_faltantes < 0:
            return format_html('<span style="color: #86868b;"><b>Ya pasó</b> (hace {} días)</span>', abs(dias_faltantes))
        elif dias_faltantes <= 3:
            return format_html('<span style="color: #d9201e;"><b>Crítico</b> (Faltan {} días)</span>', dias_faltantes)
        elif dias_faltantes <= 7:
            return format_html('<span style="color: #f39c12;"><b>Atención</b> (Faltan {} días)</span>', dias_faltantes)
        else:
            return format_html('<span style="color: #1e833f;"><b>A tiempo</b> (Faltan {} días)</span>', dias_faltantes)
            
    apertura_semaforo.short_description = "Fecha de Apertura"

    def get_urls(self):
        urls = super().get_urls()
        custom_urls = [
            path('<path:object_id>/exportar-analisis/', self.admin_site.admin_view(self.exportar_analisis_view), name='exportar_analisis_licitacion'),
            path('<path:object_id>/exportar-reporte-laboratorios/', self.admin_site.admin_view(self.exportar_reporte_laboratorios_view), name='exportar_reporte_laboratorios_licitacion'),
            path('<path:object_id>/borrar-partidas/', self.admin_site.admin_view(self.borrar_partidas_view), name='borrar_partidas_licitacion'),
            path('<path:object_id>/notificar-socios/', self.admin_site.admin_view(self.notificar_socios_view), name='notificar_socios_licitacion'),
            path('<path:object_id>/notificar-resultados/', self.admin_site.admin_view(self.notificar_resultados_view), name='notificar_resultados_licitacion'),
            path('<path:object_id>/notificar-whatsapp/', self.admin_site.admin_view(self.notificar_whatsapp_view), name='notificar_whatsapp_licitacion'),
            path('<path:object_id>/ver-sabana-general/', self.admin_site.admin_view(self.ver_sabana_general_view), name='ver_sabana_general_licitacion'),
            path('<path:object_id>/ver-sabana-socios/', self.admin_site.admin_view(self.ver_sabana_socios_view), name='ver_sabana_socios_licitacion'),
            path('editar-marca-lab/<int:med_id>/', self.admin_site.admin_view(self.editar_marca_lab_view), name='editar_marca_lab_partida'),
        ]
        return custom_urls + urls

    def editar_marca_lab_view(self, request, med_id):
        med = CatalogoMedicamento.objects.get(id=med_id)
        if request.method == 'POST':
            med.denominacion_distintiva = request.POST.get('marca', '').strip()
            med.fabricante = request.POST.get('fabricante', '').strip()
            med.save()
            return HttpResponse("""
                <html><body style="font-family:sans-serif; text-align:center; padding:30px;">
                    <h3 style="color:#1e833f;">✅ Marca y Fabricante actualizados</h3>
                    <script>
                        if (window.opener) { window.opener.location.reload(); }
                        setTimeout(function(){ window.close(); }, 400);
                    </script>
                </body></html>
            """)

        html = f"""
        <html>
        <head><title>Editar Marca y Fabricante</title></head>
        <body style="font-family:-apple-system,sans-serif; padding:20px; background:#f8fafc;">
            <h3 style="margin-top:0;">Editar Marca y Laboratorio</h3>
            <p style="font-size:13px; color:#475569;">Clave (intacta): <b>{med.clave_sector}</b></p>
            <form method="post">
                <input type="hidden" name="csrfmiddlewaretoken" value="{request.META.get('CSRF_COOKIE', '')}">
                <div style="margin-bottom:12px;">
                    <label style="display:block; font-size:12px; font-weight:600; margin-bottom:4px;">Marca (Denominación Distintiva)</label>
                    <input type="text" name="marca" value="{med.denominacion_distintiva or ''}" style="width:100%; padding:8px; border:1px solid #cbd5e1; border-radius:6px;">
                </div>
                <div style="margin-bottom:16px;">
                    <label style="display:block; font-size:12px; font-weight:600; margin-bottom:4px;">Fabricante / Laboratorio</label>
                    <input type="text" name="fabricante" value="{med.fabricante or ''}" style="width:100%; padding:8px; border:1px solid #cbd5e1; border-radius:6px;">
                </div>
                <button type="submit" style="background:#0071e3; color:#fff; border:none; padding:9px 16px; border-radius:6px; font-weight:600; cursor:pointer;">Guardar cambios</button>
                <button type="button" onclick="window.close()" style="background:#e2e8f0; color:#334155; border:none; padding:9px 14px; border-radius:6px; margin-left:8px; cursor:pointer;">Cancelar</button>
            </form>
        </body>
        </html>
        """
        return HttpResponse(html)


    def ver_sabana_general_view(self, request, object_id):
        licitacion = self.get_object(request, object_id)
        from .models import CatalogoMedicamento, HistorialPrecio
        from django.db.models import Min
        
        datos = []
        for p in licitacion.partidas.all():
            if p.medicamento:
                meds = CatalogoMedicamento.objects.filter(clave_sector=p.medicamento.clave_sector)
                min_precio = HistorialPrecio.objects.filter(medicamento__clave_sector=p.medicamento.clave_sector).aggregate(Min('precio'))['precio__min'] or 0.0
                for med in meds:
                    datos.append({
                        'partida': p.numero_partida, 'clave': med.clave_sector, 'descripcion': med.descripcion,
                        'generica': med.denominacion_generica, 'socio': med.socio_contacto.nombre if med.socio_contacto else 'S/D',
                        'min': p.cantidad_minima, 'max': p.cantidad_maxima, 
                        'precio_hist': float(min_precio), 'precio': float(p.precio), 'importe': float(p.cantidad_maxima * p.precio), 'res': p.resultado
                    })
        context = {'title': f'Sábana General: {licitacion.num_procedimiento}', 'licitacion': licitacion, 'datos': datos, 'tipo': 'general', 'opts': self.model._meta}
        return render(request, 'admin/licitaciones/licitacion/sabana_visual.html', context)

    def ver_sabana_socios_view(self, request, object_id):
        licitacion = self.get_object(request, object_id)
        from .models import CatalogoMedicamento, Inventario, HistorialPrecio
        from django.db.models import Min
        
        datos = []
        for p in licitacion.partidas.all():
            if p.medicamento:
                meds = CatalogoMedicamento.objects.filter(clave_sector=p.medicamento.clave_sector)
                min_precio = HistorialPrecio.objects.filter(medicamento__clave_sector=p.medicamento.clave_sector).aggregate(Min('precio'))['precio__min'] or 0.0
                for med in meds:
                    stock_disp = Inventario.objects.filter(medicamento=med, cantidad_disponible__gt=0)
                    total_piezas = sum(item.cantidad_disponible for item in stock_disp)
                    datos.append({
                        'socio': med.socio_contacto.nombre if med.socio_contacto else 'S/D',
                        'partida': p.numero_partida, 'clave': med.clave_sector, 'descripcion': med.denominacion_generica,
                        'fab': med.fabricante, 'reg': med.num_registro_sanitario,
                        'min': p.cantidad_minima, 'max': p.cantidad_maxima, 'stock': total_piezas,
                        'precio_hist': float(min_precio), 'costo': 0.0, 'precio': float(p.precio), 'importe': float(p.cantidad_maxima * p.precio)
                    })
        datos.sort(key=lambda x: str(x['socio']))
        context = {'title': f'Sábana por Socios: {licitacion.num_procedimiento}', 'licitacion': licitacion, 'datos': datos, 'tipo': 'socios', 'opts': self.model._meta}
        return render(request, 'admin/licitaciones/licitacion/sabana_visual.html', context)

    def exportar_analisis_view(self, request, object_id):
        return exportar_analisis_unificado(self, request, Licitacion.objects.filter(id=object_id))

    def exportar_reporte_laboratorios_view(self, request, object_id):
        return exportar_socios_unificado(self, request, Licitacion.objects.filter(id=object_id))

    def save_model(self, request, obj, form, change):
        super().save_model(request, obj, form, change) 
        datos_excel = form.cleaned_data.get('pegar_excel')
        
        if datos_excel:
            import io, csv
            from django.db import transaction
            import re
            
            importes_agregados = 0
            claves_nuevas_creadas = []
            alertas_discrepancia = []
            claves_rechazadas = []
            
            texto_seguro = datos_excel.replace('\r\n', '\n').replace('\r', '\n')
            f = io.StringIO(texto_seguro)
            lector = csv.reader(f, dialect='excel-tab')
            
            patron_clave = re.compile(r'^(\d{3}\.\d{3}\.\d{4}\.\d{2}|060\.\d{3}\.\d{4})$')
            
            for columnas in lector:
                if not columnas or not "".join(columnas).strip(): continue
                
                try:
                    with transaction.atomic():
                        # 👇 DETECCIÓN INTELIGENTE DE 3 O 4 COLUMNAS 👇
                        if len(columnas) == 3:
                            partida_val = columnas[0].strip()
                            clave_val = columnas[1].strip()
                            min_str = "0"
                            max_str = columnas[2].strip().replace(',', '').replace(' ', '')
                        elif len(columnas) >= 4:
                            partida_val = columnas[0].strip()
                            clave_val = columnas[1].strip()
                            min_str = columnas[2].strip().replace(',', '').replace(' ', '')
                            max_str = columnas[3].strip().replace(',', '').replace(' ', '')
                        else:
                            continue 
                            
                        if not clave_val or not max_str: continue
                        
                        # 👇 EL CANDADO DE TITANIO (Validación Regex) 👇
                        if not patron_clave.match(clave_val):
                            claves_rechazadas.append(clave_val)
                            continue # 🛑 SALTA ESTA FILA Y NO LA GUARDA
                        
                        num_partida = int(float(partida_val))
                        num_piezas_min = int(float(min_str)) if min_str else 0
                        num_piezas_max = int(float(max_str))
                        
                        # 👇 REVISIÓN DE DISCREPANCIAS EN EL CATÁLOGO 👇
                        medicamentos_db = CatalogoMedicamento.objects.filter(clave_sector=clave_val)
                        
                        if medicamentos_db.count() > 1:
                            descripciones = set([m.denominacion_generica.strip().upper() for m in medicamentos_db if m.denominacion_generica])
                            if len(descripciones) > 1:
                                alertas_discrepancia.append(clave_val)
                        
                        medicamento_db = medicamentos_db.first()
                        
                        # 👇 SI LA CLAVE NO EXISTE, SE CREA COMO PENDIENTE 👇
                        if not medicamento_db:
                            medicamento_db = CatalogoMedicamento(
                                clave_sector=clave_val, 
                                descripcion='⚠ PENDIENTE DE ACTUALIZAR', 
                                denominacion_generica='⚠️ PENDIENTE DE ACTUALIZAR', 
                                fabricante=''
                            )
                            medicamento_db.save()
                            claves_nuevas_creadas.append(clave_val)
                            
                        PartidaRequerimiento.objects.create(
                            licitacion=obj, 
                            numero_partida=num_partida, 
                            medicamento=medicamento_db, 
                            cantidad_minima=num_piezas_min, 
                            cantidad_maxima=num_piezas_max, 
                            costo=0, 
                            precio=0
                        )
                        importes_agregados += 1
                        
                except Exception as e:
                    continue 
                    
            # 👇 AVISOS AL USUARIO AL TERMINAR EL GUARDADO 👇
            if importes_agregados > 0: 
                messages.success(request, f"¡Éxito! Se cargaron {importes_agregados} partidas al evento.")
                
            if claves_nuevas_creadas: 
                claves_str = ", ".join(list(set(claves_nuevas_creadas))[:10])
                messages.warning(request, f"🚨 ATENCIÓN: Se detectaron {len(claves_nuevas_creadas)} CLAVES NUEVAS que no existían. Se guardaron con descripción 'PENDIENTE'. Ve al catálogo a completarlas. Ej: {claves_str}")
                
            if alertas_discrepancia:
                claves_disc = ", ".join(list(set(alertas_discrepancia))[:10])
                messages.error(request, f"⚠️ DISCREPANCIA EN CATÁLOGO: Tienes descripciones diferentes guardadas para las mismas claves: {claves_disc}. Por favor unifica tu catálogo.")

            if claves_rechazadas:
                rechazadas_str = ", ".join(list(set(claves_rechazadas))[:10])
                messages.error(request, f"🛑 BLOQUEO DE SEGURIDAD: Se rechazaron {len(claves_rechazadas)} claves por no cumplir el formato estricto de 12 dígitos (XXX.XXX.XXXX.XX). Ejemplos: {rechazadas_str}")
        carpeta = request.POST.get('carpeta_licitacion_masiva', '01. Bases de la Convocatoria')
        for archivo in request.FILES.getlist('archivos_bases'):
            DocumentoBaseLicitacion.objects.create(
                licitacion=obj,
                carpeta=carpeta,
                archivo=archivo,
                descripcion=archivo.name
            )
    def borrar_partidas_view(self, request, object_id):
        licitacion = self.get_object(request, object_id)
        cantidad = licitacion.partidas.count()
        licitacion.partidas.all().delete()
        messages.success(request, f"Se eliminaron {cantidad} partidas.")
        return redirect('admin:licitaciones_licitacion_change', object_id)

    def notificar_socios_view(self, request, object_id):
        from django.template.loader import render_to_string
        from django.utils.html import strip_tags
        from django.conf import settings
        
        licitacion = self.get_object(request, object_id)
        partidas = licitacion.partidas.all()
        
        socios_dict = {}
        nombre_a_id = {}
        
        for p in partidas:
            if not p.medicamento: continue
            medicamentos_relacionados = CatalogoMedicamento.objects.filter(clave_sector=p.medicamento.clave_sector)
            for med in medicamentos_relacionados:
                socio = med.socio_contacto
                if socio:
                    nombre_key = socio.nombre.strip().upper()
                    if nombre_key not in nombre_a_id:
                        nombre_a_id[nombre_key] = socio.id
                        socios_dict[socio.id] = {'socio': socio, 'partidas': [], 'correos_set': set()}
                    
                    rep_id = nombre_a_id[nombre_key]
                    if p not in socios_dict[rep_id]['partidas']: 
                        socios_dict[rep_id]['partidas'].append(p)
                        
                    if socio.correos:
                        for c in socio.correos.split(','):
                            if c.strip(): socios_dict[rep_id]['correos_set'].add(c.strip())

        if request.method == 'POST':
            socios_seleccionados = request.POST.getlist('socios')
            archivos_adjuntos = request.FILES.getlist('adjuntos') 
            empresa_id = request.POST.get('empresa_emisora')
            empresa_emisora = Empresa.objects.get(id=empresa_id)
            observaciones_extra = request.POST.get('observaciones_extra', '').strip()
            
            nombre_empresa_up = empresa_emisora.nombre.upper()
            if "SAGO" in nombre_empresa_up: lista_respuesta = ["sagomedical.licitaciones@gmail.com"]
            elif "GSM" in nombre_empresa_up: lista_respuesta = ["gsm.licitaciones@gmail.com"]
            else: lista_respuesta = ["licitaciones2@gpharma.com"]

            if empresa_emisora.correos_notificacion:
                empleados = [c.strip() for c in empresa_emisora.correos_notificacion.split(',') if c.strip()]
                lista_respuesta.extend(empleados)

            remitente = empresa_emisora.correo_remitente if empresa_emisora.correo_remitente else "notificaciones@jcv-sistemas.lat"
            from_email_str = f'"{empresa_emisora.nombre}" <{remitente}>'
            
            conexion_dinamica = get_connection()
            correos_enviados = 0
            
            f_apertura = licitacion.fecha_apertura.strftime('%d/%m/%Y %H:%M') if licitacion.fecha_apertura else 'Por definir'
            
            for socio_id in socios_seleccionados:
                data = socios_dict.get(int(socio_id))
                if not data: continue
                socio = data['socio']
                destinatarios = list(data['correos_set'])
                if not destinatarios:
                    messages.warning(request, f"⚠️ Saltado: {socio.nombre} no tiene un correo válido.")
                    continue

                asunto = f"Requerimiento de Cotización - Evento {licitacion.num_procedimiento}"
                
                partidas_html = []
                for p in data['partidas']:
                    partidas_html.append({
                        'partida': p.numero_partida,
                        'clave': p.medicamento.clave_sector,
                        'descripcion': p.medicamento.descripcion,
                        'cantidad_minima': f"{p.cantidad_minima:,}" if p.cantidad_minima else "0",
                        'cantidad': f"{p.cantidad_maxima:,}" 
                    })
                
                if "SAGO" in nombre_empresa_up: color_empresa = "#8B0000"
                elif "GAMS" in nombre_empresa_up: color_empresa = "#005b96"
                elif "GSM" in nombre_empresa_up: color_empresa = "#218838"
                else: color_empresa = "#333333"
                
                contexto_email = {
                    'socio_nombre': socio.nombre,
                    'evento_num': licitacion.num_procedimiento,
                    'dependencia': licitacion.dependencia,
                    'fecha_apertura': f_apertura,
                    'empresa_emisora': empresa_emisora.nombre,
                    'url_logo': empresa_emisora.url_logo if hasattr(empresa_emisora, 'url_logo') and empresa_emisora.url_logo else None,
                    'color_empresa': color_empresa,
                    'fecha_actual': timezone.now().strftime('%d/%m/%Y'),
                    'items': partidas_html,
                    'observaciones_extra': observaciones_extra,
                }
                
                html_content = render_to_string('admin/licitaciones/licitacion/emails/cotizacion_email.html', contexto_email)
                text_content = strip_tags(html_content) 

                try:
                    correo = EmailMultiAlternatives(
                        subject=asunto, body=text_content, from_email=from_email_str, 
                        to=destinatarios, connection=conexion_dinamica, bcc=lista_respuesta, reply_to=lista_respuesta
                    )
                    correo.attach_alternative(html_content, "text/html")
                    for archivo in archivos_adjuntos: 
                        archivo.seek(0)
                        correo.attach(archivo.name, archivo.read(), archivo.content_type)
                    correo.send(fail_silently=False)
                    correos_enviados += 1
                except Exception as e: 
                    messages.error(request, f"Error al enviar a {socio.nombre}: {e}")
            
            if correos_enviados > 0: messages.success(request, f"¡Se enviaron {correos_enviados} requerimientos!")
            return redirect('admin:licitaciones_licitacion_change', object_id)

        context = {'title': f'Notificar Socios: {licitacion.num_procedimiento}', 'licitacion': licitacion, 'socios_data': socios_dict.values(), 'opts': self.model._meta, 'empresas_grupo': Empresa.objects.all(), 'has_view_permission': self.has_view_permission(request, licitacion)}
        return render(request, 'admin/licitaciones/licitacion/notificar_socios.html', context)

    def notificar_resultados_view(self, request, object_id):
        from django.template.loader import render_to_string
        from django.utils.html import strip_tags
        from django.conf import settings
        
        licitacion = self.get_object(request, object_id)
        socios_dict = {}
        
        for p in licitacion.partidas.all():
            if not p.medicamento: continue
            meds_relacionados = CatalogoMedicamento.objects.filter(clave_sector=p.medicamento.clave_sector)
            for med in meds_relacionados:
                socio = med.socio_contacto
                if socio:
                    if socio.id not in socios_dict: socios_dict[socio.id] = {'socio': socio, 'asignadas': [], 'perdidas_precio': [], 'perdidas_tecnica': [], 'pendientes': []}
                    if p.resultado == 'Asignada' and p not in socios_dict[socio.id]['asignadas']: socios_dict[socio.id]['asignadas'].append(p)
                    elif p.resultado == 'Perdida por precio' and p not in socios_dict[socio.id]['perdidas_precio']: socios_dict[socio.id]['perdidas_precio'].append(p)
                    elif p.resultado == 'Perdida técnicamente' and p not in socios_dict[socio.id]['perdidas_tecnica']: socios_dict[socio.id]['perdidas_tecnica'].append(p)
                    elif p.resultado not in ['Asignada', 'Perdida por precio', 'Perdida técnicamente'] and p not in socios_dict[socio.id]['pendientes']: socios_dict[socio.id]['pendientes'].append(p)

        if request.method == 'POST':
            socios_seleccionados = request.POST.getlist('socios')
            archivos_adjuntos = request.FILES.getlist('adjuntos') 
            empresa_id = request.POST.get('empresa_emisora')
            empresa_emisora = Empresa.objects.get(id=empresa_id)
            
            nombre_empresa_up = empresa_emisora.nombre.upper()
            if "SAGO" in nombre_empresa_up: lista_respuesta = ["sagomedical.licitaciones@gmail.com"]
            elif "GSM" in nombre_empresa_up: lista_respuesta = ["gsm.licitaciones@gmail.com"]
            else: lista_respuesta = ["licitaciones2@gpharma.com"]

            if empresa_emisora.correos_notificacion:
                empleados = [c.strip() for c in empresa_emisora.correos_notificacion.split(',') if c.strip()]
                lista_respuesta.extend(empleados)

            remitente = empresa_emisora.correo_remitente if empresa_emisora.correo_remitente else "notificaciones@jcv-sistemas.lat"
            from_email_str = f'"{empresa_emisora.nombre}" <{remitente}>'

            conexion_dinamica = get_connection()
            correos_enviados = 0
            
            for socio_id in socios_seleccionados:
                data = socios_dict.get(int(socio_id))
                if not data: continue
                socio = data['socio']
                
                correos_raw = socio.correos if socio.correos else ""
                destinatarios = [c.strip() for c in correos_raw.split(',') if c.strip()]
                if not destinatarios:
                    messages.warning(request, f"⚠️ Saltado: {socio.nombre} no tiene un correo válido.")
                    continue

                asunto = f"Resultados Oficiales (Evento {licitacion.num_procedimiento}) - {empresa_emisora.nombre}"
                if "SAGO" in nombre_empresa_up: color_empresa = "#8B0000"
                elif "GAMS" in nombre_empresa_up: color_empresa = "#005b96"
                elif "GSM" in nombre_empresa_up: color_empresa = "#218838"
                else: color_empresa = "#333333"

                def formato_item(p):
                    return {
                        'partida': p.numero_partida,
                        'clave': p.medicamento.clave_sector,
                        'descripcion': p.medicamento.descripcion,
                        'cantidad': f"{p.cantidad_maxima:,}",
                        'motivo': p.motivo_perdida if p.motivo_perdida else "No especificado en el sistema."
                    }

                contexto_email = {
                    'socio_nombre': socio.nombre,
                    'evento_num': licitacion.num_procedimiento,
                    'empresa_emisora': empresa_emisora.nombre,
                    'url_logo': empresa_emisora.url_logo if hasattr(empresa_emisora, 'url_logo') and empresa_emisora.url_logo else None,
                    'color_empresa': color_empresa,
                    'fecha_actual': timezone.now().strftime('%d/%m/%Y'),
                    'url_drive': licitacion.url_carpeta_drive if hasattr(licitacion, 'url_drive') and licitacion.url_carpeta_drive else None,
                    'asignadas': [formato_item(p) for p in data['asignadas']],
                    'perdidas_precio': [formato_item(p) for p in data['perdidas_precio']],
                    'perdidas_tecnica': [formato_item(p) for p in data['perdidas_tecnica']],
                }
                
                html_content = render_to_string('admin/licitaciones/licitacion/emails/resultados_email.html', contexto_email)
                text_content = strip_tags(html_content)

                try:
                    correo = EmailMultiAlternatives(
                        subject=asunto, body=text_content, from_email=from_email_str, 
                        to=destinatarios, connection=conexion_dinamica, bcc=lista_respuesta, reply_to=lista_respuesta
                    )
                    correo.attach_alternative(html_content, "text/html")
                    for archivo in archivos_adjuntos:
                        archivo.seek(0)
                        correo.attach(archivo.name, archivo.read(), archivo.content_type)
                    correo.send(fail_silently=False)
                    correos_enviados += 1
                except Exception as e: 
                    messages.error(request, f"Error al enviar a {socio.nombre}: {e}")
            
            if correos_enviados > 0: messages.success(request, f"Resultados enviados a {correos_enviados} socios.")
            return redirect('admin:licitaciones_licitacion_change', object_id)

        context = {'title': f'Notificar Resultados: {licitacion.num_procedimiento}', 'licitacion': licitacion, 'socios_data': socios_dict.values(), 'opts': self.model._meta, 'empresas_grupo': Empresa.objects.all(), 'has_view_permission': self.has_view_permission(request, licitacion)}
        return render(request, 'admin/licitaciones/licitacion/notificar_resultados.html', context)
    
    def notificar_whatsapp_btn(self, obj):
        tiene_resultados = obj.partidas.exclude(resultado='Pendiente').exists()
        if not tiene_resultados:
            return mark_safe('<span style="color: #94a3b8; background: #f1f5f9; padding: 4px 8px; border-radius: 4px; font-size: 11px; font-weight: 600;"><i class="fas fa-lock"></i> Capturar Resultados</span>')
            
        return format_html('<a class="button" href="{}/notificar-whatsapp/" onclick="window.open(this.href, \'whatsapp_popup\', \'width=500,height=520,resizable=no,scrollbars=yes\'); return false;" style="background-color: #25D366; color:white; padding: 5px 10px; border-radius: 4px; text-decoration: none; font-weight:bold; font-size:11px;"><i class="fab fa-whatsapp"></i> Notificar WA</a>', obj.id)
    notificar_whatsapp_btn.short_description = "WhatsApp"

    def notificar_whatsapp_view(self, request, object_id):
        from twilio.rest import Client
        licitacion = self.get_object(request, object_id)
        equipo = PerfilEquipo.objects.select_related('user').filter(activo=True)

        if request.method == 'POST':
            miembros_ids = request.POST.getlist('miembros')
            estatus_txt = licitacion.estatus.estado if licitacion.estatus else "Finalizado"
            mensaje_texto = f"📋 *{settings.SITE_TITLE} - Alerta de Fallo*\n\nEl analista ha registrado los resultados del evento:\n• *Procedimiento:* {licitacion.num_procedimiento}\n• *Dependencia:* {licitacion.get_dependencia_display()}\n• *Resultado General:* {estatus_txt}\n\nPor favor ingresa al ERP para consultar el desglose de las claves asignadas."

            if miembros_ids:
                try:
                    client = Client(settings.TWILIO_ACCOUNT_SID, settings.TWILIO_AUTH_TOKEN)
                    enviados = 0
                    for m_id in miembros_ids:
                        miembro = PerfilEquipo.objects.get(id=m_id)
                        if miembro.whatsapp:
                            client.messages.create(from_=settings.TWILIO_PHONE_NUMBER, body=mensaje_texto, to=f"whatsapp:{miembro.whatsapp}")
                            enviados += 1
                    return HttpResponse(f"<html><body><script>alert('¡Éxito! Notificaciones enviadas correctamente a {enviados} integrantes.'); window.close();</script></body></html>")
                except Exception as e:
                    return HttpResponse(f"<html><body><h3 style='color:#dc3545;'>Error al disparar Twilio: {str(e)}</h3><button onclick='window.close()'>Cerrar Ventana</button></body></html>")

        context = {'licitacion': licitacion, 'equipo': equipo, 'opts': self.model._meta}
        return render(request, 'admin/licitaciones/licitacion/notificar_whatsapp_popup.html', context)

    def save_related(self, request, form, formsets, change):
        super().save_related(request, form, formsets, change)
        licitacion = form.instance
        dep_lic = (licitacion.dependencia or '').strip()
        if not dep_lic:
            return

        encontrados = {}
        for p in licitacion.partidas.select_related('medicamento').all():
            if not p.medicamento_id or not p.cantidad_maxima:
                continue

            qs = PartidaCotizacion.objects.filter(
                medicamento_id=p.medicamento_id,
                cantidad=p.cantidad_maxima,
                cotizacion__dependencia=dep_lic
            ).select_related('cotizacion')

            for m in qs:
                cot = m.cotizacion
                # Si la dependencia es "OTRA", valida que coincida el texto escrito
                if dep_lic.upper() == 'OTRA':
                    if (licitacion.otra_dependencia or '').strip().lower() != (cot.razon_social or '').strip().lower():
                        continue
                if cot.id not in encontrados:
                    encontrados[cot.id] = [cot.id, cot.folio, []]
                etiqueta_clave = f"{p.medicamento.clave_sector} ({p.cantidad_maxima} pzs)"
                if etiqueta_clave not in encontrados[cot.id][2]:
                    encontrados[cot.id][2].append(etiqueta_clave)

        if encontrados:
            _notificar_coincidencia_popup(request, 'cotizacion', list(encontrados.values()))

@admin.register(Empresa)
class EmpresaAdmin(ImportExportModelAdmin):
    list_per_page = 30
    list_display = ('nombre', 'rfc', 'representante', 'telefono')
    search_fields = ('nombre', 'rfc')
    
    def has_module_permission(self, request):
        return request.user.is_superuser
        
    def has_view_permission(self, request, obj=None):
        return request.user.is_superuser

@admin.register(SocioComercial)
class SocioComercialAdmin(admin.ModelAdmin):
    list_per_page = 30
    list_display = ('nombre', 'correos', 'telefono')
    search_fields = ('nombre', 'correos')

@admin.register(PartidaRequerimiento)
class PartidaRequerimientoAdmin(admin.ModelAdmin):
    list_per_page = 50
    list_display = ('licitacion', 'numero_partida', 'clave_medicamento', 'cantidad_maxima', 'precio', 'importe_total', 'resultado')
    list_filter = ('resultado', 'licitacion__num_procedimiento')
    search_fields = ('numero_partida', 'medicamento__clave_sector', 'medicamento__denominacion_generica', 'licitacion__num_procedimiento')
    ordering = ('licitacion', 'numero_partida')
    list_editable = ('precio', 'resultado')

    def has_module_permission(self, request):
        return False

    def clave_medicamento(self, obj):
        return f"{obj.medicamento.clave_sector} - {obj.medicamento.denominacion_generica[:30]}..."
    clave_medicamento.short_description = "Clave / Medicamento"
    clave_medicamento.admin_order_field = 'medicamento__clave_sector'

    def importe_total(self, obj):
        total = (obj.cantidad_maxima or 0) * (obj.precio or 0)
        return format_html('<b>${}</b>', f"{total:,.2f}")
    importe_total.short_description = "Importe Máximo"
    importe_total.admin_order_field = 'cantidad_maxima'

admin.site.register(CatalogoMedicamento, CatalogoMedicamentoAdmin)

# ==========================================
# --- FASE 2: MÓDULO DE CONTRATOS Y LOGÍSTICA ---
# ==========================================
class FianzaContratoInline(admin.TabularInline):
    model = FianzaContrato
    extra = 1

class ClaveContratoInline(admin.TabularInline):
    model = ClaveContrato
    extra = 0
    autocomplete_fields = ['medicamento']
    fields = (
        'medicamento', 'marcas_aprobadas', 'fabricantes_aprobados', 'cantidad_maxima', 'cantidad_ampliada', 'precio_neto', 
        'piezas_historicas_solicitadas', 'piezas_historicas_entregadas', 'piezas_vigentes_pendientes',
        'piezas_incumplidas_visual', 'avance_visual', 'monto_pendiente_visual'
    )
    readonly_fields = ('piezas_incumplidas_visual', 'avance_visual', 'monto_pendiente_visual')

    def piezas_incumplidas_visual(self, obj):
        inc = obj.piezas_incumplidas
        if inc > 0: return format_html('<b style="color: #dc3545;">{}</b>', f"{inc:,}")
        return mark_safe('<b style="color: #28a745;">0</b>')
    piezas_incumplidas_visual.short_description = "Incumplidas"

    def avance_visual(self, obj):
        color = 'green' if obj.avance_contrato >= 95 else ('orange' if obj.avance_contrato >= 70 else 'red')
        return format_html('<b style="color: {};">{}%</b>', color, obj.avance_contrato)
    avance_visual.short_description = "% Avance"

    def monto_pendiente_visual(self, obj):
        return format_html('<b style="color: #5e35b1;">${}</b>', f"{obj.monto_pendiente_emitir:,.2f}")
    monto_pendiente_visual.short_description = "Pendiente ($)"

class EmpresaSeguraWidget(ForeignKeyWidget):
    def clean(self, value, row=None, **kwargs):
        if not value or str(value).strip() in ['', 'None', 'N/A', 'NA']: 
            return None
            
        nombre_empresa = str(value).strip()
        
        # Magia: Si la empresa (ej. NOVAG) no existe, la crea al vuelo.
        empresa, creado = self.model.objects.get_or_create(
            nombre=nombre_empresa,
            defaults={'servidor_correo': 'smtp.resend.com'}
        )
        return empresa

class LicitacionOpcionalWidget(ForeignKeyWidget):
    def clean(self, value, row=None, **kwargs):
        if not value or str(value).strip() in ['', 'None', 'N/A', 'NA']: return None
        return self.model.objects.filter(num_procedimiento=str(value).strip()).first()

class CargaMaestraContratoResource(resources.ModelResource):
    empresa = fields.Field(column_name='empresa', attribute='empresa', widget=EmpresaSeguraWidget(Empresa, field='nombre'))
    licitacion = fields.Field(column_name='licitacion', attribute='licitacion_origen', widget=LicitacionOpcionalWidget(Licitacion, field='num_procedimiento'))
    fecha_fin = fields.Field(column_name='fecha_fin', attribute='fecha_fin', widget=DateWidget(format='%Y-%m-%d'))

    class Meta:
        model = Contrato
        fields = ('numero_contrato', 'dependencia', 'empresa', 'fecha_fin', 'licitacion')
        import_id_fields = ('numero_contrato',)
        skip_unchanged = False

    # Corrección Error 1: Ajuste de parámetros
    def before_import(self, dataset, **kwargs):
        nuevos_encabezados = []
        for h in dataset.headers:
            h_upper = str(h).strip().upper()
            if h_upper in ['RAZON SOCIAL', 'EMPRESA']: nuevos_encabezados.append('empresa')
            elif h_upper == 'EVENTO': nuevos_encabezados.append('licitacion')
            elif h_upper in ['CONTRATO', 'REG SAI']: nuevos_encabezados.append('numero_contrato')
            elif h_upper == 'DEPENDENCIA': nuevos_encabezados.append('dependencia')
            elif h_upper in ['FECHA DE TERMINACION', 'FECHA FIN']: nuevos_encabezados.append('fecha_fin')
            else: nuevos_encabezados.append(h)
        dataset.headers = nuevos_encabezados

    def before_import_row(self, row, **kwargs):
        for key in list(row.keys()):
            if isinstance(row[key], str):
                row[key] = row[key].strip()

        lic_str = row.get('licitacion')
        dep_str = row.get('dependencia', 'S/D')
        if lic_str:
            lic_obj = Licitacion.objects.filter(num_procedimiento=lic_str).first()
            if not lic_obj:
                Licitacion.objects.create(num_procedimiento=lic_str, dependencia=dep_str)

        clave_sec = None
        for key, val in row.items():
            if str(key).strip().upper() == 'CLAVE':
                clave_sec = str(val).strip() if val else None
                break

        if clave_sec:
            medicamento = CatalogoMedicamento.objects.filter(clave_sector=clave_sec).first()
            if not medicamento:
                CatalogoMedicamento.objects.create(clave_sector=clave_sec, descripcion='Agregada por Contrato', denominacion_generica='PENDIENTE ASIGNAR')

    # Corrección Error 2: Evitar chocar con la base de datos al crear el Contrato
    def skip_row(self, instance, original, row, import_validation_errors=None):
        # El sistema default falla si no ignoramos manualmente el "choque"
        # Le decimos: "No te preocupes por la carátula, déjame que yo meta la Partida en el after_import_row"
        return False

    def get_or_init_instance(self, instance_loader, row):
        # Si el contrato ya existe, lo usamos. Si no, creamos la estructura base.
        instance, created = super().get_or_init_instance(instance_loader, row)
        return instance, created

    def after_import_row(self, row, row_result, **kwargs):
        if kwargs.get('dry_run'): return 
            
        num_contrato = row.get('numero_contrato')
        clave_sec = None
        cant_max, ampliacion, precio = 0, 0, 0.0
        hist_sol, hist_ent, vigentes = 0, 0, 0
        marcas_val, fab_val = "", "" # <--- Variables para pescar las marcas
        
        for key, val in row.items():
            k_upper = str(key).strip().upper()
            if k_upper == 'CLAVE': clave_sec = str(val).strip() if val else None
            # 👇 PESCAMOS LAS COLUMNAS DEL EXCEL 👇
            elif k_upper in ['MARCA', 'MARCAS', 'MARCA APROBADA']: marcas_val = str(val).strip() if val else ""
            elif k_upper in ['FABRICANTE', 'FABRICANTES', 'LABORATORIO']: fab_val = str(val).strip() if val else ""
            
            elif k_upper == 'CANTIDAD MAXIMA ASIGNADA':
                try: cant_max = int(float(val or 0))
                except: cant_max = 0
            elif k_upper == '20% AMPLIACION':
                try: ampliacion = int(float(val or 0))
                except: ampliacion = 0
            elif k_upper == 'PRECIO NETO':
                try: precio = float(val or 0.0)
                except: precio = 0.0
            elif k_upper == 'CANTIDAD EJERCIDA':
                try: hist_sol = int(float(val or 0))
                except: hist_sol = 0
            elif k_upper in ['CANTIDAD ENTREGADA', 'CANTIDAD ENTREGADO']:
                try: hist_ent = int(float(val or 0))
                except: hist_ent = 0
            elif 'ORDENES VIGENTES' in k_upper:
                try: vigentes = int(float(val or 0))
                except: vigentes = 0
                
        if num_contrato and clave_sec:
            contrato_obj = Contrato.objects.filter(numero_contrato=num_contrato).first()
            med_obj = CatalogoMedicamento.objects.filter(clave_sector=clave_sec).first()
            
            if contrato_obj and med_obj:
                ClaveContrato.objects.update_or_create(
                    contrato=contrato_obj, medicamento=med_obj,
                    defaults={
                        'marcas_aprobadas': marcas_val,         # <--- Lo guardamos
                        'fabricantes_aprobados': fab_val,       # <--- Lo guardamos
                        'cantidad_maxima': cant_max,
                        'cantidad_ampliada': ampliacion,
                        'precio_neto': precio,
                        'piezas_historicas_solicitadas': hist_sol,
                        'piezas_historicas_entregadas': hist_ent,
                        'piezas_vigentes_pendientes': vigentes
                    }
                )

class DocumentoContratoInline(admin.TabularInline):
    model = DocumentoContrato
    extra = 0
    fields = ('carpeta', 'archivo', 'descripcion')
    template = 'admin/contrato_s3_inline.html'

@admin.register(Contrato)
class ContratoAdmin(ImportExportModelAdmin): 
    resource_class = CargaMaestraContratoResource 
    
    list_per_page = 30
    list_display = ('numero_contrato',  'licitacion_origen', 'dependencia', 'empresa', 'fecha_inicio', 'fecha_fin', 'fianzas_badges', 'mostrar_monto', 'mostrar_avance', 'mostrar_abasto', 'boton_expediente', 'monto_penalizado')
    search_fields = ('numero_contrato', 'dependencia', 'fianzas__numero_fianza', 'licitacion_origen__num_procedimiento') 
    list_filter = ('empresa', 'fecha_fin', 'licitacion_origen')
    inlines = [FianzaContratoInline, ClaveContratoInline, DocumentoContratoInline]
    autocomplete_fields = ['licitacion_origen']
    change_form_template = "admin/licitaciones/licitacion/boton_contrato.html"

    fieldsets = (
        ('🏢 Datos Generales del Contrato', {'fields': ('empresa', 'numero_contrato', 'dependencia')}),
        ('📅 Vigencia', {'fields': ('fecha_inicio', 'fecha_fin') }),
        ('🤖 Vinculación', {'fields': ('licitacion_origen',), 'description': 'Selecciona la Licitación de origen.'}),
        ('📂 Expediente Físico/Servidor', {'fields': ('ruta_carpeta_servidor',), 'description': 'Pega la ruta de la carpeta compartida de tu red.'}),
    )

    def fianzas_badges(self, obj):
        fianzas = obj.fianzas.all()
        if not fianzas: return format_html('<span style="color: #ccc;">{}</span>', 'Sin Fianzas')
        badges = []
        for f in fianzas:
            badges.append(f'<span style="background-color: #17a2b8; color: white; padding: 3px 8px; border-radius: 10px; font-size: 10px; display: inline-block; margin-bottom: 3px;">{f.get_tipo_display()}: {f.numero_fianza}</span>')
        return format_html(''.join(badges))
    fianzas_badges.short_description = "Pólizas / Fianzas"

    def mostrar_monto(self, obj):
        return format_html('<b style="color: #28a745;">${}</b>', f"{obj.monto_total_contrato:,.2f}")
    mostrar_monto.short_description = "Monto Total Máximo"

    def import_action(self, request, *args, **kwargs):
        return redirect('admin:actualizar_avance_excel')
    
    def get_urls(self):
        urls = super().get_urls()
        custom_urls = [
            path('<path:object_id>/seleccionar-claves/', self.admin_site.admin_view(self.seleccionar_claves_view), name='seleccionar_claves_contrato'),
            path('actualizar-avance-excel/', self.admin_site.admin_view(self.actualizar_avance_excel_view), name='actualizar_avance_excel'),
        ]    
        return custom_urls + urls
    
    def boton_expediente(self, obj):
        if hasattr(obj, 'ruta_carpeta_servidor') and obj.ruta_carpeta_servidor:
            ruta_segura = obj.ruta_carpeta_servidor.replace('\\', '\\\\')
            return format_html('<button type="button" onclick="navigator.clipboard.writeText(\'{}\'); alert(\'¡Ruta copiada!\');" style="background-color: #6c757d; color: white; padding: 4px 10px; border: none; border-radius: 4px; font-size: 11px; font-weight: bold; cursor: pointer;">📋 Copiar Ruta</button>', ruta_segura)
        return mark_safe('<span style="color: #ccc;">-</span>')
    boton_expediente.short_description = "Expediente"

    def mostrar_avance(self, obj):
        avance = obj.porcentaje_avance
        color = 'green' if avance < 80 else ('orange' if avance <= 95 else 'red')
        return format_html('<b style="color: {};">{}%</b>', color, avance)
    mostrar_avance.short_description = 'Avance Financiero'

    def mostrar_abasto(self, obj):
        abasto = obj.porcentaje_abasto
        color = 'green' if abasto >= 95 else ('orange' if abasto >= 80 else 'red')
        return format_html('<b style="color: {};">{}%</b>', color, abasto)
    mostrar_abasto.short_description = 'Nivel de Abasto'

    def seleccionar_claves_view(self, request, object_id):
        contrato = self.get_object(request, object_id)
        if not contrato.licitacion_origen:
            messages.error(request, "Este contrato no tiene una Licitación de origen vinculada.")
            return redirect('admin:licitaciones_contrato_change', object_id)

        claves_ya_en_contrato = contrato.claves.values_list('medicamento_id', flat=True)
        partidas_ganadas = contrato.licitacion_origen.partidas.filter(resultado='Asignada').exclude(medicamento_id__in=claves_ya_en_contrato)

        if request.method == 'POST':
            partidas_seleccionadas = request.POST.getlist('partidas')
            claves_creadas = 0
            for partida_id in partidas_seleccionadas:
                partida = PartidaRequerimiento.objects.get(id=partida_id)
                ClaveContrato.objects.create(
                    contrato=contrato, medicamento=partida.medicamento,
                    precio_neto=partida.precio if partida.precio else 0,
                    cantidad_minima=partida.cantidad_minima if partida.cantidad_minima else 0,
                    cantidad_maxima=partida.cantidad_maxima if partida.cantidad_maxima else 0
                )
                claves_creadas += 1
            if claves_creadas > 0: messages.success(request, f"¡Éxito! Se agregaron {claves_creadas} claves al contrato.")
            return redirect('admin:licitaciones_contrato_change', object_id)

        context = {'title': f'Elegir Claves Ganadas: {contrato.numero_contrato}', 'contrato': contrato, 'partidas': partidas_ganadas, 'opts': self.model._meta, 'has_view_permission': self.has_view_permission(request, contrato)}
        return render(request, 'admin/licitaciones/licitacion/seleccionar_claves_contrato.html', context)

    def monto_penalizado(self, obj):
        ordenes = OrdenSuministro.objects.filter(partidas__clave_contrato__contrato=obj).distinct()
        try: total_multas = sum(float(orden.penalizacion_estimada) for orden in ordenes)
        except (ValueError, TypeError): total_multas = 0.0
            
        if total_multas > 0: return format_html('<span style="color: #dc3545; font-weight: bold;">- ${}</span>', f"{total_multas:,.2f}")
        return mark_safe('<span style="color: #28a745; font-weight: bold;">$0.00</span>')
    monto_penalizado.short_description = "Penalizaciones"

    def save_model(self, request, obj, form, change):
     super().save_model(request, obj, form, change)
     carpeta = request.POST.get('carpeta_contrato_masiva', '1. Contrato')
     for archivo in request.FILES.getlist('archivos_contrato'):
         DocumentoContrato.objects.create(
             contrato=obj,
             carpeta=carpeta,
             archivo=archivo,
             descripcion=archivo.name
         )

    def actualizar_avance_excel_view(self, request):
        if request.method == 'POST' and request.FILES.get('archivo_excel'):
            archivo = request.FILES['archivo_excel']
            wb = openpyxl.load_workbook(archivo, data_only=True)

            mapa_dep = {
                'IMSS': 'IMSS_ORDINARIO',
                'IMSS ORDINARIO': 'IMSS_ORDINARIO',
                'ISSSTE': 'ISSSTE',
                'BIENESTAR': 'IMSS_BIENESTAR',
                'IMSS BIENESTAR': 'IMSS_BIENESTAR',
                'IMSS-BIENESTAR': 'IMSS_BIENESTAR',
                'BIRMEX': 'BIRMEX',
                'PEMEX': 'PEMEX',
                'CONASAMA': 'CONASAMA',
                'CCINSHAE': 'CCINSHAE',
            }

            def _num_int(val):
                try:
                    return int(round(float(val))) if val not in (None, '', '.', '-') else 0
                except (ValueError, TypeError):
                    return 0

            def _num_dec(val):
                try:
                    return Decimal(str(round(float(val), 2))) if val not in (None, '', '.', '-') else Decimal('0.00')
                except (ValueError, TypeError):
                    return Decimal('0.00')

            contratos_creados = 0
            claves_actualizadas = 0
            claves_con_aumento = 0
            claves_nuevas = 0

            for nombre_hoja in wb.sheetnames:
                ws = wb[nombre_hoja]
                fila_header = None
                headers = {}
                for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), 1):
                    vals = [str(c).strip().upper() if c is not None else '' for c in row]
                    if any(v == 'CONTRATO' for v in vals) and any(v == 'CLAVE' for v in vals):
                        fila_header = r_idx
                        for c_idx, v in enumerate(vals):
                            if v and v not in headers:
                                headers[v] = c_idx
                        break

                if not fila_header:
                    continue

                def _col(row_vals, *nombres):
                    for n in nombres:
                        for h_key, idx in headers.items():
                            if n in h_key and idx < len(row_vals):
                                return row_vals[idx]
                    return None

                for row in ws.iter_rows(min_row=fila_header + 1, values_only=True):
                    num_contrato = str(_col(row, 'CONTRATO') or '').strip()
                    clave_raw = str(_col(row, 'CLAVE') or '').strip()
                    precio_raw = str(_col(row, 'PRECIO') or '').strip().upper()

                    if not num_contrato or num_contrato in ('.', '-', 'TOTAL') or not clave_raw or clave_raw in ('.', '-', 'TOTAL') or precio_raw == 'TOTAL':
                        continue

                    empresa_str = str(_col(row, 'EMPRESA', 'RAZON SOCIAL') or '').strip()
                    lic_str = str(_col(row, 'LICITACIÓN', 'LICITACION', 'EVENTO') or '').strip()
                    cliente_str = str(_col(row, 'CLIENTE', 'DEPENDENCIA') or nombre_hoja).strip().upper()
                    vigencia_str = str(_col(row, 'VIGENCIA') or '').strip()
                    vig_amp = _col(row, 'VIGENCIA AMPLIACION')
                    if hasattr(vig_amp, 'date'):
                        vig_amp = vig_amp.date()
                    elif not isinstance(vig_amp, date):
                        vig_amp = None

                    empresa_obj = None
                    if empresa_str and empresa_str != '.':
                        empresa_obj, _ = Empresa.objects.get_or_create(nombre=empresa_str)

                    dep_code = mapa_dep.get(cliente_str, 'OTRA')

                    lic_obj = None
                    if lic_str and lic_str != '.':
                        lic_obj, _ = Licitacion.objects.get_or_create(
                            num_procedimiento=lic_str,
                            defaults={'dependencia': dep_code, 'empresa': empresa_obj}
                        )

                    contrato_obj, creado_c = Contrato.objects.update_or_create(
                        numero_contrato=num_contrato,
                        defaults={
                            'empresa': empresa_obj,
                            'dependencia': dep_code,
                            'licitacion_origen': lic_obj,
                            'vigencia_texto': vigencia_str if vigencia_str != '.' else None,
                            'vigencia_ampliacion': vig_amp,
                        }
                    )
                    if creado_c:
                        contratos_creados += 1

                    med_obj = CatalogoMedicamento.objects.filter(clave_sector__iexact=clave_raw).first()
                    if not med_obj:
                        med_obj = CatalogoMedicamento.objects.filter(clave_sector__icontains=clave_raw).first()
                    if not med_obj:
                        desc = str(_col(row, 'DESCRIPCIÓN', 'DESCRIPCION') or 'Agregada por Excel de Contratos').strip()
                        med_obj = CatalogoMedicamento.objects.create(
                            clave_sector=clave_raw,
                            descripcion=desc,
                            denominacion_generica=desc,
                            denominacion_distintiva='',
                            fabricante='',
                            rfc_fabricante='',
                            pais_fabricacion='',
                            num_registro_sanitario='',
                            codigo_barras='',
                        )

                    cant_max = _num_int(_col(row, 'MÁXIMA EN UNIDADES', 'MAXIMA EN UNIDADES'))
                    ampliacion = _num_int(_col(row, '20 AMPLIACION', 'AMPLIACION'))
                    precio = _num_dec(_col(row, 'PRECIO'))
                    ej_2025 = _num_int(_col(row, 'EJERCIDO 2025'))
                    ent_2025 = _num_int(_col(row, 'ENTREGADO 2025'))
                    ej_2026 = _num_int(_col(row, 'EJERCIDO 2026'))
                    ent_2026 = _num_int(_col(row, 'ENTREGADO 2026'))
                    tot_ej = ej_2025 + ej_2026
                    tot_ent = ent_2025 + ent_2026

                    clave_obj = ClaveContrato.objects.filter(contrato=contrato_obj, medicamento=med_obj).first()
                    if clave_obj:
                        hubo_aumento = (
                            tot_ej > clave_obj.piezas_historicas_solicitadas or
                            tot_ent > clave_obj.piezas_historicas_entregadas or
                            ampliacion > clave_obj.cantidad_ampliada
                        )
                        clave_obj.cantidad_maxima = cant_max
                        clave_obj.cantidad_ampliada = ampliacion
                        clave_obj.precio_neto = precio
                        clave_obj.ejercido_2025 = ej_2025
                        clave_obj.entregado_2025 = ent_2025
                        clave_obj.ejercido_2026 = ej_2026
                        clave_obj.entregado_2026 = ent_2026
                        clave_obj.piezas_historicas_solicitadas = tot_ej
                        clave_obj.piezas_historicas_entregadas = tot_ent
                        clave_obj.save()
                        claves_actualizadas += 1
                        if hubo_aumento:
                            claves_con_aumento += 1
                    else:
                        ClaveContrato.objects.create(
                            contrato=contrato_obj,
                            medicamento=med_obj,
                            cantidad_maxima=cant_max,
                            cantidad_ampliada=ampliacion,
                            precio_neto=precio,
                            ejercido_2025=ej_2025,
                            entregado_2025=ent_2025,
                            ejercido_2026=ej_2026,
                            entregado_2026=ent_2026,
                            piezas_historicas_solicitadas=tot_ej,
                            piezas_historicas_entregadas=tot_ent,
                        )
                        claves_nuevas += 1

            messages.success(
                request,
                f"✅ Excel procesado sin duplicados: {contratos_creados} contratos nuevos, "
                f"{claves_nuevas} claves nuevas, {claves_actualizadas} claves revisadas/actualizadas "
                f"({claves_con_aumento} con aumento en cantidades)."
            )
            return redirect('admin:licitaciones_contrato_changelist')

        html = f"""
        <div style="max-width:520px; margin:40px auto; padding:28px; background:#fff; border-radius:12px; box-shadow:0 4px 20px rgba(0,0,0,0.08); font-family:sans-serif;">
            <h2 style="margin-top:0; color:#1e293b;">📥 Actualizar Avance de Contratos (Excel)</h2>
            <p style="color:#475569; font-size:14px;">Sube el archivo Excel con las pestañas que tengas (IMSS, ISSSTE, BIENESTAR, BIRMEX, PEMEX, CONASAMA, CCINSHAE). El sistema procesará solo las que existan y actualizará cantidades sin duplicar.</p>
            <form method="post" enctype="multipart/form-data">
                <input type="hidden" name="csrfmiddlewaretoken" value="{request.META.get('CSRF_COOKIE', '')}">
                <input type="file" name="archivo_excel" accept=".xlsx" required style="margin:15px 0; display:block;">
                <button type="submit" style="background:#16a34a; color:#fff; border:none; padding:10px 20px; border-radius:8px; font-weight:bold; cursor:pointer;">Subir y Actualizar Dashboard</button>
                <a href="/admin/licitaciones/contrato/" style="margin-left:12px; color:#64748b; text-decoration:none;">Cancelar</a>
            </form>
        </div>
        """
        return HttpResponse(html)
# ==========================================
# RECURSOS LOGÍSTICOS
# ==========================================
class ClaveContratoWidget(ForeignKeyWidget):
    def clean(self, value, row=None, **kwargs):
        num_contrato = str(row.get('numero_contrato', '')).strip()
        clave_sec = str(row.get('clave_medicamento', '')).strip()
        if num_contrato and clave_sec:
            return ClaveContrato.objects.filter(contrato__numero_contrato__iexact=num_contrato, medicamento__clave_sector__iexact=clave_sec).first()
        return None

class OrdenSuministroResource(resources.ModelResource):
    actions = ['marcar_como_canceladas']
    clave_contrato = fields.Field(column_name='clave_medicamento', attribute='clave_contrato', widget=ClaveContratoWidget(ClaveContrato, field='id'))
    clave_medicamento_historico = fields.Field(column_name='clave_medicamento', attribute='clave_medicamento_historico')
    numero_contrato_historico = fields.Field(column_name='numero_contrato', attribute='numero_contrato_historico')
    fecha_recepcion = fields.Field(column_name='fecha_recepcion', attribute='fecha_recepcion', widget=DateWidget(format='%Y-%m-%d'))
    fecha_limite = fields.Field(column_name='fecha_limite', attribute='fecha_limite', widget=DateWidget(format='%Y-%m-%d'))
    fecha_entrega_real = fields.Field(column_name='fecha_entrega_real', attribute='fecha_entrega_real', widget=DateWidget(format='%Y-%m-%d'))

    class Meta:
        model = OrdenSuministro
        fields = ('razon_social', 'numero_orden_suministro', 'numero_procedimiento_extra', 'numero_contrato_historico', 'clave_medicamento_historico', 'descripcion_medicamento', 'cantidad_solicitada', 'cantidad_entregada', 'precio_unitario', 'clues_destino', 'entidad_destino', 'nombre_unidad', 'fecha_recepcion', 'fecha_limite', 'fecha_entrega_real', 'clave_contrato', 'estatus')
        import_id_fields = ('numero_orden_suministro', 'clave_medicamento_historico')

    def before_import_row(self, row, **kwargs):
        for key in list(row.keys()):
            if isinstance(row[key], str): row[key] = row[key].strip()
        row['numero_contrato_historico'] = str(row.get('numero_contrato', '')).strip()
        row['clave_medicamento_historico'] = str(row.get('clave_medicamento', '')).strip()

        try:
            solicitada = int(float(row.get('cantidad_solicitada', 0) or 0))
            entregada = int(float(row.get('cantidad_entregada', 0) or 0))
        except (ValueError, TypeError):
            solicitada, entregada = 0, 0

        if entregada > 0:
            if entregada >= solicitada: row['estatus'] = 'ENTREGADA'
            else: row['estatus'] = 'PARCIAL'
        else: row['estatus'] = 'PENDIENTE'

class PartidaOrdenInline(admin.TabularInline):
    model = PartidaOrden
    extra = 1
    autocomplete_fields = ['medicamento']
    fields = ('clave_contrato', 'medicamento', 'cantidad_solicitada', 'precio_unitario', 'cantidad_entregada')

@admin.register(OrdenSuministro)
class OrdenSuministroAdmin(ImportExportModelAdmin):
    resource_class = OrdenSuministroResource
    inlines = [PartidaOrdenInline]
    list_per_page = 50
    list_display = ('razon_social', 'numero_orden_suministro', 'numero_contrato', 'dependencia', 'entidad_destino', 'almacen_entrega', 'piezas_solicitadas', 'piezas_entregadas', 'piezas_pendientes', 'estatus_logistico', 'monto_penalizacion', 'estatus', 'btn_surtir')
    search_fields = ('numero_orden_suministro', 'numero_contrato', 'dependencia', 'razon_social', 'entidad_destino', 'clues_destino', 'almacen_entrega', 'nombre_unidad')
    list_filter = ('razon_social', 'dependencia', 'estatus')
    list_editable = ('estatus',)

    fieldsets = (
        ('1. Datos del Documento', {'fields': ('tipo_documento', 'numero_orden_suministro', 'numero_contrato', 'fecha_recepcion', 'fecha_limite')}),
        ('2. Cliente / Dependencia', {'fields': ('razon_social', 'dependencia', 'entidad_destino', 'clues_destino', 'almacen_entrega', 'nombre_unidad')}),
        ('3. Logística y Estatus', {'fields': ('estatus', 'fecha_entrega_real', 'motivo_incidencia')}),
    )

    def get_queryset(self, request):
        return super().get_queryset(request).filter(tipo_documento='SUMINISTRO')

    def piezas_solicitadas(self, obj): return sum(p.cantidad_solicitada for p in obj.partidas.all())
    piezas_solicitadas.short_description = "Cant. Solicitada"

    def piezas_entregadas(self, obj):
        enviadas = sum((r.cantidad_entregada or 0) for r in obj.remisiones.exclude(estatus_viaje='RECHAZO'))
        total_solicitado = sum(p.cantidad_solicitada for p in obj.partidas.all())
        if enviadas >= total_solicitado and total_solicitado > 0: return format_html('<b style="color: #28a745;">{}</b>', f"{enviadas:,}") 
        return format_html('<b style="color: #007bff;">{}</b>', f"{enviadas:,}")
    piezas_entregadas.short_description = "Cant. Entregada"

    def piezas_pendientes(self, obj):
        enviadas = sum((r.cantidad_entregada or 0) for r in obj.remisiones.exclude(estatus_viaje='RECHAZO'))
        total_solicitado = sum(p.cantidad_solicitada for p in obj.partidas.all())
        pendientes = total_solicitado - enviadas
        if pendientes <= 0: return mark_safe('<b style="color: #28a745;">0</b>') 
        return format_html('<b style="color: #dc3545;">{}</b>', f"{pendientes:,}")
    piezas_pendientes.short_description = "Cant. Pendiente"

    def estatus_logistico(self, obj):
        color = "#6c757d"
        texto = obj.get_estatus_display()
        if obj.estatus == 'ENTREGADA': color = "#28a745"
        elif obj.estatus == 'PENDIENTE': color = "#ffc107"
        elif obj.estatus == 'DEVUELTA': color = "#dc3545"
        elif obj.estatus == 'PARCIAL': color = "#17a2b8"
        elif obj.estatus == 'NO_ATENDIDA': color = "#343a40"

        if obj.estatus in ['CANCELADA', 'CANCELADA_EVIDENCIA']:
            piezas_entregadas = sum((r.cantidad_entregada or 0) for r in obj.remisiones.exclude(estatus_viaje='RECHAZO'))
            if piezas_entregadas > 0:
                return format_html('<div style="text-align: center; line-height: 1.2;"><span style="background-color: #000; color: white; padding: 4px 8px; border-radius: 4px; font-weight: bold; font-size: 10px; display: block; margin-bottom: 2px;">🚨 CANCELADA (TIENE EVIDENCIA)</span><span style="font-size: 10px; color: #dc3545; font-weight: bold;">Se entregaron {} pzas</span></div>', f"{piezas_entregadas:,}")
            return mark_safe('<span style="background-color: #6f42c1; color: white; padding: 5px 10px; border-radius: 4px; font-weight: bold; font-size: 11px;">🚫 CANCELADA (Sin entregas)</span>')

        if obj.estatus in ['PENDIENTE', 'PARCIAL'] and obj.dias_atraso > 0:
            return format_html('<span style="background-color: #dc3545; color: white; padding: 5px 10px; border-radius: 4px; font-weight: bold; font-size: 11px;">⚠️ ATRASADA ({} DÍAS)</span>', obj.dias_atraso)

        return format_html('<span style="background-color: {}; color: white; padding: 5px 10px; border-radius: 4px; font-weight: bold; font-size: 11px;">{}</span>', color, texto)
    estatus_logistico.short_description = "Semáforo"

    def monto_penalizacion(self, obj):
        try: penalizacion = float(obj.penalizacion_estimada)
        except (ValueError, TypeError): penalizacion = 0.0
        if penalizacion > 0: return format_html('<span style="color: #dc3545; font-weight: bold;">- ${}</span>', f"{penalizacion:,.2f}")
        return mark_safe('<span style="color: #ccc;">$0.00</span>')
    monto_penalizacion.short_description = "Penalización Acumulada"
    
    def btn_surtir(self, obj):
        if obj.estatus == 'ENTREGADA': return mark_safe('<span style="color: green; font-weight:bold;">✔ Completada</span>')
        return format_html('<a class="button" href="{}/surtir/" style="background-color: #007bff; color:white; padding: 5px 10px; border-radius: 4px; text-decoration: none; font-weight:bold;">🚚 Surtir</a>', obj.id)
    btn_surtir.short_description = "Logística"

    def import_action(self, request, *args, **kwargs):
        return redirect('admin:importar_ordenes_suministro')
    
    def get_urls(self):
        urls = super().get_urls()
        custom_urls = [
            path('importar-ordenes/', self.admin_site.admin_view(self.importar_ordenes_view), name='importar_ordenes_suministro'),
            path('resumen-estados/', self.admin_site.admin_view(self.resumen_estados_view), name='resumen_estados_ordenes'),
            path('<path:object_id>/surtir/', self.admin_site.admin_view(self.surtir_orden_view), name='surtir_orden_logistica')
            ]
        return custom_urls + urls

    def surtir_orden_view(self, request, object_id):
        orden = self.get_object(request, object_id)
        claves_buscar = [p.clave_contrato.medicamento.clave_sector for p in orden.partidas.all() if p.clave_contrato and p.clave_contrato.medicamento]
        lotes_disponibles = Inventario.objects.filter(medicamento__clave_sector__in=claves_buscar, cantidad_disponible__gt=0).order_by('fecha_caducidad')
        total_solicitado = sum(p.cantidad_solicitada for p in orden.partidas.all())
        ya_enviado = sum(r.cantidad_entregada for r in orden.remisiones.all())
        falta_enviar = total_solicitado - ya_enviado

        if request.method == 'POST':
            lote_id, cantidad_a_enviar, folio_remision = request.POST.get('lote_id'), int(request.POST.get('cantidad', 0)), request.POST.get('folio_remision')
            if cantidad_a_enviar > 0 and lote_id and folio_remision:
                lote_seleccionado = Inventario.objects.get(id=lote_id)
                if cantidad_a_enviar > lote_seleccionado.cantidad_disponible:
                    messages.error(request, "No puedes enviar más piezas de las que hay en ese lote.")
                else:
                    lote_seleccionado.cantidad_disponible -= cantidad_a_enviar
                    lote_seleccionado.save()
                    RemisionEntrega.objects.create(orden=orden, folio_remision_factura=folio_remision, cantidad_entregada=cantidad_a_enviar, lote=lote_seleccionado.lote, caducidad=lote_seleccionado.fecha_caducidad)
                    orden.estatus = 'EN_RUTA'
                    orden.save()
                    messages.success(request, f"¡Camión en ruta! Se despacharon {cantidad_a_enviar} piezas con la remisión {folio_remision}.")
                    return redirect('admin:licitaciones_ordensuministro_changelist')

        context = {'title': f'Surtir Orden: {orden.numero_orden_suministro}', 'orden': orden, 'lotes': lotes_disponibles, 'falta_enviar': falta_enviar, 'opts': self.model._meta}
        return render(request, 'admin/licitaciones/ordensuministro/surtir_orden.html', context)

    @admin.action(description='🚫 Marcar seleccionadas como CANCELADAS')
    def marcar_como_canceladas(self, request, queryset):
        ordenes_procesadas, con_evidencia = 0, 0
        for orden in queryset:
            piezas_entregadas = sum((r.cantidad_entregada or 0) for r in orden.remisiones.exclude(estatus_viaje='RECHAZO'))
            if piezas_entregadas > 0:
                orden.estatus = 'CANCELADA_EVIDENCIA'
                con_evidencia += 1
            else:
                orden.estatus = 'CANCELADA'
            orden.save()
            ordenes_procesadas += 1
        if con_evidencia > 0: messages.warning(request, f"¡Atención! Se cancelaron {ordenes_procesadas} órdenes, {con_evidencia} CON EVIDENCIA.")
        else: messages.success(request, f"Se cancelaron {ordenes_procesadas} órdenes correctamente.")

    def get_actions(self, request):
        actions = super().get_actions(request)
        if not request.user.is_superuser and 'marcar_como_canceladas' in actions: del actions['marcar_como_canceladas']
        return actions

    def importar_ordenes_view(self, request):
        if request.method == 'POST' and request.FILES.get('archivo_ordenes'):
            import io
            from datetime import datetime

            archivo = request.FILES['archivo_ordenes']
            nombre_archivo = archivo.name.lower()

            def _parse_fecha(val):
                if not val or str(val).strip() in ('', 'None', 'nan', '-', '.'):
                    return None
                if hasattr(val, 'date'):
                    return val.date()
                if isinstance(val, date):
                    return val
                txt = str(val).strip().split(' ')[0]
                for fmt in ('%d/%m/%Y', '%Y-%m-%d', '%d-%m-%Y', '%Y/%m/%d'):
                    try:
                        return datetime.strptime(txt, fmt).date()
                    except ValueError:
                        continue
                return None

            def _num_int(val):
                try:
                    return int(round(float(str(val).replace(',', '').strip()))) if val not in (None, '', '.', '-') else 0
                except (ValueError, TypeError):
                    return 0

            def _num_dec(val):
                try:
                    return Decimal(str(round(float(str(val).replace(',', '').replace('$', '').strip()), 2))) if val not in (None, '', '.', '-') else Decimal('0.00')
                except (ValueError, TypeError):
                    return Decimal('0.00')

            def _normalizar_clave(raw):
                txt = str(raw or '').strip()
                if not txt:
                    return ''
                # IMSS Ordinario viene con espacios: "010 000 2540 00 00" -> "010.000.2540.00"
                partes = txt.split()
                if len(partes) >= 4 and '.' not in txt:
                    if partes[0] == '060':
                        return '.'.join(partes[:3])
                    return '.'.join(partes[:4])
                return txt

            # 1. Leer filas (soporta .csv y .xlsx)
            filas = []
            headers = []
            try:
                if nombre_archivo.endswith('.csv'):
                    raw_bytes = archivo.read()
                    try:
                        texto = raw_bytes.decode('utf-8-sig')
                    except UnicodeDecodeError:
                        texto = raw_bytes.decode('latin-1')
                    lector = csv.DictReader(io.StringIO(texto))
                    headers = [h.strip() for h in (lector.fieldnames or []) if h]
                    for r in lector:
                        filas.append({(k.strip() if k else ''): (v.strip() if isinstance(v, str) else v) for k, v in r.items()})
                elif nombre_archivo.endswith('.xlsx'):
                    wb = openpyxl.load_workbook(archivo, data_only=True)
                    ws = wb.active
                    rows_iter = ws.iter_rows(values_only=True)
                    primera = next(rows_iter, None)
                    if primera:
                        headers = [str(h).strip() if h is not None else '' for h in primera]
                        for row_vals in rows_iter:
                            if not any(v is not None and str(v).strip() != '' for v in row_vals):
                                continue
                            fila_dict = {}
                            for idx, h in enumerate(headers):
                                if h and idx < len(row_vals):
                                    val = row_vals[idx]
                                    fila_dict[h] = val.strip() if isinstance(val, str) else val
                            filas.append(fila_dict)
                else:
                    messages.error(request, "Formato no soportado. Sube un archivo .xlsx o .csv.")
                    return redirect('admin:importar_ordenes_suministro')
            except Exception as e:
                messages.error(request, f"Error al leer el archivo: {e}")
                return redirect('admin:importar_ordenes_suministro')

            # 2. Detectar automáticamente el tipo de archivo (IMSS Ordinario vs IMSS Bienestar)
            headers_lower = {h.lower(): h for h in headers}
            if 'numero_orden_suministro' in headers_lower and 'clave_medicamento' in headers_lower:
                origen = 'IMSS_BIENESTAR'
            elif 'orden' in headers_lower and 'cvearticulo' in headers_lower:
                origen = 'IMSS_ORDINARIO'
            # --- AQUÍ SE AGREGARÁ BIRMEX EN CUANTO DEFINAN SU FORMATO ---
            else:
                messages.error(request, f"No se reconoció el formato del archivo. Columnas detectadas: {', '.join(headers[:8])}")
                return redirect('admin:importar_ordenes_suministro')

            def _get(fila, *posibles):
                for p in posibles:
                    k_real = headers_lower.get(p.lower())
                    if k_real and k_real in fila:
                        return fila[k_real]
                return None

            ordenes_creadas = 0
            ordenes_actualizadas = 0

            for fila in filas:
                if origen == 'IMSS_BIENESTAR':
                    num_orden = str(_get(fila, 'numero_orden_suministro') or '').strip()
                    num_contrato = str(_get(fila, 'numero_contrato') or '').strip()
                    cant_sol = _num_int(_get(fila, 'cantidad_solicitada'))
                    precio = _num_dec(_get(fila, 'precio_unitario'))
                    clave_norm = _normalizar_clave(_get(fila, 'clave_medicamento'))
                    f_aut = _parse_fecha(_get(fila, 'fecha_autorizacion')) or timezone.now().date()
                    f_lim = _parse_fecha(_get(fila, 'fecha_limite_entrega')) or f_aut
                    entidad = str(_get(fila, 'entidad_destino') or '').strip()
                    clues = str(_get(fila, 'clues_destino') or '').strip()
                    almacen_ent = str(_get(fila, 'almacen_entrega') or '').strip()
                    nombre_uni = str(_get(fila, 'nombre_unidad') or '').strip()
                    razon_soc = str(_get(fila, 'razon_social') or '').strip()
                    est_raw = str(_get(fila, 'descripcion_estatus_orden_suministro', 'estatus') or '').strip().upper()
                else:  # IMSS_ORDINARIO
                    num_orden = str(_get(fila, 'orden') or '').strip()
                    num_contrato = str(_get(fila, 'contrato') or '').strip()
                    cant_sol = _num_int(_get(fila, 'cantidadSolicitada'))
                    precio = _num_dec(_get(fila, 'precio'))
                    clave_norm = _normalizar_clave(_get(fila, 'cveArticulo'))
                    f_aut = _parse_fecha(_get(fila, 'fechaExpedicion')) or timezone.now().date()
                    f_lim = _parse_fecha(_get(fila, 'fechaEntrega')) or f_aut
                    entidad = str(_get(fila, 'descripciónEntrega', 'descripcionEntrega') or '').strip()
                    clues = ''
                    almacen_ent = ''
                    nombre_uni = entidad
                    razon_soc = ''
                    est_raw = str(_get(fila, 'estatus') or '').strip().upper()

                if not num_orden:
                    continue

                if 'CANCEL' in est_raw:
                    estatus_nuevo = 'CANCELADA'
                elif 'ATENDID' in est_raw or 'ENTREGAD' in est_raw:
                    estatus_nuevo = 'ENTREGADA'
                else:
                    estatus_nuevo = 'PENDIENTE'

                orden_obj = OrdenSuministro.objects.filter(
                    numero_orden_suministro=num_orden,
                    tipo_documento='SUMINISTRO'
                ).first()

                if orden_obj:
                    orden_obj.dependencia = origen
                    orden_obj.numero_contrato = num_contrato or orden_obj.numero_contrato
                    orden_obj.entidad_destino = entidad or orden_obj.entidad_destino
                    orden_obj.clues_destino = clues or orden_obj.clues_destino
                    orden_obj.almacen_entrega = almacen_ent or orden_obj.almacen_entrega
                    orden_obj.nombre_unidad = nombre_uni or orden_obj.nombre_unidad
                    if razon_soc:
                        orden_obj.razon_social = razon_soc
                    orden_obj.fecha_recepcion = f_aut
                    orden_obj.fecha_limite = f_lim
                    # No sobrescribir ENTREGADA/PARCIAL a PENDIENTE si ya tiene avances
                    if estatus_nuevo in ('CANCELADA', 'ENTREGADA'):
                        orden_obj.estatus = estatus_nuevo
                    orden_obj.save()
                    ordenes_actualizadas += 1
                else:
                    orden_obj = OrdenSuministro.objects.create(
                        tipo_documento='SUMINISTRO',
                        dependencia=origen,
                        numero_orden_suministro=num_orden,
                        numero_contrato=num_contrato,
                        razon_social=razon_soc or None,
                        entidad_destino=entidad or None,
                        clues_destino=clues or None,
                        almacen_entrega=almacen_ent or None,
                        nombre_unidad=nombre_uni or None,
                        fecha_recepcion=f_aut,
                        fecha_limite=f_lim,
                        estatus=estatus_nuevo,
                    )
                    ordenes_creadas += 1

                # Vincular medicamento y clave_contrato sin duplicar partidas
                med_obj = CatalogoMedicamento.objects.filter(clave_sector__iexact=clave_norm).first() if clave_norm else None
                clave_contrato_obj = None
                if num_contrato and med_obj:
                    clave_contrato_obj = ClaveContrato.objects.filter(
                        contrato__numero_contrato__iexact=num_contrato,
                        medicamento=med_obj
                    ).first()

                partida = PartidaOrden.objects.filter(orden=orden_obj, clave_historica=clave_norm).first()
                if not partida and med_obj:
                    partida = PartidaOrden.objects.filter(orden=orden_obj, medicamento=med_obj).first()

                if partida:
                    partida.clave_contrato = clave_contrato_obj or partida.clave_contrato
                    partida.medicamento = med_obj or partida.medicamento
                    partida.cantidad_solicitada = cant_sol
                    partida.precio_unitario = precio
                    partida.clave_historica = clave_norm
                    partida.save()
                else:
                    PartidaOrden.objects.create(
                        orden=orden_obj,
                        clave_contrato=clave_contrato_obj,
                        medicamento=med_obj,
                        cantidad_solicitada=cant_sol,
                        precio_unitario=precio,
                        clave_historica=clave_norm,
                    )

            etiqueta = "IMSS Bienestar" if origen == 'IMSS_BIENESTAR' else "IMSS Ordinario"
            messages.success(
                request,
                f"✅ Archivo de {etiqueta} procesado sin duplicados: "
                f"{ordenes_creadas} órdenes nuevas y {ordenes_actualizadas} actualizadas."
            )
            return redirect('admin:licitaciones_ordensuministro_changelist')

        html = f"""
        <div style="max-width:540px; margin:40px auto; padding:28px; background:#fff; border-radius:12px; box-shadow:0 4px 20px rgba(0,0,0,0.08); font-family:sans-serif;">
            <h2 style="margin-top:0; color:#1e293b;">📥 Importar Órdenes de Suministro</h2>
            <p style="color:#475569; font-size:14px;">
                Sube el archivo de <b>IMSS Ordinario (.xlsx)</b> o <b>IMSS Bienestar (.csv)</b>.
                El sistema detectará el formato automáticamente, normalizará las claves y actualizará sin duplicar órdenes.
            </p>
            <form method="post" enctype="multipart/form-data">
                <input type="hidden" name="csrfmiddlewaretoken" value="{request.META.get('CSRF_COOKIE', '')}">
                <input type="file" name="archivo_ordenes" accept=".xlsx,.csv" required style="margin:15px 0; display:block;">
                <button type="submit" style="background:#0071e3; color:#fff; border:none; padding:10px 20px; border-radius:8px; font-weight:bold; cursor:pointer;">Subir y Procesar Órdenes</button>
                <a href="/admin/licitaciones/ordensuministro/" style="margin-left:12px; color:#64748b; text-decoration:none;">Cancelar</a>
            </form>
        </div>
        """
        return HttpResponse(html)
    def resumen_estados_view(self, request):
        import unicodedata

        def _limpiar(txt):
            if not txt:
                return ''
            txt = unicodedata.normalize('NFKD', str(txt).upper())
            return ''.join(c for c in txt if not unicodedata.combining(c)).strip()

        ESTADOS_MX = [
            ('BAJA CALIFORNIA SUR', ['BAJA CALIFORNIA SUR', 'B.C.S.', 'BCS']),
            ('BAJA CALIFORNIA', ['BAJA CALIFORNIA', 'B.C.']),
            ('CIUDAD DE MEXICO', ['CIUDAD DE MEXICO', 'CDMX', 'DISTRITO FEDERAL', 'D.F.']),
            ('ESTADO DE MEXICO', ['ESTADO DE MEXICO', 'EDO. DE MEXICO', 'EDO MEX', 'EDOMEX', 'MEXICO ORIENTE', 'MEXICO PONIENTE', 'TOLUCA', 'NAUCALPAN', 'ECATEPEC']),
            ('AGUASCALIENTES', ['AGUASCALIENTES']),
            ('CAMPECHE', ['CAMPECHE']),
            ('CHIAPAS', ['CHIAPAS']),
            ('CHIHUAHUA', ['CHIHUAHUA']),
            ('COAHUILA', ['COAHUILA']),
            ('COLIMA', ['COLIMA']),
            ('DURANGO', ['DURANGO']),
            ('GUANAJUATO', ['GUANAJUATO']),
            ('GUERRERO', ['GUERRERO']),
            ('HIDALGO', ['HIDALGO']),
            ('JALISCO', ['JALISCO']),
            ('MICHOACAN', ['MICHOACAN']),
            ('MORELOS', ['MORELOS']),
            ('NAYARIT', ['NAYARIT']),
            ('NUEVO LEON', ['NUEVO LEON']),
            ('OAXACA', ['OAXACA']),
            ('PUEBLA', ['PUEBLA']),
            ('QUERETARO', ['QUERETARO']),
            ('QUINTANA ROO', ['QUINTANA ROO']),
            ('SAN LUIS POTOSI', ['SAN LUIS POTOSI']),
            ('SINALOA', ['SINALOA']),
            ('SONORA', ['SONORA']),
            ('TABASCO', ['TABASCO']),
            ('TAMAULIPAS', ['TAMAULIPAS']),
            ('TLAXCALA', ['TLAXCALA']),
            ('VERACRUZ', ['VERACRUZ']),
            ('YUCATAN', ['YUCATAN']),
            ('ZACATECAS', ['ZACATECAS']),
        ]

        def _detectar_estado(orden):
            texto = _limpiar(f"{orden.entidad_destino or ''} {orden.nombre_unidad or ''}")
            for nombre_oficial, variantes in ESTADOS_MX:
                for v in variantes:
                    if v in texto:
                        return nombre_oficial
            return 'SIN ESTADO DEFINIDO'

        solo_activas = request.GET.get('solo_activas') == '1'
        qs = OrdenSuministro.objects.filter(tipo_documento='SUMINISTRO').prefetch_related('partidas')
        if solo_activas:
            qs = qs.exclude(estatus__in=['CANCELADA', 'CANCELADA_EVIDENCIA'])

        resumen = {}
        tot_ord_imss = 0
        tot_val_imss = 0.0
        tot_ord_bien = 0
        tot_val_bien = 0.0
        tot_ord_otras = 0
        tot_val_otras = 0.0

        for o in qs:
            estado = _detectar_estado(o)
            valor = float(o.valor_total or 0)
            if estado not in resumen:
                resumen[estado] = {
                    'ord_imss': 0, 'val_imss': 0.0,
                    'ord_bien': 0, 'val_bien': 0.0,
                    'ord_otras': 0, 'val_otras': 0.0,
                    'total_ord': 0, 'total_val': 0.0,
                }

            resumen[estado]['total_ord'] += 1
            resumen[estado]['total_val'] += valor

            if o.dependencia == 'IMSS_ORDINARIO':
                resumen[estado]['ord_imss'] += 1
                resumen[estado]['val_imss'] += valor
                tot_ord_imss += 1
                tot_val_imss += valor
            elif o.dependencia == 'IMSS_BIENESTAR':
                resumen[estado]['ord_bien'] += 1
                resumen[estado]['val_bien'] += valor
                tot_ord_bien += 1
                tot_val_bien += valor
            else:
                resumen[estado]['ord_otras'] += 1
                resumen[estado]['val_otras'] += valor
                tot_ord_otras += 1
                tot_val_otras += valor

        filas_ordenadas = sorted(resumen.items(), key=lambda x: x[1]['total_val'], reverse=True)
        total_ordenes_global = tot_ord_imss + tot_ord_bien + tot_ord_otras
        total_valor_global = tot_val_imss + tot_val_bien + tot_val_otras

        filas_html = ""
        for est, d in filas_ordenadas:
            filas_html += f"""
            <tr>
                <td style="font-weight:700; color:#1e293b;">{est}</td>
                <td style="text-align:center;">{d['ord_imss']:,}</td>
                <td style="text-align:right; color:#0369a1;">${d['val_imss']:,.2f}</td>
                <td style="text-align:center;">{d['ord_bien']:,}</td>
                <td style="text-align:right; color:#15803d;">${d['val_bien']:,.2f}</td>
                <td style="text-align:center; font-weight:700;">{d['total_ord']:,}</td>
                <td style="text-align:right; font-weight:700; color:#0f172a;">${d['total_val']:,.2f}</td>
            </tr>
            """

        btn_filtro = (
            '<a href="?" style="background:#475569; color:#fff; padding:8px 14px; border-radius:8px; text-decoration:none; font-size:13px; font-weight:600;">Ver Todas (Incl. Canceladas)</a>'
            if solo_activas else
            '<a href="?solo_activas=1" style="background:#0071e3; color:#fff; padding:8px 14px; border-radius:8px; text-decoration:none; font-size:13px; font-weight:600;">Ocultar Canceladas</a>'
        )

        html = f"""
        <html>
        <head><title>Resumen por Estado - Órdenes de Suministro</title></head>
        <body style="font-family:'Segoe UI',sans-serif; background:#f1f5f9; margin:0; padding:28px;">
            <div style="max-width:1100px; margin:0 auto;">
                <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:20px;">
                    <div>
                        <h2 style="margin:0; color:#0f172a;">🗺️ Cuantificación de Órdenes por Estado</h2>
                        <span style="color:#64748b; font-size:13px;">Desglose de valores ($) y cantidad de órdenes: IMSS Ordinario vs. IMSS Bienestar</span>
                    </div>
                    <div style="display:flex; gap:10px;">
                        {btn_filtro}
                        <a href="/admin/licitaciones/ordensuministro/" style="background:#e2e8f0; color:#1e293b; padding:8px 14px; border-radius:8px; text-decoration:none; font-size:13px; font-weight:600;">⬅ Volver a Órdenes</a>
                    </div>
                </div>

                <div style="display:grid; grid-template-columns:repeat(4, 1fr); gap:14px; margin-bottom:22px;">
                    <div style="background:#fff; padding:16px; border-radius:12px; box-shadow:0 2px 8px rgba(0,0,0,0.05);">
                        <div style="font-size:12px; color:#64748b; font-weight:600;">TOTAL ÓRDENES</div>
                        <div style="font-size:26px; font-weight:800; color:#0f172a;">{total_ordenes_global:,}</div>
                    </div>
                    <div style="background:#fff; padding:16px; border-radius:12px; box-shadow:0 2px 8px rgba(0,0,0,0.05); border-left:4px solid #0284c7;">
                        <div style="font-size:12px; color:#0369a1; font-weight:600;">IMSS ORDINARIO</div>
                        <div style="font-size:22px; font-weight:800; color:#0369a1;">{tot_ord_imss:,} órdenes</div>
                        <div style="font-size:13px; color:#475569;">${tot_val_imss:,.2f}</div>
                    </div>
                    <div style="background:#fff; padding:16px; border-radius:12px; box-shadow:0 2px 8px rgba(0,0,0,0.05); border-left:4px solid #16a34a;">
                        <div style="font-size:12px; color:#15803d; font-weight:600;">IMSS BIENESTAR</div>
                        <div style="font-size:22px; font-weight:800; color:#15803d;">{tot_ord_bien:,} órdenes</div>
                        <div style="font-size:13px; color:#475569;">${tot_val_bien:,.2f}</div>
                    </div>
                    <div style="background:#fff; padding:16px; border-radius:12px; box-shadow:0 2px 8px rgba(0,0,0,0.05); border-left:4px solid #7c3aed;">
                        <div style="font-size:12px; color:#6d28d9; font-weight:600;">VALOR TOTAL GLOBAL</div>
                        <div style="font-size:22px; font-weight:800; color:#0f172a;">${total_valor_global:,.2f}</div>
                    </div>
                </div>

                <div style="background:#fff; border-radius:12px; box-shadow:0 2px 12px rgba(0,0,0,0.06); overflow:hidden;">
                    <table style="width:100%; border-collapse:collapse; font-size:14px;">
                        <thead>
                            <tr style="background:#1e293b; color:#fff;">
                                <th style="padding:12px; text-align:left;">Estado</th>
                                <th style="padding:12px; text-align:center;">Órdenes IMSS Ord.</th>
                                <th style="padding:12px; text-align:right;">Valor IMSS Ord. ($)</th>
                                <th style="padding:12px; text-align:center;">Órdenes IMSS Bien.</th>
                                <th style="padding:12px; text-align:right;">Valor IMSS Bien. ($)</th>
                                <th style="padding:12px; text-align:center;">Total Órdenes</th>
                                <th style="padding:12px; text-align:right;">Valor Total ($)</th>
                            </tr>
                        </thead>
                        <tbody>
                            {filas_html}
                        </tbody>
                        <tfoot>
                            <tr style="background:#f8fafc; font-weight:800; border-top:2px solid #cbd5e1;">
                                <td style="padding:12px;">TOTAL GENERAL</td>
                                <td style="padding:12px; text-align:center;">{tot_ord_imss:,}</td>
                                <td style="padding:12px; text-align:right; color:#0369a1;">${tot_val_imss:,.2f}</td>
                                <td style="padding:12px; text-align:center;">{tot_ord_bien:,}</td>
                                <td style="padding:12px; text-align:right; color:#15803d;">${tot_val_bien:,.2f}</td>
                                <td style="padding:12px; text-align:center;">{total_ordenes_global:,}</td>
                                <td style="padding:12px; text-align:right;">${total_valor_global:,.2f}</td>
                            </tr>
                        </tfoot>
                    </table>
                </div>
            </div>
        </body>
        </html>
        """
        return HttpResponse(html)
# ==========================================
# REGISTRO DEL NUEVO MÓDULO DE INVENTARIO
# ==========================================

# 1. Traductores Inteligentes para limpiar basura del Excel
class AlmacenSeguroWidget(ForeignKeyWidget):
    def clean(self, value, row=None, **kwargs):
        val = str(value).strip() if value else ''
        if val:
            almacen, _ = self.model.objects.get_or_create(nombre=val)
            return almacen
        return None

class MedicamentoSeguroWidget(ForeignKeyWidget):
    def clean(self, value, row=None, **kwargs):
        clave = str(value).strip() if value else ''
        if not clave:
            return None
            
        socio_nombre = str(row.get('SOCIO COMERCIAL', '')).strip()
        fab_nombre = str(row.get('FABRICANTE', '')).strip()
        desc = str(row.get('DESCRIPCIÓN', 'Agregado por Excel')).strip()
        
        # 1. Resolver el Socio Comercial si viene en el Excel
        socio_obj = None
        if socio_nombre and socio_nombre.upper() not in ['N/A', 'NONE', 'NULL', 'SIN ASIGNAR', 'SIN LABORATORIO', '']:
            # Buscamos o creamos el laboratorio al vuelo
            from .models import SocioComercial # Asegurar que lo importa
            socio_obj, _ = SocioComercial.objects.get_or_create(nombre=socio_nombre)

        # 2. Buscar si ya existe la clave CON ese socio comercial específico
        med = None
        if socio_obj:
            med = self.model.objects.filter(clave_sector=clave, socio_contacto=socio_obj).first()
            
        # Si no lo encontró con el socio, busca la clave genérica
        if not med:
            med = self.model.objects.filter(clave_sector=clave).first()

        # 3. Si de plano no existe, lo creamos con TODOS los datos
        if not med:
            med = self.model.objects.create(
                clave_sector=clave,
                descripcion=desc,
                denominacion_generica=desc,
                fabricante=fab_nombre,
                socio_contacto=socio_obj
            )
        else:
            # 4. MAGIA: Si ya existía pero estaba "pelón", lo actualizamos con los datos del Excel
            modificado = False
            if not med.socio_contacto and socio_obj:
                med.socio_contacto = socio_obj
                modificado = True
            if not med.fabricante and fab_nombre:
                med.fabricante = fab_nombre
                modificado = True
                
            if modificado:
                med.save()
                
        return med

# 2. El "Mapa" (Resource) principal
class InventarioResource(resources.ModelResource):
    almacen = fields.Field(
        column_name='almacen__nombre',
        attribute='almacen',
        widget=AlmacenSeguroWidget(Almacen, 'nombre')
    )
    medicamento = fields.Field(
        column_name='CLAVE SECTOR',
        attribute='medicamento',
        widget=MedicamentoSeguroWidget(CatalogoMedicamento, 'clave_sector')
    )
    
    # Campos visuales que solo sirven al descargar
    descripcion = fields.Field(attribute='medicamento__denominacion_generica', column_name='DESCRIPCIÓN', readonly=True)
    fabricante = fields.Field(attribute='medicamento__fabricante', column_name='FABRICANTE', readonly=True)
    socio_comercial = fields.Field(attribute='medicamento__socio_contacto__nombre', column_name='SOCIO COMERCIAL', readonly=True)

    class Meta:
        model = Inventario
        fields = ('almacen', 'medicamento', 'descripcion', 'socio_comercial', 'fabricante', 'tipo_producto', 'lote', 'fecha_caducidad', 'cantidad_disponible')
        export_order = fields
        import_id_fields = ('medicamento', 'lote')

    def before_import_row(self, row, **kwargs):
        # 1. Limpiar y forzar el tipo de producto
        val_tipo = str(row.get('tipo_producto', '')).strip().upper()
        if 'GEN' in val_tipo:
            row['tipo_producto'] = 'GENERICO'
        else:
            row['tipo_producto'] = 'COMERCIAL'

        # 2. Rellenar Fechas de Caducidad vacías
        val_fecha = str(row.get('fecha_caducidad', '')).strip()
        if not val_fecha or val_fecha.upper() in ['N/A', 'NONE', 'NULL', 'S/F']:
            row['fecha_caducidad'] = '2030-12-31'
            
# ==========================================
# --- REPORTE DE INVENTARIO "CHULO" ---
# ==========================================
@admin.action(description='📊 Descargar Inventario Ejecutivo (Excel Especial)')
def exportar_inventario_personalizado(modeladmin, request, queryset):
    response = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    response['Content-Disposition'] = f'attachment; filename="Inventario_Detallado_{settings.SITE_BRAND}.xlsx"'
    
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Inventario Actual"

    font_cabecera = Font(bold=True, color="000000")
    fill_cabecera = PatternFill("solid", fgColor="D9D9D9")
    alineacion_centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
    alineacion_izq = Alignment(horizontal="left", vertical="center", wrap_text=True)
    borde_delgado = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

    encabezados = ['ALMACÉN', 'CLAVE SECTOR', 'DESCRIPCIÓN', 'SOCIO COMERCIAL', 'FABRICANTE', 'TIPO', 'LOTE', 'CADUCIDAD', 'EXISTENCIA']
    ws.append(encabezados)

    for col_num, header in enumerate(encabezados, 1):
        celda = ws.cell(row=1, column=col_num)
        celda.font = font_cabecera
        celda.fill = fill_cabecera
        celda.alignment = alineacion_centro
        celda.border = borde_delgado

    for item in queryset:
        med = item.medicamento
        socio = med.socio_contacto.nombre if med.socio_contacto else "SIN ASIGNAR"
        
        fila = [
            item.almacen.nombre if item.almacen else "BODEGA CENTRAL",
            med.clave_sector,
            med.denominacion_generica,
            socio,
            med.fabricante,
            item.get_tipo_producto_display(),
            item.lote,
            item.fecha_caducidad.strftime('%d/%m/%Y') if item.fecha_caducidad else "S/F",
            item.cantidad_disponible
        ]
        ws.append(fila)
        
        r = ws.max_row
        for c in range(1, 10):
            celda = ws.cell(row=r, column=c)
            celda.border = borde_delgado
            celda.alignment = alineacion_centro if c != 3 else alineacion_izq

    ws.column_dimensions['A'].width = 20
    ws.column_dimensions['B'].width = 18
    ws.column_dimensions['C'].width = 45
    ws.column_dimensions['D'].width = 25
    ws.column_dimensions['E'].width = 25
    ws.column_dimensions['F'].width = 15
    ws.column_dimensions['G'].width = 15
    ws.column_dimensions['H'].width = 15
    ws.column_dimensions['I'].width = 12

    wb.save(response)
    return response

@admin.register(Inventario)
class InventarioAdmin(ImportExportModelAdmin):
    resource_class = InventarioResource
    list_per_page = 50
    list_display = ('almacen', 'medicamento', 'tipo_producto', 'lote', 'fecha_caducidad', 'cantidad_disponible', 'fecha_ingreso')
    search_fields = ('medicamento__clave_sector', 'medicamento__denominacion_generica', 'lote')
    list_filter = ('tipo_producto', 'almacen', 'fecha_caducidad',)
    autocomplete_fields = ['medicamento']
    actions = [exportar_inventario_personalizado]

@admin.register(RemisionEntrega)
class RemisionEntregaAdmin(admin.ModelAdmin):
    list_per_page = 50
    list_display = ('folio_remision_factura', 'orden_vinculada', 'cantidad_entregada', 'estatus_viaje', 'imprimir_pdf')
    search_fields = ('folio_remision_factura', 'lote', 'orden__numero_orden_suministro')
    list_filter = ('estatus_viaje',)

    fieldsets = (
        ('📦 Datos del Viaje', {'fields': ('orden', 'folio_remision_factura', 'cantidad_entregada', 'lote', 'caducidad')}),
        ('🚚 Logística y Comprobación', {'fields': ('estatus_viaje', 'archivo_evidencia')}),
        ('🔴 Incidencias: Rechazo', {'fields': ('motivo_rechazo', 'evidencia_rechazo')}),
    )

    def orden_vinculada(self, obj): return obj.orden.numero_orden_suministro
    orden_vinculada.short_description = "OPM Vinculada"

    def imprimir_pdf(self, obj):
        return format_html('<a class="button" href="{}/pdf/" style="background-color: #e74c3c; color:white; padding: 5px 10px; border-radius: 4px; text-decoration: none; font-weight:bold;"><i class="fas fa-file-pdf"></i> Generar PDF</a>', obj.id)
    imprimir_pdf.short_description = "Formato Oficial"

    def get_urls(self):
        urls = super().get_urls()
        custom_urls = [path('<path:object_id>/pdf/', self.admin_site.admin_view(self.generar_remision_pdf_view), name='generar_remision_pdf')]
        return custom_urls + urls

    def generar_remision_pdf_view(self, request, object_id):
        from django.template.loader import render_to_string
        import io
        try: from xhtml2pdf import pisa
        except ImportError:
            messages.error(request, "Falta instalar xhtml2pdf. Ejecuta: pip install xhtml2pdf")
            return redirect('admin:licitaciones_remisionentrega_changelist')

        remision = self.get_object(request, object_id)
        orden = remision.orden
        
        num_contrato_hist, clave_hist, desc_hist, precio_hist = getattr(orden, 'numero_contrato_historico', None), getattr(orden, 'clave_medicamento_historico', None), getattr(orden, 'descripcion_medicamento', None), getattr(orden, 'precio_unitario', "0.00")
        
        contrato_vinculado, empresa_emisora = None, None
        primera_partida = orden.partidas.first()
        if primera_partida and hasattr(primera_partida, 'clave_contrato') and primera_partida.clave_contrato:
            contrato_vinculado = primera_partida.clave_contrato.contrato
        if not contrato_vinculado and num_contrato_hist:
            contrato_vinculado = Contrato.objects.filter(numero_contrato__iexact=num_contrato_hist).first()

        if contrato_vinculado:
            empresa_emisora, numero_contrato_final = contrato_vinculado.empresa, contrato_vinculado.numero_contrato
        else: numero_contrato_final = num_contrato_hist or "S/D"

        cliente_final = getattr(orden, 'dependencia', '') or getattr(orden, 'razon_social', '') or "S/D"
        cliente_upper = cliente_final.upper()
        if "SAGO" in cliente_upper or "GAMS" in cliente_upper or "GSM" in cliente_upper:
            cliente_final = getattr(orden, 'entidad_destino', '') or getattr(orden, 'nombre_unidad', '') or "DEPENDENCIA NO ESPECIFICADA"
        dependencia_str = (getattr(orden, 'dependencia', '') or '').upper()

        contexto = {
            'remision': remision, 'orden': orden, 'empresa': empresa_emisora, 'numero_contrato_final': numero_contrato_final,
            'cliente_final': cliente_final, 'dependencia_str': dependencia_str, 'clave_hist': clave_hist, 'desc_hist': desc_hist,
            'precio_hist': precio_hist, 'fecha_actual': getattr(remision, 'fecha_despacho', timezone.now().date()),
        }

        html_string = render_to_string('admin/licitaciones/remisionentrega/pdf/formato_remision.html', contexto)
        result_file = io.BytesIO()
        pisa_status = pisa.CreatePDF(html_string, dest=result_file)
        
        if not pisa_status.err:
            response = HttpResponse(result_file.getvalue(), content_type='application/pdf')
            response['Content-Disposition'] = f'inline; filename="Remision_{dependencia_str}_{remision.folio_remision_factura}.pdf".replace(" ", "_")'
            return response
        messages.error(request, "Error al procesar el documento PDF.")
        return redirect('admin:licitaciones_remisionentrega_changelist')

# ==========================================
# 🚀 MÓDULO: COTIZACIONES Y VENTAS DIRECTAS
# ==========================================
class CotizacionForm(forms.ModelForm):
    archivos_bases = MultipleFileField(
        required=False,
        label="📂 Subir múltiples Bases a la vez (Amazon S3)",
        help_text="Puedes seleccionar 15 o más archivos juntos manteniendo presionado Ctrl o Shift."
    )
    pegar_excel = forms.CharField(label="📥 Carga Masiva (Pegar desde Excel)", required=False, widget=forms.Textarea(attrs={'rows': 6, 'placeholder': 'Ejemplo:\n1\t010.000.4434.00\tPARACETAMOL 500MG\t500\t1000'}), help_text="NUEVO FORMATO: Solo 3 o 4 columnas: PARTIDA | CLAVE | (OPCIONAL: PIEZAS MIN) | PIEZAS MAX.")
    fecha_apertura = forms.DateTimeField(label="Fecha y hora de apertura", required=False, widget=forms.DateTimeInput(format='%Y-%m-%dT%H:%M', attrs={'type': 'datetime-local'}))
    class Meta: model = Cotizacion; fields = '__all__'

class PartidaCotizacionInline(admin.TabularInline):
    model = PartidaCotizacion
    extra = 0
    autocomplete_fields = ['medicamento']  
    fields = ('medicamento', 'cantidad', 'precio_unitario', 'importe_visual')
    readonly_fields = ('importe_visual',)

    def importe_visual(self, obj):
        if obj.cantidad and obj.precio_unitario: return format_html('<b>${}</b>', "{:,.2f}".format(float(obj.cantidad) * float(obj.precio_unitario)))
        return "$0.00"
    importe_visual.short_description = "Importe"

@admin.register(Cotizacion)
class CotizacionAdmin(admin.ModelAdmin):
    list_per_page = 30
    form = CotizacionForm
    inlines = [PartidaCotizacionInline, DocumentoBaseCotizacionInline]
    change_form_template = "admin/licitaciones/cotizacion/change_form.html"
    list_display = ('folio', 'tipo_procedimiento', 'cliente_visual', 'fecha_emision', 'fecha_apertura', 'total_cotizado', 'estatus_badge', 'btn_convertir')
    search_fields = ('folio', 'razon_social', 'dependencia')
    list_filter = ('tipo_procedimiento', 'estatus', 'fecha_emision')
    actions = [exportar_analisis_unificado, exportar_socios_unificado]

    fieldsets = (
        ('📄 Datos del Evento', {'fields': ('tipo_procedimiento', 'empresa', 'folio', 'fecha_emision', 'fecha_apertura', 'vigencia_dias', 'archivos_bases')}),
        ('🏢 Cliente', {'fields': ('razon_social', 'dependencia')}),
        ('🚦 Estatus', {'fields': ('estatus',)}),
        ('⚡ Carga Automática (Excel)', {'fields': ('pegar_excel',)}),
    )

    def save_model(self, request, obj, form, change):
        super().save_model(request, obj, form, change) 
        datos_excel = form.cleaned_data.get('pegar_excel')
        if datos_excel:
            import io, csv
            from django.db import transaction
            import re
            
            importes_agregados, claves_nuevas, claves_rechazadas = 0, [], []
            f = io.StringIO(datos_excel.replace('\r\n', '\n').replace('\r', '\n'))
            
            patron_clave = re.compile(r'^(\d{3}\.\d{3}\.\d{4}\.\d{2}|060\.\d{3}\.\d{4})$')
            
            for columnas in csv.reader(f, dialect='excel-tab'):
                if not columnas or not "".join(columnas).strip(): continue
                try:
                    with transaction.atomic():
                        if len(columnas) == 3:
                            clave_val = columnas[1].strip()
                            max_str = columnas[2].strip().replace(',', '').replace(' ', '')
                        elif len(columnas) >= 4:
                            clave_val = columnas[1].strip()
                            max_str = columnas[3].strip().replace(',', '').replace(' ', '')
                        else:
                            continue
                            
                        if not clave_val or not max_str: continue
                        
                        # 👇 EL CANDADO DE TITANIO (Validación Regex) 👇
                        if not patron_clave.match(clave_val):
                            claves_rechazadas.append(clave_val)
                            continue # 🛑 SALTA ESTA FILA Y NO LA GUARDA
                            
                        cantidad_final = int(float(max_str))
                        
                        medicamento_db = CatalogoMedicamento.objects.filter(clave_sector=clave_val).first()
                        if not medicamento_db:
                            medicamento_db = CatalogoMedicamento.objects.create(
                                clave_sector=clave_val, 
                                descripcion='⚠️ PENDIENTE DE ACTUALIZAR', 
                                denominacion_generica='⚠️ PENDIENTE DE ACTUALIZAR', 
                                fabricante=''
                            )
                            claves_nuevas.append(clave_val)
                            
                        PartidaCotizacion.objects.create(cotizacion=obj, medicamento=medicamento_db, cantidad=cantidad_final, precio_unitario=0.00)
                        importes_agregados += 1
                except Exception as e: 
                    continue 
            if importes_agregados > 0: messages.success(request, f"¡Éxito! Se cargaron {importes_agregados} partidas.")
            if claves_nuevas: messages.warning(request, f"🔔 Se crearon {len(claves_nuevas)} CLAVES NUEVAS con descripción 'PENDIENTE'.")
            if claves_rechazadas:
                rechazadas_str = ", ".join(list(set(claves_rechazadas))[:10])
                messages.error(request, f"🛑 BLOQUEO DE SEGURIDAD: Se rechazaron {len(claves_rechazadas)} claves por no cumplir el formato estricto de 12 dígitos (XXX.XXX.XXXX.XX). Ejemplos: {rechazadas_str}")

        for archivo in request.FILES.getlist('archivos_bases'):
            DocumentoBaseLicitacion.objects.create(
               cotizacion=obj,
               archivo=archivo,
               descripcion=archivo.name
            )

    def get_urls(self):
        urls = super().get_urls()
        custom_urls = [
            path('<path:object_id>/convertir-pedido/', self.admin_site.admin_view(self.convertir_pedido_view), name='convertir_cotizacion_pedido'),
            path('<path:object_id>/exportar-analisis/', self.admin_site.admin_view(self.exportar_analisis_view), name='exportar_analisis_cotizacion'),
            path('<path:object_id>/exportar-reporte-laboratorios/', self.admin_site.admin_view(self.exportar_reporte_laboratorios_view), name='exportar_reporte_laboratorios_cotizacion'),
            path('<path:object_id>/notificar-socios/', self.admin_site.admin_view(self.notificar_socios_view), name='notificar_socios_cotizacion'),
            path('<path:object_id>/notificar-resultados/', self.admin_site.admin_view(self.notificar_resultados_view), name='notificar_resultados_cotizacion'),
        ]
        return custom_urls + urls

    def exportar_analisis_view(self, request, object_id):
        return exportar_analisis_unificado(self, request, Cotizacion.objects.filter(id=object_id))

    def exportar_reporte_laboratorios_view(self, request, object_id):
        return exportar_socios_unificado(self, request, Cotizacion.objects.filter(id=object_id))

    def notificar_socios_view(self, request, object_id):
        from django.template.loader import render_to_string
        from django.utils.html import strip_tags
        from django.conf import settings
        
        try: cotizacion = Cotizacion.objects.get(id=object_id)
        except Cotizacion.DoesNotExist: return redirect('admin:licitaciones_cotizacion_changelist')
            
        socios_dict = {}
        nombre_a_id = {}
        
        for p in cotizacion.partidas_cotizacion.all():
            if not p.medicamento: continue
            meds_relacionados = CatalogoMedicamento.objects.filter(clave_sector=p.medicamento.clave_sector)
            for med in meds_relacionados:
                socio = med.socio_contacto
                if socio:
                    # Agrupar por nombre exacto para fusionar duplicados
                    nombre_key = socio.nombre.strip().upper()
                    if nombre_key not in nombre_a_id:
                        nombre_a_id[nombre_key] = socio.id
                        socios_dict[socio.id] = {'socio': socio, 'partidas': [], 'correos_set': set()}
                    
                    rep_id = nombre_a_id[nombre_key]
                    
                    if p not in socios_dict[rep_id]['partidas']: 
                        socios_dict[rep_id]['partidas'].append(p)
                        
                    if socio.correos:
                        for c in socio.correos.split(','):
                            if c.strip(): socios_dict[rep_id]['correos_set'].add(c.strip())

        if request.method == 'POST':
            socios_seleccionados = request.POST.getlist('socios')
            archivos_adjuntos = request.FILES.getlist('adjuntos')
            empresa_emisora = Empresa.objects.get(id=request.POST.get('empresa_emisora'))
            
            nombre_empresa_up = empresa_emisora.nombre.upper()
            observaciones_extra = request.POST.get('observaciones_extra', '').strip()
            lista_respuesta = ["sagomedical.licitaciones@gmail.com"] if "SAGO" in nombre_empresa_up else (["gsm.licitaciones@gmail.com"] if "GSM" in nombre_empresa_up else ["licitaciones2@gpharma.com"])
            if empresa_emisora.correos_notificacion: lista_respuesta.extend([c.strip() for c in empresa_emisora.correos_notificacion.split(',') if c.strip()])

            remitente = empresa_emisora.correo_remitente if empresa_emisora.correo_remitente else "notificaciones@jcv-sistemas.lat"
            from_email_str = f'"{empresa_emisora.nombre}" <{remitente}>'
            conexion_dinamica = get_connection()
            correos_enviados = 0
            
            f_apertura = cotizacion.fecha_apertura.strftime('%d/%m/%Y %H:%M') if cotizacion.fecha_apertura else 'Por definir'
            
            for s_id in socios_seleccionados:
                data = socios_dict.get(int(s_id))
                if not data: continue
                socio = data['socio']
                destinatarios = list(data['correos_set'])
                if not destinatarios: continue
                
                color_empresa = "#8B0000" if "SAGO" in nombre_empresa_up else ("#005b96" if "GAMS" in nombre_empresa_up else ("#218838" if "GSM" in nombre_empresa_up else "#3498db"))
                
                items = [{'partida': i+1, 'clave': p.medicamento.clave_sector, 'descripcion': p.medicamento.descripcion or p.medicamento.denominacion_generica or "Sin descripción registrada", 'cantidad_minima': "0", 'cantidad': f"{p.cantidad:,}"} for i, p in enumerate(data['partidas'])]
                
                ctx = {
                    'socio_nombre': socio.nombre, 
                    'evento_num': cotizacion.folio, 
                    'dependencia': self.cliente_visual(cotizacion), 
                    'fecha_apertura': f_apertura,
                    'empresa_emisora': empresa_emisora.nombre,
                    'url_logo': empresa_emisora.url_logo if hasattr(empresa_emisora, 'url_logo') else None, 
                    'color_empresa': color_empresa, 
                    'fecha_actual': timezone.now().strftime('%d/%m/%Y'), 
                    'items': items,
                    'observaciones_extra': observaciones_extra,
                }
                
                html_content = render_to_string('admin/licitaciones/licitacion/emails/cotizacion_email.html', ctx)
                try: 
                    msg = EmailMultiAlternatives(subject=f"Requerimiento de Cotización - Evento {cotizacion.folio}", body=strip_tags(html_content), from_email=from_email_str, to=destinatarios, connection=conexion_dinamica, bcc=lista_respuesta, reply_to=lista_respuesta)
                    msg.attach_alternative(html_content, "text/html")
                    for archivo in archivos_adjuntos: 
                        archivo.seek(0)
                        msg.attach(archivo.name, archivo.read(), archivo.content_type)
                    msg.send(fail_silently=False)
                    correos_enviados += 1
                except Exception as e: messages.error(request, f"Error SMTP con {socio.nombre}: {e}")
                
            if correos_enviados > 0: messages.success(request, f"¡Se enviaron {correos_enviados} requerimientos a laboratorios!")
            return redirect('admin:licitaciones_cotizacion_change', object_id)

        context = {'title': f'Notificar Socios: {cotizacion.folio}', 'evento': cotizacion, 'socios_data': socios_dict.values(), 'opts': self.model._meta, 'empresas_grupo': Empresa.objects.all(), 'has_view_permission': True}
        return render(request, 'admin/licitaciones/cotizacion/notificar_socios_cot.html', context)

    def notificar_resultados_view(self, request, object_id):
        from django.template.loader import render_to_string
        from django.utils.html import strip_tags
        try: cotizacion = Cotizacion.objects.get(id=object_id)
        except Cotizacion.DoesNotExist: return redirect('admin:licitaciones_cotizacion_changelist')
            
        socios_dict = {}
        for p in cotizacion.partidas_cotizacion.all():
            if not p.medicamento: continue
            meds_relacionados = CatalogoMedicamento.objects.filter(clave_sector=p.medicamento.clave_sector)
            for med in meds_relacionados:
                socio = med.socio_contacto
                if socio:
                    if socio.id not in socios_dict: socios_dict[socio.id] = {'socio': socio, 'asignadas': [], 'perdidas_precio': [], 'perdidas_tecnica': [], 'pendientes': []}
                    if cotizacion.estatus == 'GANADA' and p not in socios_dict[socio.id]['asignadas']: socios_dict[socio.id]['asignadas'].append(p)
                    elif cotizacion.estatus in ['PERDIDA', 'CANCELADA'] and p not in socios_dict[socio.id]['perdidas_precio']: socios_dict[socio.id]['perdidas_precio'].append(p)
                    elif cotizacion.estatus not in ['GANADA', 'PERDIDA', 'CANCELADA'] and p not in socios_dict[socio.id]['pendientes']: socios_dict[socio.id]['pendientes'].append(p)

        if request.method == 'POST':
            socios_seleccionados = request.POST.getlist('socios')
            archivos_adjuntos = request.FILES.getlist('adjuntos')
            empresa_emisora = Empresa.objects.get(id=request.POST.get('empresa_emisora'))
            
            nombre_empresa_up = empresa_emisora.nombre.upper()
            lista_respuesta = ["sagomedical.licitaciones@gmail.com"] if "SAGO" in nombre_empresa_up else (["gsm.licitaciones@gmail.com"] if "GSM" in nombre_empresa_up else ["licitaciones2@gpharma.com"])
            if empresa_emisora.correos_notificacion: lista_respuesta.extend([c.strip() for c in empresa_emisora.correos_notificacion.split(',') if c.strip()])

            remitente = empresa_emisora.correo_remitente if empresa_emisora.correo_remitente else "notificaciones@jcv-sistemas.lat"
            from_email_str = f'"{empresa_emisora.nombre}" <{remitente}>'
            conexion_dinamica = get_connection()
            correos_enviados = 0
            
            for socio_id in socios_seleccionados:
                data = socios_dict.get(int(socio_id))
                if not data: continue
                socio = data['socio']
                
                correos_raw = socio.correos if socio.correos else ""
                destinatarios = [c.strip() for c in correos_raw.split(',') if c.strip()]
                if not destinatarios: continue
                
                color_empresa = "#8B0000" if "SAGO" in nombre_empresa_up else ("#005b96" if "GAMS" in nombre_empresa_up else ("#218838" if "GSM" in nombre_empresa_up else "#3498db"))
                def formato_item(p): return {'partida': '-', 'clave': p.medicamento.clave_sector, 'descripcion': p.medicamento.denominacion_generica, 'cantidad': f"{p.cantidad:,}", 'motivo': f"Cotización global: {cotizacion.get_estatus_display()}"}

                ctx = {
                    'socio_nombre': socio.nombre, 'evento_num': cotizacion.folio, 'empresa_emisora': empresa_emisora.nombre, 'url_logo': empresa_emisora.url_logo if hasattr(empresa_emisora, 'url_logo') else None,
                    'color_empresa': color_empresa, 'fecha_actual': timezone.now().strftime('%d/%m/%Y'), 'url_drive': None, 
                    'asignadas': [formato_item(p) for p in data['asignadas']], 'perdidas_precio': [formato_item(p) for p in data['perdidas_precio']], 'perdidas_tecnica': [formato_item(p) for p in data['perdidas_tecnica']],
                }
                
                html_content = render_to_string('admin/licitaciones/licitacion/emails/resultados_email.html', ctx)
                try: 
                    msg = EmailMultiAlternatives(subject=f"Resultados de Cotización (Evento {cotizacion.folio}) - {empresa_emisora.nombre}", body=strip_tags(html_content), from_email=from_email_str, to=destinatarios, connection=conexion_dinamica, bcc=lista_respuesta, reply_to=lista_respuesta)
                    msg.attach_alternative(html_content, "text/html")
                    for archivo in archivos_adjuntos:
                        archivo.seek(0)
                        msg.attach(archivo.name, archivo.read(), archivo.content_type)
                    msg.send(fail_silently=False)
                    correos_enviados += 1
                except Exception as e: messages.error(request, f"Error SMTP con {socio.nombre}: {e}")
                
            if correos_enviados > 0: messages.success(request, f"¡Resultados enviados a {correos_enviados} laboratorios!")
            return redirect('admin:licitaciones_cotizacion_change', object_id)

        context = {'title': f'Notificar Resultados: {cotizacion.folio}', 'evento': cotizacion, 'socios_data': socios_dict.values(), 'opts': self.model._meta, 'empresas_grupo': Empresa.objects.all(), 'has_view_permission': True}
        return render(request, 'admin/licitaciones/cotizacion/notificar_resultados_cot.html', context)

    def cliente_visual(self, obj): return obj.razon_social if obj.tipo_procedimiento == 'COTIZACION_PRIVADA' else obj.get_dependencia_display()
    cliente_visual.short_description = "Cliente / Dependencia"

    def total_cotizado(self, obj): return format_html('<b style="color: #5e35b1;">${}</b>', "{:,.2f}".format(float(obj.total_cotizacion)))
    total_cotizado.short_description = "Monto Total"

    def estatus_badge(self, obj):
        colores = {'BORRADOR': '#6c757d', 'ENVIADA': '#17a2b8', 'GANADA': '#28a745', 'PERDIDA': '#dc3545', 'CANCELADA': '#343a40'}
        return format_html('<span style="background-color: {}; color: white; padding: 4px 10px; border-radius: 6px; font-weight: bold; font-size: 11px;">{}</span>', colores.get(obj.estatus, '#000'), obj.get_estatus_display())
    estatus_badge.short_description = "Estatus"

    def btn_convertir(self, obj):
        if obj.estatus == 'GANADA': return mark_safe('<span style="color: #28a745; font-weight:bold;">✔ Ya es Pedido</span>')
        if obj.estatus in ['PERDIDA', 'CANCELADA']: return mark_safe('<span style="color: #dc3545; font-weight:bold;">🚫 Rechazada</span>')
        return format_html('<a class="button" href="{}/convertir-pedido/" style="background-color: #28a745; color:white; padding: 5px 10px; border-radius: 4px; text-decoration: none; font-weight:bold;">✨ Hacer Pedido</a>', obj.id)
    btn_convertir.short_description = "Acción"

    def convertir_pedido_view(self, request, object_id):
        cotizacion = self.get_object(request, object_id)
        nueva_orden = PedidoDirecto.objects.create(numero_orden_suministro=f"PED-{cotizacion.folio}", razon_social=cotizacion.razon_social, dependencia=cotizacion.dependencia, fecha_recepcion=timezone.now().date(), estatus='PENDIENTE')
        for partida in cotizacion.partidas_cotizacion.all():
            np = PartidaOrden.objects.create(orden=nueva_orden, cantidad_solicitada=partida.cantidad, precio_unitario=partida.precio_unitario)
            if partida.medicamento: np.medicamento = partida.medicamento; np.save()
            else: np.clave_historica = partida.medicamento.clave_sector; np.save()
        cotizacion.estatus = 'GANADA'
        cotizacion.save()
        messages.success(request, "Se generó el Pedido Directo.")
        return redirect('admin:licitaciones_pedidodirecto_change', nueva_orden.id)

    def save_related(self, request, form, formsets, change):
        super().save_related(request, form, formsets, change)
        cotizacion = form.instance
        dep_cot = (cotizacion.dependencia or '').strip()
        if not dep_cot:
            return

        encontrados = {}
        for p in cotizacion.partidas_cotizacion.select_related('medicamento').all():
            if not p.medicamento_id or not p.cantidad:
                continue

            qs = PartidaRequerimiento.objects.filter(
                medicamento_id=p.medicamento_id,
                cantidad_maxima=p.cantidad,
                licitacion__dependencia=dep_cot
            ).select_related('licitacion')

            for m in qs:
                lic = m.licitacion
                # Si la dependencia es "OTRA", valida que coincida el texto escrito
                if dep_cot.upper() == 'OTRA':
                    if (cotizacion.razon_social or '').strip().lower() != (lic.otra_dependencia or '').strip().lower():
                        continue
                if lic.id not in encontrados:
                    encontrados[lic.id] = [lic.id, lic.num_procedimiento, []]
                etiqueta_clave = f"{p.medicamento.clave_sector} ({p.cantidad} pzs)"
                if etiqueta_clave not in encontrados[lic.id][2]:
                    encontrados[lic.id][2].append(etiqueta_clave)

        if encontrados:
            _notificar_coincidencia_popup(request, 'licitacion', list(encontrados.values()))

# ==========================================
# 🛑 PANEL DE CUARENTENA, MERMAS Y DEVOLUCIONES
# ==========================================
from .models import IncidenciaInventario

@admin.register(IncidenciaInventario)
class IncidenciaInventarioAdmin(ImportExportModelAdmin):
    list_display = ('id', 'medicamento_clave', 'lote', 'cantidad_afectada', 'motivo', 'resolucion_badge', 'socio_comercial', 'total_recuperado')
    list_filter = ('motivo', 'resolucion', 'socio_comercial', 'genera_nota_credito')
    search_fields = ('medicamento__clave_sector', 'lote', 'observaciones')
    autocomplete_fields = ['inventario_origen', 'medicamento', 'socio_comercial']
    
    fieldsets = (
        ('1. Origen del Problema (Descuento de Stock)', {'fields': ('inventario_origen', 'cantidad_afectada', 'motivo', 'observaciones'), 'description': 'Al guardar, estas piezas se restarán del Inventario sano y pasarán a estado de cuarentena.'}),
        ('2. Resolución y Destino', {'fields': ('resolucion',)}),
        ('3. Finanzas y Reclamaciones (Socio Comercial)', {'fields': ('socio_comercial', 'genera_nota_credito', 'monto_nota_credito', 'aplica_penalizacion', 'monto_penalizacion'), 'description': 'Llena esto si el producto se devolverá al proveedor y se le cobrará mediante nota de crédito o multa.'}),
    )

    def medicamento_clave(self, obj): return obj.medicamento.clave_sector
    medicamento_clave.short_description = "Clave"

    def resolucion_badge(self, obj):
        colores = {'EN_CUARENTENA': '#f39c12', 'DONATIVO': '#17a2b8', 'DEVOLUCION': '#28a745', 'DESTRUCCION': '#dc3545'}
        return format_html('<span style="background-color: {}; color: white; padding: 4px 8px; border-radius: 4px; font-weight: bold; font-size: 11px;">{}</span>', colores.get(obj.resolucion, '#000'), obj.get_resolucion_display())
    resolucion_badge.short_description = "Estatus / Destino"

    def total_recuperado(self, obj):
        total = float(obj.monto_nota_credito) + float(obj.monto_penalizacion)
        if total > 0: return format_html('<b style="color: #28a745;">+ ${}</b>', f"{total:,.2f}")
        return mark_safe('<span style="color: #ccc;">$0.00</span>') 
    total_recuperado.short_description = "Cobro a Proveedor"

# ==========================================
# 👥 PANEL DE EQUIPO Y ROLES
# ==========================================
@admin.register(PerfilEquipo)
class PerfilEquipoAdmin(admin.ModelAdmin):
    list_display = ('user', 'rol', 'whatsapp', 'activo')
    list_filter = ('rol', 'activo')

# ==========================================
# 🚀 MÓDULO RÁPIDO: PEDIDOS DIRECTOS (10 DÍAS)
# ==========================================
@admin.register(PedidoDirecto)
class PedidoDirectoAdmin(admin.ModelAdmin):
    list_display = ('numero_orden_suministro', 'cliente_info', 'fecha_recepcion', 'fecha_limite', 'semaforo_urgencia', 'estatus')
    list_filter = ('estatus', 'fecha_recepcion')
    search_fields = ('numero_orden_suministro', 'razon_social', 'dependencia')
    exclude = ('tipo_documento',) 

    def get_queryset(self, request):
        return super().get_queryset(request).filter(tipo_documento='PEDIDO')

    def cliente_info(self, obj): return obj.razon_social or obj.get_dependencia_display() or "Sin Cliente"
    cliente_info.short_description = 'Cliente / Dependencia'

    def semaforo_urgencia(self, obj):
        if obj.estatus in ['ENTREGADA', 'CANCELADA', 'CANCELADA_EVIDENCIA', 'DEVUELTA']: return format_html('<span style="color: #94a3b8; font-weight: bold;"><i class="fas fa-check-circle"></i> Cerrado</span>')
        if not obj.fecha_limite: return "-"
        dias_restantes = (obj.fecha_limite - timezone.now().date()).days
        if dias_restantes < 0: return format_html('<span style="color: white; background: #e74c3c; padding: 4px 8px; border-radius: 4px; font-weight: bold; font-size: 11px;">🚨 VENCIDO ({} días)</span>', abs(dias_restantes))
        elif dias_restantes <= 3: return format_html('<span style="color: #856404; background: #f1c40f; padding: 4px 8px; border-radius: 4px; font-weight: bold; font-size: 11px;">⏳ Crítico ({} días)</span>', dias_restantes)
        else: return format_html('<span style="color: white; background: #2ecc71; padding: 4px 8px; border-radius: 4px; font-weight: bold; font-size: 11px;">🟢 A tiempo ({} días)</span>', dias_restantes)
    semaforo_urgencia.short_description = 'Tiempo de Entrega'

class ClaveContratoResource(resources.ModelResource):
    contrato = fields.Field(column_name='numero_contrato', attribute='contrato', widget=ForeignKeyWidget(Contrato, field='numero_contrato'))
    medicamento = fields.Field(column_name='clave_sector', attribute='medicamento', widget=ForeignKeyWidget(CatalogoMedicamento, field='clave_sector'))

    class Meta:
        model = ClaveContrato
        fields = ('contrato', 'medicamento', 'cantidad_minima', 'cantidad_maxima', 'precio_neto')
        import_id_fields = ('contrato', 'medicamento')


# =========================================================================
# 🛒 RECUPERADO: MÓDULO DE COMPRAS Y RECEPCIÓN CEGUECIDA
# =========================================================================

class PartidaCompraInline(admin.TabularInline):
    model = PartidaCompra
    extra = 1
    autocomplete_fields = ['medicamento']
    fields = ('medicamento', 'custom_cantidad_pedida', 'precio_unitario', 'importe_visual', 'cantidad_recibida')
    readonly_fields = ('importe_visual', 'custom_cantidad_pedida')

    def custom_cantidad_pedida(self, obj):
        return f"{obj.cantidad:,}" if obj.cantidad else "0"
    custom_cantidad_pedida.short_description = "Cantidad Solicitada"

    def importe_visual(self, obj):
        if obj.cantidad and obj.precio_unitario:
            total = float(obj.cantidad) * float(obj.precio_unitario)
            return format_html('<b>${}</b>', f"{total:,.2f}")
        return "$0.00"
    importe_visual.short_description = "Importe total"

    def formfield_for_foreignkey(self, db_field, request, **kwargs):
        formfield = super().formfield_for_foreignkey(db_field, request, **kwargs)
        if db_field.name == "medicamento":
            formfield.widget.attrs.update({'style': 'width: 450px; min-width: 450px;'})
        return formfield


class DocumentoOrdenCompraInline(admin.TabularInline):
    model = DocumentoOrdenCompra
    extra = 1
    fields = ('descripcion', 'archivo')


@admin.register(OrdenCompra)
class OrdenCompraAdmin(admin.ModelAdmin):
    list_display = ('folio', 'proveedor', 'fecha_entrega_esperada', 'mostrar_total', 'penalizacion_calculada', 'auditoria_ciega', 'estatus_badge', 'enviar_oc_link')
    list_filter = ('estatus', 'empresa_compradora', 'proveedor')
    search_fields = ('folio', 'proveedor__nombre', 'destino') 
    inlines = [PartidaCompraInline, DocumentoOrdenCompraInline]
    autocomplete_fields = ['proveedor'] 
    list_per_page = 30
    actions = ['marcar_recibida_y_crear_inventario']

    def penalizacion_calculada(self, obj):
        return f"${obj.penalizacion_calculada:,.2f}"
    penalizacion_calculada.short_description = "📉 Penalización por Atraso"

    def enviar_oc_link(self, obj):
        return format_html('<a class="button" href="{}" style="background-color: #5e35b1; color:white; padding: 5px 10px; border-radius: 4px; text-decoration: none; font-size:11px; font-weight:bold;">✉️ Enviar OC</a>', f"{obj.id}/notificar-proveedor/")
    enviar_oc_link.short_description = "Notificar"

    def mostrar_total(self, obj):
        return format_html('<b style="color: #5e35b1;">${}</b>', f"{obj.total_compra:,.2f}")
    mostrar_total.short_description = "Total OC"

    def estatus_badge(self, obj):
        colores = {'BORRADOR': '#6c757d', 'AUTORIZADA': '#007bff', 'TRANSITO': '#fd7e14', 'RECIBIDA': '#28a745', 'CANCELADA': '#dc3545'}
        return format_html('<span style="background-color: {}; color: white; padding: 4px 10px; border-radius: 6px; font-weight: bold; font-size: 11px;">{}</span>', colores.get(obj.estatus, '#000'), obj.get_estatus_display())
    estatus_badge.short_description = "Estatus"

    def get_urls(self):
        urls = super().get_urls()
        custom_urls = [
            path('<path:object_id>/notificar-proveedor/', self.admin_site.admin_view(self.notificar_proveedor_view), name='notificar_proveedor_oc'),
            path('<path:object_id>/vista-previa-pdf/', self.admin_site.admin_view(self.vista_previa_pdf_view), name='vista_previa_pdf_oc'),
        ]
        return custom_urls + urls

    def vista_previa_pdf_view(self, request, object_id):
        from io import BytesIO
        try: from xhtml2pdf import pisa
        except ImportError:
            messages.error(request, "Falta xhtml2pdf.")
            return redirect('admin:licitaciones_ordencompra_changelist')
        oc = self.get_object(request, object_id)
        contexto = {'oc': oc, 'proveedor': oc.proveedor, 'empresa': oc.empresa_compradora, 'partidas': oc.partidas_compra.all()}
        html_pdf = render_to_string('admin/licitaciones/ordencompra/pdf/orden_compra_pdf.html', contexto)
        result_file = BytesIO()
        pisa.CreatePDF(html_pdf, dest=result_file)
        response = HttpResponse(result_file.getvalue(), content_type='application/pdf')
        response['Content-Disposition'] = f'inline; filename="Borrador_{oc.folio}.pdf"'
        return response

    def notificar_proveedor_view(self, request, object_id):
        from io import BytesIO
        try: from xhtml2pdf import pisa
        except ImportError: return redirect('admin:licitaciones_ordencompra_changelist')
        
        oc = self.get_object(request, object_id)
        proveedor = oc.proveedor
        
        if request.method == 'POST':
            empresa = oc.empresa_compradora
            remitente = empresa.correo_remitente if empresa.correo_remitente else "notificaciones@jcv-sistemas.lat"
            destinatarios = [c.strip() for c in proveedor.correos.split(',') if c.strip()]
            
            asunto = f"ORDEN DE COMPRA OFICIAL: {oc.folio} - {empresa.nombre}"
            contexto = {'oc': oc, 'proveedor': proveedor, 'empresa': empresa, 'partidas': oc.partidas_compra.all(), 'total': f"{oc.total_compra:,.2f}"}
            
            html_content = render_to_string('admin/licitaciones/ordencompra/emails/orden_compra_email.html', contexto)
            msg = EmailMultiAlternatives(subject=asunto, body=strip_tags(html_content), from_email=f'"{empresa.nombre}" <{remitente}>', to=destinatarios)
            msg.attach_alternative(html_content, "text/html")
            
            result_file = BytesIO()
            pisa.CreatePDF(render_to_string('admin/licitaciones/ordencompra/pdf/orden_compra_pdf.html', contexto), dest=result_file)
            msg.attach(f"OC_{oc.folio}.pdf", result_file.getvalue(), 'application/pdf')
            msg.send()
            
            if oc.estatus == 'BORRADOR':
                oc.estatus = 'AUTORIZADA'
                oc.save()
            messages.success(request, "🚀 ¡Orden de Compra enviada con éxito!")
            return redirect('admin:licitaciones_ordencompra_changelist')
            
        return render(request, 'admin/licitaciones/ordencompra/confirmar_envio_oc.html', {'oc': oc, 'proveedor': proveedor, 'opts': self.model._meta})

    @admin.action(description='📦 Marcar como RECIBIDA e Ingresar al Inventario')
    def marcar_recibida_y_crear_inventario(self, request, queryset):
        import datetime
        procesadas = 0
        for orden in queryset:
            if orden.estatus == 'RECIBIDA': continue
            orden.estatus = 'RECIBIDA'
            orden.save()
            for p in orden.partidas_compra.all():
                p.custom_cantidad_recibida = p.cantidad
                p.save()
                Inventario.objects.create(
                    medicamento=p.medicamento, cantidad_disponible=p.custom_cantidad_recibida,
                    lote=f"LOT-{orden.folio}", fecha_ingreso=datetime.date.today(),
                    fecha_caducidad=datetime.date.today() + datetime.timedelta(days=730)
                )
            procesadas += 1
        messages.success(request, f"Se procesaron {procesadas} órdenes correctamente.")

    def auditoria_ciega(self, obj):
        reclamado = sum(p.cantidad_recibida for p in obj.partidas_compra.all() if p.cantidad_recibida)
        recibido = sum(e.cantidad_recibida for e in obj.entradaalmacen_set.all() if e.cantidad_recibida)
        if reclamado == 0 and recibido == 0: return mark_safe('<span style="color: #95a5a6; font-weight: bold;">➖ Pendiente</span>')
        if reclamado == recibido: return format_html('<span style="color: #28a745; font-weight: bold;">✅ CUADRA PERFECTO ({})</span>', f"{recibido:,}")
        return format_html('<span style="color: #dc3545; font-weight: bold;">❌ DISCREPANCIA (Comp: {} | Alm: {})</span>', f"{reclamado:,}", f"{recibido:,}")
    auditoria_ciega.short_description = "Auditoría de Recepción"


# =========================================================================
# 📦 RECUPERADO: FORMULARIO DINÁMICO AJAX Y RECEPCIÓN ALMACÉN
# =========================================================================

class EntradaAlmacenForm(forms.ModelForm):
    class Meta:
        model = EntradaAlmacen
        fields = '__all__'

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        if self.instance and self.instance.pk and self.instance.orden_id:
            self.fields['medicamento'].queryset = CatalogoMedicamento.objects.filter(id__in=PartidaCompra.objects.filter(orden=self.instance.orden).values('medicamento'))
        elif self.data.get('orden'):
            self.fields['medicamento'].queryset = CatalogoMedicamento.objects.filter(id__in=PartidaCompra.objects.filter(orden_id=self.data.get('orden')).values('medicamento'))
        else:
            self.fields['medicamento'].queryset = CatalogoMedicamento.objects.none()

        js = """
        <script type="text/javascript">
            document.addEventListener('DOMContentLoaded', function() {
                var $ = django.jQuery || window.jQuery;
                $('#id_orden').on('change', function() {
                    var ordenId = $(this).val();
                    var $medSelect =$('#id_medicamento');
                    if (!ordenId) { $medSelect.empty(); return; }$medSelect.html('<option value="">🔄 Buscando en la OC...</option>');
                    $.ajax({
                        url: '/admin/licitaciones/entradaalmacen/ajax/load-medicamentos/?orden_id=' + ordenId,
                        success: function(data) {
                            $medSelect.empty().append('<option value="">--- Selecciona clave ---</option>');
                            $.each(data, function(i, item) { $medSelect.append('<option value="'+item.id+'">'+item.text+'</option>'); });
                        }
                    });
                });
            });
        </script>
        """
        if 'orden' in self.fields:
            self.fields['orden'].help_text = mark_safe((self.fields['orden'].help_text or '') + js)


@admin.register(EntradaAlmacen)
class EntradaAlmacenAdmin(admin.ModelAdmin):
    form = EntradaAlmacenForm
    list_per_page = 30
    list_display = ('orden', 'almacen_destino', 'medicamento', 'custom_cant_recibida', 'lote', 'ver_acuse', 'ver_factura', 'documentacion_ok', 'fecha_ingreso')
    search_fields = ('orden__folio', 'medicamento__clave_sector', 'lote')
    list_filter = ('almacen_destino', 'documentacion_completa', 'fecha_ingreso')
    autocomplete_fields = ['orden']

    def custom_cant_recibida(self, obj):
        return f"{obj.cantidad_recibida:,}" if obj.cantidad_recibida else "0"
    custom_cant_recibida.short_description = "Cantidad Recibida"

    fieldsets = (
        ('🔗 Vinculación', {'fields': ('almacen_destino', 'orden', 'medicamento')}),
        ('📦 Datos Físicos', {'fields': ('cantidad_recibida', 'lote', 'fecha_caducidad')}),
        ('📋 Calidad y Logística', {'fields': ('documentacion_completa', 'ubicacion', 'observaciones_calidad', 'acuse_recibo', 'factura_proveedor')}),
    )

    def get_urls(self):
        return [path('ajax/load-medicamentos/', self.admin_site.admin_view(self.load_medicamentos), name='ajax_load_medicamentos_almacen')] + super().get_urls()

    def load_medicamentos(self, request):
        from django.http import JsonResponse
        orden_id = request.GET.get('orden_id')
        if not orden_id: return JsonResponse([])
        partidas = PartidaCompra.objects.filter(orden_id=orden_id).select_related('medicamento')
        return JsonResponse([{'id': p.medicamento.id, 'text': f"Clave: {p.medicamento.clave_sector} | {p.medicamento.denominacion_generica[:40]}..."} for p in partidas], safe=False)

    def ver_acuse(self, obj):
        if obj.acuse_recibo: return format_html('<a href="{}" target="_blank" style="background-color: #17a2b8; color: white; padding: 4px 8px; border-radius: 4px; text-decoration: none; font-size: 11px; font-weight: bold;">📄 Acuse</a>', obj.acuse_recibo.url)
        return "-"
    ver_acuse.short_description = "Acuse"

    def ver_factura(self, obj):
        if obj.factura_proveedor: return format_html('<a href="{}" target="_blank" style="background-color: #6c757d; color: white; padding: 4px 8px; border-radius: 4px; text-decoration: none; font-size: 11px; font-weight: bold;">🧾 Factura</a>', obj.factura_proveedor.url)
        return "-"
    ver_factura.short_description = "Factura"

    def documentacion_ok(self, obj):
        if obj.documentacion_completa: return mark_safe('<span style="color: #28a745; font-weight: bold;">✔ Completa</span>')
        return mark_safe('<span style="color: #dc3545; font-weight: bold;">❌ Faltante</span>')
    documentacion_ok.short_description = "Documentación"


# ==========================================
# 🚚 RECUPERADO: TRASPASOS INTERCOMPANY Y ESCÁNER KARDEX
# ==========================================

@admin.register(TraspasoIntercompany)
class TraspasoIntercompanyAdmin(admin.ModelAdmin):
    list_display = ('folio_factura', 'almacen_origen', 'almacen_destino', 'medicamento', 'lote', 'custom_cantidad', 'mostrar_importe', 'estatus')
    search_fields = ('folio_factura', 'medicamento__clave_sector', 'lote')
    list_filter = ('estatus', 'almacen_origen', 'almacen_destino', 'fecha_operacion')
    autocomplete_fields = ['medicamento']
    
    def custom_cantidad(self, obj):
        return f"{obj.cantidad:,}" if obj.cantidad else "0"
    custom_cantidad.short_description = "Cantidad"

    def get_readonly_fields(self, request, obj=None):
        if obj and obj.procesado: return ('almacen_origen', 'almacen_destino', 'medicamento', 'lote', 'cantidad', 'precio_unitario', 'folio_factura', 'estatus')
        return ()

    def mostrar_importe(self, obj):
        total = obj.cantidad * obj.precio_unitario
        return format_html('<b>${}</b>', f"{total:,.2f}")
    mostrar_importe.short_description = "Valor Fiscal Total"


@admin.register(EscanerKardex)
class EscanerKardexAdmin(admin.ModelAdmin):
    def changelist_view(self, request, extra_context=None):
        return HttpResponseRedirect(reverse('buscar_kardex'))
    
from .models import HistorialPrecio

from django.contrib import admin
from django.utils.html import format_html
from import_export import resources, fields
from import_export.admin import ImportExportModelAdmin
from .models import HistorialPrecio, CatalogoMedicamento

# ==========================================
# 📊 PANEL: HISTORIAL DE PRECIOS
# ==========================================

# 1. TRADUCTOR
class HistorialPrecioResource(resources.ModelResource):
    medicamento = fields.Field(
        column_name='clave',
        attribute='medicamento',
        widget=MedicamentoSeguroWidget(CatalogoMedicamento, 'clave_sector')
    )
    class Meta:
        model = HistorialPrecio

# 2. PANEL VISUAL (Aquí estaba el error del letrero)
@admin.register(HistorialPrecio)
class HistorialPrecioAdmin(ImportExportModelAdmin):
    resource_class = HistorialPrecioResource
    
    list_per_page = 50
    list_display = ('clave', 'descripcion_corta', 'institucion', 'procedimiento', 'proveedor', 'mostrar_precio', 'cantidad', 'mostrar_valor', 'fecha_captura')
    search_fields = ('clave', 'descripcion', 'procedimiento', 'institucion', 'proveedor')
    list_filter = ('institucion', 'tipo_procedimiento', 'proveedor', 'fecha_captura')

    def descripcion_corta(self, obj):
        if obj.descripcion and len(obj.descripcion) > 35:
            return f"{obj.descripcion[:35]}..."
        return obj.descripcion
    descripcion_corta.short_description = "Descripción"

    def mostrar_precio(self, obj):
        precio_str = "{:,.2f}".format(float(obj.precio or 0))
        return format_html('<b style="color: #28a745;">${}</b>', precio_str)
    mostrar_precio.short_description = "Precio Unitario"
    mostrar_precio.admin_order_field = 'precio'

    def mostrar_valor(self, obj):
        valor_str = "{:,.2f}".format(float(obj.valor or 0))
        return format_html('<b>${}</b>', valor_str)
    mostrar_valor.short_description = "Valor Total"
    mostrar_valor.admin_order_field = 'valor'

    def has_import_permission(self, request):
        return True
        
    def has_add_permission(self, request):
        return False

    def get_readonly_fields(self, request, obj=None):
        return [f.name for f in self.model._meta.fields]
    
    def get_instance(self, instance_loader, row):
        return None

from django.contrib.auth.models import User
from django.contrib.contenttypes.models import ContentType
from .models import ControlAccesoUsuario, MODULOS_PRINCIPALES


class ModuloChoiceField(forms.ModelMultipleChoiceField):
    def label_from_instance(self, obj):
        modelo = obj.model_class()
        if modelo:
            return str(modelo._meta.verbose_name_plural).strip()
        return obj.name


class ControlAccesoUsuarioForm(forms.ModelForm):
    username = forms.CharField(label="Nombre de usuario (Login)", max_length=150)
    password = forms.CharField(
        label="Contraseña",
        required=False,
        widget=forms.PasswordInput(render_value=False),
        help_text="Al crear un usuario es obligatoria. Al editar, déjala vacía si no quieres cambiarla."
    )
    first_name = forms.CharField(label="Nombre completo", max_length=150, required=False)
    email = forms.EmailField(label="Correo electrónico", required=False)
    is_active = forms.BooleanField(label="Usuario activo (puede iniciar sesión)", required=False, initial=True)

    modulos_permitidos = ModuloChoiceField(
        queryset=ContentType.objects.filter(app_label='licitaciones', model__in=MODULOS_PRINCIPALES).order_by('model'),
        widget=forms.CheckboxSelectMultiple(attrs={'class': 'grid-modulos-check'}),
        required=False,
        label="Acceso Completo (Ver, Crear, Editar y Eliminar)"
    )
    modulos_solo_lectura = ModuloChoiceField(
        queryset=ContentType.objects.filter(app_label='licitaciones', model__in=MODULOS_PRINCIPALES).order_by('model'),
        widget=forms.CheckboxSelectMultiple(attrs={'class': 'grid-modulos-check'}),
        required=False,
        label="Solo Visualizar y Descargar"
    )

    class Meta:
        model = ControlAccesoUsuario
        exclude = ('usuario',)

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        if self.instance and self.instance.pk and self.instance.usuario:
            u = self.instance.usuario
            self.fields['username'].initial = u.username
            self.fields['first_name'].initial = u.first_name
            self.fields['email'].initial = u.email
            self.fields['is_active'].initial = u.is_active

    def clean(self):
        cleaned = super().clean()
        username = cleaned.get('username', '').strip()
        password = cleaned.get('password', '').strip()

        if not self.instance.pk:
            # Creando un acceso nuevo
            usuario_existente = User.objects.filter(username=username).first()
            if usuario_existente:
                if hasattr(usuario_existente, 'control_acceso'):
                    raise forms.ValidationError(f"El usuario '{username}' ya existe en Control de Accesos.")
            elif not password:
                raise forms.ValidationError("Debes escribir una contraseña para crear un usuario nuevo.")
        else:
            # Editando uno existente: validar que el nuevo username no choque con otro
            if User.objects.filter(username=username).exclude(pk=self.instance.usuario.pk).exists():
                raise forms.ValidationError(f"Ya existe otro usuario con el nombre '{username}'.")
        return cleaned

    def save(self, commit=True):
        acceso = super().save(commit=False)
        username = self.cleaned_data['username'].strip()
        password = self.cleaned_data.get('password', '').strip()
        first_name = self.cleaned_data.get('first_name', '').strip()
        email = self.cleaned_data.get('email', '').strip()
        is_active = self.cleaned_data.get('is_active', True)

        if acceso.pk and acceso.usuario:
            u = acceso.usuario
            u.username = username
            u.first_name = first_name
            u.email = email
            u.is_active = is_active
            if password:
                u.set_password(password)
            u.save()
        else:
            u = User.objects.filter(username=username).first()
            if not u:
                u = User.objects.create_user(
                    username=username,
                    password=password,
                    first_name=first_name,
                    email=email,
                    is_staff=True,
                    is_active=is_active
                )
            else:
                u.first_name = first_name or u.first_name
                u.email = email or u.email
                u.is_staff = True
                u.is_active = is_active
                if password:
                    u.set_password(password)
                u.save()
            acceso.usuario = u

        if commit:
            acceso.save()
            self.save_m2m()
        return acceso


@admin.register(ControlAccesoUsuario)
class ControlAccesoUsuarioAdmin(admin.ModelAdmin):
    form = ControlAccesoUsuarioForm
    list_display = ('usuario', 'nombre_usuario', 'activo', 'solo_dashboards', 'dash_comercial', 'dash_precios', 'dash_contratos', 'dash_compras', 'dash_logistica', 'dash_almacen')
    list_filter = ('solo_dashboards', 'usuario__is_active')
    search_fields = ('usuario__username', 'usuario__first_name', 'usuario__email')

    fieldsets = (
        ('👤 Datos de Cuenta y Contraseña', {
            'fields': ('username', 'password', 'first_name', 'email', 'is_active')
        }),
        ('🔒 Modo de Acceso', {
            'fields': ('solo_dashboards',)
        }),
        ('📊 Dashboards Permitidos', {
            'fields': ('dash_comercial', 'dash_precios', 'dash_contratos', 'dash_compras', 'dash_logistica', 'dash_almacen')
        }),
        ('📂 Módulos del Panel Admin', {
            'fields': ('modulos_permitidos', 'modulos_solo_lectura'),
            'description': 'Si activaste "Solo Dashboards", estas listas se ignoran automáticamente. Si un módulo está en ambas listas, gana Acceso Completo.'
        }),
    )

    def nombre_usuario(self, obj):
        return obj.usuario.first_name or "-"
    nombre_usuario.short_description = "Nombre"

    def activo(self, obj):
        return obj.usuario.is_active
    activo.boolean = True
    activo.short_description = "Activo"

    # Candado: SOLO visible y editable para superadministrador
    def has_module_permission(self, request):
        return request.user.is_superuser

    def has_view_permission(self, request, obj=None):
        return request.user.is_superuser

    def has_add_permission(self, request):
        return request.user.is_superuser

    def has_change_permission(self, request, obj=None):
        return request.user.is_superuser

    def has_delete_permission(self, request, obj=None):
        return request.user.is_superuser

    def save_related(self, request, form, formsets, change):
        super().save_related(request, form, formsets, change)
        form.instance.sincronizar_permisos()

    # Al eliminar un registro aquí, también borra el Usuario de Django (protegiendo superadmins)
    def delete_model(self, request, obj):
        usuario = obj.usuario
        if usuario and not usuario.is_superuser and usuario != request.user:
            usuario.delete()  # Por CASCADE borra también el ControlAccesoUsuario
        else:
            super().delete_model(request, obj)

    def delete_queryset(self, request, queryset):
        for obj in queryset:
            self.delete_model(request, obj)

            # ==============================================================================
# 🔒 CANDADO GLOBAL: Filtros y Acciones Masivas (Ejecutar) SOLO para Superadmin
# ==============================================================================
def _restringir_barra_solo_superadmin():
    for model_admin in admin.site._registry.values():
        orig_get_actions = model_admin.get_actions
        orig_get_list_filter = model_admin.get_list_filter

        def make_get_actions(orig):
            def get_actions(request):
                if not request.user.is_superuser:
                    return {}
                return orig(request)
            return get_actions

        def make_get_list_filter(orig):
            def get_list_filter(request):
                if not request.user.is_superuser:
                    return ()
                return orig(request)
            return get_list_filter

        model_admin.get_actions = make_get_actions(orig_get_actions)
        model_admin.get_list_filter = make_get_list_filter(orig_get_list_filter)

_restringir_barra_solo_superadmin()