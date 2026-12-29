from django.contrib import admin
from django.urls import path, include
from django.views.generic import RedirectView 
from django.conf import settings
from django.conf.urls.static import static
from licitaciones.views import probar_whatsapp, panel_equipo
# Importamos tus vistas para el tablero
from licitaciones import views
from licitaciones.views import registrar_ubicacion_view
from licitaciones.views import registrar_ubicacion_view, monitor_ubicaciones_view
from rest_framework.routers import DefaultRouter
from licitaciones.api_views import (
    ping_view, LicitacionViewSet, ContratoViewSet,
    OrdenSuministroViewSet, OrdenCompraViewSet,
    CatalogoMedicamentoViewSet, EmpresaViewSet
)

api_router = DefaultRouter()
api_router.register(r'licitaciones', LicitacionViewSet, basename='api-licitaciones')
api_router.register(r'contratos', ContratoViewSet, basename='api-contratos')
api_router.register(r'ordenes-suministro', OrdenSuministroViewSet, basename='api-ordenes-suministro')
api_router.register(r'ordenes-compra', OrdenCompraViewSet, basename='api-ordenes-compra')
api_router.register(r'catalogo-medicamentos', CatalogoMedicamentoViewSet, basename='api-catalogo-medicamentos')
api_router.register(r'empresas', EmpresaViewSet, basename='api-empresas')

# ==============================================================
# 🚀 EL GOLPE DEFINITIVO A JAZZMIN (Monkey Patching)
# Reemplazamos el "cerebro" del inicio oficial del admin por el tuyo
# ==============================================================
def inicio_personalizado(request, extra_context=None):
    return views.dashboard_inicio(request)

admin.site.index = inicio_personalizado
# ==============================================================

urlpatterns = [
    # Si alguien entra a la raíz, lo mandamos al admin
    path('', RedirectView.as_view(url='/admin/', permanent=False)),
    
    # La ruta oficial del admin
    path('admin/', admin.site.urls),
    
    # Rutas para tus dashboards independientes
    path('dashboard/inicio/', views.dashboard_inicio, name='dashboard_inicio'),
    path('dashboard/contratos/', views.dashboard_contratos, name='dashboard_contratos'),
    path('dashboard/licitaciones/', views.dashboard_licitaciones, name='dashboard_licitaciones'),
    path('dashboard/ordenes/', views.dashboard_ordenes, name='dashboard_ordenes'),
    path('dashboard/compras/', views.dashboard_compras, name='dashboard_compras'),
    path('dashboard/inventario/', views.dashboard_inventario, name='dashboard_inventario'),
    path('dashboard/equipo/', panel_equipo, name='panel_equipo'),
    # 🔥 NUEVA RUTA: El escáner del Kardex
    path('dashboard/kardex/', views.buscar_kardex, name='buscar_kardex'),
    path('probar-whatsapp/', probar_whatsapp, name='probar_whatsapp'),
    path('dashboard/historial-precios/', views.dashboard_historial, name='dashboard_historial'),
    path('ubicacion/registrar/', registrar_ubicacion_view, name='registrar_ubicacion'),
    path('ubicacion/monitor/', monitor_ubicaciones_view, name='monitor_ubicaciones'),
    path('dashboard/documentos/', views.dashboard_documentos, name='dashboard_documentos'),
    path('api/v1/ping/', ping_view, name='api-ping'),
    path('api/v1/ping', ping_view, name='api-ping-noslash'),
    path('api/v1/', include(api_router.urls)),
]

# ==============================================================
# 📂 SERVIDOR DE ARCHIVOS (ESTÁTICOS Y MEDIA)
# ==============================================================
if settings.DEBUG:
    # Para CSS, JS e Imágenes de diseño
    urlpatterns += static(settings.STATIC_URL, document_root=settings.STATIC_ROOT)
    # 🚀 LA MAGIA: Esto permite que el Admin abra tus PDFs de evidencias
    urlpatterns += static(settings.MEDIA_URL, document_root=settings.MEDIA_ROOT)