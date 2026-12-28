from django.utils.dateparse import parse_datetime
from rest_framework import viewsets
from rest_framework.authentication import TokenAuthentication
from rest_framework.decorators import api_view, permission_classes
from rest_framework.filters import OrderingFilter
from rest_framework.pagination import PageNumberPagination
from rest_framework.permissions import AllowAny, IsAuthenticated, DjangoModelPermissions
from rest_framework.response import Response

from .models import (
    Empresa, CatalogoMedicamento, Licitacion, Contrato, OrdenSuministro, OrdenCompra
)
from .serializers import (
    EmpresaSerializer, CatalogoMedicamentoSerializer, LicitacionSerializer,
    ContratoSerializer, OrdenSuministroSerializer, OrdenCompraSerializer
)


class StandardPagination(PageNumberPagination):
    page_size = 100
    page_size_query_param = 'page_size'
    max_page_size = 500


@api_view(['GET'])
@permission_classes([AllowAny])
def ping_view(request):
    return Response({"status": "ok", "version": "1.0"})


class BaseSyncViewSet(viewsets.ReadOnlyModelViewSet):
    authentication_classes = [TokenAuthentication]
    permission_classes = [IsAuthenticated, DjangoModelPermissions]
    pagination_class = StandardPagination
    filter_backends = [OrderingFilter]
    ordering_fields = ['updated_at', 'id']
    ordering = ['updated_at', 'id']

    def filter_incremental(self, qs):
        since = self.request.query_params.get('updated_since')
        if since:
            dt = parse_datetime(since)
            if dt:
                qs = qs.filter(updated_at__gte=dt)
        estatus = self.request.query_params.get('estatus')
        if estatus and hasattr(qs.model, 'estatus'):
            if qs.model is Licitacion:
                qs = qs.filter(estatus__estado__iexact=estatus)
            else:
                qs = qs.filter(estatus__iexact=estatus)
        return qs


class LicitacionViewSet(BaseSyncViewSet):
    serializer_class = LicitacionSerializer

    def get_queryset(self):
        qs = Licitacion.objects.select_related('empresa', 'estatus').prefetch_related('partidas', 'partidas__medicamento')
        return self.filter_incremental(qs)


class ContratoViewSet(BaseSyncViewSet):
    serializer_class = ContratoSerializer

    def get_queryset(self):
        qs = Contrato.objects.select_related('empresa', 'licitacion_origen').prefetch_related('claves', 'claves__medicamento', 'fianzas')
        return self.filter_incremental(qs)


class OrdenSuministroViewSet(BaseSyncViewSet):
    serializer_class = OrdenSuministroSerializer

    def get_queryset(self):
        qs = OrdenSuministro.objects.prefetch_related('partidas', 'partidas__medicamento', 'partidas__clave_contrato__medicamento')
        return self.filter_incremental(qs)


class OrdenCompraViewSet(BaseSyncViewSet):
    serializer_class = OrdenCompraSerializer

    def get_queryset(self):
        qs = OrdenCompra.objects.select_related('empresa_compradora', 'proveedor').prefetch_related('partidas_compra', 'partidas_compra__medicamento')
        return self.filter_incremental(qs)


class CatalogoMedicamentoViewSet(BaseSyncViewSet):
    serializer_class = CatalogoMedicamentoSerializer

    def get_queryset(self):
        return self.filter_incremental(CatalogoMedicamento.objects.all())


class EmpresaViewSet(BaseSyncViewSet):
    serializer_class = EmpresaSerializer

    def get_queryset(self):
        return self.filter_incremental(Empresa.objects.all())