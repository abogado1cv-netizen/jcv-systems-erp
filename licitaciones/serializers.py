from datetime import timezone as dt_timezone
from rest_framework import serializers
from .models import (
    Empresa, CatalogoMedicamento, Licitacion, PartidaRequerimiento,
    Contrato, ClaveContrato, FianzaContrato,
    OrdenSuministro, PartidaOrden, OrdenCompra, PartidaCompra
)


class UTCDateTimeField(serializers.DateTimeField):
    """Serializa fechas/horas siempre en UTC (ISO 8601 con Z) sin cambiar TIME_ZONE del Admin."""
    def to_representation(self, value):
        if value is None:
            return None
        if value.tzinfo is not None:
            value = value.astimezone(dt_timezone.utc)
        return value.strftime('%Y-%m-%dT%H:%M:%SZ')


class EmpresaSerializer(serializers.ModelSerializer):
    activo = serializers.SerializerMethodField()
    updated_at = UTCDateTimeField(read_only=True)

    class Meta:
        model = Empresa
        fields = ['id', 'nombre', 'rfc', 'activo', 'updated_at']

    def get_activo(self, obj):
        return True


class CatalogoMedicamentoSerializer(serializers.ModelSerializer):
    clave = serializers.CharField(source='clave_sector', read_only=True)
    registro_sanitario = serializers.CharField(source='num_registro_sanitario', read_only=True)
    updated_at = UTCDateTimeField(read_only=True)

    class Meta:
        model = CatalogoMedicamento
        fields = ['id', 'clave', 'descripcion', 'presentacion', 'denominacion_generica', 'registro_sanitario', 'updated_at']


class PartidaRequerimientoSerializer(serializers.ModelSerializer):
    medicamento_clave = serializers.CharField(source='medicamento.clave_sector', read_only=True)
    medicamento_descripcion = serializers.CharField(source='medicamento.descripcion', read_only=True)
    cantidad = serializers.IntegerField(source='cantidad_maxima', read_only=True)
    precio_unitario = serializers.DecimalField(source='precio', max_digits=12, decimal_places=2, read_only=True)

    class Meta:
        model = PartidaRequerimiento
        fields = [
            'id', 'numero_partida', 'medicamento', 'medicamento_clave',
            'medicamento_descripcion', 'cantidad_minima', 'cantidad',
            'precio_unitario', 'resultado'
        ]


class LicitacionSerializer(serializers.ModelSerializer):
    empresa_nombre = serializers.CharField(source='empresa.nombre', read_only=True, default=None)
    estatus = serializers.CharField(source='estatus.estado', read_only=True, default=None)
    fecha_publicacion = UTCDateTimeField(read_only=True)
    fecha_apertura = UTCDateTimeField(read_only=True)
    fecha_junta = UTCDateTimeField(read_only=True)
    fecha_fallo = UTCDateTimeField(read_only=True)
    created_at = UTCDateTimeField(read_only=True)
    updated_at = UTCDateTimeField(read_only=True)
    partidas = PartidaRequerimientoSerializer(many=True, read_only=True)

    class Meta:
        model = Licitacion
        fields = [
            'id', 'num_procedimiento', 'empresa', 'empresa_nombre',
            'dependencia', 'otra_dependencia', 'estatus',
            'fecha_publicacion', 'fecha_apertura', 'fecha_junta', 'fecha_fallo',
            'requiere_anexos', 'url_carpeta_drive', 'partidas',
            'created_at', 'updated_at'
        ]


class ClaveContratoSerializer(serializers.ModelSerializer):
    medicamento_clave = serializers.CharField(source='medicamento.clave_sector', read_only=True)
    precio_unitario = serializers.DecimalField(source='precio_neto', max_digits=12, decimal_places=2, read_only=True)
    monto_maximo = serializers.SerializerMethodField()

    class Meta:
        model = ClaveContrato
        fields = [
            'id', 'medicamento', 'medicamento_clave', 'cantidad_maxima',
            'cantidad_ampliada', 'precio_unitario', 'monto_maximo',
            'piezas_historicas_solicitadas', 'piezas_historicas_entregadas'
        ]

    def get_monto_maximo(self, obj):
        return f"{obj.monto_asignado:.2f}"


class FianzaContratoSerializer(serializers.ModelSerializer):
    numero = serializers.CharField(source='numero_fianza', read_only=True)

    class Meta:
        model = FianzaContrato
        fields = ['id', 'tipo', 'numero', 'afianzadora', 'monto', 'vigencia']


class ContratoSerializer(serializers.ModelSerializer):
    empresa_nombre = serializers.CharField(source='empresa.nombre', read_only=True, default=None)
    created_at = UTCDateTimeField(read_only=True)
    updated_at = UTCDateTimeField(read_only=True)
    claves = ClaveContratoSerializer(many=True, read_only=True)
    fianzas = FianzaContratoSerializer(many=True, read_only=True)

    class Meta:
        model = Contrato
        fields = [
            'id', 'numero_contrato', 'empresa', 'empresa_nombre',
            'dependencia', 'fecha_inicio', 'fecha_fin', 'vigencia_texto',
            'vigencia_ampliacion', 'licitacion_origen', 'claves', 'fianzas',
            'created_at', 'updated_at'
        ]


class PartidaOrdenSerializer(serializers.ModelSerializer):
    medicamento_clave = serializers.SerializerMethodField()
    clave_contrato = serializers.SerializerMethodField()

    class Meta:
        model = PartidaOrden
        fields = [
            'id', 'medicamento', 'medicamento_clave', 'clave_contrato',
            'cantidad_solicitada', 'cantidad_entregada', 'precio_unitario'
        ]

    def get_medicamento_clave(self, obj):
        if obj.medicamento:
            return obj.medicamento.clave_sector
        if obj.clave_contrato and obj.clave_contrato.medicamento:
            return obj.clave_contrato.medicamento.clave_sector
        return obj.clave_historica

    def get_clave_contrato(self, obj):
        if obj.clave_contrato and obj.clave_contrato.medicamento:
            return obj.clave_contrato.medicamento.clave_sector
        return obj.clave_historica


class OrdenSuministroSerializer(serializers.ModelSerializer):
    empresa = serializers.SerializerMethodField()
    empresa_nombre = serializers.SerializerMethodField()
    created_at = UTCDateTimeField(read_only=True)
    updated_at = UTCDateTimeField(read_only=True)
    partidas = PartidaOrdenSerializer(many=True, read_only=True)

    class Meta:
        model = OrdenSuministro
        fields = [
            'id', 'tipo_documento', 'numero_orden_suministro', 'numero_contrato',
            'empresa', 'empresa_nombre',
            'fecha_recepcion', 'fecha_limite', 'razon_social', 'dependencia',
            'entidad_destino', 'clues_destino', 'almacen_entrega', 'nombre_unidad',
            'estatus', 'fecha_entrega_real', 'motivo_incidencia', 'partidas',
            'created_at', 'updated_at'
        ]

    def _resolver_empresa(self, obj):
        # 1. Por contrato vinculado
        if obj.numero_contrato:
            contrato = Contrato.objects.select_related('empresa').filter(
                numero_contrato__iexact=obj.numero_contrato.strip()
            ).first()
            if contrato and contrato.empresa:
                return contrato.empresa
        # 2. Por coincidencia de razón social
        if obj.razon_social:
            emp = Empresa.objects.filter(nombre__iexact=obj.razon_social.strip()).first()
            if emp:
                return emp
        # 3. Empresa principal de la instancia
        return Empresa.objects.first()

    def get_empresa(self, obj):
        emp = self._resolver_empresa(obj)
        return emp.id if emp else None

    def get_empresa_nombre(self, obj):
        emp = self._resolver_empresa(obj)
        return emp.nombre if emp else obj.razon_social


class PartidaCompraSerializer(serializers.ModelSerializer):
    medicamento_clave = serializers.CharField(source='medicamento.clave_sector', read_only=True)

    class Meta:
        model = PartidaCompra
        fields = ['id', 'medicamento', 'medicamento_clave', 'cantidad', 'cantidad_recibida', 'precio_unitario']


class OrdenCompraSerializer(serializers.ModelSerializer):
    empresa = serializers.IntegerField(source='empresa_compradora_id', read_only=True)
    empresa_nombre = serializers.CharField(source='empresa_compradora.nombre', read_only=True, default=None)
    proveedor_nombre = serializers.CharField(source='proveedor.nombre', read_only=True, default=None)
    created_at = UTCDateTimeField(read_only=True)
    updated_at = UTCDateTimeField(read_only=True)
    partidas = PartidaCompraSerializer(source='partidas_compra', many=True, read_only=True)

    class Meta:
        model = OrdenCompra
        fields = [
            'id', 'folio', 'empresa', 'empresa_nombre', 'proveedor', 'proveedor_nombre',
            'fecha_emision', 'fecha_entrega_esperada', 'fecha_recepcion_real',
            'estatus', 'destino', 'partidas', 'created_at', 'updated_at'
        ]