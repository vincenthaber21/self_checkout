import base64
import io

import barcode
from barcode.writer import SVGWriter
from django.contrib import admin
from django.utils.html import format_html

from .models import Category, Product, StockTransaction


@admin.register(Category)
class CategoryAdmin(admin.ModelAdmin):
    list_display = ['name', 'is_active', 'created_at']
    list_filter = ['is_active']
    search_fields = ['name']


@admin.register(Product)
class ProductAdmin(admin.ModelAdmin):
    list_display = ['name', 'barcode', 'barcode_image_preview', 'category', 'price', 'stock_quantity', 'is_low_stock', 'is_active']
    list_filter = ['is_active', 'category']
    search_fields = ['name', 'barcode']
    readonly_fields = ['barcode_image', 'created_at', 'updated_at']

    @admin.display(description='Barcode Preview')
    def barcode_image_preview(self, obj):
        if not obj.barcode:
            return '-'
        try:
            barcode_class = barcode.get_barcode_class('code128')
            buffer = io.BytesIO()
            barcode_class(
                obj.barcode,
                writer=SVGWriter(),
            ).write(buffer, options={
                'write_text': True,
                'module_height': 5.0,
                'module_width': 0.4,
                'font_size': 4,
                'text_distance': 2.0,
                'quiet_zone': 1.0,
            })
            svg_data = buffer.getvalue().decode('utf-8')
            # Encode as base64 data URI for safe embedding
            b64 = base64.b64encode(svg_data.encode('utf-8')).decode('ascii')
            return format_html(
                '<img src="data:image/svg+xml;base64,{}" height="30" style="max-width:90px;" />',
                b64,
            )
        except Exception:
            # Fallback: show the barcode text
            return obj.barcode

    fieldsets = (
        ('Basic Information', {
            'fields': ('name', 'description', 'barcode', 'category', 'image', 'barcode_image')
        }),
        ('Pricing', {
            'fields': ('price', 'cost')
        }),
        ('Inventory', {
            'fields': ('stock_quantity', 'low_stock_threshold')
        }),
        ('Status', {
            'fields': ('is_active',)
        }),
        ('Timestamps', {
            'fields': ('created_at', 'updated_at'),
            'classes': ('collapse',)
        }),
    )


@admin.register(StockTransaction)
class StockTransactionAdmin(admin.ModelAdmin):
    list_display = ['product', 'transaction_type', 'quantity', 'stock_after', 'created_at']
    list_filter = ['transaction_type', 'created_at']
    search_fields = ['product__name']
    readonly_fields = ['created_at']
