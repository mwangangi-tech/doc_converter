from django.contrib import admin
from .models import Document

@admin.register(Document)
class DocumentAdmin(admin.ModelAdmin):
    list_display = ('filename', 'user', 'conversion_type', 'uploaded_at', 'converted_at')
    list_filter = ('conversion_type', 'uploaded_at', 'preserve_stamps')
    search_fields = ('original_file', 'user__username')