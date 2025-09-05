from django.db import models
from django.contrib.auth.models import User
import os
import uuid

def user_directory_path(instance, filename):
    ext = filename.split('.')[-1]
    unique_filename = f"{uuid.uuid4().hex}.{ext}"
    return f"user_{instance.user.id}/{unique_filename}"

class Document(models.Model):
    CONVERSION_CHOICES = (
        ('pdf', 'PDF'),
        ('docx', 'Word'),
    )
    
    FILE_TYPE_CHOICES = (
        ('document', 'Document'),
        ('image', 'Image'),
    )
    
    QUALITY_CHOICES = (
        ('standard', 'Standard'),
        ('enhanced', 'Enhanced'),
        ('premium', 'Premium'),
    )
    
    user = models.ForeignKey(User, on_delete=models.CASCADE)
    original_file = models.FileField(upload_to=user_directory_path)
    converted_file = models.FileField(upload_to=user_directory_path, blank=True, null=True)
    conversion_type = models.CharField(max_length=10, choices=CONVERSION_CHOICES)
    file_type = models.CharField(max_length=10, choices=FILE_TYPE_CHOICES, default='document')
    quality = models.CharField(max_length=10, choices=QUALITY_CHOICES, default='standard')
    uploaded_at = models.DateTimeField(auto_now_add=True)
    converted_at = models.DateTimeField(blank=True, null=True)
    preserve_stamps = models.BooleanField(default=True)
    ocr_enabled = models.BooleanField(default=False, help_text="Enable OCR for image to text conversion")
    deskew_enabled = models.BooleanField(default=False, help_text="Auto-deskew images for better alignment")
    
    def filename(self):
        return os.path.basename(self.original_file.name)
    
    def file_extension(self):
        return os.path.splitext(self.original_file.name)[1].lower()
    
    def is_image(self):
        image_extensions = ['.jpg', '.jpeg', '.png', '.gif', '.bmp', '.tiff', '.webp']
        return self.file_extension() in image_extensions
    
    def __str__(self):
        return f"{self.filename()} - {self.conversion_type}"