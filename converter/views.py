from django.shortcuts import render, redirect, get_object_or_404
from django.contrib.auth.decorators import login_required
from django.contrib import messages
from django.http import FileResponse
from django.conf import settings
import os
import uuid
from datetime import datetime

from .models import Document
from .forms import DocumentForm
from .utils import convert_to_pdf, convert_to_docx, preprocess_image, detect_edges_and_deskew

@login_required
def dashboard(request):
    # Get some statistics for the dashboard
    total_documents = Document.objects.filter(user=request.user).count()
    recent_documents = Document.objects.filter(user=request.user).order_by('-uploaded_at')[:5]
    
    context = {
        'total_documents': total_documents,
        'recent_documents': recent_documents,
    }
    return render(request, 'converter/dashboard.html', context)

@login_required
def upload_document(request):
    if request.method == 'POST':
        form = DocumentForm(request.POST, request.FILES)
        if form.is_valid():
            document = form.save(commit=False)
            document.user = request.user
            
            # Determine file type
            document.file_type = 'image' if document.is_image() else 'document'
            
            # Save the document
            document.save()
            
            # Preprocess image if needed
            if document.is_image() and document.deskew_enabled:
                try:
                    detect_edges_and_deskew(document.original_file.path)
                    messages.info(request, 'Image deskewing completed.')
                except Exception as e:
                    messages.warning(request, f"Deskewing failed: {str(e)}")
            
            # Perform conversion
            try:
                original_path = document.original_file.path
                ext = document.conversion_type
                filename = f"{uuid.uuid4().hex}.{ext}"
                converted_path = os.path.join(settings.MEDIA_ROOT, f"user_{request.user.id}", filename)
                
                os.makedirs(os.path.dirname(converted_path), exist_ok=True)
                
                success = False
                if document.conversion_type == 'pdf':
                    success = convert_to_pdf(
                        original_path, 
                        converted_path, 
                        preserve_stamps=document.preserve_stamps,
                        ocr_enabled=document.ocr_enabled,
                        is_image=document.is_image(),
                        quality=document.quality
                    )
                else:
                    success = convert_to_docx(
                        original_path, 
                        converted_path, 
                        preserve_stamps=document.preserve_stamps,
                        ocr_enabled=document.ocr_enabled,
                        is_image=document.is_image(),
                        quality=document.quality
                    )
                
                if success:
                    # Save converted file to model
                    document.converted_file.name = f"user_{request.user.id}/{filename}"
                    document.converted_at = datetime.now()
                    document.save()
                    
                    messages.success(request, 'Document converted successfully!')
                    return redirect('document_list')
                else:
                    document.delete()
                    messages.error(request, 'Conversion failed. Please try again.')
                    return redirect('upload_document')
                    
            except Exception as e:
                document.delete()
                messages.error(request, f'Conversion failed: {str(e)}')
                return redirect('upload_document')
    else:
        form = DocumentForm()
    
    return render(request, 'converter/upload.html', {'form': form})

@login_required
def document_list(request):
    documents = Document.objects.filter(user=request.user).order_by('-uploaded_at')
    return render(request, 'converter/document_list.html', {'documents': documents})

@login_required
def download_document(request, document_id):
    document = get_object_or_404(Document, id=document_id, user=request.user)
    if document.converted_file:
        response = FileResponse(
            document.converted_file.open(), 
            as_attachment=True, 
            filename=f"converted_{document.id}.{document.conversion_type}"
        )
        return response
    else:
        messages.error(request, 'No converted file available.')
        return redirect('document_list')

@login_required
def delete_document(request, document_id):
    document = get_object_or_404(Document, id=document_id, user=request.user)
    if request.method == 'POST':
        # Delete associated files
        if document.original_file:
            document.original_file.delete(save=False)
        if document.converted_file:
            document.converted_file.delete(save=False)
        document.delete()
        messages.success(request, 'Document deleted successfully!')
        return redirect('document_list')
    return render(request, 'converter/confirm_delete.html', {'document': document})