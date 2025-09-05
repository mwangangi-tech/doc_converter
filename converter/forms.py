from django import forms
from .models import Document

class DocumentForm(forms.ModelForm):
    class Meta:
        model = Document
        fields = ['original_file', 'conversion_type', 'preserve_stamps', 'ocr_enabled']
        widgets = {
            'conversion_type': forms.RadioSelect,
            'preserve_stamps': forms.CheckboxInput(attrs={'class': 'form-check-input'}),
            'ocr_enabled': forms.CheckboxInput(attrs={'class': 'form-check-input'}),
        }
    
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.fields['original_file'].widget.attrs.update({'class': 'form-control'})
        self.fields['ocr_enabled'].required = False