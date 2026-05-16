# transcription/views.py  —  COMPLETE FILE (replace your existing one)
from django.contrib.auth.forms import UserCreationForm
from django.contrib.auth import login
import base64
from django.core.files.base import ContentFile
from django.shortcuts import render, redirect, get_object_or_404
from django.contrib.auth.decorators import login_required
from django.contrib import messages
from django.http import HttpResponse
import whisper
from docx import Document

from django.http import HttpResponse

from reportlab.pdfgen import canvas

from .models import AudioRecord, Transcript, ClinicalDocument
from .ai_pipeline import transcribe_audio, process_nlp, structure_clinical_document
from .exports import generate_pdf, generate_docx
# gpt
from django.contrib.admin.views.decorators import staff_member_required
from django.contrib.auth.models import User
@staff_member_required
def admin_dashboard(request):

    total_users = User.objects.count()

    total_records = AudioRecord.objects.count()

    total_documents = ClinicalDocument.objects.count()

    approved_documents = ClinicalDocument.objects.filter(
        is_approved=True
    ).count()

    recent_records = AudioRecord.objects.order_by(
        '-uploaded_at'
    )[:10]

    context = {
        'total_users': total_users,
        'total_records': total_records,
        'total_documents': total_documents,
        'approved_documents': approved_documents,
        'recent_records': recent_records,
    }

    return render(
        request,
        'transcription/admin_dashboard.html',
        context
    )
# ══════════════════════════════════════════════════════════════════════════════
#  DASHBOARD
# ══════════════════════════════════════════════════════════════════════════════

@login_required
def dashboard(request):
    records = (
    AudioRecord.objects
    .filter(doctor=request.user)
    .select_related('transcript__clinicaldocument')
    .order_by('-uploaded_at')
    )
    return render(request, 'transcription/dashboard.html', {'records': records})


# ══════════════════════════════════════════════════════════════════════════════
#  UPLOAD / RECORD AUDIO  →  runs the full AI pipeline
# ══════════════════════════════════════════════════════════════════════════════

@login_required
def upload_audio(request):

    if request.method == 'POST':

        patient_name = request.POST.get(
            'patient_name',
            ''
        ).strip()

        # NORMAL FILE UPLOAD
        audio_file = request.FILES.get(
            'audio_file'
        )

        # LIVE MICROPHONE RECORDING
        recorded_audio = request.POST.get(
            'recorded_audio'
        )

        # HANDLE RECORDED AUDIO
        if recorded_audio:

            import base64

            from django.core.files.base import ContentFile

            format, audio_string = recorded_audio.split(
                ';base64,'
            )

            ext = format.split('/')[-1]

            audio_file = ContentFile(
                base64.b64decode(audio_string),
                name='recorded_audio.' + ext
            )

        # VALIDATION
        if not audio_file:

            messages.error(
                request,
                'No audio file received. Please try again.'
            )

            return render(
                request,
                'transcription/upload.html'
            )

        # SAVE AUDIO RECORD
        record = AudioRecord.objects.create(

            doctor=request.user,

            audio_file=audio_file,

        )

        try:
            # 2. Whisper ASR — speech → raw text
            audio_path = record.audio_file.path
            raw_text   = transcribe_audio(audio_path)

            # 3. NLP processing — clean + entity extraction
            processed_text, entities = process_nlp(raw_text)

            # 4. Save transcript
            transcript = Transcript.objects.create(
                audio=record,
                raw_text=raw_text,
                processed_text=processed_text,
            )

            # 5. Clinical structuring
            sections = structure_clinical_document(processed_text, entities)

            # 6. Save clinical document
            clinical_doc = ClinicalDocument.objects.create(
                transcript=transcript,
                patient_name=patient_name,
                **sections,
            )

            messages.success(request, 'Transcription complete! Review and edit the document below.')
            return redirect('view_document', pk=clinical_doc.pk)

        except Exception as e:
            # Clean up the orphaned audio record on failure
            record.delete()
            messages.error(request, f'AI pipeline error: {str(e)}. Please try again.')
            return render(request, 'transcription/upload.html')

    return render(request, 'transcription/upload.html')


# ══════════════════════════════════════════════════════════════════════════════
#  VIEW / EDIT CLINICAL DOCUMENT
# ══════════════════════════════════════════════════════════════════════════════

@login_required
def view_document(request, pk):
    doc = get_object_or_404(
        ClinicalDocument,
        pk=pk,
        transcript__audio__doctor=request.user,
    )

    if request.method == 'POST':
        # Update all editable fields
        editable_fields = [
            'patient_name', 'chief_complaint', 'history',
            'examination', 'diagnosis', 'prescription',
            'treatment_plan', 'follow_up',
        ]
        for field in editable_fields:
            setattr(doc, field, request.POST.get(field, ''))

        # Approve only if the approve button was clicked
        if 'approve' in request.POST:
            doc.is_approved = True
            messages.success(request, 'Document approved and finalised.')
        else:
            messages.success(request, 'Changes saved successfully.')

        doc.save()
        return redirect('view_document', pk=pk)

    return render(request, 'transcription/document.html', {'doc': doc})


# ══════════════════════════════════════════════════════════════════════════════
#  EXPORT — PDF
# ══════════════════════════════════════════════════════════════════════════════

@login_required
def export_pdf(request, pk):
    """Generate and download a professional clinical PDF."""
    doc = get_object_or_404(
        ClinicalDocument,
        pk=pk,
        transcript__audio__doctor=request.user,
    )

    try:
        pdf_bytes = generate_pdf(doc)
    except Exception as e:
        messages.error(request, f'PDF export failed: {e}')
        return redirect('view_document', pk=pk)

    patient  = (doc.patient_name or 'patient').replace(' ', '_').lower()
    date_str = doc.created_at.strftime('%Y%m%d')
    filename = f'clinical_{patient}_{date_str}_DOCAI{doc.pk:05d}.pdf'

    response = HttpResponse(pdf_bytes, content_type='application/pdf')
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    return response


# ══════════════════════════════════════════════════════════════════════════════
#  EXPORT — DOCX
# ══════════════════════════════════════════════════════════════════════════════

@login_required
def export_docx(request, pk):
    """Generate and download a professional clinical Word document."""
    doc = get_object_or_404(
        ClinicalDocument,
        pk=pk,
        transcript__audio__doctor=request.user,
    )

    try:
        docx_bytes = generate_docx(doc)
    except Exception as e:
        messages.error(request, f'DOCX export failed: {e}')
        return redirect('view_document', pk=pk)

    patient  = (doc.patient_name or 'patient').replace(' ', '_').lower()
    date_str = doc.created_at.strftime('%Y%m%d')
    filename = f'clinical_{patient}_{date_str}_DOCAI{doc.pk:05d}.docx'

    response = HttpResponse(
        docx_bytes,
        content_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    )
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    return response

def register_view(request):

    if request.method == 'POST':

        form = UserCreationForm(request.POST)

        if form.is_valid():

            user = form.save()

            login(request, user)

            return redirect('dashboard')

    else:

        form = UserCreationForm()

    return render(

        request,

        'registration/register.html',

        {

            'form': form

        }

    )

def download_pdf(request, pk):

    doc = ClinicalDocument.objects.get(pk=pk)

    response = HttpResponse(
        content_type='application/pdf'
    )

    response['Content-Disposition'] = (

        f'attachment; filename="report_{pk}.pdf"'

    )

    p = canvas.Canvas(response)

    # TITLE

    p.setFont("Helvetica-Bold", 20)

    p.drawString(
        180,
        800,
        "DocAI Clinical Report"
    )

    # CONTENT

    p.setFont("Helvetica", 12)

    y = 740

    fields = [

        ("Patient", doc.patient_name),

        ("Chief Complaint", doc.chief_complaint),

        ("History", doc.history),

        ("Diagnosis", doc.diagnosis),

        ("Prescription", doc.prescription),

        ("Treatment Plan", doc.treatment_plan),

        ("Follow Up", doc.follow_up),

    ]

    for label, value in fields:

        p.drawString(
            50,
            y,
            f"{label}: {value}"
        )

        y -= 40

    p.save()

    return response

def download_docx(request, pk):

    doc = ClinicalDocument.objects.get(pk=pk)

    document = Document()

    # TITLE

    document.add_heading(
        'DocAI Clinical Report',
        level=1
    )

    # CONTENT

    document.add_paragraph(
        f"Patient: {doc.patient_name}"
    )

    document.add_paragraph(
        f"Chief Complaint: {doc.chief_complaint}"
    )

    document.add_paragraph(
        f"History: {doc.history}"
    )

    document.add_paragraph(
        f"Diagnosis: {doc.diagnosis}"
    )

    document.add_paragraph(
        f"Prescription: {doc.prescription}"
    )

    document.add_paragraph(
        f"Treatment Plan: {doc.treatment_plan}"
    )

    document.add_paragraph(
        f"Follow Up: {doc.follow_up}"
    )

    # RESPONSE

    response = HttpResponse(

        content_type=

        'application/vnd.openxmlformats-officedocument.wordprocessingml.document'

    )

    response['Content-Disposition'] = (

        f'attachment; filename="report_{pk}.docx"'

    )

    document.save(response)

    return response