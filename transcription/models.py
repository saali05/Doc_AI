from django.db import models

# Create your models here.
# added
from django.contrib.auth.models import User
class AudioRecord(models.Model):
    doctor = models.ForeignKey(User, on_delete=models.CASCADE)
    audio_file = models.FileField(upload_to='audio/')
    uploaded_at = models.DateTimeField(auto_now_add=True)
    duration_seconds = models.FloatField(null=True, blank=True)

    def __str__(self):
        return f"Audio by {self.doctor.username} at {self.uploaded_at}"

class Transcript(models.Model):
    audio = models.OneToOneField(AudioRecord, on_delete=models.CASCADE)
    raw_text = models.TextField()          # Whisper output
    processed_text = models.TextField()    # After NLP
    created_at = models.DateTimeField(auto_now_add=True)

class ClinicalDocument(models.Model):
    transcript = models.OneToOneField(Transcript, on_delete=models.CASCADE)
    patient_name = models.CharField(max_length=200, blank=True)
    chief_complaint = models.TextField(blank=True)
    history = models.TextField(blank=True)
    examination = models.TextField(blank=True)
    diagnosis = models.TextField(blank=True)
    prescription = models.TextField(blank=True)
    treatment_plan = models.TextField(blank=True)
    follow_up = models.TextField(blank=True)
    is_approved = models.BooleanField(default=False)
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)