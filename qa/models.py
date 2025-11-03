# models.py
from django.db import models

class QAItem(models.Model):
    username = models.CharField(max_length=150)
    filename = models.CharField(max_length=255)
    question = models.TextField()
    answer = models.TextField()
    created_at = models.DateTimeField(auto_now_add=True)

    def __str__(self):
        return f"{self.filename} - {self.question[:30]}"

    class Meta:
        app_label = 'qa'
        db_table = 'qaitem'


class User(models.Model):
    username = models.CharField(max_length=150, unique=True)
    password = models.CharField(max_length=128)

    def __str__(self):
        return self.username

    class Meta:
        app_label = 'qa'
        db_table = 'user'