from django.db import models
from django.contrib.auth.models import User
from django.utils import timezone

# Options for Departments
DEPARTMENT_CHOICES = [
    ('CS', 'Computer Science'),
    ('ECE', 'Electronics and Communication'),
    ('MECH', 'Mechanical Engineering'),
    ('CIVIL', 'Civil Engineering'),
    ('IT', 'Information Technology'),
    ('EEE', 'Electrical and Electronics Engineering'),
    ('MECHATRONICS', 'Mechatronics Engineering'),
    ('BIOTECH', 'Biotechnology Engineering'),
    ('ADS', 'Artificial Intelligence and Data Science'),
]

# Options for Academic Years
YEAR_CHOICES = [
    ('1st Year', '1st Year'),
    ('2nd Year', '2nd Year'),
    ('3rd Year', '3rd Year'),
    ('4th Year', '4th Year'),
]
PROGRAMMING_LANGUAGE_CHOICES = [
    ('python', 'Python'),
    ('c', 'C Language'),
    ('java', 'Java'),
]
SECTION_CHOICES = [
    ('A', 'A Section'),
    ('B', 'B Section'),
    ('C', 'C Section'),
]
class Staff(models.Model):
    user = models.OneToOneField(User, on_delete=models.CASCADE)
    full_name = models.CharField(max_length=100)
    degree = models.CharField(max_length=50)
    email = models.EmailField(unique=True)
    department = models.CharField(max_length=50, choices=DEPARTMENT_CHOICES, default='CS')
    # Removed: assigned_year and assigned_batch
    
    def __str__(self):
        return f"{self.full_name} ({self.department})"

class Student(models.Model):
    user = models.OneToOneField(User, on_delete=models.CASCADE)
    reg_no = models.CharField(max_length=20, unique=True) # This acts as Username
    name = models.CharField(max_length=100)
    
    # New Field
    department = models.CharField(max_length=50, choices=DEPARTMENT_CHOICES, default='CS')
    
    year = models.CharField(max_length=10, choices=YEAR_CHOICES)
    section = models.CharField(max_length=1, choices=SECTION_CHOICES, default='A')

    batch = models.CharField(max_length=20, help_text="e.g. 2021-2025")
    domain = models.CharField(max_length=50, help_text="e.g. AI/ML, Cyber Security")

    def __str__(self):
        return f"{self.reg_no} - {self.name}"
    
class Question(models.Model):
    DIFFICULTY_CHOICES = [
        ('Easy', 'Easy'),
        ('Medium', 'Medium'),
        ('Hard', 'Hard'),
    ]
    CATEGORY_CHOICES = [('LAB', 'Lab'), ('SEM', 'Semester'), ('MOD', 'Model')]
     
    staff = models.ForeignKey(Staff, on_delete=models.CASCADE, related_name='questions')
    title = models.CharField(max_length=255)
    description = models.TextField()
    difficulty = models.CharField(max_length=10, choices=DIFFICULTY_CHOICES)
    category = models.CharField(max_length=3, choices=CATEGORY_CHOICES, default='LAB')

    max_marks = models.IntegerField(default=10) # Different marks for different Qs

    # --- NEW FIELDS FOR TARGETING ---
    target_year = models.CharField(max_length=10, choices=YEAR_CHOICES, help_text="The academic year this assignment is for.")
    target_batch = models.CharField(max_length=20, help_text="The batch/graduation year (e.g., 2025-2029).")
    target_section = models.CharField(max_length=1, choices=SECTION_CHOICES, default='A')
    required_language = models.CharField(max_length=20, choices=PROGRAMMING_LANGUAGE_CHOICES)
    # ---------------------------------
    
    created_at = models.DateTimeField(auto_now_add=True)

    def __str__(self):
        return f"{self.title} ({self.target_year} {self.target_batch})"
    
class StaffAssignment(models.Model):
    staff = models.ForeignKey(Staff, on_delete=models.CASCADE, related_name='assignments')
    assigned_year = models.CharField(max_length=10, choices=YEAR_CHOICES)
    assigned_batch = models.CharField(max_length=20, help_text="e.g. 2024-2028")
    assigned_section = models.CharField(max_length=1, choices=SECTION_CHOICES, default='A')

    
    class Meta:
        # Ensures a staff member doesn't get assigned to the same year/batch twice
        unique_together = ('staff', 'assigned_year', 'assigned_batch','assigned_section')

    def __str__(self):
        return f"{self.staff.full_name} assigned to {self.assigned_year} - {self.assigned_batch}"
    
class TestCase(models.Model):
    question = models.ForeignKey(Question, on_delete=models.CASCADE, related_name='test_cases')
    input_data = models.TextField(help_text="The input provided to the student's code.")
    expected_output = models.TextField(help_text="The exact output expected.")
    is_sample = models.BooleanField(default=False, help_text="If true, show this test case to the student.")

    def __str__(self):
        return f"Test Case for {self.question.title} (Sample: {self.is_sample})"

# models.py (Updated Submission Model)

class Submission(models.Model):
    student = models.ForeignKey(Student, on_delete=models.CASCADE, related_name='submissions')
    question = models.ForeignKey(Question, on_delete=models.CASCADE, related_name='submissions')
    code = models.TextField()
    submitted_at = models.DateTimeField(auto_now_add=True)
    score = models.IntegerField(default=0)
    time_remaining_seconds = models.IntegerField(default=3600) # Default to 1 hour (3600s)
    status = models.CharField(max_length=50, default='Pending') # e.g., Passed, Failed, Error

    class Meta:
        # ENFORCES UNIQUE SUBMISSION: A student can only submit once per question.
        unique_together = ('student', 'question') 
    
    def __str__(self):
        return f"Submission by {self.student.name} for {self.question.title} (Score: {self.score})"
    
class ExamSession(models.Model):
    student = models.ForeignKey(Student, on_delete=models.CASCADE)
    category = models.CharField(max_length=3) # SEM or MOD
    malpractice_detected = models.BooleanField(default=False) # New Field
    questions = models.ManyToManyField(Question)
    start_time = models.DateTimeField(auto_now_add=True)
    end_time = models.DateTimeField()
    is_completed = models.BooleanField(default=False)
    is_disqualified = models.BooleanField(default=False) # <--- NEW FIELD

    def is_expired(self):
        return timezone.now() > self.end_time
    
class MCQSet(models.Model):
    title = models.CharField(max_length=200)
    staff = models.ForeignKey(Staff, on_delete=models.CASCADE)
    target_year = models.IntegerField()
    target_batch = models.CharField(max_length=50)
    target_section = models.CharField(max_length=10)
    created_at = models.DateTimeField(auto_now_add=True)

    def __str__(self):
        return self.title

class MCQQuestion(models.Model):
    mcq_set = models.ForeignKey('MCQSet', on_delete=models.CASCADE, related_name='questions', null=True,       # ✅ ADD THIS
    blank=True)
    question_text = models.TextField()
    option_1 = models.CharField(max_length=255)
    option_2 = models.CharField(max_length=255)
    option_3 = models.CharField(max_length=255)
    option_4 = models.CharField(max_length=255)
    correct_option = models.IntegerField(choices=[(1, 'Option 1'), (2, 'Option 2'), (3, 'Option 3'), (4, 'Option 4')])

class MCQSubmission(models.Model):
    student = models.ForeignKey(Student, on_delete=models.CASCADE)
    mcq_set = models.ForeignKey('MCQSet', on_delete=models.CASCADE)
    score = models.IntegerField()
    total_questions = models.IntegerField(default=10)
    submitted_at = models.DateTimeField(auto_now_add=True)

