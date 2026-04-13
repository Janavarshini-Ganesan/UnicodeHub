from django import forms
from .models import Staff, Student, Question,StaffAssignment, TestCase, MCQSet
from django.contrib.auth.models import User
class AdminLoginForm(forms.Form):
    username = forms.CharField(
        widget=forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'Username'})
    )
    password = forms.CharField(
        widget=forms.PasswordInput(attrs={'class': 'form-control', 'placeholder': 'Password'})
    )

class StaffForm(forms.ModelForm):
    username = forms.CharField(max_length=50)
    password = forms.CharField(widget=forms.PasswordInput, required=False)

    class Meta:
        model = Staff
        fields = ['full_name', 'degree', 'email', 'department', 'username', 'password']

    def save(self, commit=True):
        staff_instance = super().save(commit=False)
        username = self.cleaned_data.get('username')
        password = self.cleaned_data.get('password')

        if staff_instance.pk: # Editing existing
            user = staff_instance.user
            user.username = username
        else: # Creating new
            user = User.objects.create_user(username=username)
        
        if password:
            user.set_password(password)
        
        user.save()
        staff_instance.user = user
        
        if commit:
            staff_instance.save()
        return staff_instance
    
class StudentForm(forms.ModelForm):
    password = forms.CharField(widget=forms.PasswordInput, required=False)

    BATCH_CHOICES = [
        ("2022-2026", "2022-2026"),
        ("2023-2027", "2023-2027"),
        ("2024-2028", "2024-2028"),
        ("2025-2029", "2025-2029"),
    ]

    batch = forms.ChoiceField(
        choices=BATCH_CHOICES,
        widget=forms.Select(attrs={'class': 'form-control'})
    )
    class Meta:
        model = Student
        fields = ['reg_no', 'name', 'department', 'year', 'batch','section' ,'domain', 'password']

    def save(self, commit=True):
        student = super().save(commit=False)
        reg_no = self.cleaned_data['reg_no']
        password = self.cleaned_data['password']

        if student.pk: # Editing
            user = student.user
            user.username = reg_no
        else: # Creating new
            user = User.objects.create_user(username=reg_no)

        if password:
            user.set_password(password)
        
        user.save()
        student.user = user
        if commit:
            student.save()
        return student
    

class QuestionForm(forms.ModelForm):
    BATCH_CHOICES = [
    ("2022-2026", "2022-2026"),
    ("2023-2027", "2023-2027"),
    ("2024-2028", "2024-2028"),
    ("2025-2029", "2025-2029"),
]

    target_batch = forms.ChoiceField(
        choices=BATCH_CHOICES,
        widget=forms.Select(attrs={'class': 'form-control'})
    )
    class Meta:
        model = Question
        fields = ['category','title', 'description', 'difficulty', 'max_marks', 'target_year', 'target_batch', 'target_section','required_language']
        
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)

    # 🔥 Make CSV fields NOT required
        self.fields['title'].required = False
        self.fields['description'].required = False
        self.fields['difficulty'].required = False

        #widgets = {
        #    'title': forms.TextInput(attrs={'class': 'form-control'}),
        #    'description': forms.Textarea(attrs={'class': 'form-control', 'rows': 4}),
        #    'difficulty': forms.Select(attrs={'class': 'form-control'}),
        #}



class StaffAssignmentForm(forms.ModelForm):

    BATCH_CHOICES = [
        ("2022-2026", "2022 - 2026"),
        ("2023-2027", "2023 - 2027"),
        ("2024-2028", "2024 - 2028"),
        ("2025-2029", "2025 - 2029"),
    ]

    assigned_batch = forms.ChoiceField(
        choices=BATCH_CHOICES,
        widget=forms.Select(attrs={'class': 'form-input'})
    )

    class Meta:
        model = StaffAssignment
        fields = ['assigned_year', 'assigned_batch', 'assigned_section']
class TestCaseForm(forms.ModelForm):
    class Meta:
        model = TestCase
        fields = ['input_data', 'expected_output', 'is_sample']


"""
class MCQForm(forms.ModelForm):

    BATCH_CHOICES = [
        ("2022-2026", "2022-2026"),
        ("2023-2027", "2023-2027"),
        ("2024-2028", "2024-2028"),
        ("2025-2029", "2025-2029"),
    ]

    target_batch = forms.ChoiceField(
        choices=BATCH_CHOICES,
        widget=forms.Select(attrs={'class': 'form-control'})
    )

    class Meta:
        model = MCQSet
        fields = [
            'category',
            'max_marks',
            'target_year',
            'target_batch',
            'target_section'
        ]

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)

        # CSV mode → no need title/desc
        # (we are generating from CSV)
"""
