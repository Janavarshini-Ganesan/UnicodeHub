from datetime import timedelta
from django.shortcuts import render, redirect, get_object_or_404
from django.contrib.auth import authenticate, login, logout
from django.urls import reverse
from git import safe_decode
from .forms import AdminLoginForm
from django.contrib.auth.decorators import login_required, user_passes_test
from .models import Staff,Student, Question, StaffAssignment, Submission, TestCase,ExamSession, MCQSet, MCQQuestion, MCQSubmission
from .forms import StaffForm, StudentForm, QuestionForm, StaffAssignmentForm, TestCaseForm
from django.contrib import messages
import json
import requests
import base64  
from django.http import JsonResponse
from django.views.decorators.csrf import csrf_exempt
from django.contrib.auth.decorators import login_required
from django.db.models import Q, Max, Sum
import re
import random
from django.utils import timezone
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from django.http import HttpResponse
from django.db.models import Q
import json as _json  # add this import at top of views.py if not present
import csv
from io import TextIOWrapper
from django.contrib import messages

# --- RapidAPI + OneCompiler Configuration ---
RAPIDAPI_HOST = 'onecompiler-apis.p.rapidapi.com'
RAPIDAPI_KEY = '1fa3c2a984mshf1d9558655e53b3p142c12jsne5f41aa091b3' 
ONECOMPILER_API_URL = f'https://{RAPIDAPI_HOST}/api/v1/run'

# Map frontend language names to OneCompiler language IDs
LANGUAGE_MAP = {
    'c': 'c',
    'python': 'python',
    'java': 'java'
}
def normalize(text):
    return ' '.join(text.strip().split())
def grade_submission(submission, language_id):
    """
    Run all test cases for this submission via OneCompiler API.
    Score = round( passed_cases / total_cases * question.max_marks )
    Returns: (status, score, total_cases, passed_cases, detailed_results)
    """
    question       = submission.question
    all_test_cases = TestCase.objects.filter(question=question)
    total_cases    = all_test_cases.count()
    passed_cases   = 0
    detailed_results = []

    if not total_cases:
        submission.status = "No Test Cases"
        submission.save()
        return submission.status, 0, 0, 0, []

    headers = {
        'Content-Type':    'application/json',
        'x-rapidapi-host': RAPIDAPI_HOST,
        'x-rapidapi-key':  RAPIDAPI_KEY,
    }
    filenames = {'java': 'Main.java', 'c': 'main.c', 'python': 'index.py'}
    filename  = filenames.get(language_id, 'script.txt')

    # marks each test case is worth (for display only)
    marks_each = round(question.max_marks / total_cases, 1)

    for index, tc in enumerate(all_test_cases):
        payload = {
            "language": language_id,
            "stdin":    tc.input_data,
            "files":    [{"name": filename, "content": submission.code}]
        }

        try:
            response   = requests.post(ONECOMPILER_API_URL, headers=headers,
                                        json=payload, timeout=12)
            api_result = response.json()

            raw_stdout    = api_result.get('stdout', '')
            actual_output = safe_decode(raw_stdout)
            actual_stderr = safe_decode(api_result.get('stderr', ''))

            if api_result.get('exception') or actual_stderr:
                test_case_status = "Runtime Error"
                display_output   = actual_stderr or api_result.get('exception')
            else:
                clean_actual   = actual_output.strip().lower()
                clean_expected = tc.expected_output.strip().lower()

                if clean_expected in clean_actual:
                    passed_cases    += 1
                    test_case_status = "Passed"
                else:
                    test_case_status = "Failed"

                display_output = actual_output.strip()

        except Exception as e:
            test_case_status = "Error"
            display_output   = str(e)

        detailed_results.append({
            'case_num':   index + 1,
            'status':     test_case_status,
            'is_sample':  tc.is_sample,
            'expected':   tc.expected_output.strip(),
            'actual':     display_output,
            'marks_each': marks_each,   # e.g. 5.0 when 10 cases on 50-mark question
        })

    # ── Calculate score proportionally ──────────────────────
    # 5 passed / 10 total * 50 max_marks = 25
    score = round((passed_cases / total_cases) * question.max_marks) if total_cases > 0 else 0

    # ── Status ──────────────────────────────────────────────
    if passed_cases == total_cases:
        submission.status = "Passed"           # full marks
    elif passed_cases > 0:
        submission.status = "Partially Passed" # partial marks
    else:
        submission.status = "Failed"           # 0 — pass mark may apply later

    submission.score = score
    submission.save()

    return submission.status, score, total_cases, passed_cases, detailed_results
from django.core.mail import send_mail
from django.conf import settings

def send_welcome_email(user_email, username, password, role, name):
    subject = f"Welcome to Unicode Hub - Your {role} Credentials"
    
    message = f"""
    Hello {name},

    Your account has been created on Unicode Hub as a {role}.
    You can log in using the following credentials:

    Username: {username}
    Password: {password}

    Login Link: http://your-website-url.com/login/

    Please change your password after your first login for security.

    Regards,
    Administration Team
    """
    
    send_mail(
        subject,
        message,
        settings.EMAIL_HOST_USER,
        [user_email],
        fail_silently=False,
    )


@login_required
def export_results_excel(request, category):
    if not hasattr(request.user, 'staff'): 
        return redirect('staff_login')
    
    staff = request.user.staff
    assignments = staff.assignments.all()
    
    # 1. Filter Students based on staff assignments
    q_filter = Q()
    for a in assignments:
        q_filter |= Q(year=a.assigned_year, batch=a.assigned_batch, department=staff.department)
    students = Student.objects.filter(q_filter).distinct().order_by('reg_no')

    # 2. Setup Workbook
    wb = openpyxl.Workbook()
    ws = wb.active
    
    # Common Styles
    header_font = Font(color="FFFFFF", bold=True)
    center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    fill_blue = PatternFill(start_color="4F46E5", end_color="4F46E5", fill_type="solid")
    fill_grey = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")

    # 3. Category Specific Logic
    if category == 'lab':
        ws.title = "Lab Assessment Report"
        lab_qs = Question.objects.filter(staff=staff, category='LAB').order_by('id')
        
        # Headers
        ws.cell(row=1, column=1, value="Reg No").font = Font(bold=True)
        ws.cell(row=1, column=2, value="Student Name").font = Font(bold=True)
        col = 3
        for q in lab_qs:
            cell = ws.cell(row=1, column=col, value=q.title)
            cell.fill = fill_blue
            cell.font = header_font
            col += 1
            
        # Data
        row_idx = 2
        for student in students:
            ws.cell(row=row_idx, column=1, value=student.reg_no)
            ws.cell(row=row_idx, column=2, value=student.name)
            col = 3
            for q in lab_qs:
                sub = Submission.objects.filter(student=student, question=q).first()
                ws.cell(row=row_idx, column=col, value=sub.score if sub else 0)
                col += 1
            row_idx += 1

    elif category in ['sem', 'mod']:
        cat_upper = category.upper()
        ws.title = f"{cat_upper} Exam Report"
        
        # Headers
        headers = ["Reg No", "Student Name", "Question 1", "Score 1", "Question 2", "Score 2", "Total", "Status"]
        for i, h in enumerate(headers):
            cell = ws.cell(row=1, column=i+1, value=h)
            cell.fill = fill_blue
            cell.font = header_font

        # Data
        row_idx = 2
        for student in students:
            ws.cell(row=row_idx, column=1, value=student.reg_no)
            ws.cell(row=row_idx, column=2, value=student.name)
            
            session = ExamSession.objects.filter(student=student, category=cat_upper).first()
            if session:
                qs = list(session.questions.all())
                # Q1
                if len(qs) >= 1:
                    sub1 = Submission.objects.filter(student=student, question=qs[0]).first()
                    ws.cell(row=row_idx, column=3, value=qs[0].title)
                    ws.cell(row=row_idx, column=4, value=sub1.score if sub1 else 0)
                # Q2
                if len(qs) >= 2:
                    sub2 = Submission.objects.filter(student=student, question=qs[1]).first()
                    ws.cell(row=row_idx, column=5, value=qs[1].title)
                    ws.cell(row=row_idx, column=6, value=sub2.score if sub2 else 0)
                
                total = (Submission.objects.filter(student=student, question__in=qs).aggregate(Sum('score'))['score__sum'] or 0)
                ws.cell(row=row_idx, column=7, value=total)
                
                status = "Completed" if session.is_completed else "In Progress"
                if session.malpractice_detected: status = "MALPRACTICE"
                ws.cell(row=row_idx, column=8, value=status)
            row_idx += 1

    # Final Adjustment
    for col in ws.columns:
        max_length = 0
        column = col[0].column_letter
        for cell in col:
            try: max_length = max(max_length, len(str(cell.value)))
            except: pass
        ws.column_dimensions[column].width = max_length + 2

    response = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    response['Content-Disposition'] = f'attachment; filename={category}_report.xlsx'
    wb.save(response)
    return response

# --- CORE AUTH VIEWS (Admin/Staff/Student Login/Logout) ---

def is_admin(user):
    return user.is_superuser

def admin_login(request):
    if request.method == "POST":
        form = AdminLoginForm(request.POST)
        if form.is_valid():
            user = authenticate(request, username=form.cleaned_data['username'], password=form.cleaned_data['password'])
            if user is not None and user.is_superuser:
                login(request, user)
                return redirect('admin_dashboard')
            else:
                error = "Invalid credentials"
                return render(request, 'admin_login.html', {'form': form, 'error': error})
    else:
        form = AdminLoginForm()
    return render(request, 'admin_login.html', {'form': form})

def admin_logout(request):
    logout(request)
    return redirect('login')

def staff_login(request):
    if request.method == "POST":
        form = AdminLoginForm(request.POST) 
        if form.is_valid():
            user = authenticate(request, username=form.cleaned_data['username'], password=form.cleaned_data['password'])
            if user is not None and hasattr(user, 'staff'):
                login(request, user)
                return redirect('staff_dashboard')
            else:
                error = "Invalid Staff credentials or account does not exist."
                return render(request, 'staff_login.html', {'form': form, 'error': error})
    else:
        form = AdminLoginForm()
    return render(request, 'staff_login.html', {'form': form})

def student_login(request):
    if request.method == "POST":
        form = AdminLoginForm(request.POST)
        if form.is_valid():
            user = authenticate(request, username=form.cleaned_data['username'], password=form.cleaned_data['password'])
            if user is not None and hasattr(user, 'student'):
                login(request, user)
                return redirect('student_dashboard')
            else:
                error = "Invalid Student credentials. Use your Reg No as username."
                return render(request, 'student_login.html', {'form': form, 'error': error})
    else:
        form = AdminLoginForm()
    return render(request, 'student_login.html', {'form': form})


# --- ADMIN CRUD VIEWS ---
@login_required
@user_passes_test(is_admin)
def admin_dashboard(request):
    # Just the landing page with counts
    staff_count = Staff.objects.count()
    student_count = Student.objects.count()
    return render(request, 'admin_dashboard.html', {'staff_count': staff_count, 'student_count': student_count})
# views.py
@login_required
@user_passes_test(is_admin)
def staff_list(request):
    # Start with all staff and prefetch assignments to avoid N+1 queries
    staff_members = Staff.objects.all().prefetch_related('assignments').distinct()

    # Get filter values
    dept = request.GET.get('dept')
    year = request.GET.get('year')
    section = request.GET.get('section')
    query = request.GET.get('q')

    # Apply Filters
    if dept:
        staff_members = staff_members.filter(department=dept)
    if year:
        staff_members = staff_members.filter(assignments__assigned_year=year)
    if section:
        staff_members = staff_members.filter(assignments__assigned_section__icontains=section)
    if query:
        staff_members = staff_members.filter(
            Q(full_name__icontains=query) | 
            Q(user__username__icontains=query)
        )

    from .models import DEPARTMENT_CHOICES, YEAR_CHOICES

    context = {
        'staff_list': staff_members,
        'departments': DEPARTMENT_CHOICES,
        'years': YEAR_CHOICES,
        'selected_dept': dept,
        'selected_year': year,
        'selected_section': section,
        'search_query': query,
    }
    return render(request, 'staff_list.html', context)

from django.db.models import Q

@login_required
@user_passes_test(is_admin)
def student_list(request):
    # Get all students initially
    students = Student.objects.all().order_by('reg_no')

    # Get filter values from URL
    dept = request.GET.get('dept')
    year = request.GET.get('year')
    sec = request.GET.get('sec')
    query = request.GET.get('q')

    # Apply filters if they exist
    if dept:
        students = students.filter(department=dept)
    if year:
        students = students.filter(year=year)
    if sec:
        students = students.filter(section=sec)
    if query:
        students = students.filter(
            Q(name__icontains=query) | Q(reg_no__icontains=query)
        )

    # Pass choices to template for the dropdowns
    from .models import DEPARTMENT_CHOICES, YEAR_CHOICES

    context = {
        'student_list': students,
        'departments': DEPARTMENT_CHOICES,
        'years': YEAR_CHOICES,
    }
    return render(request, 'student_list.html', context)


@login_required
@user_passes_test(is_admin)
def add_staff(request):
    if request.method == "POST":
        form = StaffForm(request.POST)
        if form.is_valid():
            # Extract raw data to send in email
            email = form.cleaned_data.get('email')
            username = form.cleaned_data.get('username')
            password = form.cleaned_data.get('password') # The raw password
            first_name = form.cleaned_data.get('first_name')
            
            # Save the staff member
            staff = form.save() 
            
            # Send the email
            try:
                send_welcome_email(email, username, password, "Staff", first_name)
                messages.success(request, f"Staff created and credentials sent to {email}")
            except Exception as e:
                messages.error(request, f"Staff created but email failed: {str(e)}")
                
            return redirect('admin_dashboard')
    else:
        form = StaffForm()
    return render(request, 'add_staff.html', {'form': form})

@login_required
@user_passes_test(is_admin)
def delete_staff(request, staff_id):
    staff_instance = get_object_or_404(Staff, id=staff_id)
    staff_instance.user.delete()
    staff_instance.delete()
    return redirect('admin_dashboard')

@login_required
@user_passes_test(is_admin)
def edit_staff(request, staff_id):
    staff_instance = get_object_or_404(Staff, id=staff_id)
    if request.method == "POST":
        form = StaffForm(request.POST, instance=staff_instance)
        if form.is_valid():
            form.save()
            return redirect('admin_dashboard')
    else:
        form = StaffForm(instance=staff_instance)
        form.fields['username'].initial = staff_instance.user.username
    return render(request, 'edit_staff.html', {'form': form})

# views.py

@login_required
@user_passes_test(is_admin)
def add_student(request):
    if request.method == "POST":
        form = StudentForm(request.POST)
        if form.is_valid():
            # Extract raw data
            email = form.cleaned_data.get('email')
            username = form.cleaned_data.get('reg_no') # Usually reg_no is username
            password = form.cleaned_data.get('password')
            name = form.cleaned_data.get('name')
            
            # Save the student
            form.save()
            
            # Send the email
            try:
                send_welcome_email(email, username, password, "Student", name)
                messages.success(request, f"Student created and credentials sent to {email}")
            except Exception as e:
                messages.error(request, f"Student created but email failed: {str(e)}")

            return redirect('admin_dashboard')
    else:
        form = StudentForm()
    return render(request, 'add_student.html', {'form': form})

@login_required
@user_passes_test(is_admin)
def delete_student(request, student_id):
    student = get_object_or_404(Student, id=student_id)
    student.user.delete()
    return redirect('admin_dashboard')

@login_required
@user_passes_test(is_admin)
def edit_student(request, student_id):
    student_instance = get_object_or_404(Student, id=student_id)
    if request.method == "POST":
        form = StudentForm(request.POST, instance=student_instance)
        if form.is_valid():
            form.save()
            return redirect('admin_dashboard')
    else:
        form = StudentForm(instance=student_instance)
    return render(request, 'edit_student.html', {'form': form})

@login_required
@user_passes_test(is_admin)
def manage_assignments(request, staff_id):
    staff_instance = get_object_or_404(Staff, id=staff_id)
    assignments = StaffAssignment.objects.filter(staff=staff_instance)
    
    if request.method == "POST":
        form = StaffAssignmentForm(request.POST)
        if form.is_valid():
            assignment = form.save(commit=False)
            assignment.staff = staff_instance
            try:
                assignment.save()
                messages.success(request, "Assignment added successfully.")
            except:
                messages.error(request, "Assignment already exists for this Staff member.")
            return redirect('manage_assignments', staff_id=staff_id)
    else:
        form = StaffAssignmentForm()
        
    return render(request, 'manage_assignments.html', {'staff': staff_instance, 'assignments': assignments, 'form': form})

@login_required
@user_passes_test(is_admin)
def delete_assignment(request, assignment_id):
    assignment = get_object_or_404(StaffAssignment, id=assignment_id)
    staff_id = assignment.staff.id
    assignment.delete()
    messages.success(request, "Assignment removed.")
    return redirect('manage_assignments', staff_id=staff_id)


# --- STAFF QUESTION CRUD VIEWS ---

@login_required
def add_question(request):
    if not hasattr(request.user, 'staff'):
        return redirect('staff_login')

    if request.method == "POST":

        form = QuestionForm(request.POST)   # ✅ MUST FIRST
        csv_file = request.FILES.get('csv_file')

        # 🔥 CSV MODE
        if csv_file:

            if not form.is_valid():
                print("FORM ERROR ❌", form.errors)
                messages.error(request, "Fill all required fields (Year/Batch/Section)")
                return redirect('add_question')

            file = TextIOWrapper(csv_file.file, encoding='utf-8')
            reader = csv.DictReader(file)

            added = 0
            skipped = 0

            for row in reader:
                print("ROW:", row)
                title = row.get('Challenge Title', '').strip()
                desc = row.get('Problem Statement(Markdown Supported)', '').strip()
                diff = row.get('Difficulty Complexity(EASY / MEDIUM / HARD)', '').strip()
                
                if not title:
                    skipped += 1
                    continue

                if Question.objects.filter(title=title).exists():
                    skipped += 1
                    continue

                if not diff:
                    skipped += 1
                    continue

                diff = diff.strip().upper()

                if diff not in ['EASY', 'MEDIUM', 'HARD']:
                    skipped += 1
                    continue

                Question.objects.create(
                    category=form.cleaned_data['category'],
                    max_marks=form.cleaned_data['max_marks'],
                    target_year=form.cleaned_data['target_year'],
                    target_batch=form.cleaned_data['target_batch'],
                    target_section=form.cleaned_data['target_section'],
                    required_language=form.cleaned_data['required_language'],

                    title=title,
                    description=desc,
                    difficulty=diff,
                    staff=request.user.staff
                )

                added += 1

            print("ADDED:", added)
            messages.success(request, f"{added} questions added, {skipped} skipped 🚀")
            return redirect('question_bank')

        # 🔥 NORMAL FORM MODE
        else:
            if form.is_valid():
                question = form.save(commit=False)
                question.staff = request.user.staff
                question.save()
                return redirect('question_bank')

    else:
        form = QuestionForm()

    return render(request, 'add_question.html', {'form': form})

def download_sample_csv(request):
    import csv
    from django.http import HttpResponse

    response = HttpResponse(content_type='text/csv')
    response['Content-Disposition'] = 'attachment; filename="sample_questions.csv"'

    writer = csv.writer(response)
    writer.writerow([
        'Challenge Title',
        'Problem Statement(Markdown Supported)',
        'Difficulty Complexity(EASY / MEDIUM / HARD)'
    ])

    writer.writerow([
        'Sum of Two Numbers',
        'Write a program to add two numbers.',
        'EASY'
    ])

    writer.writerow([
        'Palindrome Check',
        'Check whether a string is palindrome.',
        'MEDIUM'
    ])

    return response

@login_required
def edit_question(request, q_id):
    question = get_object_or_404(Question, id=q_id, staff=request.user.staff)
    if request.method == "POST":
        form = QuestionForm(request.POST, instance=question)
        if form.is_valid():
            form.save()
            return redirect('staff_dashboard')
    else:
        form = QuestionForm(instance=question)
    return render(request, 'edit_question.html', {'form': form})

@login_required
def delete_question(request, q_id):
    question = get_object_or_404(Question, id=q_id, staff=request.user.staff)
    question.delete()
    return redirect('staff_dashboard')

@login_required
@user_passes_test(lambda u: hasattr(u, 'staff'))

def manage_test_cases(request, q_id):
    question = get_object_or_404(Question, id=q_id, staff=request.user.staff)
    test_cases = TestCase.objects.filter(question=question)

    if request.method == "POST":

        # 🔥 1. CHECK CSV FIRST (PRIORITY)
        if request.FILES.get('testcase_csv'):
            csv_file = request.FILES['testcase_csv']

            if not csv_file.name.endswith('.csv'):
                messages.error(request, "Only CSV files are allowed.")
                return redirect('manage_test_cases', q_id=q_id)

            decoded = csv_file.read().decode('utf-8').splitlines()
            reader = csv.DictReader(decoded)

            testcases = []

            for i, row in enumerate(reader):
                input_data = row.get('input')
                output_data = row.get('expected_output')

                if not input_data or not output_data:
                    continue  # skip empty rows

                # 🔥 Handle multi-line input
                input_data = input_data.replace("\\n", "\n")

                # 🔥 First 2 = sample (if no column)
                is_sample = row.get('is_sample')
                if is_sample is not None:
                    is_sample = is_sample.upper() == "TRUE"
                else:
                    is_sample = True if i < 2 else False

                testcases.append(TestCase(
                    question=question,
                    input_data=input_data,
                    expected_output=output_data,
                    is_sample=is_sample
                ))

            TestCase.objects.bulk_create(testcases)

            messages.success(request, "CSV uploaded successfully!")
            return redirect('manage_test_cases', q_id=q_id)

        # 🔥 2. MANUAL ENTRY (DEFAULT)
        form = TestCaseForm(request.POST)
        if form.is_valid():
            test_case = form.save(commit=False)
            test_case.question = question
            test_case.save()

            messages.success(request, "Testcase added!")
            return redirect('manage_test_cases', q_id=q_id)

    else:
        form = TestCaseForm()

    return render(request, 'manage_test_cases.html', {
        'question': question,
        'test_cases': test_cases,
        'form': form
    })

def download_testcase_csv(request):
    response = HttpResponse(content_type='text/csv')
    response['Content-Disposition'] = 'attachment; filename="testcase_sample.csv"'

    writer = csv.writer(response)

    # Header
    writer.writerow(['input', 'expected_output', 'is_sample'])

    # Sample rows
    writer.writerow(['1\\n2', '3', 'TRUE'])
    writer.writerow(['5\\n6', '11', 'TRUE'])
    writer.writerow(['10\\n20', '30', 'FALSE'])

    return response

@login_required
@user_passes_test(lambda u: hasattr(u, 'staff'))
def delete_test_case(request, tc_id):
    test_case = get_object_or_404(TestCase, id=tc_id, question__staff=request.user.staff)
    q_id = test_case.question.id
    test_case.delete()
    return redirect('manage_test_cases', q_id=q_id)


# --- STAFF/STUDENT DASHBOARDS ---

@login_required
def staff_dashboard(request):
    if not hasattr(request.user, 'staff'):
        return redirect('staff_login')
    
    staff = request.user.staff
    assignments = staff.assignments.all()
    mcq_count = MCQSet.objects.filter(staff=staff).count()
    total_qs = Question.objects.filter(staff=staff).count()
    
    # Stats for Success Rate
    total_passed = Submission.objects.filter(question__staff=staff, status='Passed').count()

    # Class Cards Logic

    assigned_students = Student.objects.none()

    for a in assignments:
        assigned_students |= Student.objects.filter(
            year__iexact=str(a.assigned_year).strip(),
            batch__iexact=str(a.assigned_batch).strip(),
            section__iexact=str(a.assigned_section).strip(),
            department=staff.department
        )

    assigned_students = assigned_students.distinct()
        
    #print("Assignments:", list(assignments.values()))
    #print("Students:", list(Student.objects.all().values('year','batch','section','department')))

    grouped_students = {}
    for s in assigned_students:
        key = (s.year, s.batch, s.section)
        if key not in grouped_students: 
            grouped_students[key] = []
        grouped_students[key].append(s)

    # Chart Data (Top 5 for visual impact)
    questions = Question.objects.filter(staff=staff)
    submission_summary = []
    for q in questions:
        subs = Submission.objects.filter(question=q)
        submission_summary.append({
            'question': q,
            'total_submissions': subs.count(),
            'passed_count': subs.filter(status='Passed').count()
        })
    submission_summary = sorted(submission_summary, key=lambda x: x['total_submissions'], reverse=True)[:5]

    
    return render(request, 'staff_dashboard.html', {
        'staff': staff,
        'mcq_count': mcq_count,
        'grouped_students': grouped_students,
        'assignments': assignments,
        'total_qs': total_qs,
        'total_passed': total_passed,
        'submission_summary': submission_summary,

        
    })
    


@login_required
def question_bank(request):
    if not hasattr(request.user, 'staff'):
        return redirect('staff_login')
    
    staff = request.user.staff
    questions = Question.objects.filter(staff=staff)

    # Capture Filters
    f_cat = request.GET.get('cat')
    f_year = request.GET.get('year')
    f_sec = request.GET.get('sec')

    if f_cat: questions = questions.filter(category=f_cat)
    if f_year: questions = questions.filter(target_year=f_year)
    if f_sec: questions = questions.filter(target_section__icontains=f_sec)

    # Build Table Data
    submission_summary = []
    for q in questions.order_by('-created_at'):
        subs = Submission.objects.filter(question=q)
        submission_summary.append({
            'question': q,
            'total_submissions': subs.count(),
            'passed_count': subs.filter(status='Passed').count()
        })

    return render(request, 'question_bank.html', {
        'submission_summary': submission_summary,
        'filters': {'cat': f_cat, 'year': f_year, 'sec': f_sec}
    })
import random
from django.utils import timezone
from datetime import timedelta
from django.shortcuts import render, redirect
from django.contrib.auth.decorators import login_required
from .models import Question, Submission, ExamSession, Student

@login_required
def student_dashboard(request):
    if not hasattr(request.user, 'student'):
        return redirect('student_login')
    
    student = request.user.student
    now = timezone.now()
    
    # 1. Year Cleaning for MCQ logic
    try:
        numeric_year_str = re.sub("[^0-9]", "", str(student.year))
        actual_year = int(numeric_year_str) if numeric_year_str else 0
    except:
        actual_year = 0

    # --- 2. LAB QUESTIONS LOGIC ---
    lab_qs = Question.objects.filter(
        category='LAB', 
        target_year=student.year,
        target_batch=student.batch,
        target_section=student.section
    )
    for q in lab_qs:
        sub = Submission.objects.filter(student=student, question=q).first()
        q.my_score = sub.score if sub else "N/A"
        q.my_status = sub.status if sub else "Not Attempted"
    
    # --- 3. SEMESTER EXAM LOGIC ---
    sem_session = ExamSession.objects.filter(student=student, category='SEM').first()
    
    # Create or Populate Session if questions are available
    if not sem_session or sem_session.questions.count() == 0:
        avail_sem = list(Question.objects.filter(
            category='SEM', 
            target_year=student.year, 
            target_batch=student.batch,
            target_section=student.section
        ))
        
        if avail_sem:
            if not sem_session:
                sem_session = ExamSession.objects.create(
                    student=student,
                    category='SEM',
                    end_time=now + timedelta(minutes=60),
                    is_completed=False
                )
            # Pick up to 2 random questions
            sample_size = min(len(avail_sem), 2)
            sem_session.questions.set(random.sample(avail_sem, sample_size))

    # Auto-Expire Session
    if sem_session and not sem_session.is_completed:
        if now > sem_session.end_time:
            sem_session.is_completed = True
            sem_session.save()

    # Prepare SEM Question Data for Template
    sem_questions_data = []
    if sem_session:
        for q in sem_session.questions.all():
            sub = Submission.objects.filter(student=student, question=q).first()
            q.my_score = sub.score if sub else 0
            q.is_completed = sub is not None and sub.status in ['Passed', 'Failed', 'Partially Passed']
            sem_questions_data.append(q)

    # --- 4. MODEL EXAM LOGIC ---
    mod_session = ExamSession.objects.filter(student=student, category='MOD').first()
    
    if not mod_session or mod_session.questions.count() == 0:
        avail_mod = list(Question.objects.filter(
            category='MOD', 
            target_year=student.year, 
            target_batch=student.batch,
            target_section=student.section
        ))
        
        if avail_mod:
            if not mod_session:
                mod_session = ExamSession.objects.create(
                    student=student,
                    category='MOD',
                    end_time=now + timedelta(minutes=90),
                    is_completed=False
                )
            sample_size = min(len(avail_mod), 2)
            mod_session.questions.set(random.sample(avail_mod, sample_size))

    if mod_session and not mod_session.is_completed:
        if now > mod_session.end_time:
            mod_session.is_completed = True
            mod_session.save()

    # Prepare MOD Question Data for Template
    mod_questions_data = []
    if mod_session:
        for q in mod_session.questions.all():
            sub = Submission.objects.filter(student=student, question=q).first()
            q.my_score = sub.score if sub else 0
            q.is_completed = sub is not None and sub.status in ['Passed', 'Failed', 'Partially Passed']
            mod_questions_data.append(q)

    # --- 5. MCQ LOGIC ---
    batch_str = str(student.batch).strip()
    section_str = str(student.section).strip()
    
    available_mcqs = MCQSet.objects.filter(
        target_year=actual_year,
        target_batch=batch_str,
        target_section=section_str
    ).prefetch_related('questions')

    for mcq in available_mcqs:
        sub = MCQSubmission.objects.filter(student=student, mcq_set=mcq).first()
        mcq.is_completed = sub is not None
        mcq.my_score = sub.score if sub else None

    # --- 6. RENDER ---
    return render(request, 'student_dashboard.html', {
        'student': student,
        'lab_questions': lab_qs,
        'sem_questions': sem_questions_data,
        'mod_questions': mod_questions_data,
        'available_mcqs': available_mcqs,
        'sem_session': sem_session,
        'mod_session': mod_session,
    })
@login_required
@csrf_exempt
def execute_code(request):
    if not hasattr(request.user, 'student'):
        return JsonResponse({'error': 'Unauthorized'}, status=401)

    if request.method != 'POST':
        return JsonResponse({'error': 'Invalid request'}, status=405)

    try:
        data = json.loads(request.body)
        code = data.get('code', '')
        language = data.get('language', 'python')
        input_data = data.get('input_data', '')
    except Exception as e:
        return JsonResponse({'error': f'Invalid JSON: {e}'}, status=400)

    lang_id = LANGUAGE_MAP.get(language.lower())
    if not lang_id:
        return JsonResponse({'error': 'Unsupported language'}, status=400)

    filename = "index.py"
    if language == "c":
        filename = "main.c"
    elif language == "java":
        filename = "Main.java"

    payload = {
        "language": lang_id,
        "stdin": input_data,
        "files": [{"name": filename, "content": code}]
    }

    headers = {
        "Content-Type": "application/json",
        "x-rapidapi-host": RAPIDAPI_HOST,
        "x-rapidapi-key": RAPIDAPI_KEY
    }

    try:
        response = requests.post(
            ONECOMPILER_API_URL,
            json=payload,
            headers=headers,
            timeout=15  # ✅ VERY IMPORTANT
        )

        if response.status_code != 200:
            return JsonResponse({
                "error": f"Compiler API HTTP {response.status_code}",
                "raw": response.text[:500]
            }, status=500)

        result = response.json()

        def safe_decode(value):
            if isinstance(value, str) and re.fullmatch(r'[A-Za-z0-9+/=]+', value):
                try:
                    return base64.b64decode(value).decode("utf-8", errors="ignore")
                except Exception:
                    return value
            return value

        stdout = safe_decode(result.get("stdout", ""))
        stderr = safe_decode(result.get("stderr", ""))

        if stderr or result.get("exception"):
            return JsonResponse({
                "output": stderr or result.get("exception"),
                "status": "Runtime Error"
            })

        return JsonResponse({
            "output": stdout.strip() if stdout else "No Output",
            "status": "Success"
        })

    except requests.exceptions.Timeout:
        return JsonResponse({"error": "Compiler timeout"}, status=504)

    except Exception as e:
        return JsonResponse({
            "error": "Compiler service failed",
            "details": str(e)
        }, status=500)


@login_required
@csrf_exempt
def execute_assignment_sample(request, q_id):
    if not hasattr(request.user, 'student'):
        return JsonResponse({'error': 'Unauthorized'}, status=401)
    
    question = get_object_or_404(Question, id=q_id)
    sample_case = TestCase.objects.filter(question=question, is_sample=True).first()

    if request.method != 'POST':
        return JsonResponse({'error': 'Invalid request method'}, status=405)

    try:
        data = json.loads(request.body)
        code = data.get('code', '')
        language = data.get('language', 'python')
    except json.JSONDecodeError:
        return JsonResponse({'error': 'Invalid JSON'}, status=400)

    # 1. ENFORCE LANGUAGE MATCH
    if language != question.required_language:
         return JsonResponse({'error': f"Language Mismatch: Must use {question.required_language}."}, status=400)


    input_data = sample_case.input_data if sample_case else ""
    expected_output = sample_case.expected_output.strip() if sample_case else ""
    
    lang_id = LANGUAGE_MAP.get(language.lower())
    if not lang_id:
        return JsonResponse({'error': 'Unsupported language'}, status=400)

    # Determine filename
    filename = "Main.java" if language == 'java' else ("main.c" if language == 'c' else "index.py")

    payload = {
        "language": lang_id,
        "stdin": input_data,
        "files": [{"name": filename, "content": code}]
    }

    headers = {
        "Content-Type": "application/json",
        "x-rapidapi-host": RAPIDAPI_HOST,
        "x-rapidapi-key": RAPIDAPI_KEY
    }

    try:
        response = requests.post(ONECOMPILER_API_URL, json=payload, headers=headers)
        response.raise_for_status()
        result = response.json()

        stdout = base64.b64decode(result.get("stdout", "")).decode("utf-8", errors="ignore").strip()
        stderr = base64.b64decode(result.get("stderr", "")).decode("utf-8", errors="ignore").strip()

        is_error = bool(stderr or result.get("exception") or result.get('status', {}).get('id', 0) > 3)
        
        is_correct = False
        if sample_case and not is_error:
            is_correct = (stdout == expected_output)

        return JsonResponse({
            "output": stdout if not is_error else stderr,
            "status": "Error" if is_error else "Success",
            "is_correct": is_correct,
            "expected": expected_output
        })

    except Exception:
        return JsonResponse({'error': "Compiler service failed"}, status=500)


from django.contrib import messages
from django.shortcuts import render, redirect, get_object_or_404
# Assuming imports for models, forms, and decorators are present

# --- In views.py ---

@login_required
def assignment_detail(request, q_id):
    question = get_object_or_404(Question, id=q_id)
    
    # FIX: Ensure we get the Student object, not Staff
    student = request.user.student
    if not student:
        messages.error(request, "You must be logged in as a student to attempt this.")
        return redirect('student_login')
    
    # 1. Security Check
    if not (question.target_year == student.year and question.target_batch == student.batch):
        messages.error(request, "This assignment is not meant for your class.")
        return redirect('student_dashboard')
    
    latest_submission = Submission.objects.filter(student=student, question=question).first()
    
    if request.method == "POST":
        language_submitted = request.POST.get('language')
        code = request.POST.get('code', '').strip()
        
        # --- NEW: Read time remaining from POST data ---
        # This assumes your assignment_detail.html form has an input named 'time_remaining'
        time_remaining = request.POST.get('time_remaining', 0) # Default to 0 if not sent/timed
        try:
            time_remaining = int(time_remaining)
        except ValueError:
            time_remaining = 0 # Default to 0 if conversion fails
        # -------------------------------------------------
        
        # 2. Validation: Language Check
        if language_submitted != question.required_language:
            messages.error(request, f"Error: Must use {question.get_required_language_display()}.")
            return redirect('assignment_detail', q_id=q_id)

        # 3. Update or Create submission record
        submission, created = Submission.objects.update_or_create(
            student=student,
            question=question,
            defaults={
                'code': code,
                'status': 'Processing', 
                'score': 0,
                'time_remaining_seconds': time_remaining # <--- SAVE IT HERE
            }
        )
        
        # 5. Call the Smart Grading function
        language_id = LANGUAGE_MAP.get(language_submitted)
        status, score, total, passed, detailed_results = grade_submission(submission, language_id)
        
        return render(request, 'assignment_detail.html', {
            'question': question,
            'sample_cases': TestCase.objects.filter(question=question, is_sample=True),
            'latest_submission': submission,
            'message': f"Grading complete! Score: {score}/{question.max_marks}.",
            'detailed_results': detailed_results 
        })
        
    # GET Request
    sample_cases = TestCase.objects.filter(question=question, is_sample=True)
    return render(request, 'assignment_detail.html', {
        'question': question,
        'sample_cases': sample_cases,
        'latest_submission': latest_submission,
    })
@login_required
def debug_grade_assignment(request, q_id):
    if request.method != 'POST':
        return JsonResponse({'error': 'Invalid method'}, status=405)

    try:
        # 1. Parse Input
        data = json.loads(request.body)
        student_code = data.get('code', '')
        manual_stdin = data.get('stdin', '')
        
        question = get_object_or_404(Question, id=q_id)
        
        # 2. Setup Compiler Config
        lang_id = LANGUAGE_MAP.get(question.required_language.lower(), 'python')
        filenames = {'java': 'Main.java', 'c': 'main.c', 'python': 'index.py'}
        filename = filenames.get(lang_id, 'script.py')
        
        all_test_cases = TestCase.objects.filter(question=question).order_by('id')
        detailed_results = []
        passed_count = 0
        total_cases = all_test_cases.count()

        headers = {
            'Content-Type': 'application/json',
            'x-rapidapi-host': RAPIDAPI_HOST,
            'x-rapidapi-key': RAPIDAPI_KEY 
        }

        # 3. Execute Test Cases One by One
        for index, tc in enumerate(all_test_cases):
            # Use Manual Input only for the first case if provided
            current_stdin = manual_stdin if (manual_stdin and index == 0) else tc.input_data
            
            payload = {
                "language": lang_id,
                "stdin": current_stdin,
                "files": [{"name": filename, "content": student_code}]
            }

            # Call API
            resp = requests.post(ONECOMPILER_API_URL, headers=headers, json=payload, timeout=12)
            result = resp.json()
            
            # Decode Outputs
            raw_stdout = safe_decode(result.get('stdout', ''))
            raw_stderr = safe_decode(result.get('stderr', ''))
            
            # 4. Smart Matching Logic
            status = "Failed"
            actual_display = raw_stdout
            
            if result.get('exception') or raw_stderr:
                status = "Runtime Error"
                actual_display = raw_stderr or result.get('exception')
            else:
                # Clean both for "Pakka" matching
                # .lower() makes 'Odd' match 'odd'
                # .strip() removes hidden newlines
                clean_actual = raw_stdout.strip().lower()
                clean_expected = tc.expected_output.strip().lower()

                # Check if expected answer exists inside the student's output
                if clean_expected in clean_actual:
                    status = "Passed"
                    passed_count += 1
            
            detailed_results.append({
                'case_num': index + 1,
                'status': status,
                'is_sample': tc.is_sample,
                'expected': tc.expected_output.strip(),
                'actual': actual_display
            })

        # 5. Final Response
        return JsonResponse({
            'status': 'Passed' if passed_count == total_cases else 'Failed',
            'score': int((passed_count / total_cases) * question.max_marks) if total_cases > 0 else 0,
            'passed': passed_count,
            'total': total_cases,
            'results': detailed_results
        })

    except Exception as e:
        return JsonResponse({'error': str(e)}, status=500)
    
from django.shortcuts import render, redirect, get_object_or_404
from django.contrib.auth.decorators import login_required
from django.db.models import Q
from .models import Student, Question, Submission, ExamSession, MCQSubmission

@login_required
def staff_results_view(request):
    # 1. Security Check: Ensure user is Staff
    if not hasattr(request.user, 'staff'):
        return redirect('staff_login')
    
    staff = request.user.staff
    assignments = staff.assignments.all()
    
    # 2. Filter Students based on staff assignments (Year, Batch, Dept)
    q_filter = Q()
    for a in assignments:
        q_filter |= Q(
            year=a.assigned_year, 
            batch=a.assigned_batch, 
            section=a.assigned_section,
            department=staff.department
        )
    
    if not assignments:
        students = Student.objects.none()
    else:
        students = Student.objects.filter(q_filter).distinct().order_by('reg_no')

    # 3. Get Lab Questions created by this staff to build the table columns
    lab_qs = Question.objects.filter(staff=staff, category='LAB').order_by('id')
    
    results_data = []
    
    for student in students:
        # --- A. LAB SCORES ---
        lab_scores = []
        for q in lab_qs:
            sub = Submission.objects.filter(student=student, question=q).first()
            lab_scores.append(sub.score if sub else 0)
        
        # --- B. SEMESTER EXAM DATA ---
        sem_session = ExamSession.objects.filter(student=student, category='SEM').first()
        sem_q1_data = {'title': '-', 'score': 0}
        sem_q2_data = {'title': '-', 'score': 0}
        sem_total = 0
        
        if sem_session:
            # Get the questions assigned to this specific session
            questions = list(sem_session.questions.all())
            if len(questions) >= 1:
                sub1 = Submission.objects.filter(student=student, question=questions[0]).first()
                sem_q1_data = {'title': questions[0].title, 'score': sub1.score if sub1 else 0}
                sem_total += sem_q1_data['score']
            
            if len(questions) >= 2:
                sub2 = Submission.objects.filter(student=student, question=questions[1]).first()
                sem_q2_data = {'title': questions[1].title, 'score': sub2.score if sub2 else 0}
                sem_total += sem_q2_data['score']
        
        # --- C. MODEL EXAM DATA ---
        mod_session = ExamSession.objects.filter(student=student, category='MOD').first()
        mod_q1_data = {'title': '-', 'score': 0}
        mod_q2_data = {'title': '-', 'score': 0}
        mod_total = 0
        
        if mod_session:
            questions = list(mod_session.questions.all())
            if len(questions) >= 1:
                sub1 = Submission.objects.filter(student=student, question=questions[0]).first()
                mod_q1_data = {'title': questions[0].title, 'score': sub1.score if sub1 else 0}
                mod_total += mod_q1_data['score']
            
            if len(questions) >= 2:
                sub2 = Submission.objects.filter(student=student, question=questions[1]).first()
                mod_q2_data = {'title': questions[1].title, 'score': sub2.score if sub2 else 0}
                mod_total += mod_q2_data['score']

        # --- D. MCQ DATA ---
        mcq_results = []
        mcq_subs = MCQSubmission.objects.filter(student=student).select_related('mcq_set')
        for sub in mcq_subs:
            mcq_results.append({'title': sub.mcq_set.title, 'score': sub.score})
        
        # --- E. CONSOLIDATE DATA FOR THIS STUDENT ---
        results_data.append({
            'student': student,
            'lab_scores': lab_scores,
            'mcq_results': mcq_results,
            
            # Semester Fields
            'sem_q1': sem_q1_data,
            'sem_q2': sem_q2_data,
            'sem_total': sem_total,
            'sem_malpractice': sem_session.malpractice_detected if sem_session else False,
            'sem_completed': sem_session.is_completed if sem_session else False,
            'sem_session_id': sem_session.id if sem_session else None,
            
            # Model Fields
            'mod_q1': mod_q1_data,
            'mod_q2': mod_q2_data,
            'mod_total': mod_total,
            'mod_malpractice': mod_session.malpractice_detected if mod_session else False,
            'mod_completed': mod_session.is_completed if mod_session else False,
            'mod_session_id': mod_session.id if mod_session else None,
        })
    
    # 4. Render the template
    context = {
        'staff': staff,
        'lab_qs': lab_qs,
        'results_data': results_data,
    }
    return render(request, 'staff_results.html', context)

@login_required
def start_exam(request, category):
    student = request.user.student
    
    # 1. Check for existing active session
    session = ExamSession.objects.filter(student=student, category=category, is_completed=False).first()
    
    if not session:
        # 2. Get questions for this student's year/batch and specific category
        available_qs = list(Question.objects.filter(
            category=category, 
            target_year=student.year, 
            target_batch=student.batch
        ))
        
        if len(available_qs) < 2:
            messages.error(request, f"Insufficient questions in the {category} pool (Need 2).")
            return redirect('student_dashboard')

        # 3. Pick 2 random questions
        selected_qs = random.sample(available_qs, 2)
        
        # 4. Set Time Limit (SEM: 60 min, MOD: 90 min)
        minutes = 60 if category == 'SEM' else 90
        end_time = timezone.now() + timedelta(minutes=minutes)
        
        session = ExamSession.objects.create(
            student=student, 
            category=category, 
            end_time=end_time
        )
        session.questions.set(selected_qs)

    # 5. If time expired, close it
    if timezone.now() > session.end_time:
        session.is_completed = True
        session.save()
        messages.error(request, "Exam time expired.")
        return redirect('student_dashboard')

    return render(request, 'exam_interface.html', {
        'session': session,
        'questions': session.questions.all(), # This will only be the 2 random ones
        'category_full': "Semester Exam" if category == "SEM" else "Model Exam"
    })


@login_required
@csrf_exempt
def execute_exam_code(request):
    if request.method != 'POST':
        return JsonResponse({'error': 'Invalid method'}, status=405)

    try:
        data     = _json.loads(request.body)
        q_id     = data.get('q_id')
        code     = data.get('code', '')
        question = get_object_or_404(Question, id=q_id)
        student  = request.user.student

        session = ExamSession.objects.filter(student=student, questions=question).first()
        if not session or session.is_completed or timezone.now() > session.end_time:
            return JsonResponse({'error': 'Session expired or invalid'}, status=403)

        submission, _ = Submission.objects.update_or_create(
            student=student, question=question,
            defaults={'code': code, 'status': 'Processing'}
        )

        lang_id = LANGUAGE_MAP.get(question.required_language)
        status, score, total, passed, detailed_results = grade_submission(submission, lang_id)

        # Total test cases and marks-per-case for the UI header
        marks_each = round(question.max_marks / total, 1) if total > 0 else 0

        return JsonResponse({
            'result_list':  detailed_results,   # rich per-case rows
            'score':        score,               # e.g. 25
            'total_cases':  total,               # e.g. 10
            'passed_cases': passed,              # e.g. 5
            'marks_each':   marks_each,          # e.g. 5.0
            'max_marks':    question.max_marks,  # e.g. 50
            'status':       status,
        })

    except Exception as e:
        return JsonResponse({'error': str(e)}, status=500)

@login_required
def exam_interface(request, q_id):
    question = get_object_or_404(Question, id=q_id)
    student  = request.user.student

    session = ExamSession.objects.filter(student=student, questions=question).first()

    if not session:
        messages.error(request, "Invalid exam access.")
        return redirect('student_dashboard')
    if session.is_completed:
        messages.error(request, "This exam session has ended.")
        return redirect('student_dashboard')
    if timezone.now() > session.end_time:
        session.is_completed = True
        session.save()
        messages.error(request, "Exam time has expired.")
        return redirect('student_dashboard')
    if session.malpractice_detected:
        messages.error(request, "Access denied due to malpractice detection.")
        return redirect('student_dashboard')

    existing_submission = Submission.objects.filter(student=student, question=question).first()
    is_question_completed = bool(
        existing_submission and existing_submission.status in ['Passed', 'Failed', 'Partially Passed']
    )

    # ── Build per-question summary data in Python (safe for template) ──
    all_session_qs   = list(session.questions.all())
    completed_q_ids  = set()
    session_scores   = {}

    for q in all_session_qs:
        sub = Submission.objects.filter(student=student, question=q).first()
        if sub and sub.status in ['Passed', 'Failed', 'Partially Passed']:
            completed_q_ids.add(q.id)
            session_scores[q.id] = sub.score or 0
        else:
            session_scores[q.id] = 0

    total_max = sum(q.max_marks for q in all_session_qs)
    pass_mark = 35  # guaranteed minimum if both questions fail

    # ── Pre-serialise entire JS data blob — avoids ALL template tag errors ──
    all_qs_json = _json.dumps([
        {
            'id':        str(q.id),
            'title':     q.title,
            'maxMarks':  q.max_marks,
            'done':      q.id in completed_q_ids,
            'score':     session_scores.get(q.id, 0),
            # Test case count for marks-per-case display
            'totalCases': TestCase.objects.filter(question=q).count(),
        }
        for q in all_session_qs
    ])

    completed_q_ids_str = ','.join(str(i) for i in completed_q_ids)

    return render(request, 'exam_interface.html', {
        'question':            question,
        'session':             session,
        'existing_code':       existing_submission.code if existing_submission else '',
        'is_completed':        is_question_completed,
        'sample_cases':        TestCase.objects.filter(question=question, is_sample=True),
        # JS-safe context
        'completed_q_ids_str': completed_q_ids_str,
        'all_qs_json':         all_qs_json,
        'pass_mark':           pass_mark,
        'total_max':           total_max,
    })

@login_required
def complete_exam(request, q_id):
    question = get_object_or_404(Question, id=q_id)
    student = request.user.student
    
    # 1. Get the current exam session
    session = ExamSession.objects.filter(student=student, questions=question).first()
    if not session:
        return redirect('student_dashboard')

    # 2. Ensure a submission exists (even if score is 0)
    submission = Submission.objects.filter(student=student, question=question).first()
    if not submission:
        # Create an empty submission if they just clicked submit without running
        submission = Submission.objects.create(
            student=student, 
            question=question, 
            code="// No code submitted", 
            status="Failed", 
            score=0
        )

    # 3. Check if ALL questions in this session are now submitted
    all_questions = session.questions.all()
    total_submitted = 0
    for q in all_questions:
        if Submission.objects.filter(student=student, question=q).exists():
            total_submitted += 1
    
    # 4. Only lock the whole session if all assigned questions (usually 2) are done
    if total_submitted >= all_questions.count():
        session.is_completed = True
        session.save()
        messages.success(request, "Exam finalized. All questions submitted.")
    else:
        messages.info(request, "Question submitted. You can now start the next question.")

    return redirect('student_dashboard')

@login_required
@csrf_exempt
def terminate_exam_session(request):
    if request.method == "POST":
        student = request.user.student
        # Find the active session and SHUT IT DOWN
        session = ExamSession.objects.filter(student=student, is_completed=False).first()
        if session:
            session.is_completed = True # This locks the dashboard
            session.malpractice_detected = True # This flags the staff report
            session.save()
            return JsonResponse({'status': 'terminated'})
    return JsonResponse({'status': 'error'}, status=400)

@login_required
def reset_exam_session(request, session_id):
    if not hasattr(request.user, 'staff'):
        return redirect('staff_login')

    session = get_object_or_404(ExamSession, id=session_id)

    # Clear malpractice flag and reopen with 30 min from now
    session.is_completed         = False
    session.malpractice_detected = False
    session.end_time             = timezone.now() + timedelta(minutes=30)
    session.save()

    messages.success(request, f"Exam re-opened for {session.student.name}. 30 minutes added.")

    # Redirect with ?reopened=1 so the template shows a toast
    return redirect(f"{reverse('staff_results')}?reopened=1")

from django.shortcuts import render, redirect, get_object_or_404
from django.contrib import messages
from .models import MCQSet, MCQQuestion, MCQSubmission # Ensure these models exist

# 1. Manage MCQ - List all sets
@login_required
def manage_mcq(request):
    staff = request.user.staff
    mcq_sets = MCQSet.objects.filter(staff=staff).order_by('-created_at')

    # Fetch ALL submissions for sets created by THIS staff member
    all_submissions = MCQSubmission.objects.filter(
        mcq_set__staff=staff
    ).select_related('student', 'mcq_set').order_by('-submitted_at')

    # ── FILTER LOGIC ─────────────────────────────────────────
    f_year    = request.GET.get('year', '').strip()
    f_batch   = request.GET.get('batch', '').strip()
    f_section = request.GET.get('section', '').strip()

    if f_year:
        all_submissions = all_submissions.filter(student__year__icontains=f_year)
    if f_batch:
        all_submissions = all_submissions.filter(student__batch__iexact=f_batch)
    if f_section:
        all_submissions = all_submissions.filter(student__section__iexact=f_section)

    # Build dropdown choices from ALL submissions (unfiltered) so options are always populated
    base_subs = MCQSubmission.objects.filter(mcq_set__staff=staff).select_related('student')
    year_choices    = sorted(set(base_subs.values_list('student__year',    flat=True)))
    batch_choices   = sorted(set(base_subs.values_list('student__batch',   flat=True)))
    section_choices = sorted(set(base_subs.values_list('student__section', flat=True)))

    return render(request, 'manage_mcq.html', {
        'mcq_sets':        mcq_sets,
        'all_submissions': all_submissions,
        # filter dropdown data
        'year_choices':    year_choices,
        'batch_choices':   batch_choices,
        'section_choices': section_choices,
        # currently selected values (to keep dropdowns in sync)
        'f_year':    f_year,
        'f_batch':   f_batch,
        'f_section': f_section,
    })
# 2. Add MCQ Set
# views.py

"""
from django.shortcuts import render, redirect
from .models import MCQSet, MCQQuestion
from .models import MCQ
@login_required
def mcq(request):
    if not hasattr(request.user, 'staff'):
        return redirect('staff_login')

    if request.method == "POST":
        csv_file = request.FILES.get('csv_file')

        if not csv_file:
            return render(request, 'mcq.html', {'error': 'CSV file required'})

        decoded = csv_file.read().decode('utf-8').splitlines()
        reader = csv.DictReader(decoded)

        # ✅ Create MCQ Set
        mcq_set = MCQS.objects.create(
            title="Bulk MCQ",
            category="MCQ",
            max_marks=10,
            target_year=request.POST.get('target_year'),
            target_batch=request.POST.get('target_batch'),
            target_section=request.POST.get('target_section'),
            staff=request.user.staff
        )

        questions = []

        for row in reader:
            if not row.get('question'):
                continue

            questions.append(MCQQuestion(
                mcq=mcq_set,   # ✅ FIXED
                question_text=row.get('question'),
                option1=row.get('option1'),
                option2=row.get('option2'),
                option3=row.get('option3'),
                option4=row.get('option4'),
                correct_answer=row.get('answer'),
            ))

        MCQQuestion.objects.bulk_create(questions)

        return redirect('manage_mcq')

    return render(request, 'mcq.html')
from django.http import HttpResponse

def download_sample_csv(request):
    response = HttpResponse(content_type='text/csv')
    response['Content-Disposition'] = 'attachment; filename="mcq_template.csv"'

    writer = csv.writer(response)
    writer.writerow(['question','option1','option2','option3','option4','answer'])

    writer.writerow(['What is 2+2?','2','3','4','5','4'])
    writer.writerow(['Capital of India?','Delhi','Mumbai','Chennai','Kolkata','Delhi'])

    return response
"""
@login_required
def add_mcq_set(request):
    if request.method == "POST":
        MCQSet.objects.create(
            title=request.POST.get('title'),
            staff=request.user.staff,
            target_year=int(request.POST.get('target_year', 0)),  # Save as int
            target_batch=request.POST.get('target_batch', '').strip(),
            target_section=request.POST.get('target_section', '').strip()
        )
        messages.success(request, "MCQ Set Allocated successfully!")
        return redirect('manage_mcq')
    return render(request, 'add_mcq_set.html')

@login_required
def edit_mcq_set(request, set_id):
    mcq_set = get_object_or_404(MCQSet, id=set_id, staff=request.user.staff)
    if request.method == "POST":
        mcq_set.title = request.POST.get('title')
        mcq_set.target_year = request.POST.get('target_year')
        mcq_set.target_batch = request.POST.get('target_batch')
        mcq_set.target_section = request.POST.get('target_section') # <--- MATCH THIS
        mcq_set.save()
        messages.success(request, "Allocation Updated!")
        return redirect('manage_mcq')
    return render(request, 'edit_mcq_set.html', {'mcq_set': mcq_set})

# 4. Delete MCQ Set
@login_required
def delete_mcq_set(request, set_id):
    mcq_set = get_object_or_404(MCQSet, id=set_id, staff=request.user.staff)
    mcq_set.delete()
    messages.success(request, "MCQ Set deleted.")
    return redirect('manage_mcq')

# 5. Manage Questions inside a Set
@login_required
def manage_mcq_questions(request, set_id):
    staff = request.user.staff
    mcq_set = get_object_or_404(MCQSet, id=set_id, staff=staff)
    questions = mcq_set.questions.all()
    
    # NEW: Fetch all submissions for THIS specific test
    results = MCQSubmission.objects.filter(mcq_set=mcq_set).select_related('student').order_by('-score')
    
    return render(request, 'manage_mcq_questions.html', {
        'mcq_set': mcq_set, 
        'questions': questions,
        'results': results # Pass this to the staff view
    })
# 6. Add Question to Set (With 10 Question Limit)
@login_required
def add_mcq_question(request, set_id):
    mcq_set = get_object_or_404(MCQSet, id=set_id, staff=request.user.staff)
    
    # ENFORCE 10 QUESTION LIMIT
    if mcq_set.questions.count() >= 10:
        messages.error(request, "Maximum of 10 questions allowed per set.")
        return redirect('manage_mcq_questions', set_id=set_id)

    if request.method == "POST":
        MCQQuestion.objects.create(
            mcq_set=mcq_set,
            question_text=request.POST.get('question_text'),
            option_1=request.POST.get('option_1'),
            option_2=request.POST.get('option_2'),
            option_3=request.POST.get('option_3'),
            option_4=request.POST.get('option_4'),
            correct_option=request.POST.get('correct_option')
        )
        messages.success(request, "Question added!")
        return redirect('manage_mcq_questions', set_id=set_id)
    return render(request, 'add_mcq_question.html', {'mcq_set': mcq_set})

# 7. Edit Question
@login_required
def edit_mcq_question(request, question_id):
    question = get_object_or_404(MCQQuestion, id=question_id, mcq_set__staff=request.user.staff)
    if request.method == "POST":
        question.question_text = request.POST.get('question_text')
        question.option_1 = request.POST.get('option_1')
        question.option_2 = request.POST.get('option_2')
        question.option_3 = request.POST.get('option_3')
        question.option_4 = request.POST.get('option_4')
        question.correct_option = request.POST.get('correct_option')
        question.save()
        messages.success(request, "Question updated!")
        return redirect('manage_mcq_questions', set_id=question.mcq_set.id)
    return render(request, 'edit_mcq_question.html', {'question': question})

# 8. Delete Question
@login_required
def delete_mcq_question(request, question_id):
    question = get_object_or_404(MCQQuestion, id=question_id, mcq_set__staff=request.user.staff)
    set_id = question.mcq_set.id
    question.delete()
    messages.success(request, "Question removed.")
    return redirect('manage_mcq_questions', set_id=set_id)

# 1. Take MCQ - Display quiz and process results
@login_required
def take_mcq(request, set_id):
    # Ensure the user is a student
    if not hasattr(request.user, 'student'):
        return redirect('student_login')
        
    student = request.user.student
    numeric_year = int(re.sub("[^0-9]", "", str(student.year)))
    # Fetch the MCQ set ensuring it's for this student's Year, Batch, and Section
    mcq_set = get_object_or_404(MCQSet, id=set_id, 
                                target_year=numeric_year, 
                                target_batch=student.batch, 
                                target_section=student.section)

    # CHECK IF ALREADY SUBMITTED
    if MCQSubmission.objects.filter(student=student, mcq_set=mcq_set).exists():
        messages.warning(request, "You have already completed this assessment.")
        return redirect('mcq_result', set_id=set_id)

    if request.method == "POST":
        score = 0
        questions = mcq_set.questions.all()
        total_qs = questions.count()

        # Calculate Score
        for q in questions:
            selected_option = request.POST.get(f'q_{q.id}')
            if selected_option and int(selected_option) == q.correct_option:
                score += 1
        
        # Save the submission
        MCQSubmission.objects.create(
            student=student,
            mcq_set=mcq_set,
            score=score,
            total_questions=total_qs
        )

        messages.success(request, f"Quiz submitted! You scored {score}/{total_qs}")
        return redirect('mcq_result', set_id=set_id)

    # GET Request: Show the questions
    return render(request, 'take_mcq.html', {
        'mcq_set': mcq_set,
        'questions': mcq_set.questions.all()
    })

# 2. MCQ Result - Show performance and correct answers
@login_required
def mcq_result(request, set_id):
    if not hasattr(request.user, 'student'):
        return redirect('student_login')

    student = request.user.student
    mcq_set = get_object_or_404(MCQSet, id=set_id)
    submission = get_object_or_404(MCQSubmission, student=student, mcq_set=mcq_set)
    
    # We pass the questions so we can show the "Correct Answers" in the UI
    return render(request, 'mcq_result.html', {
        'submission': submission,
        'mcq_set': mcq_set,
        'questions': mcq_set.questions.all()
    })
# Add this to your views.py

@login_required
def view_class_students(request, year, batch, section):
    if not hasattr(request.user, 'staff'):
        return redirect('staff_login')
    
    students = Student.objects.filter(
        year=year, 
        batch=batch, 
        section=section, 
        department=request.user.staff.department
    ).order_by('reg_no')
    
    return render(request, 'class_students.html', {
        'year': year, 'batch': batch, 'section': section, 'students': students
    })

@login_required
def view_submissions(request, q_id):
    if not hasattr(request.user, 'staff'):
        return redirect('staff_login')
    
    question = get_object_or_404(Question, id=q_id, staff=request.user.staff)
    submissions = Submission.objects.filter(question=question).select_related('student').order_by('-score')
    
    return render(request, 'view_submissions.html', {
        'question': question, 
        'submissions': submissions
    })



def unified_login(request):
    if request.method == "POST":
        form = AdminLoginForm(request.POST)

        if form.is_valid():
            username = form.cleaned_data['username']
            password = form.cleaned_data['password']

            user = authenticate(request, username=username, password=password)

            if user is None:
                return render(request, 'login.html', {
                    'form': form,
                    'error': "Invalid credentials"
                })

            # ADMIN LOGIN
            if user.is_superuser:
                login(request, user)
                return redirect('admin_dashboard')

            # STAFF LOGIN (username starts with T)
            if username.upper().startswith("T"):
                if hasattr(user, 'staff'):
                    login(request, user)
                    return redirect('staff_dashboard')
                else:
                    return render(request, 'login.html', {
                        'form': form,
                        'error': "Staff account not found"
                    })

            # STUDENT LOGIN (username starts with number)
            if username[0].isdigit():
                if hasattr(user, 'student'):
                    login(request, user)
                    return redirect('student_dashboard')
                else:
                    return render(request, 'login.html', {
                        'form': form,
                        'error': "Student account not found"
                    })

            return render(request, 'login.html', {
                'form': form,
                'error': "Invalid login type"
            })

    else:
        form = AdminLoginForm()

    return render(request, 'login.html', {'form': form})