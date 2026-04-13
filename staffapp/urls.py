from django.urls import path
from . import views

urlpatterns = [
    # ==========================================
    # --- AUTHENTICATION ---
    # ==========================================
    path('', views.unified_login, name='login'),
    #path('', views.admin_login, name='admin_login'), 
    path('logout/', views.admin_logout, name='admin_logout'),
    path('staff-login/', views.staff_login, name='staff_login'),
    path('student-login/', views.student_login, name='student_login'),
    
    # ==========================================
    # --- ADMIN HUB & MANAGEMENT ---
    # ==========================================
    # The Main Hub (Landing Page with Action Cards)
    path('admin/dashboard/', views.admin_dashboard, name='admin_dashboard'),
    
    # Dedicated List Pages
    path('admin/staff/', views.staff_list, name='staff_list'),
    path('admin/students/', views.student_list, name='student_list'),
    
    # Staff Admin CRUD
    path('staff/add/', views.add_staff, name='add_staff'),
    path('staff/edit/<int:staff_id>/', views.edit_staff, name='edit_staff'),
    path('staff/delete/<int:staff_id>/', views.delete_staff, name='delete_staff'),
    
    # Student Admin CRUD
    path('students/add/', views.add_student, name='add_student'),
    path('students/edit/<int:student_id>/', views.edit_student, name='edit_student'),
    path('students/delete/<int:student_id>/', views.delete_student, name='delete_student'),

    # Admin Assignment Management
    path('staff/assignments/manage/<int:staff_id>/', views.manage_assignments, name='manage_assignments'),
    path('staff/assignments/delete/<int:assignment_id>/', views.delete_assignment, name='delete_assignment'),

    # ==========================================
    # --- STAFF PORTAL ---
    # ==========================================
    path('staff-dashboard/', views.staff_dashboard, name='staff_dashboard'),
    path('staff/results/', views.staff_results_view, name='staff_results'),
# urls.py
    path('staff/export-results/<str:category>/', views.export_results_excel, name='export_results'),
    path('staff/reset-exam/<int:session_id>/', views.reset_exam_session, name='reset_exam_session'),
    
    # Staff Question CRUD
    path('staff/question/add/', views.add_question, name='add_question'), 
    path('staff/question/edit/<int:q_id>/', views.edit_question, name='edit_question'),
    path('staff/question/delete/<int:q_id>/', views.delete_question, name='delete_question'),
    path('class-roster/<str:year>/<str:batch>/<str:section>/', views.view_class_students, name='view_class_students'),    
    path('question-submissions/<int:q_id>/', views.view_submissions, name='view_submissions'),
    path('download-csv/', views.download_sample_csv, name='download_sample_csv'),

    # Staff Test Case Management
    path('staff/question/<int:q_id>/testcases/', views.manage_test_cases, name='manage_test_cases'),
    path('staff/testcase/delete/<int:tc_id>/', views.delete_test_case, name='delete_test_case'),
    path('download-testcase-csv/', views.download_testcase_csv, name='download_testcase_csv'),
    # urls.py
    path('staff/question-bank/', views.question_bank, name='question_bank'),

    # ==========================================
    # --- STAFF MCQ MANAGEMENT ---
    # ==========================================
    # Manage the Sets (Year, Batch, Section)
    path('manage-mcq/', views.manage_mcq, name='manage_mcq'),
    path('mcq/add/', views.add_mcq_set, name='add_mcq_set'),
    path('mcq/edit/<int:set_id>/', views.edit_mcq_set, name='edit_mcq_set'),
    path('mcq/delete/<int:set_id>/', views.delete_mcq_set, name='delete_mcq_set'),
    #path('mcq/', views.mcq, name='mcq'),

    # Manage Questions inside a Set (Limit 10)
    path('mcq/<int:set_id>/questions/', views.manage_mcq_questions, name='manage_mcq_questions'),
    path('mcq/question/add/<int:set_id>/', views.add_mcq_question, name='add_mcq_question'),
    path('mcq/question/edit/<int:question_id>/', views.edit_mcq_question, name='edit_mcq_question'),
    path('mcq/question/delete/<int:question_id>/', views.delete_mcq_question, name='delete_mcq_question'),

    # ==========================================
    # --- STUDENT MCQ ACCESS ---
    # ==========================================
    # Path for student to view and submit the MCQ
    path('student/mcq/take/<int:set_id>/', views.take_mcq, name='take_mcq'),
    path('student/mcq/result/<int:set_id>/', views.mcq_result, name='mcq_result'),

    # ==========================================
    # --- STUDENT PORTAL ---
    # ==========================================
    path('student-dashboard/', views.student_dashboard, name='student_dashboard'),
    
    # Code Execution (Playground & Assignments)
    path('student/execute-code/', views.execute_code, name='execute_code'), 
    path('student/assignment/<int:q_id>/run-sample/', views.execute_assignment_sample, name='execute_assignment_sample'),
    path('student/assignment/<int:q_id>/debug-grade/', views.debug_grade_assignment, name='debug_grade_assignment'),
    
    # Assignment Detail
    path('student/assignment/<int:q_id>/', views.assignment_detail, name='assignment_detail'),

    # ==========================================
    # --- EXAM SYSTEM ---
    # ==========================================
    path('start-exam/<str:category>/', views.start_exam, name='start_exam'),
    path('exam-interface/<int:q_id>/', views.exam_interface, name='exam_interface'),
    path('execute-exam-code/', views.execute_exam_code, name='execute_exam_code'), # Fixed View Name
    path('terminate-exam/', views.terminate_exam_session, name='terminate_exam_session'),
    path('complete-exam/<int:q_id>/', views.complete_exam, name='complete_exam'),]