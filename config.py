APP_NAME = "ResultSync"
VERSION = "1.0.0"

# --- Column Header Fuzzy Match Patterns (all lowercase) ---
MATRIC_PATTERNS = [
    'matric no', 'matric number', 'matric', 'reg no', 'registration no',
    'student id', 'reg number', 'mat no', 'registration number',
    'student number', 'id number', 'regno', 'matricno', 'matrix no',
    'matrix number', 'mat number', 'student reg', 'reg', 'matric_no'
]

CA_PATTERNS = [
    'ca', 'c a', 'ca score', 'ca 30', 'ca30', 'continuous assessment',
    'c a score', 'test score', 'continuous assessment score', 'coursework',
    'ca score 30', 'test', 'ca mark', 'ca marks', 'continuous assess',
    'c a 30', 'cont assessment', 'cont assess', 'ca result', 'c a result'
]

EXAM_PATTERNS = [
    'exam', 'exam score', 'exam 70', 'exam70', 'examination',
    'exams', 'ex', 'examination score', 'exam mark', 'exam marks',
    'exam score 70', 'written exam', 'examination 70', 'e s',
    'examination score 70', 'exam result', 'written examination'
]

# --- Fuzzy Match Thresholds ---
FUZZY_THRESHOLD = 80           # Confident match — proceed automatically
FUZZY_SUGGEST_THRESHOLD = 60   # Possible match — ask user to confirm

# --- Score Constraints ---
CA_MIN = 0
CA_MAX = 30
EXAM_MIN = 0
EXAM_MAX = 70

# --- Matric Number Rules ---
MATRIC_LENGTH = 11
MATRIC_YEAR_MIN = 2000
MATRIC_YEAR_MAX = 2040

# --- File Constraints ---
MAX_FILE_SIZE_MB = 20
MAX_STUDENTS = 10000
HEADER_SEARCH_LIMIT = 40      # Only search first 40 rows for the header

# --- Paths ---
UPLOAD_FOLDER = 'uploads'
OUTPUT_FOLDER = 'output'
LOG_FOLDER = 'logs'

# --- Session ---
SECRET_KEY_LENGTH = 32
OUTPUT_MAX_AGE_HOURS = 24
