import tkinter as tk
from tkinter import messagebox, ttk
import pandas as pd
import random
import re
from PIL import Image, ImageTk
from time import time, strftime, gmtime
import sys
from pathlib import Path
from openpyxl import load_workbook
from datetime import datetime
import pygame  

# Initialize pygame mixer
pygame.mixer.init()

# Handle resource path
if getattr(sys, 'frozen', False):
    BASE_DIR = Path(sys._MEIPASS)
else:
    BASE_DIR = Path(__file__).parent

QUESTION_FILE = BASE_DIR / "questions.xlsx"
USER_FILE = BASE_DIR / "users.xlsx"

# Place this near the top of the file, after imports
translations = {
    "English": {
        "thank_you": "Thank You for Attempting the Quiz, {}!",
        "score_display": "Your Score: {} / 20",
        "score_header": "Score",
        "time_taken": "Total Time Taken: {}",
        "restart": "Restart",
        "your_answer": "Your Answer: {}",
        "wrong_answer": "Incorrect Answer",
        "correct_answer": "Correct Answer: {}",
        "no_answer": "No Answer",
        "leaderboard": "Top 5 Performers",
        "your_standing": "Your Standing",
        "rank": "Rank",
        "name": "Name",
        "time": "Time",
        "position": "Position",
        "no_leaderboard": "No previous attempts found",
        "error_loading": "Error loading leaderboard data"
    },
    "Hindi": {
        "thank_you": "क्विज़ में भाग लेने के लिए धन्यवाद, {}!",
        "score_display": "आपका स्कोर: {} / 30",
        "score_header": "स्कोर",
        "time_taken": "कुल समय: {}",
        "restart": "पुनः प्रारंभ करें",
        "your_answer": "आपका उत्तर: {}",
        "wrong_answer": "गलत उत्तर",
        "correct_answer": "सही उत्तर: {}",
        "no_answer": "कोई उत्तर नहीं",
        "leaderboard": "शीर्ष 5 प्रदर्शनकर्ता",
        "your_standing": "आपकी रैंकिंग",
        "rank": "रैंक",
        "name": "नाम",
        "time": "समय",
        "position": "स्थान",
        "no_leaderboard": "कोई पिछला प्रयास नहीं मिला",
        "error_loading": "लीडरबोर्ड डेटा लोड करने में त्रुटि"
    },
}
# Add all other languages using English as fallback except thank_you
for lang, thank_you in [
    ("Gujarati", "ક્વિઝમાં ભાગ લેવા બદલ આભાર, {}!"),
    ("Kannada", "ಕ್ವಿಜ್‌ನಲ್ಲಿ ಭಾಗವಹಿಸಿದ್ದಕ್ಕಾಗಿ ಧನ್ಯವಾದಗಳು, {}!"),
    ("Telugu", "క్విజ్‌లో పాల్గొన్నందుకు ధన్యవాదాలు, {}!"),
    ("Tamil", "வினாடி வினாவில் பங்கேற்றதற்கு நன்றி, {}!"),
    ("Malayalam", "ക്വിസിൽ പങ്കെടുത്തതിന് നന്ദി, {}!"),
    ("Urdu", "کوئز میں حصہ لینے کا شکریہ، {}!"),
    ("Marathi", "क्विझमध्ये भाग घेतल्याबद्दल धन्यवाद, {}!"),
    ("Bangla", "কুইজে অংশগ্রহণ করার জন্য ধন্যবাদ, {}!"),
    ("Oriya", "କ୍ୱିଜ୍ ରେ ଅଂଶଗ୍ରହଣ କରିଥିବା ପାଇଁ ଧନ୍ୟବାଦ, {}!"),
    ("Punjabi", "ਕਵਿਜ਼ ਵਿੱਚ ਭਾਗ ਲੈਣ ਲਈ ਧੰਨਵਾਦ, {}!"),
    ("Assamese", "কুইজত অংশগ্ৰহণ কৰাৰ বাবে ধন্যবাদ, {}!"),
    ("Sanskrit", "क्विज् प्रतिस्पर्धायाम् भागग्रहणाय धन्यवादाः, {}!"),
]:
    translations[lang] = {"thank_you": thank_you, **{k: v for k, v in translations["English"].items() if k != "thank_you"}}

class TopicCard(tk.Frame):
    def __init__(self, parent, text, variable, *args, **kwargs):
        super().__init__(parent, *args, **kwargs)
        self.configure(bg="white", highlightbackground="#e0e0e0", highlightthickness=1, bd=0)
        
        self.variable = variable
        self.is_selected = False
        
        # Create the card content
        self.content_frame = tk.Frame(self, bg="white", padx=10, pady=5)
        self.content_frame.pack(fill="both", expand=True)
        
        # Topic label
        self.label = tk.Label(self.content_frame, text=text, font=("Arial", 18), bg="white")
        self.label.pack(side="left", padx=5)
        
        # Selection indicator
        self.indicator = tk.Label(self.content_frame, text="○", font=("Arial", 20), bg="white", fg="#666666")
        self.indicator.pack(side="right", padx=5)
        
        # Bind click events
        self.bind("<Button-1>", self.toggle)
        self.content_frame.bind("<Button-1>", self.toggle)
        self.label.bind("<Button-1>", self.toggle)
        self.indicator.bind("<Button-1>", self.toggle)
        
        # Initial state
        self.update_appearance()
    
    def toggle(self, event=None):
        self.variable.set(not self.variable.get())
        self.update_appearance()
    
    def update_appearance(self):
        if self.variable.get():
            self.configure(highlightbackground="#4CAF50", highlightthickness=2)
            self.indicator.configure(text="●", fg="#4CAF50")
            self.label.configure(fg="#4CAF50")
        else:
            self.configure(highlightbackground="#e0e0e0", highlightthickness=1)
            self.indicator.configure(text="○", fg="#666666")
            self.label.configure(fg="black")

class CollapsibleFrame(ttk.Frame):
    def __init__(self, parent, text="", *args, **kwargs):
        ttk.Frame.__init__(self, parent, *args, **kwargs)
        
        self.show = tk.BooleanVar(value=True)
        self.parent = parent
        
        # Create header frame
        self.header = ttk.Frame(self)
        self.header.pack(fill="x", expand=True)
        
        # Create toggle button
        self.toggle_button = ttk.Label(self.header, text="▼ " + text, cursor="hand2")
        self.toggle_button.pack(side="left", padx=5, pady=5)
        self.toggle_button.bind("<Button-1>", self.toggle)
        
        # Create content frame
        self.content = ttk.Frame(self)
        self.content.pack(fill="x", expand=True)
        
        # Initial state
        self.show_content()
    
    def toggle(self, event=None):
        if self.show.get():
            self.hide_content()
        else:
            self.show_content()
    
    def show_content(self):
        self.show.set(True)
        self.content.pack(fill="x", expand=True)
        self.toggle_button.configure(text="▼ " + self.toggle_button.cget("text")[2:])
    
    def hide_content(self):
        self.show.set(False)
        self.content.pack_forget()
        self.toggle_button.configure(text="▶ " + self.toggle_button.cget("text")[2:])

class TopicDropdown(tk.Frame):
    def __init__(self, parent, topics, title, is_default=False, root=None, *args, **kwargs):
        super().__init__(parent, *args, **kwargs)
        self.configure(bg="white")
        
        self.topics = topics
        self.title = title
        self.is_default = is_default
        self.selected_topic = topics[0] if topics and is_default else None
        self.root = root or parent.winfo_toplevel()
        
        if self.is_default and topics:
            # For default section, show topics inline with title
            topics_text = ", ".join(topics)
            self.label = tk.Label(self,
                                text=f"{title}: {topics_text}",
                                font=("Arial", 14),
                                bg="white",
                                fg="#333333",
                                wraplength=350)  # Adjusted wraplength
            self.label.pack(fill="x", expand=True)
            self.selected_topic = topics[0]  # Still keep first topic as selected
        else:
            # For other sections, show combobox
            self.combo_var = tk.StringVar(value="Choose")
            self.combobox = ttk.Combobox(self,
                                       textvariable=self.combo_var,
                                       values=topics,
                                       font=("Arial", 14),
                                       state="readonly",
                                       width=25)  # Adjusted width
            self.combobox.pack(fill="x", expand=True)
            
            # Bind selection event
            self.combobox.bind('<<ComboboxSelected>>', self.on_select)
    
    def on_select(self, event):
        if not self.is_default:  # Only allow changes for non-default sections
            self.selected_topic = self.combo_var.get()
    
    def get_selected_topics(self):
        return [self.selected_topic] if self.selected_topic else []

def get_language_sheet_names():
    try:
        wb = load_workbook(QUESTION_FILE, read_only=True)
        return wb.sheetnames
    except Exception as e:
        print(f"Error reading sheet names: {e}")
        return ["English"]

def load_questions_from_excel(language):
    try:
        df = pd.read_excel(QUESTION_FILE, sheet_name=language, engine='openpyxl')
        return df.to_dict(orient='records')
    except Exception as e:
        print(f"Error loading questions for {language}: {e}")
        return []

def get_topics_by_complexity():
    try:
        topics_by_complexity = {
            "Default": set(),
            "Beginner": set(),
            "Advance": set(),
            "Professional": set()
        }
        for sheet_name in get_language_sheet_names():
            try:
                df = pd.read_excel(QUESTION_FILE, sheet_name=sheet_name, engine='openpyxl')
                if 'topics' in df.columns and 'complexity' in df.columns:
                    for _, row in df.iterrows():
                        topic = row['topics']
                        complexity = row['complexity']
                        if complexity in topics_by_complexity:
                            topics_by_complexity[complexity].add(topic)
            except Exception as e:
                print(f"Error reading sheet {sheet_name}: {e}")
        return {k: sorted(list(v)) for k, v in topics_by_complexity.items()}
    except Exception as e:
        print(f"Error loading topics by complexity: {e}")
        return {
            "Default": ["General Knowledge", "History", "Geography"],
            "Beginner": ["General Knowledge"],
            "Advance": ["History"],
            "Professional": ["Geography"]
        }

class QuizApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Interactive Quiz")
        self.root.state("zoomed")
        self.root.config(bg='black')
        
        # Initialize audio variables
        self.current_audio = None
        self.is_playing = False

        # Configure ttk styles
        style = ttk.Style()
        style.configure("Collapsible.TFrame", background="white")
        style.configure("Collapsible.TLabel", background="white", font=("Arial", 20, "bold"))

        icon_path = BASE_DIR / "iprlogo.png"
        try:
            self.root.tk.call('wm', 'iconphoto', root._w, tk.PhotoImage(file=str(icon_path)))
        except:
            pass

        self.main_frame = tk.Frame(root, bg="white")
        self.main_frame.pack(fill="both", expand=True)

        self.create_header()
        self.reset_quiz()

    def create_header(self):
        self.header_frame = tk.Frame(self.main_frame, bg="#ecb37e", height=200)
        self.header_frame.pack(fill="x", side="top")

        self.header_label = tk.Label(self.header_frame, text="INSTITUTE FOR PLASMA RESEARCH",
                                     font=("Arial", 40, "bold"), fg="#311d83", bg="#ecb37e")
        self.header_label.pack(side="left", fill="x", expand=True, padx=10, pady=10)

        icon_path = BASE_DIR / "iprlogo.png"
        try:
            img = Image.open(icon_path)
            img = img.resize((80, 80))
            self.logo_img = ImageTk.PhotoImage(img)
            logo_label = tk.Label(self.header_frame, image=self.logo_img, bg="#ecb37e")
            logo_label.pack(side="right", padx=10, pady=5)
        except Exception as e:
            print(f"Error loading logo: {e}")

    def reset_quiz(self):
        self.user_name = ""
        self.email = ""
        self.language_choice = "English"
        self.selected_topics = []  # Will be populated from selected complexity levels
        self.create_header()
        self.questions = []
        self.selected_questions = []
        self.current_question_index = 0
        self.user_answers = []
        self.timer_seconds = 30
        self.start_time = None
        self.quiz_running = False
        self.build_user_form()

    def build_user_form(self):
        for widget in self.main_frame.winfo_children():
            if widget != self.header_frame:
                widget.destroy()

        # Create main content frame that uses full window space
        self.form_frame = tk.Frame(self.main_frame, bg="white")
        self.form_frame.pack(fill="both", expand=True, padx=100, pady=(50, 0))  # Removed bottom padding

        # Create a title frame
        title_frame = tk.Frame(self.form_frame, bg="white")
        title_frame.pack(fill="x", pady=(0, 50))

        # Add a welcome message
        welcome_label = tk.Label(title_frame,
                               text="Welcome to IPR Quiz",
                               font=("Arial", 40, "bold"),
                               fg="#311d83",
                               bg="white")
        welcome_label.pack(expand=True)

        # Create main content area
        content_frame = tk.Frame(self.form_frame, bg="white")
        content_frame.pack(fill="both", expand=True)

        # Create a container frame for the left side with border
        left_container = tk.Frame(content_frame, bg="#e0e0e0", padx=1)  # Border color
        left_container.pack(side="left", fill="both", expand=True)

        # Left side - Personal Information
        left_frame = tk.Frame(left_container, bg="white", padx=50)
        left_frame.pack(fill="both", expand=True)

        # User Info Section Title
        user_info_title = tk.Label(left_frame,
                                 text="USER INFORMATION",
                                 font=("Arial", 24, "bold"),
                                 fg="#311d83",
                                 bg="white")
        user_info_title.pack(fill="x", pady=(0, 30))

        # Name input
        name_frame = tk.Frame(left_frame, bg="white")
        name_frame.pack(fill="x", pady=(0, 30))

        tk.Label(name_frame,
                text="Full Name",
                font=("Arial", 18, "bold"),
                fg="#333333",
                bg="white").pack(anchor="w")

        self.name_entry = tk.Entry(name_frame,
                                 font=("Arial", 18),
                                 relief="solid",
                                 bd=1,
                                 highlightthickness=1,
                                 highlightbackground="#e0e0e0",
                                 highlightcolor="#4CAF50",
                                 width=40)
        self.name_entry.insert(0, "Your Name")
        self.name_entry.config(fg='grey')

        def on_name_focus_in(event):
            if self.name_entry.get() == "Your Name":
                self.name_entry.delete(0, tk.END)
                self.name_entry.config(fg='black')
            self.name_entry.config(highlightbackground="#e0e0e0", highlightcolor="#4CAF50", highlightthickness=1)
            validate_name_entry()
        def on_name_focus_out(event):
            if not self.name_entry.get():
                self.name_entry.insert(0, "Your Name")
                self.name_entry.config(fg='grey')
            self.name_entry.config(highlightbackground="#e0e0e0", highlightcolor="#4CAF50", highlightthickness=1)
            validate_name_entry()
        def validate_name_entry(event=None):
            name = self.name_entry.get().strip()
            if not name or name == "Your Name":
                self.name_entry.config(highlightbackground="#e0e0e0", highlightcolor="#4CAF50", highlightthickness=1)
            elif not name.replace(" ", "").isalpha():
                self.name_entry.config(highlightbackground="red", highlightcolor="red", highlightthickness=2)
            else:
                self.name_entry.config(highlightbackground="#4CAF50", highlightcolor="#4CAF50", highlightthickness=2)
        self.name_entry.bind("<FocusIn>", on_name_focus_in)
        self.name_entry.bind("<FocusOut>", on_name_focus_out)
        self.name_entry.bind("<KeyRelease>", validate_name_entry)
        self.name_entry.pack(fill="x", pady=(10, 0))

        # Email input
        email_frame = tk.Frame(left_frame, bg="white")
        email_frame.pack(fill="x", pady=(0, 30))

        tk.Label(email_frame,
                text="Email Address",
                font=("Arial", 18, "bold"),
                fg="#333333",
                bg="white").pack(anchor="w")

        self.email_entry = tk.Entry(email_frame,
                                  font=("Arial", 18),
                                  relief="solid",
                                  bd=1,
                                  highlightthickness=1,
                                  highlightbackground="#e0e0e0",
                                  highlightcolor="#4CAF50",
                                  width=40)
        self.email_entry.insert(0, "email@gmail.com")
        self.email_entry.config(fg='grey')

        def on_email_focus_in(event):
            if self.email_entry.get() == "email@gmail.com":
                self.email_entry.delete(0, tk.END)
                self.email_entry.config(fg='black')
            self.email_entry.config(highlightbackground="#e0e0e0", highlightcolor="#4CAF50", highlightthickness=1)
            validate_email_entry()
        def on_email_focus_out(event):
            if not self.email_entry.get():
                self.email_entry.insert(0, "email@gmail.com")
                self.email_entry.config(fg='grey')
            self.email_entry.config(highlightbackground="#e0e0e0", highlightcolor="#4CAF50", highlightthickness=1)
            validate_email_entry()
        def validate_email_entry(event=None):
            email = self.email_entry.get().strip()
            if not email or email == "email@gmail.com":
                self.email_entry.config(highlightbackground="#e0e0e0", highlightcolor="#4CAF50", highlightthickness=1)
            elif not re.match(r"[^@]+@[^@]+\.[^@]+", email):
                self.email_entry.config(highlightbackground="red", highlightcolor="red", highlightthickness=2)
            else:
                self.email_entry.config(highlightbackground="#4CAF50", highlightcolor="#4CAF50", highlightthickness=2)
        self.email_entry.bind("<FocusIn>", on_email_focus_in)
        self.email_entry.bind("<FocusOut>", on_email_focus_out)
        self.email_entry.bind("<KeyRelease>", validate_email_entry)
        self.email_entry.pack(fill="x", pady=(10, 0))

        # Language selection
        lang_frame = tk.Frame(left_frame, bg="white")
        lang_frame.pack(fill="x", pady=(0, 30))

        tk.Label(lang_frame,
                text="Preferred Language",
                font=("Arial", 18, "bold"),
                fg="#333333",
                bg="white").pack(anchor="w")

        self.lang_var = tk.StringVar()
        lang_menu = ttk.Combobox(lang_frame,
                                textvariable=self.lang_var,
                                values=get_language_sheet_names(),
                                font=("Arial", 18),
                                state="readonly",
                                width=25)
        lang_menu.pack(fill="x", pady=(10, 0))
        
        # Set placeholder text
        lang_menu.set("Select Language")
        lang_menu.configure(foreground='grey')
        
        # Add event binding to change text color
        def on_language_select(event):
            if self.lang_var.get():
                lang_menu.configure(foreground='black')
        
        lang_menu.bind('<<ComboboxSelected>>', on_language_select)

        # Create a container frame for the right side with border
        right_container = tk.Frame(content_frame, bg="#e0e0e0", padx=1)  # Border color
        right_container.pack(side="right", fill="both", expand=True)

        # Right side - Topic Selection
        right_frame = tk.Frame(right_container, bg="white", padx=30)
        right_frame.pack(fill="both", expand=True)

        # Topic selection section
        topics_frame = tk.Frame(right_frame, bg="white")
        topics_frame.pack(fill="both", expand=True)

        # Initialize topic_dropdowns dictionary
        self.topic_dropdowns = {}

        # Get topics by complexity
        topics_by_complexity = get_topics_by_complexity()

        # Add "Select Topics:" header
        tk.Label(topics_frame,
                text="SELECT TOPICS",
                font=("Arial", 24, "bold"),
                fg="#311d83",
                bg="white").pack(fill="x", pady=(0, 20))

        # First show Default section
        default_frame = tk.Frame(topics_frame, bg="white")
        default_frame.pack(fill="x", pady=(0, 15))
        
        tk.Label(default_frame,
                text="Default Topics:",
                font=("Arial", 16, "bold"),
                fg="#333333",
                bg="white").pack(anchor="w")
        
        default_topics = topics_by_complexity["Default"]
        if not default_topics:
            default_topics = ["No topics available"]
        
        default_dropdown = TopicDropdown(default_frame,
                                      topics=default_topics,
                                      title="Default",
                                      is_default=True,
                                      root=self.root)
        default_dropdown.pack(fill="x", pady=(5, 0))
        self.topic_dropdowns["Default"] = default_dropdown

        # Create frames for other complexity levels
        for complexity in ["Beginner", "Advance", "Professional"]:
            level_frame = tk.Frame(topics_frame, bg="white")
            level_frame.pack(fill="x", pady=(0, 15))
            
            tk.Label(level_frame,
                    text=f"{complexity} Topics:",
                    font=("Arial", 16, "bold"),
                    fg="#333333",
                    bg="white").pack(anchor="w")
            
            topics = topics_by_complexity[complexity]
            if not topics:
                topics = ["No topics available"]
            
            dropdown = TopicDropdown(level_frame,
                                   topics=topics,
                                   title="Select Topic",
                                   is_default=False,
                                   root=self.root)
            dropdown.pack(fill="x", pady=(5, 0))
            self.topic_dropdowns[complexity] = dropdown

        # Create a dedicated bottom frame for the button
        self.bottom_frame = tk.Frame(self.main_frame, bg="white", height=100)
        self.bottom_frame.pack(side="bottom", fill="x", pady=(20, 20))

        # Start button in the bottom frame (always enabled)
        self.start_button = tk.Button(self.bottom_frame,
                                    text="START QUIZ",
                                    font=("Arial", 24, "bold"),
                                    bg="#4CAF50",
                                    fg="white",
                                    relief="flat",
                                    padx=50,
                                    pady=15,
                                    cursor="hand2",
                                    command=self.validate_user)
        
        # Add hover effects
        def on_enter(e):
            self.start_button['bg'] = '#45a049'
            self.start_button['font'] = ("Arial", 26, "bold")

        def on_leave(e):
            self.start_button['bg'] = '#4CAF50'
            self.start_button['font'] = ("Arial", 24, "bold")

        self.start_button.bind("<Enter>", on_enter)
        self.start_button.bind("<Leave>", on_leave)
        self.start_button.pack(pady=10)  # Always pack the button

    def validate_form(self):
        # This method is kept for compatibility but no longer performs validation
        pass

    def validate_user(self):
        name = self.name_entry.get().strip()
        email = self.email_entry.get().strip()

        valid = True
        # Validate name
        if not name.replace(" ", "").isalpha():
            self.name_entry.config(highlightbackground="red", highlightcolor="red", highlightthickness=2)
            valid = False
        else:
            self.name_entry.config(highlightbackground="#4CAF50", highlightcolor="#4CAF50", highlightthickness=2)
        # Validate email
        if not re.match(r"[^@]+@[^@]+\.[^@]+", email):
            self.email_entry.config(highlightbackground="red", highlightcolor="red", highlightthickness=2)
            valid = False
        else:
            self.email_entry.config(highlightbackground="#4CAF50", highlightcolor="#4CAF50", highlightthickness=2)
        if not valid:
            return

        # Get selected topics from each complexity level
        self.selected_topics = []
        
        # Check if at least one topic is selected from each dropdown
        for complexity in ["Default", "Beginner", "Advance", "Professional"]:
            selected = self.topic_dropdowns[complexity].get_selected_topics()
            if not selected:
                messagebox.showerror("Selection Required", f"Please select at least one topic from {complexity} level.")
                return
            self.selected_topics.extend(selected)

        self.user_name = name.capitalize()
        self.email = email.lower()
        self.language_choice = self.lang_var.get()
        self.questions = load_questions_from_excel(self.language_choice)
        
        # Select 5 questions from each topic
        self.selected_questions = []
        for topic in self.selected_topics:
            topic_questions = [q for q in self.questions if q.get('topics') == topic]
            if len(topic_questions) >= 5:
                self.selected_questions.extend(random.sample(topic_questions, 5))
            else:
                messagebox.showerror("Error", f"Not enough questions available for {topic}")
                return
        
        # Shuffle the questions
        random.shuffle(self.selected_questions)
        self.show_intro()

    def show_intro(self):
        header_translations = {
            "English": "INSTITUTE FOR PLASMA RESEARCH",
            "Hindi": "प्लाज़्मा अनुसंधान संस्थान",
            "Gujarati": "પ્લાઝ્મા સંશોધન સંસ્થા",
            "Kannada": "ಪ್ಲಾಸ್ಮಾ ಸಂಶೋಧನಾ ಸಂಸ್ಥೆ",
            "Telugu": "ప్లాస్మా పరిశోధనా సంస్థ",
            "Tamil": "பிளாஸ்மா ஆராய்ச்சி நிறுவனம்",
            "Malayalam": "പ്ലാസ്മ ഗവേഷണ സ്ഥാപനം",
            "Urdu": "پلازما تحقیقاتی ادارہ",
            "Marathi": "प्लाझ्मा संशोधन संस्था",
            "Bangla": "প্লাজমা গবেষণা প্রতিষ্ঠান",
            "Oriya": "ପ୍ଲାଜ୍ମା ଗବେଷଣା ସଂସ୍ଥା",
            "Punjabi": "ਪਲਾਜ਼ਮਾ ਖੋਜ ਸੰਸਥਾ",
            "Assamese": "প্লাজমা গৱেষণা প্ৰতিষ্ঠান",
            "Sanskrit": "प्लाज्मा अनुसंधान संस्थानम्"
        }
        self.header_frame = tk.Frame(self.main_frame, bg="#ecb37e", height=200)
        self.header_frame.pack(fill="x", side="top")

        # Get the correct language translation
        header_text = header_translations.get(self.language_choice, header_translations["English"])

        self.header_label = tk.Label(self.header_frame, text=header_text,
                                    font=("Arial", 40, "bold"), fg="#311d83", bg="#ecb37e")
        self.header_label.pack(side="left", fill="x", expand=True, padx=10, pady=10)
        icon_path = BASE_DIR / "iprlogo.png"
        try:
            img = Image.open(icon_path)
            img = img.resize((80, 80))
            self.logo_img = ImageTk.PhotoImage(img)
            logo_label = tk.Label(self.header_frame, image=self.logo_img, bg="#ecb37e")
            logo_label.pack(side="right", padx=10, pady=5)
        except Exception as e:
            print(f"Error loading logo: {e}")

        for widget in self.main_frame.winfo_children():
            if widget != self.header_frame:
                widget.destroy()

        self.intro_frame = tk.Frame(self.main_frame, bg="white")
        self.intro_frame.pack(expand=True)

        instructions = {
            "English": (
                "\t           Instructions::\n"
                "1. Total Quiz Time is : 15:00 min\n"
                "2. Total Questions     : 30\n"
                "3. Total Score            : 30 qns x 1 mark = 30 marks\n"
                "4. Select the appropriate option.\n"
                "5. Only one chance per question.\n"
                "6. Once you choose, it cannot be changed.\n"
                "\t             Good Luck!!!"
            ),
            "Hindi": (
                "\t           निर्देश::\n"
                "1. कुल प्रश्नोत्तरी समय: 15:00 मिनट\n"
                "2. कुल प्रश्न: 30\n"
                "3. कुल अंक: 30 प्रश्न x 1 अंक = 30 अंक\n"
                "4. उचित विकल्प का चयन करें।\n"
                "5. प्रत्येक प्रश्न का केवल एक मौका।\n"
                "6. एक बार चयन करने के बाद उसे बदला नहीं जा सकता।\n"
                "\t             शुभकामनाएँ!!!"
            ),
            "Gujarati": (
                "\t           સૂચનાઓ::\n"
                "1. કુલ ક્વિઝ સમય: 15:00 મિનિટ\n"
                "2. કુલ પ્રશ્નો: 30\n"
                "3. કુલ ગુણ: 30 પ્રશ્ન x 1 ગુણ = 30 ગુણ\n"
                "4. યોગ્ય વિકલ્પ પસંદ કરો.\n"
                "5. દરેક પ્રશ્ન માટે એક જ તક.\n"
                "6. એકવાર પસંદ કર્યા પછી તેને બદલી શકાતું નથી.\n"
                "\t             શુભેચ્છાઓ!!!"
            ),
            "Kannada": (
                "\t           ಸೂಚನೆಗಳು::\n"
                "1. ಒಟ್ಟು ಕ್ವಿಜ್ ಸಮಯ: 15:00 ನಿಮಿಷ\n"
                "2. ಒಟ್ಟು ಪ್ರಶ್ನೆಗಳು: 30\n"
                "3. ಒಟ್ಟು ಅಂಕಗಳು: 30 ಪ್ರಶ್ನೆ x 1 ಅಂಕ = 30 ಅಂಕಗಳು\n"
                "4. ಸರಿಯಾದ ಆಯ್ಕೆಯನ್ನು ಆಯ್ಕೆಮಾಡಿ.\n"
                "5. ಪ್ರತಿ ಪ್ರಶ್ನೆಗೆ ಒಂದೇ ಅವಕಾಶ.\n"
                "6. ಒಮ್ಮೆ ಆಯ್ಕೆ ಮಾಡಿದ ಮೇಲೆ ಅದನ್ನು ಬದಲಾಯಿಸಲು ಸಾಧ್ಯವಿಲ್ಲ.\n"
                "\t             ಶುಭಾಶಯಗಳು!!!"
            ),
            "Telugu": (
                "\t           సూచనలు::\n"
                "1. మొత్తం క్విజ్ సమయం: 15:00 నిమిషాలు\n"
                "2. మొత్తం ప్రశ్నలు: 30\n"
                "3. మొత్తం స్కోరు: 30 ప్రశ్నలు x 1 మార్కు = 30 మార్కులు\n"
                "4. సరైన ఎంపికను ఎంచుకోండి.\n"
                "5. ప్రతి ప్రశ్నకు ఒక్క అవసరం మాత్రమే.\n"
                "6. ఒకసారి ఎంచుకున్న తర్వాత మార్చలేరు.\n"
                "\t             శుభాకాంక్షలు!!!"
            ),
            "Tamil": (
                "\t           வழிமுறைகள்::\n"
                "1. மொத்த வினாடி வினா நேரம்: 15:00 நிமிடம்\n"
                "2. மொத்த கேள்விகள்: 30\n"
                "3. மொத்த மதிப்பெண்கள்: 30 கேள்வி x 1 மதிப்பெண் = 30 மதிப்பெண்கள்\n"
                "4. சரியான விருப்பத்தைத் தேர்ந்தெடுக்கவும்.\n"
                "5. ஒவ்வொரு கேள்விக்கும் ஒரு வாய்ப்பு மட்டுமே.\n"
                "6. ஒருமுறை தேர்ந்தெடுத்த பிறகு அதை மாற்ற முடியாது.\n"
                "\t             வாழ்த்துகள்!!!"
            ),
            "Malayalam": (
                "\t           നിർദ്ദേശങ്ങൾ::\n"
                "1. മൊത്തം ക്വിസ് സമയം: 15:00 മിനിറ്റ്\n"
                "2. മൊത്തം ചോദ്യങ്ങൾ: 30\n"
                "3. മൊത്തം സ്കോർ: 30 ചോദ്യങ്ങൾ x 1 മാർക്ക് = 30 മാർക്ക്\n"
                "4. ശരിയായ ഓപ്ഷൻ തിരഞ്ഞെടുക്കുക.\n"
                "5. ഓരോ ചോദ്യത്തിനും ഒരു അവസരം മാത്രം.\n"
                "6. ഒരിക്കൽ തിരഞ്ഞെടുക്കുമ്പോൾ അത് മാറ്റാൻ കഴിയില്ല.\n"
                "\t             ആശംസകൾ!!!"
            ),
            "Urdu": (
                "\t           ہدایات::\n"
                "1. کل کوئز کا وقت: 15:00 منٹ\n"
                "2. کل سوالات: 30\n"
                "3. کل اسکور: 30 سوال x 1 نمبر = 30 نمبر\n"
                "4. مناسب آپشن منتخب کریں۔\n"
                "5. ہر سوال کے لیے صرف ایک موقع۔\n"
                "6. ایک بار منتخب کرنے کے بعد اسے تبدیل نہیں کیا جا سکتا۔\n"
                "\t             نیک تمنائیں!!!"
            ),
            "Marathi": (
                "\t           सूचना::\n"
                "1. एकूण क्विझ वेळ: 15:00 मिनिटे\n"
                "2. एकूण प्रश्न: 30\n"
                "3. एकूण गुण: 30 प्रश्न x 1 गुण = 30 गुण\n"
                "4. योग्य पर्याय निवडा.\n"
                "5. प्रत्येक प्रश्नासाठी एकच संधी.\n"
                "6. एकदा निवडल्यानंतर ते बदलता येणार नाही.\n"
                "\t             शुभेच्छा!!!"
            ),
            "Bangla": (
                "\t           নির্দেশাবলী::\n"
                "1. মোট কুইজ সময়: 15:00 মিনিট\n"
                "2. মোট প্রশ্ন: 30\n"
                "3. মোট স্কোর: 30 প্রশ্ন x 1 নম্বর = 30 নম্বর\n"
                "4. সঠিক অপশন নির্বাচন করুন।\n"
                "5. প্রতিটি প্রশ্নের জন্য শুধুমাত্র একটি সুযোগ।\n"
                "6. একবার নির্বাচন করার পরে এটি পরিবর্তন করা যাবে না।\n"
                "\t             শুভকামনা!!!"
            ),
            "Oriya": (
                "\t           ନିର୍ଦ୍ଦେଶନାମା::\n"
                "1. ସମୁଦାୟ କ୍ୱିଜ୍ ସମୟ: 15:00 ମିନିଟ୍\n"
                "2. ସମୁଦାୟ ପ୍ରଶ୍ନ: 30\n"
                "3. ସମୁଦାୟ ଅଙ୍କ: 30 ପ୍ରଶ୍ନ x 1 ଅଙ୍କ = 30 ଅଙ୍କ\n"
                "4. ଠିକ୍ ବିକଳ୍ପ ବାଛନ୍ତୁ।\n"
                "5. ପ୍ରତ୍ୟେକ ପ୍ରଶ୍ନ ପାଇଁ କେବଳ ଗୋଟିଏ ସୁଯୋଗ।\n"
                "6. ଏକଥର ବାଛିଲେ ପରେ ଏହାକୁ ବଦଳାଯିବ ନାହିଁ।\n"
                "\t             ଶୁଭେଚ୍ଛା!!!"
            ),
            "Punjabi": (
                "\t           ਹਦਾਇਤਾਂ::\n"
                "1. ਕੁੱਲ ਕਵਿਜ਼ ਸਮਾਂ: 15:00 ਮਿੰਟ\n"
                "2. ਕੁੱਲ ਪ੍ਰਸ਼ਨ: 30\n"
                "3. ਕੁੱਲ ਸਕੋਰ: 30 ਪ੍ਰਸ਼ਨ x 1 ਅੰਕ = 30 ਅੰਕ\n"
                "4. ਠੀਕ ਵਿਕਲਪ ਚੁਣੋ।\n"
                "5. ਹਰ ਪ੍ਰਸ਼ਨ ਲਈ ਸਿਰਫ ਇੱਕ ਮੌਕਾ।\n"
                "6. ਇੱਕ ਵਾਰੀ ਚੁਣਨ ਤੋਂ ਬਾਅਦ ਇਸਨੂੰ ਬਦਲਿਆ ਨਹੀਂ ਜਾ ਸਕਦਾ।\n"
                "\t             ਸ਼ੁਭਕਾਮਨਾਵਾਂ!!!"
            ),
            "Assamese": (
                "\t           নিৰ্দেশনা::\n"
                "1. মুঠ কুইজ সময়: 15:00 মিনিট\n"
                "2. মুঠ প্ৰশ্ন: 30\n"
                "3. মুঠ স্ক'ৰ: 30 প্ৰশ্ন x 1 নম্বৰ = 30 নম্বৰ\n"
                "4. সঠিক বিকল্প বাছনি কৰক।\n"
                "5. প্ৰতিটো প্ৰশ্নৰ বাবে কেৱল এটা সুযোগ।\n"
                "6. এবাৰ বাছনি কৰিলে, সেয়া সলনি কৰিব নোৱাৰি।\n"
                "\t             শুভেচ্ছা!!!"
            ),
            "Sanskrit": (
                "\t           निर्देशाः::\n"
                "1. कुलः क्विज् समयः: 15:00 निमेषाः\n"
                "2. कुलः प्रश्नाः: 30\n"
                "3. कुलः अंकाः: 30 प्रश्नाः x 1 अंकः = 30 अंकाः\n"
                "4. उचित विकल्पं चयनयन्तु।\n"
                "5. प्रत्येकस्य प्रश्नस्य केवलं एकः अवसरः।\n"
                "6. एकवारं चयन्य पश्चात् तस्य परिवर्तनं न शक्यते।\n"
                "\t             शुभाशयाः!!!"
            )
        }

        lang_instr = instructions.get(self.language_choice, instructions["English"])
        tk.Label(self.intro_frame, text=lang_instr, font=("Arial", 25), justify="left", bg="white").pack(pady=20)

        self.note_label = tk.Label(self.intro_frame, text="", font=("Arial", 29, "bold"), fg="red", bg="white")
        self.note_label.pack(pady=10)

        self.countdown_time = 15
        self.intro_countdown()

    def intro_countdown(self):
        countdown_translations = {
            "English": "You can start the quiz in {} seconds.",
            "Hindi": "आप {} सेकंड में प्रश्नोत्तरी शुरू कर सकते हैं।",
            "Gujarati": "તમે {} સેકંડમાં ક્વિઝ શરૂ કરી શકો છો.",
            "Kannada": "ನೀವು {} ಸೆಕನ್ನೊಳಗೊಳ್ಳಿಕೆಯನ್ನು ಆರಂಭಿಸಬಹುದು.",
            "Telugu": "మీరు {} సెకన్లో క్విజ్ ప్రారంభించవచ్చు.",
            "Tamil": "நீங்கள் {} வினாடியில் க்விஜ் தொடங்கலாம்.",
            "Malayalam": "നിങ്ങള്ക്ക് {} സെക്കൻഡ്കൾക്ക് ക്വിസ് തുടക്കായിരിക്കയോയുണ്ട്.",
            "Urdu": "آپ {} ثانیہ میں کوئز شروع کر سکتے ہیں۔",
            "Marathi": "तुम {} सेकंड मध्ये क्विझ सुरू करू शकता.",
            "Bangla": "আপনি {} সেকেন্ডে কুইজ শুরু করতে পারেন।",
            "Oriya": "ଆପଣଙ୍କୁ {} ସେକନ୍ଡରେ କୁଇଜ ଆରମ୍ଭ କରିପାରିବେ।",
            "Punjabi": "ਤੁ ਕੋ {} ਸਕਿੰਟ ਲਈ ਕੁਇਜ ਸ਼ਰੂ ਕਰ ਸਕੋ।",
            "Assamese": "আপনি {} সেকেন্ডে কুইজ শুরু করতে পারেন।",
            "Sanskrit": "तुम {} सेकण्डमध्ये क्विजं सुरू कर।य शक्यते।"
        }

        if self.countdown_time > 0:
            selected_text = countdown_translations.get(self.language_choice, countdown_translations["English"])
            self.note_label.config(text=selected_text.format(self.countdown_time))
            self.countdown_time -= 1
            self.root.after(1000, self.intro_countdown)
        else:
            self.start_quiz()

    def start_quiz(self):
        self.quiz_running = True
        self.start_time = time()

        for widget in self.main_frame.winfo_children():
            if widget != self.header_frame:
                widget.destroy()

        self.quiz_frame = tk.Frame(self.main_frame, bg="white")
        self.quiz_frame.pack(fill="both", expand=True)

        self.timer_label = tk.Label(self.quiz_frame, text="", font=("Arial", 25), fg="red", bg="white")
        self.timer_label.pack(anchor="nw", padx=20, pady=10)

        self.timer_seconds = 30
        self.display_question()
        self.update_timer()

    def update_timer(self):
        timer_translations = {
            "English": "Time Left: {} seconds",
            "Hindi": "समय शेष: {} सेकंड",
            "Gujarati": "બાકી સમય: {} સેકંડ",
            "Kannada": "ಸಮಯದ ಉಳಿದು: {} ಸೆಕನ್ನೊಳಗೊಳ್ಳಿಕೆ",
            "Telugu": "సమయం మినిమిన్లో: {} సెకన్లు",
            "Tamil": "நேரம் மீதி: {} வினாடி",
            "Malayalam": "സമയം ശേഷം: {} സെക്കൻഡ്",
            "Urdu": "زمانہ باقی: {} ثانیہ",
            "Marathi": "समय उरवले: {} सेकंड",
            "Bangla": "বাকি সময়: {} সেকেন্ড",
            "Oriya": "ବାକି ସମଯ଼: {} ସେକନ୍ଡ",
            "Punjabi": "ਬਾਕੀ ਸਮਾਂ: {} ਸਕਿੰਟ",
            "Assamese": "বাকি সময়: {} সেকেন্ড",
            "Sanskrit": "समय उरवले: {} सेकण्ड"
        }
       
        if not self.quiz_running:
            return
        if self.timer_seconds > 0:
            selected_text = timer_translations.get(self.language_choice, timer_translations["English"])
            self.timer_label.config(text=selected_text.format(self.timer_seconds))
            self.timer_seconds -= 1
            self.root.after(1000, self.update_timer)
        else:
            self.user_answers.append(None)
            self.current_question_index += 1
            self.timer_seconds = 30
            self.display_question()
            self.update_timer()

    def display_question(self):
        for widget in self.quiz_frame.winfo_children():
            if widget != self.timer_label:
                widget.destroy()

        if self.current_question_index >= len(self.selected_questions):
            self.show_result()
            return

        question = self.selected_questions[self.current_question_index]

        main_frame = tk.Frame(self.quiz_frame, bg="white")
        main_frame.pack(fill="both", expand=True)

        # Grid 1 Left
        grid1 = tk.Frame(main_frame, bg="white")
        grid1.place(relx=0, rely=0, relwidth=0.6, relheight=1)

        #  Subdiv
        question_frame = tk.Frame(grid1, bg="white")
        question_frame.place(relx=0, rely=0, relwidth=1, relheight=0.35)

        options_frame = tk.Frame(grid1, bg="white")
        options_frame.place(relx=0, rely=0.35, relwidth=1, relheight=0.65)

        # Question
        question_label = tk.Label(question_frame,
                                text=f"Q{self.current_question_index + 1}: {question['question']}",
                                font=("Arial", 24),
                                wraplength=850,
                                justify="left",
                                anchor="w",
                                bg="white")
        question_label.pack(fill="both", expand=True, padx=10, pady=5)

        # Options 
        options = ['option1', 'option2', 'option3', 'option4']
        positions = [(0, 0), (0, 1), (1, 0), (1, 1)]
        btn_font = ("Arial", 26)

        for i, opt in enumerate(options):
            opt_text = question[opt]
            btn = tk.Button(options_frame,
                            text=opt_text,
                            font=btn_font,
                            bg="#e4972c",
                            fg="white",
                            activebackground="#e76f51",
                            activeforeground="white",
                            relief="flat",
                            wraplength=350,
                            command=lambda selected=opt_text: self.select_option(selected))
            row, col = positions[i]
            btn.grid(row=row, column=col, sticky="nsew", padx=20, pady=20)

        for i in range(2):
            options_frame.grid_rowconfigure(i, weight=1)
            options_frame.grid_columnconfigure(i, weight=1)
        options_frame.grid_rowconfigure(2, weight=1)

        # Grid 3 Right 
        grid3 = tk.Frame(main_frame, bg="white")
        grid3.place(relx=0.6, rely=0, relwidth=0.4, relheight=1)

        # Create a frame for media (image or audio)
        media_frame = tk.Frame(grid3, bg="white")
        media_frame.pack(fill="both", expand=True)

        # Check for image
        question_number = question["question_number"]
        image_file = BASE_DIR / "images" / f"{question_number}.png"
        
        # Get audio file path from the question data
        audio_file = None
        if 'audio' in question and question['audio']:
            # Use the audio filename directly from the Excel file
            audio_file = BASE_DIR / "audio" / str(question['audio'])
        else:
            # Fallback to old method if audio column is not present
            audio_file = BASE_DIR / "audio" / f"{question_number}.mp3"

        if image_file.exists():
            try:
                img = Image.open(image_file)
                max_width = 600
                max_height = 900
                original_width, original_height = img.size
                scale = min(max_width / original_width, max_height / original_height, 1.0)
                new_size = (int(original_width * scale), int(original_height * scale))

                img = img.resize(new_size, Image.Resampling.LANCZOS)
                self.q_img = ImageTk.PhotoImage(img)

                img_label = tk.Label(media_frame, image=self.q_img, bg="white")
                img_label.pack(expand=True)
            except Exception as e:
                print(f"Error loading image: {e}")

        # Check for audio
        if audio_file.exists():
            try:
                # Create audio control buttons
                audio_controls = tk.Frame(media_frame, bg="white")
                audio_controls.pack(pady=10)

                play_button = tk.Button(audio_controls,
                                      text="Play Audio",
                                      font=("Arial", 16),
                                      bg="#4CAF50",
                                      fg="white",
                                      relief="flat",
                                      command=lambda: self.play_audio(audio_file))
                play_button.pack(side="left", padx=5)

                stop_button = tk.Button(audio_controls,
                                      text="Stop Audio",
                                      font=("Arial", 16),
                                      bg="#f44336",
                                      fg="white",
                                      relief="flat",
                                      command=self.stop_audio)
                stop_button.pack(side="left", padx=5)

            except Exception as e:
                print(f"Error setting up audio controls: {e}")

    def play_audio(self, audio_file):
        try:
            # Stop any currently playing audio
            self.stop_audio()
            
            # Load and play the new audio
            pygame.mixer.music.load(str(audio_file))
            pygame.mixer.music.play()
            self.is_playing = True
            self.current_audio = audio_file
        except Exception as e:
            print(f"Error playing audio: {e}")

    def stop_audio(self):
        try:
            if self.is_playing:
                pygame.mixer.music.stop()
                self.is_playing = False
                self.current_audio = None
        except Exception as e:
            print(f"Error stopping audio: {e}")

    def select_option(self, selected_option):
        # Stop any playing audio before moving to next question
        self.stop_audio()
        self.user_answers.append(selected_option)
        self.current_question_index += 1
        self.timer_seconds = 30
        self.display_question()

    def get_top_users(self):
        try:
            if not USER_FILE.exists():
                print("users.xlsx file not found")
                return [], None

            # Read the Excel file
            df = pd.read_excel(USER_FILE)
            if df.empty:
                print("No data found in users.xlsx")
                return [], None

            # Ensure required columns exist
            required_columns = ['Name', 'Email', 'Score', 'Time', 'Language']
            if not all(col in df.columns for col in required_columns):
                print("Missing required columns in users.xlsx")
                return [], None

            # Convert MM:SS time format to seconds
            def time_to_seconds(time_str):
                try:
                    if isinstance(time_str, str):
                        minutes, seconds = map(int, time_str.split(':'))
                        return minutes * 60 + seconds
                    return float('inf')
                except:
                    return float('inf')

            df['time_seconds'] = df['Time'].apply(time_to_seconds)

            # Sort by Score (desc) then Time (asc)
            df_sorted = df.sort_values(by=['Score', 'time_seconds'], ascending=[False, True]).reset_index(drop=True)

            # Prepare top 5 users
            top_users_list = []
            for _, row in df_sorted.head(5).iterrows():
                top_users_list.append((
                    str(row['Name']),
                    int(row['Score']),
                    str(row['Time'])
                ))

            # Find the current user's row
            current_user_index = None
            current_user_data = None

            for idx, row in df_sorted.iterrows():
                if str(row['Name']).strip().lower() == str(self.user_name).strip().lower() and \
                str(row['Email']).strip().lower() == str(self.email).strip().lower():
                    current_user_index = idx
                    current_user_data = row.copy()
                    current_user_data['Rank'] = idx + 1  # 1-based rank
                    break

            return top_users_list, current_user_data

        except Exception as e:
            print(f"Error getting top users: {e}")
            return [], None

    def show_result(self):
        # Stop any playing audio when showing results
        self.stop_audio()

        total_score = 0
        for idx, ans in enumerate(self.user_answers):
            if ans == self.selected_questions[idx]["answer"]:
                total_score += 1

        end_time = time()
        time_taken_seconds = round(end_time - self.start_time)
        formatted_time = strftime("%M:%S", gmtime(time_taken_seconds))

        self.save_user_result(total_score, formatted_time)

        selected_lang = translations.get(self.language_choice, translations["English"])

        main_container = tk.Frame(self.main_frame, bg="white")
        main_container.pack(fill="both", expand=True, padx=20, pady=10)

        user_results = tk.Frame(main_container, bg="white")
        user_results.pack(side="left", fill="both", expand=True, padx=10)

        thank_you_label = tk.Label(user_results,
                                text=selected_lang["thank_you"].format(self.user_name),
                                font=("Arial", 35, "bold"),
                                fg="green",
                                bg="white")
        thank_you_label.pack(pady=20)

        score_label = tk.Label(user_results,
                            text=selected_lang["score_display"].format(total_score),
                            font=("Arial", 35),
                            fg="green",
                            bg="white")
        score_label.pack(pady=10)

        time_label = tk.Label(user_results,
                            text=selected_lang["time_taken"].format(formatted_time),
                            font=("Arial", 30),
                            bg="white")
        time_label.pack(pady=10)

        leaderboard_frame = tk.Frame(main_container, bg="white", highlightbackground="#e0e0e0", highlightthickness=1, bd=0)
        leaderboard_frame.pack(side="right", fill="both", expand=True, padx=10)

        tk.Label(leaderboard_frame,
                text=selected_lang["leaderboard"],
                font=("Arial", 25, "bold"),
                bg="white").pack(pady=10)

        try:
            top_users, current_user_data = self.get_top_users()

            if not top_users:
                tk.Label(leaderboard_frame,
                        text=selected_lang["no_leaderboard"],
                        font=("Arial", 18),
                        bg="white").pack(pady=20)
            else:
                # Treeview for leaderboard
                columns = ("rank", "name", "score", "time")
                tree = ttk.Treeview(leaderboard_frame, columns=columns, show="headings", height=6)
                tree.heading("rank", text=selected_lang["rank"])
                tree.heading("name", text=selected_lang["name"])
                tree.heading("score", text=selected_lang["score_header"])
                tree.heading("time", text=selected_lang["time"])
                tree.column("rank", width=60, anchor="center")
                tree.column("name", width=150, anchor="center")
                tree.column("score", width=80, anchor="center")
                tree.column("time", width=80, anchor="center")
                tree.pack(padx=10, pady=10, fill="x")

                # Insert top users
                highlight_row = None
                for i, (name, score, time_taken) in enumerate(top_users, 1):
                    values = (str(i), name, str(score), time_taken)
                    row_id = tree.insert("", "end", values=values)
                    if current_user_data is not None and name == current_user_data["Name"]:
                        highlight_row = row_id
                # Highlight current user if in top 5
                if highlight_row:
                    tree.tag_configure('highlight', background='#e8f5e9')
                    tree.item(highlight_row, tags=('highlight',))

                # If current user not in top 5, show their standing below
                if current_user_data is not None and current_user_data["Name"] not in [u[0] for u in top_users]:
                    separator = tk.Frame(leaderboard_frame, height=2, bg="#e0e0e0")
                    separator.pack(fill="x", padx=5, pady=10)

                    tk.Label(leaderboard_frame,
                            text=selected_lang["your_standing"],
                            font=("Arial", 18, "bold"),
                            bg="white").pack(pady=5)

                    # Treeview for current user
                    user_tree = ttk.Treeview(leaderboard_frame, columns=columns, show="headings", height=1)
                    user_tree.heading("rank", text=selected_lang["rank"])
                    user_tree.heading("name", text=selected_lang["name"])
                    user_tree.heading("score", text=selected_lang["score_header"])
                    user_tree.heading("time", text=selected_lang["time"])
                    user_tree.column("rank", width=60, anchor="center")
                    user_tree.column("name", width=150, anchor="center")
                    user_tree.column("score", width=80, anchor="center")
                    user_tree.column("time", width=80, anchor="center")
                    user_tree.pack(padx=10, pady=5, fill="x")
                    user_tree.insert("", "end", values=(str(current_user_data["Rank"]), current_user_data["Name"], str(current_user_data["Score"]), current_user_data["Time"]))

        except Exception as e:
            print(f"Error displaying leaderboard: {e}")
            tk.Label(leaderboard_frame,
                    text=selected_lang["error_loading"],
                    font=("Arial", 18),
                    bg="white").pack(pady=20)

        tk.Button(self.main_frame, text=selected_lang["restart"], font=("Arial", 25),
                command=self.reset_quiz).pack(pady=20)

        review_frame = tk.Frame(self.main_frame, bg="white")
        review_frame.pack(fill="both", expand=True, padx=20, pady=10)

        canvas = tk.Canvas(review_frame, bg="white")
        scrollbar = ttk.Scrollbar(review_frame, orient="vertical", command=canvas.yview)
        scroll_frame = tk.Frame(canvas, bg="white")

        scroll_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scroll_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        for i, q in enumerate(self.selected_questions):
            correct = q['answer']
            selected = self.user_answers[i] if self.user_answers[i] else selected_lang["no_answer"]
            color = "green" if selected == correct else "red"

            tk.Label(scroll_frame,
                    text=f"Q{i+1}: {q['question']}",
                    font=("Arial", 21, "bold"),
                    wraplength=1000,
                    justify="left",
                    bg="white").pack(anchor="w", padx=20, pady=5)

            tk.Label(scroll_frame,
                    text=selected_lang["your_answer"].format(selected),
                    font=("Arial", 21),
                    fg=color,
                    bg="white").pack(anchor="w", padx=40)

            tk.Label(scroll_frame,
                    text=selected_lang["correct_answer"].format(correct),
                    font=("Arial", 21),
                    fg="blue",
                    bg="white").pack(anchor="w", padx=40, pady=(0, 10))


    def save_user_result(self, score, formatted_time):
        try:
            # Get current local date and time separately
            current_datetime = datetime.now()
            current_date = current_datetime.strftime("%Y-%m-%d")
            current_time = current_datetime.strftime("%H:%M:%S")
            
            # Convert selected topics list to a comma-separated string
            selected_topics_str = ", ".join(self.selected_topics)
            
            # Create DataFrame for new user data
            new_data = pd.DataFrame({
                'Name': [self.user_name],
                'Email': [self.email],
                'Score': [score],
                'Time': [formatted_time],
                'Language': [self.language_choice],
                'Date': [current_date],
                'Time_Started': [current_time],
                'SelectedTopics': [selected_topics_str]
            })

            if USER_FILE.exists():
                # Read existing data
                existing_df = pd.read_excel(USER_FILE)
                
                # Append new data
                updated_df = pd.concat([existing_df, new_data], ignore_index=True)
            else:
                updated_df = new_data

            # Save to Excel
            updated_df.to_excel(USER_FILE, index=False)
            
        except Exception as e:
            print(f"Error saving user data: {e}")

if __name__ == "__main__":
    root = tk.Tk()
    app = QuizApp(root)
    root.mainloop()