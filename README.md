# Quiz Platform for IPR Kiosks

An interactive, multilingual quiz application designed for Institute for Plasma Research (IPR) kiosks. This application supports 13 Indian languages and provides a comprehensive quiz experience with multimedia support, leaderboards, and detailed result reviews.

## Features

- 🌍 **Multilingual Support**: Supports 13 languages including English, Hindi, Gujarati, Kannada, Telugu, Tamil, Malayalam, Urdu, Marathi, Bangla, Oriya, Punjabi, Assamese, and Sanskrit
- 📊 **Topic-based Questions**: Questions organized by complexity levels (Default, Beginner, Advance, Professional)
- 🎨 **Modern GUI**: Built with Tkinter featuring a clean and intuitive user interface
- 🖼️ **Multimedia Support**: 
  - Image support for questions
  - Audio playback functionality
- ⏱️ **Timer System**: 30 seconds per question with overall quiz timer
- 📈 **Leaderboard**: Tracks top 5 performers with user rankings
- 📝 **Result Review**: Detailed review of all questions with correct/incorrect answers
- 💾 **Data Persistence**: Saves user results to Excel files
- ✅ **Form Validation**: Email and name validation with real-time feedback

## Requirements

- Python 3.7 or higher
- Required Python packages (see `requirements.txt`)

## Installation

1. Clone the repository:
```bash
git clone https://github.com/Achanta-Sai-Pranav/Quiz_Platform_For_IPR_Kiosks.git
cd Quiz_Platform_For_IPR_Kiosks
```

2. Install dependencies:
```bash
pip install -r requirements.txt
```

## Project Structure

```
Quiz_Platform_For_IPR_Kiosks/
├── quiz_pro.py          # Main application file
├── questions.xlsx       # Excel file containing quiz questions
├── users.xlsx          # Excel file storing user results
├── iprlogo.png        # IPR logo image
├── images/            # Directory for question images
│   └── [question_number].png
├── audio/             # Directory for question audio files
│   └── [audio_files].mp3
├── requirements.txt   # Python dependencies
├── README.md         # This file
├── LICENSE           # License file
└── .gitignore       # Git ignore file
```

## Usage

1. Ensure you have the required files:
   - `questions.xlsx` with questions organized by language sheets
   - `iprlogo.png` for the logo
   - `images/` folder with question images (optional)
   - `audio/` folder with audio files (optional)

2. Run the application:
```bash
python quiz_pro.py
```

3. Fill in the user form:
   - Enter your full name
   - Enter your email address
   - Select your preferred language
   - Select topics from each complexity level

4. Start the quiz and answer questions within the time limit

5. View your results, leaderboard position, and review answers

## Excel File Format

### questions.xlsx
The Excel file should contain multiple sheets, one for each language. Each sheet should have the following columns:
- `question_number`: Unique identifier for the question
- `question`: The question text
- `option1`, `option2`, `option3`, `option4`: Answer options
- `answer`: Correct answer (must match one of the options)
- `topics`: Topic/category of the question
- `complexity`: Complexity level (Default, Beginner, Advance, Professional)
- `audio`: Audio filename (optional)

### users.xlsx
This file is automatically created and updated. It contains:
- `Name`: User's name
- `Email`: User's email
- `Score`: Quiz score
- `Time`: Time taken (MM:SS format)
- `Language`: Selected language
- `Date`: Date of attempt
- `Time_Started`: Start time
- `SelectedTopics`: Comma-separated list of selected topics

## Quiz Rules

- Total quiz time: 15 minutes
- Total questions: 30 (5 questions per selected topic)
- Time per question: 30 seconds
- Scoring: 1 mark per correct answer
- Only one attempt per question
- Answers cannot be changed once selected

## Supported Languages

1. English
2. Hindi (हिंदी)
3. Gujarati (ગુજરાતી)
4. Kannada (ಕನ್ನಡ)
5. Telugu (తెలుగు)
6. Tamil (தமிழ்)
7. Malayalam (മലയാളം)
8. Urdu (اردو)
9. Marathi (मराठी)
10. Bangla (বাংলা)
11. Oriya (ଓଡ଼ିଆ)
12. Punjabi (ਪੰਜਾਬੀ)
13. Assamese (অসমীয়া)
14. Sanskrit (संस्कृतम्)

## Development

### Dependencies
- `tkinter`: GUI framework (usually included with Python)
- `pandas`: Excel file handling
- `openpyxl`: Excel file reading/writing
- `PIL` (Pillow): Image processing
- `pygame`: Audio playback

## Contributing

Contributions are welcome! Please feel free to submit a Pull Request.

## License

This project is licensed under the MIT License - see the LICENSE file for details.

## Author

**Achanta Sai Pranav**

## Acknowledgments

- Institute for Plasma Research (IPR)
- All contributors and testers

## Support

For issues, questions, or contributions, please open an issue on the GitHub repository.

