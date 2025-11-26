# AI-Powered-Proposal-Contract-Generator

# AI-Powered Proposal & Contract Generator

A comprehensive Python application that leverages Google's Gemini AI to automatically generate professional business documents including project proposals, service contracts, scope of work documents, and terms & conditions. Perfect for freelancers, consultants, and small businesses looking to streamline their client documentation process.


## ✨ Features

- **AI-Powered Generation**: Uses Google Gemini 2.5 Flash (with automatic fallback to alternative models) to generate contextually appropriate documents
- **Four Document Types**: Generate proposals, scope of work, contracts, and terms & conditions in one go
- **Web Interface**: Beautiful, user-friendly Gradio interface with real-time progress tracking
- **Word Export**: Automatically converts generated documents to Microsoft Word (.docx) format
- **Customizable**: Optional fields for company name and client name to personalize documents
- **Professional Formatting**: Clean markdown output with proper structure, headings, and lists
- **Progress Tracking**: Real-time status updates during document generation
- **Responsive Design**: Modern, gradient-based UI with intuitive navigation

## 🔧 Prerequisites

- Python 3.8 or higher
- Google API Key for Gemini AI ([Get one here](https://makersuite.google.com/app/apikey))
- Internet connection (for API calls)

## 📦 Installation

1. **Clone or download the repository** 

2. **Install required dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

## ⚙️ Configuration

### Setting Up Your Google API Key

1. **Get your API key**:
   - Visit [Google AI Studio](https://makersuite.google.com/app/apikey)
   - Sign in with your Google account
   - Create a new API key

2. **Configure the API key**:

   **Option A: Using a `.env` file (Recommended)**
   
   Create a `.env` file in the same directory as `proposal_contract_generator.py`:
   ```
   GOOGLE_API_KEY=your_api_key_here
   ```
   


## 🚀 Usage

### Starting the Application

1. **Run the script**:
   ```bash
   python proposal_contract_generator.py
   ```

2. **Access the web interface**:
   - The application will start a local web server
   - Open your browser and navigate to: `http://localhost:7860`
   - The interface will be available on all network interfaces (`0.0.0.0:7860`)

## 👨‍💻 Author

**Selim Ben Haj Braiek**  
🎓 Master’s Student in **Data Science & Artificial Intelligence**  
🏫 *Budapest University of Technology and Economics (BME)*  
 
---

## 🪪 License

This project is licensed under the **MIT License**.  
You’re free to use, modify, and share it for **educational or personal purposes**.  
If you find it useful, feel free to ⭐ star the repo and share it with others! 🚀  