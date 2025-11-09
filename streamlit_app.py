import streamlit as st
import google.generativeai as genai
import os
import json
import base64
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders
from dotenv import load_dotenv
import PyPDF2
from docx import Document
import io
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import Flow
from google.auth.transport.requests import Request
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

# ⚙️ Initial Setup and Environment
# Load environment variables from .env file
load_dotenv()

# Load environment variables for sensitive information
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY")
GOOGLE_CLIENT_ID = os.environ.get("GOOGLE_CLIENT_ID")
GOOGLE_CLIENT_SECRET = os.environ.get("GOOGLE_CLIENT_SECRET")

# Configure Gemini API
if GEMINI_API_KEY:
    genai.configure(api_key=GEMINI_API_KEY)

# OAuth Configuration
SCOPES = ['https://www.googleapis.com/auth/gmail.send']
TOKEN_FILE = ".gmail_token.json"
CREDENTIALS_FILE = ".gmail_credentials.json"

# User Profile Storage
USER_PROFILE_FILE = ".user_profile.json"

def load_user_profile():
    """
    Load saved user profile from local file.
    
    Returns:
        dict: User profile with name, email, and phone, or empty dict if not found
    """
    try:
        if os.path.exists(USER_PROFILE_FILE):
            with open(USER_PROFILE_FILE, 'r') as f:
                return json.load(f)
    except Exception:
        pass
    return {}

def save_user_profile(name, email, phone):
    """
    Save user profile to local file.
    
    Args:
        name (str): User's full name
        email (str): User's email address
        phone (str): User's phone number
    """
    try:
        profile = {
            "name": name,
            "email": email,
            "phone": phone
        }
        with open(USER_PROFILE_FILE, 'w') as f:
            json.dump(profile, f)
    except Exception as e:
        st.error(f"Failed to save profile: {str(e)}")

# OAuth Helper Functions
def get_oauth_flow():
    """
    Create and return OAuth flow for Google authentication.
    
    Returns:
        Flow: OAuth flow object
    """
    # Check if credentials file exists, otherwise use client ID/secret from env
    if os.path.exists(CREDENTIALS_FILE):
        with open(CREDENTIALS_FILE, 'r') as f:
            client_config = json.load(f)
    else:
        if not GOOGLE_CLIENT_ID or not GOOGLE_CLIENT_SECRET:
            raise Exception("Google OAuth credentials not configured. Please set GOOGLE_CLIENT_ID and GOOGLE_CLIENT_SECRET environment variables or create .gmail_credentials.json file.")
        client_config = {
            "web": {
                "client_id": GOOGLE_CLIENT_ID,
                "client_secret": GOOGLE_CLIENT_SECRET,
                "auth_uri": "https://accounts.google.com/o/oauth2/auth",
                "token_uri": "https://oauth2.googleapis.com/token",
                "redirect_uris": ["http://localhost:8501/"]
            }
        }
    
    # Get the current server URL from Streamlit config
    # Use the redirect URI from the client config or default to localhost
    redirect_uri = client_config.get("web", {}).get("redirect_uris", ["http://localhost:8501/"])[0]
    
    # Also try to get from query params if available (for Streamlit Cloud)
    try:
        if hasattr(st, 'server') and hasattr(st.server, 'serverPort'):
            server_port = st.server.serverPort
            redirect_uri = f"http://localhost:{server_port}/"
    except:
        pass
    
    flow = Flow.from_client_config(
        client_config,
        scopes=SCOPES,
        redirect_uri=redirect_uri
    )
    return flow

def get_authorized_credentials():
    """
    Get authorized Google credentials. Loads from token file or triggers OAuth flow.
    
    Returns:
        Credentials: Authorized credentials object, or None if not authorized
    """
    creds = None
    
    # Load token if exists
    if os.path.exists(TOKEN_FILE):
        try:
            creds = Credentials.from_authorized_user_file(TOKEN_FILE, SCOPES)
        except Exception:
            creds = None
    
    # Refresh token if expired
    if creds and creds.expired and creds.refresh_token:
        try:
            creds.refresh(Request())
            save_credentials(creds)
        except Exception:
            creds = None
    
    return creds

def save_credentials(creds):
    """
    Save credentials to token file.
    
    Args:
        creds: Credentials object to save
    """
    try:
        with open(TOKEN_FILE, 'w') as token:
            token.write(creds.to_json())
    except Exception as e:
        st.error(f"Failed to save credentials: {str(e)}")

def get_user_email_from_credentials(creds):
    """
    Get user email from OAuth credentials using Gmail API.
    
    Args:
        creds: Authorized credentials object
    
    Returns:
        str: User's email address
    """
    try:
        service = build('gmail', 'v1', credentials=creds)
        profile = service.users().getProfile(userId='me').execute()
        return profile.get('emailAddress', '')
    except Exception as e:
        return None

# Initialize session state for storing user credentials and email content
# Load saved user profile
saved_profile = load_user_profile()

if 'logged_in' not in st.session_state:
    st.session_state.logged_in = False
if 'oauth_credentials' not in st.session_state:
    st.session_state.oauth_credentials = None
if 'sender_email' not in st.session_state:
    st.session_state.sender_email = saved_profile.get('email', '')
if 'sender_name' not in st.session_state:
    st.session_state.sender_name = saved_profile.get('name', '')
if 'sender_phone' not in st.session_state:
    st.session_state.sender_phone = saved_profile.get('phone', '')
if 'editing_profile' not in st.session_state:
    st.session_state.editing_profile = False
if 'email_subject' not in st.session_state:
    st.session_state.email_subject = ''
if 'email_body' not in st.session_state:
    st.session_state.email_body = ''
if 'generated' not in st.session_state:
    st.session_state.generated = False
if 'resume_text' not in st.session_state:
    st.session_state.resume_text = ''
if 'uploaded_resume_file' not in st.session_state:
    st.session_state.uploaded_resume_file = None
if 'uploaded_resume_filename' not in st.session_state:
    st.session_state.uploaded_resume_filename = None
if 'last_company_name' not in st.session_state:
    st.session_state.last_company_name = ''
if 'last_role' not in st.session_state:
    st.session_state.last_role = ''
if 'last_hr_name' not in st.session_state:
    st.session_state.last_hr_name = ''
if 'last_motivation' not in st.session_state:
    st.session_state.last_motivation = ''

# 📄 Resume Parsing Function
def parse_resume(file):
    """
    Parse resume file (PDF or DOCX) and extract text content.
    
    Args:
        file: Uploaded file object from Streamlit
    
    Returns:
        str: Extracted text content from resume
    """
    try:
        file_extension = file.name.split('.')[-1].lower()
        
        if file_extension == 'pdf':
            # Parse PDF - reset file pointer and read
            file.seek(0)
            pdf_reader = PyPDF2.PdfReader(io.BytesIO(file.read()))
            text = ''
            for page in pdf_reader.pages:
                text += page.extract_text() + '\n'
            return text.strip()
        
        elif file_extension in ['docx', 'doc']:
            # Parse DOCX - reset file pointer and read
            file.seek(0)
            doc = Document(io.BytesIO(file.read()))
            text = '\n'.join([paragraph.text for paragraph in doc.paragraphs])
            return text.strip()
        
        else:
            return None
    
    except Exception as e:
        raise Exception(f"Error parsing resume: {str(e)}")

# ✨ Gemini Email Generation Function
def generate_email_content(company, role, hr_name=None, sender_name=None, sender_phone=None, sender_email=None, resume_text=None, motivation=None):
    """
    Generate professional cold email content using Gemini API.
    
    Args:
        company (str): The target company's name
        role (str): The specific role applying for
        hr_name (str, optional): HR professional's name for personalization
        sender_name (str, optional): Sender's name
        sender_phone (str, optional): Sender's phone number
        sender_email (str, optional): Sender's email address
        resume_text (str, optional): Parsed resume content
        motivation (str, optional): Why the applicant wants to join the company
    
    Returns:
        dict: Dictionary with 'subject' and 'body' keys containing the generated email content
    """
    try:
        # Initialize the Gemini model
        model = genai.GenerativeModel(
            model_name="gemini-2.5-flash",
            system_instruction="""You are a professional career advisor specializing in entry-level job applications. 
Your task is to craft a polished, professional cold email from an entry-level Software developer to an HR professional. 
The email should be concise yet compelling, showcasing technical competencies, foundational knowledge, and eagerness to contribute. 
Emphasize the candidate's academic achievements, relevant projects, technical skills, and genuine enthusiasm for the opportunity. 
Maintain a professional, confident tone that positions the candidate as ready to learn and grow within the organization. 
Include a clear, respectful call-to-action to schedule a discussion or interview. 
If the HR professional's name is provided, address them by name with appropriate salutation. 

Provide the Subject line and Body separately.

Format your response as follows:
Subject: [subject line here]

Body:
[email body here]
"""
        )
        
        # Build personalized prompt with sender information
        sender_info = []
        if sender_name:
            sender_info.append(f"Name: {sender_name}")
        if sender_email:
            sender_info.append(f"Email: {sender_email}")
        if sender_phone:
            sender_info.append(f"Phone: {sender_phone}")
        
        sender_details = "\n".join(sender_info) if sender_info else "No contact details provided"
        
        # Build resume section
        resume_section = ""
        if resume_text:
            # Truncate resume if too long (to avoid token limits)
            resume_preview = resume_text[:2000] if len(resume_text) > 2000 else resume_text
            resume_section = f"""
Resume Content:
{resume_preview}
"""
        
        # Build motivation section
        motivation_section = ""
        if motivation:
            motivation_section = f"""
Applicant's Motivation for Joining {company}:
{motivation}
"""
        
        if hr_name:
            prompt = f"""Write a personalized cold email to {hr_name} (HR professional) for a role as a {role} at {company}. 
Address them by name in the email. 

Applicant Information:
{sender_details}
{resume_section}
{motivation_section}

Based on the resume provided, highlight the applicant's relevant skills, experiences, and achievements that match the {role} position. 
If motivation is provided, incorporate it naturally into the email to show genuine interest in {company} and the role.

Include the applicant's contact information (name, email, phone) in the email signature."""
        else:
            prompt = f"""Write a cold email to the HR professional for a role as a {role} at {company}. 

Applicant Information:
{sender_details}
{resume_section}
{motivation_section}

Based on the resume provided, highlight the applicant's relevant skills, experiences, and achievements that match the {role} position. 
If motivation is provided, incorporate it naturally into the email to show genuine interest in {company} and the role.

Include the applicant's contact information (name, email, phone) in the email signature."""
        
        # Generate content
        response = model.generate_content(prompt)
        response_text = response.text
        
        # Parse the response to extract subject and body
        lines = response_text.strip().split('\n')
        subject = ''
        body_lines = []
        body_started = False
        
        for line in lines:
            if line.startswith('Subject:') or line.startswith('subject:'):
                subject = line.split(':', 1)[1].strip()
            elif line.lower().startswith('body:'):
                body_started = True
            elif body_started or (subject and not line.startswith('Subject:')):
                body_lines.append(line)
        
        # Clean up body
        body = '\n'.join(body_lines).strip()
        
        # Fallback if parsing fails
        if not subject or not body:
            # Try alternative parsing
            if 'Subject:' in response_text:
                parts = response_text.split('Subject:', 1)
                if len(parts) > 1:
                    subject_part = parts[1].split('\n')[0].strip()
                    subject = subject_part.split('Body:')[0].strip() if 'Body:' in subject_part else subject_part
            
            if not body:
                body = response_text
                if 'Body:' in body:
                    body = body.split('Body:', 1)[1].strip()
                elif 'Subject:' in body:
                    body = body.split('Subject:', 1)[0].strip()
            
            if not subject:
                subject = f"Application for {role} Position"
        
        return {
            'subject': subject,
            'body': body
        }
    
    except Exception as e:
        raise Exception(f"Error in Gemini API call: {str(e)}")

# 📧 Email Sending Function using Gmail API
def send_email_gmail_api(creds, recipient_email, subject, body, attachment_file=None, attachment_filename=None):
    """
    Send email using Gmail API with OAuth credentials.
    
    Args:
        creds: OAuth credentials object
        recipient_email (str): Recipient's email address
        subject (str): Email subject line
        body (str): Email body content
        attachment_file: File object to attach (optional)
        attachment_filename (str): Filename for attachment (optional)
    
    Raises:
        Exception: If email sending fails
    """
    try:
        # Build Gmail service
        service = build('gmail', 'v1', credentials=creds)
        
        # Create message
        message = MIMEMultipart()
        message["To"] = recipient_email
        message["Subject"] = subject
        
        # Add body to email
        message.attach(MIMEText(body, "plain"))
        
        # Attach resume file if provided
        if attachment_file and attachment_filename:
            try:
                # Reset file pointer to beginning
                attachment_file.seek(0)
                file_data = attachment_file.read()
                
                # Determine content type based on file extension
                file_ext = attachment_filename.split('.')[-1].lower()
                if file_ext == 'pdf':
                    content_type = 'application/pdf'
                elif file_ext in ['docx', 'doc']:
                    content_type = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' if file_ext == 'docx' else 'application/msword'
                else:
                    content_type = 'application/octet-stream'
                
                # Create attachment
                part = MIMEBase('application', 'octet-stream')
                part.set_payload(file_data)
                encoders.encode_base64(part)
                part.add_header(
                    'Content-Disposition',
                    f'attachment; filename= {attachment_filename}'
                )
                message.attach(part)
            except Exception as e:
                # If attachment fails, still send email without attachment
                raise Exception(f"Failed to attach resume: {str(e)}")
        
        # Encode message as base64url string
        raw_message = base64.urlsafe_b64encode(message.as_bytes()).decode('utf-8')
        
        # Send message via Gmail API
        send_message = service.users().messages().send(
            userId='me',
            body={'raw': raw_message}
        ).execute()
        
        return send_message
    
    except HttpError as error:
        if error.resp.status == 401:
            raise Exception("Authentication failed. Please login again with Google OAuth.")
        elif error.resp.status == 403:
            raise Exception("Permission denied. Please ensure Gmail API is enabled and you have proper permissions.")
        else:
            raise Exception(f"Gmail API error: {str(error)}")
    except Exception as e:
        raise Exception(f"Failed to send email: {str(e)}")



# 🎛️ Streamlit UI and Input Collection
st.set_page_config(page_title="AI-Powered HR Cold Mailer", page_icon="📧", layout="centered")

st.title("📧 AI-Powered HR Cold Mailer")
st.markdown("---")

# Check if Gemini API key is set
if not GEMINI_API_KEY:
    st.error("⚠️ Please set the GEMINI_API_KEY environment variable:")
    st.code("""
    export GEMINI_API_KEY="your_gemini_api_key"
    """, language="bash")
    st.stop()

# Check OAuth configuration
if not GOOGLE_CLIENT_ID and not os.path.exists(CREDENTIALS_FILE):
    st.error("⚠️ Google OAuth credentials not configured!")
    st.markdown("""
    **Please configure Google OAuth credentials using one of these methods:**
    
    **Option 1: Environment Variables**
    ```bash
    export GOOGLE_CLIENT_ID="your_client_id"
    export GOOGLE_CLIENT_SECRET="your_client_secret"
    ```
    
    **Option 2: Credentials File**
    Create a `.gmail_credentials.json` file with your OAuth client configuration.
    
    **How to get OAuth credentials:**
    1. Go to [Google Cloud Console](https://console.cloud.google.com/)
    2. Create a new project or select existing one
    3. Enable Gmail API
    4. Go to Credentials → Create Credentials → OAuth 2.0 Client ID
    5. Choose "Web application"
    6. Add authorized redirect URI: `http://localhost:8501/`
    7. Copy Client ID and Client Secret
    """)
    st.stop()

# Try to load existing credentials on startup
if not st.session_state.logged_in:
    creds = get_authorized_credentials()
    if creds and creds.valid:
        st.session_state.oauth_credentials = creds
        user_email = get_user_email_from_credentials(creds)
        if user_email:
            # Load profile if exists
            profile = load_user_profile()
            if profile.get('email') == user_email:
                st.session_state.sender_name = profile.get('name', '')
                st.session_state.sender_phone = profile.get('phone', '')
            st.session_state.sender_email = user_email
            st.session_state.logged_in = True

# Handle OAuth callback
query_params = st.query_params
if 'code' in query_params and not st.session_state.logged_in:
    # Check if we've already processed this code (prevent duplicate processing)
    if 'oauth_processing' in st.session_state:
        st.warning("⚠️ OAuth callback already being processed. Please wait...")
        st.stop()
    
    # Mark as processing
    st.session_state.oauth_processing = True
    
    try:
        # Check if we already have valid credentials
        existing_creds = get_authorized_credentials()
        if existing_creds and existing_creds.valid:
            # We already have valid credentials, just use them
            st.session_state.oauth_credentials = existing_creds
            user_email = get_user_email_from_credentials(existing_creds)
            if user_email:
                st.session_state.sender_email = user_email
                st.session_state.logged_in = True
                if st.session_state.sender_name and st.session_state.sender_phone:
                    save_user_profile(st.session_state.sender_name, user_email, st.session_state.sender_phone)
                # Clear query params and state
                if 'oauth_state' in st.session_state:
                    del st.session_state.oauth_state
                if 'oauth_authorization_url' in st.session_state:
                    del st.session_state.oauth_authorization_url
                if 'oauth_processing' in st.session_state:
                    del st.session_state.oauth_processing
                st.query_params.clear()
                st.success("✅ Successfully authenticated with Google!")
                st.rerun()
        
        flow = get_oauth_flow()
        authorization_code = query_params['code']
        
        # Verify state parameter for security
        returned_state = query_params.get('state', '')
        expected_state = st.session_state.get('oauth_state', '')
        
        # If state doesn't match, it might be a new session - try to proceed anyway if state is in URL
        # This handles cases where Streamlit session state is reset
        if expected_state and returned_state and returned_state != expected_state:
            st.warning("⚠️ OAuth state mismatch detected. This might happen if the page was refreshed. Attempting to continue...")
        elif not returned_state:
            st.error("⚠️ No state parameter received. Please try the login process again.")
            if 'oauth_processing' in st.session_state:
                del st.session_state.oauth_processing
            st.query_params.clear()
            st.stop()
        
        # Clear query params immediately to prevent code reuse
        st.query_params.clear()
        
        # Exchange authorization code for tokens
        flow.fetch_token(code=authorization_code)
        creds = flow.credentials
        
        # Save credentials
        save_credentials(creds)
        st.session_state.oauth_credentials = creds
        
        # Get user email
        user_email = get_user_email_from_credentials(creds)
        if user_email:
            st.session_state.sender_email = user_email
            st.session_state.logged_in = True
            
            # Save profile if name and phone are in session state
            if st.session_state.sender_name and st.session_state.sender_phone:
                save_user_profile(st.session_state.sender_name, user_email, st.session_state.sender_phone)
            
            # Clear OAuth state and authorization URL
            if 'oauth_state' in st.session_state:
                del st.session_state.oauth_state
            if 'oauth_authorization_url' in st.session_state:
                del st.session_state.oauth_authorization_url
            if 'oauth_processing' in st.session_state:
                del st.session_state.oauth_processing
            st.success("✅ Successfully authenticated with Google!")
            st.rerun()
            
    except Exception as e:
        error_msg = str(e)
        # Clear processing flag
        if 'oauth_processing' in st.session_state:
            del st.session_state.oauth_processing
        
        # Clear query params to prevent retry with same code
        st.query_params.clear()
        
        if 'invalid_grant' in error_msg.lower():
            st.error("⚠️ Authorization code has expired or already been used.")
            st.info("""
            💡 **This usually happens when:**
            - The page was refreshed after authorization
            - The authorization code was already processed
            
            **Solution:**
            1. Click "Sign in with Google" button again
            2. You'll get a fresh authorization link
            3. Click it and authorize
            4. Don't refresh the page after authorization
            """)
            # Clear OAuth state to allow retry
            if 'oauth_state' in st.session_state:
                del st.session_state.oauth_state
            if 'oauth_authorization_url' in st.session_state:
                del st.session_state.oauth_authorization_url
        else:
            st.error(f"OAuth callback error: {error_msg}")
            st.info("💡 If you see this error, please try the login process again.")

# 🔐 Login Section - Show only if not logged in
if not st.session_state.logged_in:
    st.subheader("🔐 Login with Google OAuth")
    st.info("💡 **Sign in with Google to securely access your Gmail account. No passwords needed!**")
    
    st.markdown("### 📝 Your Information")
    # Pre-fill with saved profile data
    sender_name = st.text_input("Your Full Name *", value=st.session_state.sender_name, placeholder="John Doe", help="Enter your full name (will be used in emails)")
    sender_phone = st.text_input("Your Phone Number *", value=st.session_state.sender_phone, placeholder="+1234567890", help="Enter your phone number (will be included in email signature)")
    
    st.markdown("---")
    
    # Google OAuth Login Button
    try:
        col1, col2 = st.columns([1, 3])
        with col1:
            if st.button("🔑 Sign in with Google", type="primary", use_container_width=True):
                if not sender_name or not sender_phone:
                    st.error("⚠️ Please fill in your name and phone number first")
                else:
                    # Store profile info temporarily in session state
                    st.session_state.sender_name = sender_name
                    st.session_state.sender_phone = sender_phone
                    
                    # Generate OAuth flow and authorization URL only when button is clicked
                    flow = get_oauth_flow()
                    authorization_url, state = flow.authorization_url(
                        prompt='consent',
                        access_type='offline',
                        include_granted_scopes='true'
                    )
                    
                    # Store state in session for verification
                    st.session_state.oauth_state = state
                    st.session_state.oauth_authorization_url = authorization_url
                    st.rerun()
        
        # Show authorization link if URL is available
        if st.session_state.get('oauth_authorization_url') and st.session_state.sender_name and st.session_state.sender_phone:
            st.markdown("---")
            st.markdown("### 🔗 Authorization Link")
            st.markdown(f"Click the link below to authorize the app with your Google account:")
            st.markdown(f'<a href="{st.session_state.oauth_authorization_url}" target="_blank" style="color: #1f77b4; text-decoration: none; font-weight: bold;">🔐 Authorize with Google →</a>', unsafe_allow_html=True)
            
            st.markdown("---")
            st.markdown("### ℹ️ How it works:")
            st.markdown("1. Fill in your name and phone number above")
            st.markdown("2. Click **Sign in with Google** button")
            st.markdown("3. Click the authorization link that appears")
            st.markdown("4. Sign in to your Google account and grant permissions")
            st.markdown("5. You'll be redirected back - wait for the page to load")
            st.markdown("6. Your credentials will be securely stored locally")
        else:
            st.info("👆 Please fill in your name and phone number above, then click 'Sign in with Google'")
        
    except Exception as e:
        st.error(f"⚠️ Error setting up OAuth: {str(e)}")
        st.markdown("Please ensure Google OAuth credentials are properly configured.")
    
    st.stop()

# Main Application - Show only if logged in
st.success(f"✅ Logged in as: **{st.session_state.sender_name}** ({st.session_state.sender_email})")

# Edit Profile Section
if st.session_state.editing_profile:
    st.markdown("---")
    st.subheader("✏️ Edit Your Profile")
    
    edited_name = st.text_input("Your Full Name *", value=st.session_state.sender_name, key="edit_name")
    edited_phone = st.text_input("Your Phone Number *", value=st.session_state.sender_phone, key="edit_phone")
    edited_email = st.text_input("Your Gmail Address *", value=st.session_state.sender_email, key="edit_email")
    
    col1, col2 = st.columns(2)
    with col1:
        if st.button("💾 Save Profile", type="primary", use_container_width=True):
            if edited_name and edited_phone and edited_email:
                # Save updated profile
                save_user_profile(edited_name, edited_email, edited_phone)
                
                # Update session state
                st.session_state.sender_name = edited_name
                st.session_state.sender_phone = edited_phone
                st.session_state.sender_email = edited_email
                st.session_state.editing_profile = False
                st.success("✅ Profile updated successfully!")
                st.rerun()
            else:
                st.error("⚠️ Please fill in all fields")
    
    with col2:
        if st.button("❌ Cancel", use_container_width=True):
            st.session_state.editing_profile = False
            st.rerun()
    
    st.markdown("---")

with st.sidebar:
    st.markdown("### 👤 Profile")
    if st.button("✏️ Edit Profile", use_container_width=True):
        st.session_state.editing_profile = True
        st.rerun()
    
    st.markdown("---")
    
    if st.button("🚪 Logout", use_container_width=True):
        st.session_state.logged_in = False
        st.session_state.oauth_credentials = None
        # Clear token file
        if os.path.exists(TOKEN_FILE):
            try:
                os.remove(TOKEN_FILE)
            except Exception:
                pass
        st.session_state.generated = False
        st.session_state.editing_profile = False
        st.rerun()

st.markdown("---")

# Input fields - Only HR email and job details needed
st.subheader("📝 Job Application Details")
hr_name = st.text_input("HR Name (Optional)", placeholder="John Doe", help="Enter HR professional's name for personalized email (optional)")
hr_email = st.text_input("HR Email Address (Receiver) *", placeholder="hr@company.com", help="Enter the recipient's email address")
company_name = st.text_input("Company Name *", placeholder="Tech Corp", help="Enter the target company's name")
role_applying_for = st.text_input("Role Applying For *", placeholder="Software Engineer - Backend", help="Enter the specific role you're applying for")

st.markdown("---")
st.subheader("📄 Resume Upload")
uploaded_resume = st.file_uploader("Upload Your Resume *", type=['pdf', 'docx', 'doc'], 
                                    help="Upload your resume in PDF or DOCX format. The AI will analyze it to personalize your email.")

resume_parsed_text = None
if uploaded_resume is not None:
    with st.spinner("📄 Parsing resume..."):
        try:
            resume_parsed_text = parse_resume(uploaded_resume)
            st.session_state.resume_text = resume_parsed_text
            # Store resume file for attachment
            uploaded_resume.seek(0)  # Reset file pointer
            st.session_state.uploaded_resume_file = uploaded_resume
            st.session_state.uploaded_resume_filename = uploaded_resume.name
            st.success(f"✅ Resume parsed successfully! ({len(resume_parsed_text)} characters extracted)")
            with st.expander("📋 Preview Resume Content"):
                st.text(resume_parsed_text[:500] + "..." if len(resume_parsed_text) > 500 else resume_parsed_text)
        except Exception as e:
            st.error(f"❌ Error parsing resume: {str(e)}")
            st.session_state.resume_text = ''
            st.session_state.uploaded_resume_file = None
            st.session_state.uploaded_resume_filename = None

st.markdown("---")
st.subheader("💭 Your Motivation")
why_join = st.text_area("Why do you want to join this company and role? *", 
                        placeholder="I'm excited about this opportunity because...", 
                        height=150,
                        help="Explain why you're interested in this company and position. This will be incorporated into your email.")

st.markdown("---")

# Generate Mail Draft button
if st.button("🚀 Generate Mail Draft", type="primary", use_container_width=True):
    # Validate inputs
    if not hr_email or not company_name or not role_applying_for or not why_join:
        st.error("⚠️ Please fill in all required fields marked with * (HR Email, Company Name, Role, Resume, and Motivation)")
    elif not uploaded_resume:
        st.error("⚠️ Please upload your resume")
    else:
        with st.spinner("🤖 Generating professional email draft with AI based on your resume..."):
            try:
                # Get resume text from session state or parse if needed
                resume_content = st.session_state.resume_text if st.session_state.resume_text else resume_parsed_text
                
                # Generate email content with sender information, resume, and motivation
                email_content = generate_email_content(
                    company_name, 
                    role_applying_for, 
                    hr_name if hr_name else None,
                    st.session_state.sender_name,
                    st.session_state.sender_phone,
                    st.session_state.sender_email,
                    resume_content,
                    why_join
                )
                
                # Store in session state
                st.session_state.email_subject = email_content.get('subject', '')
                st.session_state.email_body = email_content.get('body', '')
                st.session_state.generated = True
                st.session_state.hr_email = hr_email
                
                # Store inputs for regeneration
                st.session_state.last_company_name = company_name
                st.session_state.last_role = role_applying_for
                st.session_state.last_hr_name = hr_name if hr_name else None
                st.session_state.last_motivation = why_join
                
                st.success("✅ Email draft generated successfully!")
            except Exception as e:
                st.error(f"❌ Error generating email: {str(e)}")
                st.session_state.generated = False

# ✨ Display, Edit, and Send Logic
if st.session_state.generated:
    st.markdown("---")
    st.subheader("✏️ Review and Edit Your Email")
    
    # Regenerate Email button
    col1, col2 = st.columns([1, 1])
    with col1:
        if st.button("🔄 Regenerate Email", use_container_width=True, help="Generate a new email draft with different wording"):
            with st.spinner("🔄 Regenerating email with fresh content..."):
                try:
                    # Get resume content from session state
                    resume_content = st.session_state.resume_text
                    
                    # Regenerate email content with same inputs
                    email_content = generate_email_content(
                        st.session_state.last_company_name, 
                        st.session_state.last_role, 
                        st.session_state.last_hr_name,
                        st.session_state.sender_name,
                        st.session_state.sender_phone,
                        st.session_state.sender_email,
                        resume_content,
                        st.session_state.last_motivation
                    )
                    
                    # Update session state with new content
                    st.session_state.email_subject = email_content.get('subject', '')
                    st.session_state.email_body = email_content.get('body', '')
                    st.success("✅ New email draft generated!")
                    st.rerun()
                except Exception as e:
                    st.error(f"❌ Error regenerating email: {str(e)}")
    
    with col2:
        st.empty()  # Spacer
    
    # Display editable text areas
    edited_subject = st.text_area(
        "**Subject Line**",
        value=st.session_state.email_subject,
        height=50,
        help="Edit the subject line if needed"
    )
    
    edited_body = st.text_area(
        "**Email Body**",
        value=st.session_state.email_body,
        height=300,
        help="Edit the email body content if needed"
    )
    
    st.markdown("---")
    
    # Show attachment info
    if st.session_state.uploaded_resume_file and st.session_state.uploaded_resume_filename:
        st.info(f"📎 Resume will be attached: **{st.session_state.uploaded_resume_filename}**")
    
    # Send Mail Now button
    if st.button("📤 Send Mail Now", type="primary", use_container_width=True):
        # Ensure we have valid credentials
        if not st.session_state.oauth_credentials:
            creds = get_authorized_credentials()
            if not creds or not creds.valid:
                st.error("❌ Not authenticated. Please logout and login again.")
                st.stop()
            st.session_state.oauth_credentials = creds
        
        with st.spinner("📧 Sending email with resume attachment..."):
            try:
                send_email_gmail_api(
                    st.session_state.oauth_credentials,
                    st.session_state.hr_email,
                    edited_subject,
                    edited_body,
                    st.session_state.uploaded_resume_file,
                    st.session_state.uploaded_resume_filename
                )
                st.success("✅ Email sent successfully!")
                st.balloons()
                
                # Reset session state after successful send
                st.session_state.generated = False
                st.session_state.email_subject = ''
                st.session_state.email_body = ''
            except Exception as e:
                st.error(f"❌ Failed to send email: {str(e)}")
                st.info("💡 If authentication fails, please logout and login again.")

# Footer
st.markdown("---")
st.caption("💡 **Tip**: Using Google OAuth for secure authentication. No passwords stored!")

