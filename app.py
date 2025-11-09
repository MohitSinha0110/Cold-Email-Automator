import streamlit as st
import google.generativeai as genai
import smtplib
import ssl
import os
import json
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders
from dotenv import load_dotenv
import PyPDF2
from docx import Document
import io

# ⚙️ Initial Setup and Environment
# Load environment variables from .env file
load_dotenv()

# Load environment variables for sensitive information
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY")

# Configure Gemini API
if GEMINI_API_KEY:
    genai.configure(api_key=GEMINI_API_KEY)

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

# Initialize session state for storing user credentials and email content
# Load saved user profile
saved_profile = load_user_profile()

if 'logged_in' not in st.session_state:
    st.session_state.logged_in = False
if 'sender_email' not in st.session_state:
    st.session_state.sender_email = saved_profile.get('email', '')
if 'sender_password' not in st.session_state:
    st.session_state.sender_password = ''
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
            system_instruction="""You are a persuasive and highly professional career advisor. 
Your task is to write a concise cold email from an fresher Java programmer to an HR professional. 
The email must be direct, highlight strong technical skills, and include a clear call-to-action to schedule a brief introductory chat. 
Keep the tone enthusiastic and respectful. If the HR's name is provided, address them by name in the email. 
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

# 📧 Email Sending Function
def send_email_smtp(sender_email, sender_password, recipient_email, subject, body, attachment_file=None, attachment_filename=None):
    """
    Send email using SMTP with SSL encryption.
    
    Args:
        sender_email (str): Sender's email address (Gmail)
        sender_password (str): Sender's app password
        recipient_email (str): Recipient's email address
        subject (str): Email subject line
        body (str): Email body content
        attachment_file: File object to attach (optional)
        attachment_filename (str): Filename for attachment (optional)
    
    Raises:
        Exception: If email sending fails
    """
    try:
        # Create message
        message = MIMEMultipart()
        message["From"] = sender_email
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
        
        # SMTP Configuration
        # For Gmail: smtp.gmail.com, port 465 (SSL) or 587 (TLS)
        # You can easily switch by changing these values:
        smtp_server = "smtp.gmail.com"
        smtp_port = 465  # SSL port (alternative: 587 for TLS)
        
        # Create secure SSL context and send email
        context = ssl.create_default_context()
        
        with smtplib.SMTP_SSL(smtp_server, smtp_port, context=context) as server:
            server.login(sender_email, sender_password)
            server.sendmail(sender_email, recipient_email, message.as_string())
    
    except smtplib.SMTPAuthenticationError:
        raise Exception("Authentication failed. Please check your Gmail ID and App Password (use App Password for Gmail).")
    except smtplib.SMTPRecipientsRefused:
        raise Exception("Recipient email address is invalid or refused.")
    except smtplib.SMTPServerDisconnected:
        raise Exception("SMTP server connection lost. Please try again.")
    except Exception as e:
        raise Exception(f"Failed to send email: {str(e)}")

# 🔐 Login Function to Verify Credentials
def verify_email_credentials(email, password):
    """
    Verify Gmail credentials by attempting to connect to SMTP server.
    
    Args:
        email (str): Gmail address
        password (str): App password
    
    Returns:
        bool: True if credentials are valid, False otherwise
    """
    try:
        smtp_server = "smtp.gmail.com"
        smtp_port = 465
        context = ssl.create_default_context()
        
        with smtplib.SMTP_SSL(smtp_server, smtp_port, context=context) as server:
            server.login(email, password)
        return True
    except smtplib.SMTPAuthenticationError:
        return False
    except Exception:
        return False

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

# 🔐 Login Section - Show only if not logged in
if not st.session_state.logged_in:
    st.subheader("🔐 Login - Setup Your Profile (One Time)")
    st.info("💡 **Login once and send emails easily!** Enter your information below. You'll only need to do this once per session.")
    
    st.markdown("### 📝 Your Information")
    # Pre-fill with saved profile data
    sender_name = st.text_input("Your Full Name *", value=st.session_state.sender_name, placeholder="John Doe", help="Enter your full name (will be used in emails)")
    sender_phone = st.text_input("Your Phone Number *", value=st.session_state.sender_phone, placeholder="+1234567890", help="Enter your phone number (will be included in email signature)")
    login_email = st.text_input("Your Gmail Address *", value=st.session_state.sender_email, placeholder="your.email@gmail.com", help="Enter your Gmail address")
    
    st.markdown("### 🔐 Gmail Credentials")
    login_password = st.text_input("Gmail App Password *", type="password", placeholder="Enter your Gmail App Password", 
                                   help="Use Gmail App Password (not your regular password). Generate it from Google Account settings.")
    
    col1, col2 = st.columns([1, 3])
    with col1:
        if st.button("🔑 Login", type="primary", use_container_width=True):
            if not sender_name or not sender_phone or not login_email or not login_password:
                st.error("⚠️ Please fill in all required fields marked with *")
            else:
                with st.spinner("🔐 Verifying credentials..."):
                    if verify_email_credentials(login_email, login_password):
                        # Save profile information
                        save_user_profile(sender_name, login_email, sender_phone)
                        
                        # Update session state
                        st.session_state.logged_in = True
                        st.session_state.sender_email = login_email
                        st.session_state.sender_password = login_password
                        st.session_state.sender_name = sender_name
                        st.session_state.sender_phone = sender_phone
                        st.success("✅ Login successful! Your profile has been saved. You can now send emails.")
                        st.rerun()
                    else:
                        st.error("❌ Invalid credentials. Please check your Gmail address and App Password.")
    
    st.markdown("---")
    st.caption("📌 **How to get Gmail App Password:**")
    st.caption("1. Go to your Google Account settings")
    st.caption("2. Enable 2-Step Verification if not already enabled")
    st.caption("3. Go to Security → 2-Step Verification → App passwords")
    st.caption("4. Generate an App Password for 'Mail' and use that password here")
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
        st.session_state.sender_password = ''  # Don't clear saved profile data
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
        with st.spinner("📧 Sending email with resume attachment..."):
            try:
                send_email_smtp(
                    st.session_state.sender_email,
                    st.session_state.sender_password,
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
                st.info("💡 If authentication fails, please logout and login again with correct credentials.")

# Footer
st.markdown("---")
st.caption("💡 **Tip**: Make sure your email's app password is set correctly for Gmail or your email provider.")

