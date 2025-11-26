
'''
Author

Selim Ben Haj Braiek
🎓 Master’s student in Data Science and Artificial Intelligence
📍 Budapest University of Technology and Economics (BME)

Description:  A comprehensive system for generating professional proposals, contracts, 
scope of work documents, and terms & conditions using Google's Gemini AI.

Perfect for freelancers and small businesses looking to streamline their 
client documentation process.
'''


import os
import json
import tempfile
import time
from datetime import datetime
from typing import Dict, Tuple, Optional, List
from dotenv import load_dotenv
import google.generativeai as genai
import gradio as gr

try:
    from docx import Document  # type: ignore
    from docx.shared import Pt, Inches, RGBColor  # type: ignore
    from docx.enum.text import WD_ALIGN_PARAGRAPH  # type: ignore
    import re
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

load_dotenv(override=True)

GEMINI_MODEL = "gemini-2.5-flash"
GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY")

if not GOOGLE_API_KEY:
    raise ValueError(
        "GOOGLE_API_KEY not found in environment variables. "
        "Please set it in your .env file or environment."
    )

genai.configure(api_key=GOOGLE_API_KEY)


class ProposalContractGenerator:
    """Main class for generating professional business documents using Gemini AI."""
    
    def __init__(self, model_name: str = GEMINI_MODEL):
        """Initialize the generator with the specified Gemini model."""
        self.model_name = model_name
        try:
            self.model = genai.GenerativeModel(model_name)
            print(f"Successfully loaded model: {model_name}")
        except Exception as e:
            print(f"Warning: Could not load {model_name}. Trying fallback models...")
            fallback_models = [
                "gemini-2.5-flash-lite",
                "gemini-2.0-flash-exp",
                "gemini-1.5-flash"
            ]
            model_loaded = False
            for fallback in fallback_models:
                try:
                    self.model = genai.GenerativeModel(fallback)
                    self.model_name = fallback
                    print(f"Loaded fallback model: {fallback}")
                    model_loaded = True
                    break
                except:
                    continue
            if not model_loaded:
                raise RuntimeError(f"Could not load any Gemini model. Please check your API key and model availability.")
    
    def generate_proposal(self, project_description: str, budget: str, timeline: str, 
                         company_name: str = "", client_name: str = "") -> str:
        """Generate a professional project proposal."""
        
        prompt = f"""You are an expert business consultant specializing in creating professional project proposals.

Generate a comprehensive, professional project proposal based on the following information:

PROJECT DETAILS:
- Project Description: {project_description}
- Budget: {budget}
- Timeline: {timeline}
- Company Name: {company_name if company_name else "[Your Company Name]"}
- Client Name: {client_name if client_name else "[Client Name]"}

Please create a professional proposal that includes:
1. Executive Summary
2. Understanding of the Project
3. Proposed Solution/Approach
4. Project Scope (high-level overview)
5. Timeline and Milestones
6. Investment/Budget Breakdown
7. Why Choose Us / Our Expertise
8. Next Steps / Call to Action

Make it persuasive, professional, and tailored to the project. Use clear headings, bullet points where appropriate, and ensure it reads naturally and professionally.

Format the output in clean markdown with proper sections and structure."""

        try:
            response = self.model.generate_content(prompt)
            return response.text
        except Exception as e:
            return f"Error generating proposal: {str(e)}"
    
    def generate_scope_of_work(self, project_description: str, budget: str, 
                               timeline: str) -> str:
        """Generate a detailed Scope of Work document."""
        
        prompt = f"""You are a project management expert. Create a detailed Scope of Work (SOW) document.

PROJECT INFORMATION:
- Project Description: {project_description}
- Budget: {budget}
- Timeline: {timeline}

Generate a comprehensive Scope of Work document that includes:
1. Project Overview
2. Objectives and Goals
3. Detailed Deliverables (be specific and measurable)
4. Tasks and Activities (breakdown of work to be performed)
5. Timeline with specific milestones and deadlines
6. Budget Breakdown by deliverable/task
7. Success Criteria
8. Assumptions and Constraints
9. Out of Scope items (what is NOT included)
10. Change Management Process

Make each deliverable specific, measurable, and time-bound. The SOW should be detailed enough that both parties have clear expectations.

Format in clean markdown with clear sections, numbered lists for deliverables, and timelines."""
        
        try:
            response = self.model.generate_content(prompt)
            return response.text
        except Exception as e:
            return f"Error generating scope of work: {str(e)}"
    
    def generate_contract(self, project_description: str, budget: str, timeline: str,
                         company_name: str = "", client_name: str = "") -> str:
        """Generate a professional service contract."""
        
        prompt = f"""You are a legal consultant specializing in business contracts. Create a professional service agreement/contract.

PROJECT DETAILS:
- Project Description: {project_description}
- Budget: {budget}
- Timeline: {timeline}
- Service Provider: {company_name if company_name else "[Your Company Name]"}
- Client: {client_name if client_name else "[Client Name]"}

Generate a comprehensive service contract that includes:
1. Parties (Service Provider and Client details)
2. Scope of Services (reference to the detailed scope)
3. Payment Terms (amount, schedule, payment method)
4. Timeline and Deliverables
5. Intellectual Property Rights
6. Confidentiality and Non-Disclosure
7. Liability and Indemnification
8. Termination Clauses
9. Dispute Resolution
10. Force Majeure
11. Governing Law
12. Signatures section

Make it professional and legally sound while being clear and understandable. Include standard clauses that protect both parties. Format in clean markdown with clear sections and subsections.

IMPORTANT: Note that this is a template and should be reviewed by a legal professional before use."""
        
        try:
            response = self.model.generate_content(prompt)
            return response.text
        except Exception as e:
            return f"Error generating contract: {str(e)}"
    
    def generate_terms_conditions(self, project_description: str, budget: str) -> str:
        """Generate Terms and Conditions document."""
        
        prompt = f"""You are a legal expert. Create comprehensive Terms and Conditions for a service-based business.

CONTEXT:
- Project Type: {project_description}
- Typical Service Value: {budget}

Generate detailed Terms and Conditions that include:
1. Definitions
2. Acceptance of Terms
3. Service Description and Scope
4. Payment Terms and Conditions
5. Refund and Cancellation Policy
6. Intellectual Property
7. Confidentiality
8. Warranties and Disclaimers
9. Limitation of Liability
10. Indemnification
11. Termination
12. Modification of Services
13. Communication and Notices
14. Governing Law and Jurisdiction
15. Dispute Resolution
16. General Provisions (severability, waiver, etc.)

Make these comprehensive but clear. They should protect the service provider while being fair to clients. Format in clean markdown with clear numbered sections.

IMPORTANT: Note that this is a template and should be reviewed by a legal professional before use."""
        
        try:
            response = self.model.generate_content(prompt)
            return response.text
        except Exception as e:
            return f"Error generating terms and conditions: {str(e)}"


generator = ProposalContractGenerator()


def markdown_to_word(markdown_text: str, filename_prefix: str) -> Optional[str]:
    """
    Convert markdown text to a Word document.
    Returns the file path if successful, None otherwise.
    """
    if not DOCX_AVAILABLE:
        return None
    
    try:
        doc = Document()
        
        style = doc.styles['Normal']
        font = style.font
        font.name = 'Calibri'
        font.size = Pt(11)
        
        lines = markdown_text.split('\n')
        i = 0
        current_list = None
        
        while i < len(lines):
            line = lines[i]
            stripped = line.strip()
            
            if not stripped:
                if current_list is not None:
                    current_list = None
                i += 1
                continue
            
            if stripped.startswith('# '):
                if current_list is not None:
                    current_list = None
                p = doc.add_heading(stripped[2:], level=1)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            elif stripped.startswith('## '):
                if current_list is not None:
                    current_list = None
                p = doc.add_heading(stripped[3:], level=2)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            elif stripped.startswith('### '):
                if current_list is not None:
                    current_list = None
                p = doc.add_heading(stripped[4:], level=3)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            elif stripped.startswith('#### '):
                if current_list is not None:
                    current_list = None
                p = doc.add_heading(stripped[5:], level=4)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            elif stripped.startswith('- ') or stripped.startswith('* ') or stripped.startswith('+ '):
                p = doc.add_paragraph(stripped[2:], style='List Bullet')
                current_list = 'bullet'
            elif re.match(r'^\d+\.\s', stripped):
                p = doc.add_paragraph(re.sub(r'^\d+\.\s', '', stripped), style='List Number')
                current_list = 'numbered'
            else:
                if current_list is not None:
                    current_list = None
                
                p = doc.add_paragraph()
                parts = re.split(r'(\*\*[^*]+\*\*)', stripped)
                for part in parts:
                    if part.startswith('**') and part.endswith('**'):
                        run = p.add_run(part[2:-2])
                        run.bold = True
                    else:
                        p.add_run(part)
            
            i += 1
        
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f'{filename_prefix}_{timestamp}.docx'
        
        output_dir = os.path.join(os.getcwd(), "generated_documents")
        os.makedirs(output_dir, exist_ok=True)
        
        file_path = os.path.join(output_dir, filename)
        doc.save(file_path)
        
        return file_path
    
    except Exception as e:
        print(f"Error converting to Word: {str(e)}")
        import traceback
        traceback.print_exc()
        return None


def generate_documents(
    project_description: str,
    budget: str,
    timeline: str,
    company_name: str,
    client_name: str,
    progress=gr.Progress()
) -> Tuple[str, str, str, str, str, gr.update, gr.update, gr.update, gr.update]:
    """
    Main function to generate all documents with progress indicators.
    Returns: (status_msg, proposal, scope_of_work, contract, terms_conditions, 
              proposal_download_update, sow_download_update, contract_download_update, terms_download_update)
    """
    
    if not project_description or not budget or not timeline:
        error_msg = "Please fill in all required fields: Project Description, Budget, and Timeline."
        return (
            error_msg, error_msg, error_msg, error_msg, error_msg,
            gr.update(visible=False), gr.update(visible=False),
            gr.update(visible=False), gr.update(visible=False)
        )
    
    try:
        status_messages = []
        status_messages.append("Starting document generation process...")
        progress(0.0, desc="Initializing...")
        time.sleep(0.2)
        
        status_messages.append("Generating Project Proposal (1/4)...")
        progress(0.1, desc="Generating Project Proposal (1/4)...")
        proposal = generator.generate_proposal(
            project_description=project_description,
            budget=budget,
            timeline=timeline,
            company_name=company_name,
            client_name=client_name
        )
        status_messages.append("Proposal generated successfully")
        time.sleep(0.2)
        
        status_messages.append("Generating Scope of Work (2/4)...")
        progress(0.3, desc="Generating Scope of Work (2/4)...")
        scope_of_work = generator.generate_scope_of_work(
            project_description=project_description,
            budget=budget,
            timeline=timeline
        )
        status_messages.append("Scope of Work generated successfully")
        time.sleep(0.2)
        
        status_messages.append("Generating Service Contract (3/4)...")
        progress(0.5, desc="Generating Service Contract (3/4)...")
        contract = generator.generate_contract(
            project_description=project_description,
            budget=budget,
            timeline=timeline,
            company_name=company_name,
            client_name=client_name
        )
        status_messages.append("Contract generated successfully")
        time.sleep(0.2)
        
        status_messages.append("Generating Terms & Conditions (4/4)...")
        progress(0.7, desc="Generating Terms & Conditions (4/4)...")
        terms_conditions = generator.generate_terms_conditions(
            project_description=project_description,
            budget=budget
        )
        status_messages.append("Terms & Conditions generated successfully")
        time.sleep(0.2)
        
        status_messages.append("Creating Word documents...")
        progress(0.85, desc="Creating Word documents...")
        proposal_word = markdown_to_word(proposal, "Proposal") if DOCX_AVAILABLE else None
        sow_word = markdown_to_word(scope_of_work, "ScopeOfWork") if DOCX_AVAILABLE else None
        contract_word = markdown_to_word(contract, "Contract") if DOCX_AVAILABLE else None
        terms_word = markdown_to_word(terms_conditions, "TermsConditions") if DOCX_AVAILABLE else None
        time.sleep(0.2)
        
        progress(1.0, desc="All documents generated successfully!")
        status_messages.append("All documents generated successfully!")
        
        status_text = "\n".join(status_messages)
        
        proposal_download_update = gr.update(visible=True, value=proposal_word) if proposal_word else gr.update(visible=False)
        sow_download_update = gr.update(visible=True, value=sow_word) if sow_word else gr.update(visible=False)
        contract_download_update = gr.update(visible=True, value=contract_word) if contract_word else gr.update(visible=False)
        terms_download_update = gr.update(visible=True, value=terms_word) if terms_word else gr.update(visible=False)
        
        return (
            status_text,
            proposal,
            scope_of_work,
            contract,
            terms_conditions,
            proposal_download_update,
            sow_download_update,
            contract_download_update,
            terms_download_update
        )
    
    except Exception as e:
        error_msg = f"Error: {str(e)}"
        import traceback
        traceback.print_exc()
        return (
            error_msg, error_msg, error_msg, error_msg, error_msg,
            gr.update(visible=False), gr.update(visible=False),
            gr.update(visible=False), gr.update(visible=False)
        )


def create_interface():
    """Create and configure the Gradio interface."""
    
    custom_css = """
    .gradio-container {
        font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
        max-width: 1600px;
        margin: 0 auto;
    }
    .header-section {
        text-align: center;
        padding: 40px 20px;
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        color: white;
        border-radius: 12px;
        margin-bottom: 30px;
        box-shadow: 0 4px 6px rgba(0, 0, 0, 0.1);
    }
    .header-section h1 {
        margin: 0 0 10px 0;
        font-size: 2.8em;
        font-weight: 700;
    }
    .header-section p {
        margin: 8px 0;
        font-size: 1.1em;
    }
    .info-box {
        background: #f8f9fa;
        border-left: 4px solid #667eea;
        padding: 15px;
        margin: 20px 0;
        border-radius: 4px;
    }
    .generate-button {
        width: 100%;
        padding: 18px;
        font-size: 1.3em;
        font-weight: 600;
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        border: none;
        border-radius: 8px;
        color: white;
        cursor: pointer;
        transition: transform 0.2s;
    }
    .generate-button:hover {
        transform: translateY(-2px);
        box-shadow: 0 4px 12px rgba(102, 126, 234, 0.4);
    }
    .status-box {
        background: #e8f4f8;
        border: 1px solid #b3d9e6;
        border-radius: 6px;
        padding: 15px;
        font-family: 'Courier New', monospace;
        font-size: 0.9em;
    }
    .download-section {
        margin-top: 20px;
        padding: 20px;
        background: #f8f9fa;
        border-radius: 8px;
        border: 2px dashed #667eea;
    }
    """
    
    with gr.Blocks(
        title="AI-Powered Proposal & Contract Generator",
        theme=gr.themes.Soft(primary_hue="purple"),
        css=custom_css
    ) as demo:
        
        gr.Markdown(
            """
            <div class="header-section">
                <h1>AI-Powered Proposal & Contract Generator</h1>
                <p>Generate professional proposals, contracts, scope of work, and terms & conditions</p>
                <p><small>Powered by Google Gemini AI | Perfect for Freelancers & Small Businesses</small></p>
            </div>
            """
        )
        
        with gr.Row():
            with gr.Column(scale=1):
                gr.Markdown("### Project Information")
                
                project_description = gr.Textbox(
                    label="Project Description *",
                    placeholder="E.g., Development of a custom e-commerce website with payment integration, user dashboard, and admin panel...",
                    lines=6,
                    info="Describe what the project entails in detail"
                )
                
                budget = gr.Textbox(
                    label="Budget *",
                    placeholder="E.g., $15,000 or €12,500 or £10,000",
                    info="Total project budget"
                )
                
                timeline = gr.Textbox(
                    label="Timeline *",
                    placeholder="E.g., 8 weeks, 2 months, 60 days, Q1 2024",
                    info="Project completion timeline"
                )
                
                company_name = gr.Textbox(
                    label="Your Company Name (Optional)",
                    placeholder="E.g., Tech Solutions Inc.",
                    info="Your business/service provider name"
                )
                
                client_name = gr.Textbox(
                    label="Client Name (Optional)",
                    placeholder="E.g., ABC Corporation",
                    info="Client or customer name"
                )
                
                generate_btn = gr.Button(
                    "Generate All Documents",
                    variant="primary",
                    size="lg",
                    elem_classes=["generate-button"]
                )
                
            
            with gr.Column(scale=1):
                gr.Markdown("### Generation Status")
                
                status_output = gr.Textbox(
                    label="Progress Log",
                    lines=12,
                    interactive=False,
                    elem_classes=["status-box"],
                    value="Waiting for generation to start..."
                )
        
        gr.Markdown("### Generated Documents")
        
        with gr.Tabs() as tabs:
            with gr.Tab("Proposal", id="proposal"):
                proposal_output = gr.Markdown(
                    label="Project Proposal",
                    elem_id="proposal-output",
                    value="*Document will appear here after generation*"
                )
                with gr.Row():
                    proposal_download = gr.File(
                        label="Download Proposal as Word Document (.docx)",
                        visible=False,
                        file_count="single"
                    )
            
            with gr.Tab("Scope of Work", id="sow"):
                sow_output = gr.Markdown(
                    label="Scope of Work",
                    elem_id="sow-output",
                    value="*Document will appear here after generation*"
                )
                with gr.Row():
                    sow_download = gr.File(
                        label="Download Scope of Work as Word Document (.docx)",
                        visible=False,
                        file_count="single"
                    )
            
            with gr.Tab("Contract", id="contract"):
                contract_output = gr.Markdown(
                    label="Service Contract",
                    elem_id="contract-output",
                    value="*Document will appear here after generation*"
                )
                with gr.Row():
                    contract_download = gr.File(
                        label="Download Contract as Word Document (.docx)",
                        visible=False,
                        file_count="single"
                    )
            
            with gr.Tab("Terms & Conditions", id="terms"):
                terms_output = gr.Markdown(
                    label="Terms & Conditions",
                    elem_id="terms-output",
                    value="*Document will appear here after generation*"
                )
                with gr.Row():
                    terms_download = gr.File(
                        label="Download Terms & Conditions as Word Document (.docx)",
                        visible=False,
                        file_count="single"
                    )
        
        generate_btn.click(
            fn=generate_documents,
            inputs=[
                project_description,
                budget,
                timeline,
                company_name,
                client_name
            ],
            outputs=[
                status_output,
                proposal_output,
                sow_output,
                contract_output,
                terms_output,
                proposal_download,
                sow_download,
                contract_download,
                terms_download
            ],
            show_progress="full"
        )
        
        gr.Markdown(
            f"""
            ---
            <div style="text-align: center; color: #666; padding: 20px;">
                <p><strong>Built with Google Gemini AI</strong> | Model: {generator.model_name}</p>
                <p><small>Disclaimer: Generated documents are templates. Consult with legal professionals before using in real business transactions.</small></p>
            </div>
            """
        )
    
    return demo


if __name__ == "__main__":
    print("Starting AI-Powered Proposal & Contract Generator...")
    print(f"Using Gemini Model: {generator.model_name}")
    print(f"API Key Status: {'Configured' if GOOGLE_API_KEY else 'Missing'}")
    print(f"Word Export: {'Available' if DOCX_AVAILABLE else 'Not Available (install: pip install python-docx)'}")
    print("\n" + "="*60)
    print("Starting Gradio interface...")
    print("="*60 + "\n")
    
    interface = create_interface()
    interface.launch(
        server_name="0.0.0.0",
        server_port=7860,
        share=False,
        show_error=True
    )
