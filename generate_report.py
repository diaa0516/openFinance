import asyncio
import httpx
from hermes import Hermes, configure
import llama_index.llms.ollama.base as ollama_base
from docx import Document

# Monkey-patch Ollama LLM to force a long timeout
old_init = ollama_base.Ollama.__init__
def new_init(self, *args, **kwargs):
    kwargs['request_timeout'] = 600.0
    old_init(self, *args, **kwargs)
ollama_base.Ollama.__init__ = new_init

from llm_bridge.router import generate
from docx import Document

def main():
    print("Initializing report generation via LLM Bridge...")
    
    query = "Generate a comprehensive investment report for Apple (AAPL)."
    print(f"Running query: {query}")
    
    try:
        response = generate(query, max_tokens=1500)
        report_text = response.text

            print("\nResponse Snippet:")
            print(report_text[:500])
            
            # Save to Word Document
            doc = Document()
            doc.add_heading('Investment Report: AAPL', 0)
            doc.add_paragraph(report_text)
            doc.save("AAPL_Investment_Report.docx")
            print("\nSuccessfully saved report to AAPL_Investment_Report.docx")
    except Exception as e:
        print(f"Error during execution: {e}")

if __name__ == "__main__":
    main()
