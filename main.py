import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pdfplumber
import pandas as pd
import os
from datetime import datetime
import traceback
import openpyxl
from openpyxl.styles import Border, Side, Font
from reportlab.lib.pagesizes import letter, A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib import colors

class PDFToExcelConverter:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("PDF to Excel Converter Pro")
        
        # Force window decorations
        self.root.overrideredirect(False)
        self.root.attributes('-toolwindow', False)
        
        # Set window protocol
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        
        # Set initial size
        self.root.geometry("900x700")
        self.root.resizable(True, True)
        self.root.configure(bg='#f8f9fa')
        
        try:
            self.root.iconbitmap("pdf_icon.ico")
        except:
            pass
        
        self.configure_styles()
        
        self.current_file = None
        self.extracted_data = None
        self.current_dataframe = None
        self.editor_modified = False
        
        self.create_widgets()
    
    def configure_styles(self):
        style = ttk.Style()
        style.theme_use('clam')
        
        self.primary_color = '#4361ee'
        self.secondary_color = '#3a0ca3'
        self.success_color = '#4cc9f0'
        self.warning_color = '#f72585'
        self.light_bg = '#f8f9fa'
        self.dark_text = '#2b2d42'
        
        style.configure('Primary.TButton', 
                       background=self.primary_color,
                       foreground='white',
                       borderwidth=0,
                       focuscolor='none',
                       font=('Arial', 10, 'bold'),
                       padding=(20, 10))
        
        style.configure('Secondary.TButton',
                       background='#6c757d',
                       foreground='white',
                       borderwidth=0,
                       font=('Arial', 10),
                       padding=(20, 10))
        
        style.configure('Success.TButton',
                       background='#28a745',
                       foreground='white',
                       borderwidth=0,
                       font=('Arial', 10, 'bold'),
                       padding=(20, 10))
        
        style.configure('Custom.TNotebook', background=self.light_bg)
        style.configure('Custom.TNotebook.Tab', 
                   font=('Arial', 11, 'bold'),
                   padding=(40, 12),
                   width=15,
                   anchor='center')
    
        style.map('Custom.TNotebook.Tab',
             background=[('selected', self.primary_color),
                        ('active', '#e9ecef')],
             foreground=[('selected', 'white'),
                        ('active', self.dark_text)])
        
        style.configure('Title.TLabel',
                       font=('Arial', 20, 'bold'),
                       foreground=self.primary_color,
                       background=self.light_bg)
        
        style.configure('Subtitle.TLabel',
                       font=('Arial', 12),
                       foreground='#6c757d',
                       background=self.light_bg)
        
        style.configure('Card.TLabel',
                       font=('Arial', 10),
                       background='white')
    
    def create_widgets(self):
        header_frame = tk.Frame(self.root, bg=self.primary_color, height=120)
        header_frame.pack(fill=tk.X, padx=0, pady=0)
        header_frame.pack_propagate(False)
        
        title_label = tk.Label(header_frame, 
                            text="PDF to Excel Converter Pro",
                            font=('Arial', 24, 'bold'),
                            fg='white',
                            bg=self.primary_color)
        title_label.pack(pady=(30, 5))
        
        subtitle_label = tk.Label(header_frame,
                                text="Convert, edit and analyze your PDF tables to Excel spreadsheets",
                                font=('Arial', 11),
                                fg='#e8f4ff',
                                bg=self.primary_color)
        subtitle_label.pack(pady=(0, 20))
        
        main_container = tk.Frame(self.root, bg=self.light_bg)
        main_container.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        self.notebook = ttk.Notebook(main_container, style='Custom.TNotebook')
        self.notebook.pack(fill=tk.BOTH, expand=True)
        
        self.upload_tab = tk.Frame(self.notebook, bg=self.light_bg)
        self.notebook.add(self.upload_tab, text="📄 Upload & Convert")
        
        self.edit_tab = tk.Frame(self.notebook, bg=self.light_bg)
        self.notebook.add(self.edit_tab, text="✏️ Edit Data")
        
        # NEW TAB: Agent Performance Analysis
        self.agent_tab = tk.Frame(self.notebook, bg=self.light_bg)
        self.notebook.add(self.agent_tab, text="👥 Agent Analysis")
        
        self.kpi_tab = tk.Frame(self.notebook, bg=self.light_bg)
        self.notebook.add(self.kpi_tab, text="📊 KPI Analysis")
        
        self.create_upload_tab()
        self.create_edit_tab()
        self.create_agent_analysis_tab()  # NEW METHOD CALL
        self.create_kpi_tab()
        
        footer_frame = tk.Frame(self.root, bg=self.light_bg, height=40)
        footer_frame.pack(fill=tk.X, side=tk.BOTTOM)
        footer_frame.pack_propagate(False)
        
        footer_text = tk.Label(footer_frame,
                            text="Made with ❤️ - PDF to Excel Converter Pro v3.0",
                            font=('Arial', 9),
                            fg='#6c757d',
                            bg=self.light_bg)
        footer_text.pack(pady=10)
        
        self.notebook.bind("<<NotebookTabChanged>>", self.on_tab_changed)
    
    def create_agent_analysis_tab(self):
        """Create the Agent Performance Analysis tab"""
        # Agent Analysis Card
        agent_card = tk.Frame(self.agent_tab, bg='white', relief='raised', borderwidth=1)
        agent_card.pack(fill=tk.BOTH, expand=True, pady=(0, 15))

        # Agent Analysis header
        agent_header = tk.Frame(agent_card, bg='white')
        agent_header.pack(fill=tk.X, padx=20, pady=(15, 10))

        agent_icon = tk.Label(agent_header, 
                    text="👥", 
                    font=('Arial', 16),
                    bg='white')
        agent_icon.pack(side=tk.LEFT)

        agent_title = tk.Label(agent_header,
                        text="Agent Performance Analysis",
                        font=('Arial', 14, 'bold'),
                        bg='white',
                        fg=self.dark_text)
        agent_title.pack(side=tk.LEFT, padx=(10, 0))

        self.agent_status = tk.Label(agent_header,
                            text="No data available for analysis",
                            font=('Arial', 10),
                            bg='white',
                            fg='#6c757d')
        self.agent_status.pack(side=tk.RIGHT)

        # Agent Analysis content
        agent_content = tk.Frame(agent_card, bg='white')
        agent_content.pack(fill=tk.BOTH, expand=True, padx=20, pady=(0, 20))

        # Analysis controls frame
        controls_frame = tk.Frame(agent_content, bg='white')
        controls_frame.pack(fill=tk.X, pady=(0, 15))

        # Analysis description
        desc_label = tk.Label(controls_frame,
                            text="Analyze agent performance based on response times and SLA compliance",
                            font=('Arial', 10),
                            bg='white',
                            fg='#6c757d')
        desc_label.pack(anchor='w', pady=(0, 10))

        # Analysis buttons
        analysis_buttons = tk.Frame(controls_frame, bg='white')
        analysis_buttons.pack(fill=tk.X, pady=(10, 0))

        self.analyze_agents_btn = ttk.Button(analysis_buttons,
                                        text="🧮 Analyze Agent Performance",
                                        command=self.analyze_agent_performance,
                                        style='Primary.TButton',
                                        state="disabled")
        self.analyze_agents_btn.pack(side=tk.LEFT, padx=(0, 10))

        self.export_performance_btn = ttk.Button(analysis_buttons,
                                            text="📈 Export Performance Report",
                                            command=self.export_performance_report,
                                            style='Success.TButton',
                                            state="disabled")
        self.export_performance_btn.pack(side=tk.LEFT, padx=(0, 10))

        self.refresh_agents_btn = ttk.Button(analysis_buttons,
                                        text="🔄 Refresh Analysis",
                                        command=self.refresh_agent_analysis,
                                        style='Secondary.TButton',
                                        state="disabled")
        self.refresh_agents_btn.pack(side=tk.LEFT)

        # Agent Results Frame
        results_frame = tk.Frame(agent_content, bg='white')
        results_frame.pack(fill=tk.BOTH, expand=True)

        # Create scrollbars for agent results
        agent_v_scrollbar = ttk.Scrollbar(results_frame, orient="vertical")
        agent_h_scrollbar = ttk.Scrollbar(results_frame, orient="horizontal")

        # Create Treeview for agent results
        self.agent_results_table = ttk.Treeview(results_frame, 
                                            yscrollcommand=agent_v_scrollbar.set,
                                            xscrollcommand=agent_h_scrollbar.set,
                                            show='tree headings',
                                            height=15)

        agent_v_scrollbar.config(command=self.agent_results_table.yview)
        agent_h_scrollbar.config(command=self.agent_results_table.xview)

        # Pack agent table
        self.agent_results_table.grid(row=0, column=0, sticky='nsew')
        agent_v_scrollbar.grid(row=0, column=1, sticky='ns')
        agent_h_scrollbar.grid(row=1, column=0, sticky='ew')

        results_frame.grid_rowconfigure(0, weight=1)
        results_frame.grid_columnconfigure(0, weight=1)

        # Configure agent table columns
        self.agent_results_table['columns'] = ('Value')
        self.agent_results_table.heading('#0', text='Performance Metrics')
        self.agent_results_table.heading('Value', text='Value')
        self.agent_results_table.column('#0', width=300, minwidth=250)
        self.agent_results_table.column('Value', width=200, minwidth=150)    
    def create_upload_tab(self):
        upload_card = tk.Frame(self.upload_tab, bg='white', relief='raised', borderwidth=1)
        upload_card.pack(fill=tk.X, pady=(0, 15))
        
        upload_header = tk.Frame(upload_card, bg='white')
        upload_header.pack(fill=tk.X, padx=20, pady=(15, 10))
        
        upload_icon = tk.Label(upload_header, 
                              text="📄", 
                              font=('Arial', 16),
                              bg='white')
        upload_icon.pack(side=tk.LEFT)
        
        upload_title = tk.Label(upload_header,
                               text="Upload PDF File",
                               font=('Arial', 14, 'bold'),
                               bg='white',
                               fg=self.dark_text)
        upload_title.pack(side=tk.LEFT, padx=(10, 0))
        
        upload_content = tk.Frame(upload_card, bg='white')
        upload_content.pack(fill=tk.X, padx=20, pady=(0, 20))
        
        self.upload_area = tk.Frame(upload_content, 
                                   bg='#f8f9fa', 
                                   relief='raised', 
                                   borderwidth=2)
        self.upload_area.pack(fill=tk.X, pady=(10, 15))
        
        upload_inner = tk.Frame(self.upload_area, bg='#f8f9fa', height=100)
        upload_inner.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        upload_icon_large = tk.Label(upload_inner,
                                    text="📤",
                                    font=('Arial', 24),
                                    bg='#f8f9fa')
        upload_icon_large.pack(pady=(5, 5))
        
        upload_text = tk.Label(upload_inner,
                              text="Drag & drop your PDF file here",
                              font=('Arial', 11),
                              bg='#f8f9fa',
                              fg='#6c757d')
        upload_text.pack(pady=(0, 5))
        
        upload_subtext = tk.Label(upload_inner,
                                 text="or click the button below",
                                 font=('Arial', 9),
                                 bg='#f8f9fa',
                                 fg='#adb5bd')
        upload_subtext.pack(pady=(0, 10))
        
        self.upload_btn = ttk.Button(upload_inner,
                                    text="Browse PDF Files",
                                    command=self.upload_pdf,
                                    style='Primary.TButton')
        self.upload_btn.pack(pady=5)
        
        self.file_info_frame = tk.Frame(upload_content, bg='#e7f1ff', relief='flat')
        self.file_info_frame.pack(fill=tk.X, pady=(10, 0))
        
        file_info_inner = tk.Frame(self.file_info_frame, bg='#e7f1ff')
        file_info_inner.pack(fill=tk.X, padx=15, pady=10)
        
        self.file_icon = tk.Label(file_info_inner, text="📋", font=('Arial', 12), bg='#e7f1ff')
        self.file_icon.pack(side=tk.LEFT)
        
        self.file_label = tk.Label(file_info_inner,
                                  text="No file selected",
                                  font=('Arial', 10),
                                  bg='#e7f1ff',
                                  fg=self.primary_color)
        self.file_label.pack(side=tk.LEFT, padx=(10, 0))
        
        self.file_info_frame.pack_forget()
        
        action_card = tk.Frame(self.upload_tab, bg='white', relief='raised', borderwidth=1)
        action_card.pack(fill=tk.X, pady=(0, 15))
        
        action_content = tk.Frame(action_card, bg='white')
        action_content.pack(fill=tk.X, padx=20, pady=20)
        
        progress_header = tk.Frame(action_content, bg='white')
        progress_header.pack(fill=tk.X, pady=(0, 10))
        
        progress_title = tk.Label(progress_header,
                                 text="Conversion Progress",
                                 font=('Arial', 12, 'bold'),
                                 bg='white',
                                 fg=self.dark_text)
        progress_title.pack(side=tk.LEFT)
        
        self.status_label = tk.Label(progress_header,
                                    text="Ready to convert",
                                    font=('Arial', 10),
                                    bg='white',
                                    fg='#6c757d')
        self.status_label.pack(side=tk.RIGHT)
        
        self.progress = ttk.Progressbar(action_content, 
                                       mode='indeterminate')
        self.progress.pack(fill=tk.X, pady=(0, 15))
        
        button_frame = tk.Frame(action_content, bg='white')
        button_frame.pack(fill=tk.X)
        
        self.extract_btn = ttk.Button(button_frame,
                                     text="🔍 Extract & Edit Data",
                                     command=self.extract_and_edit,
                                     style='Primary.TButton',
                                     state="disabled")
        self.extract_btn.pack(side=tk.RIGHT, padx=(10, 0))
        
        self.convert_btn = ttk.Button(button_frame,
                                     text="🚀 Convert to Excel",
                                     command=self.convert_to_excel,
                                     style='Success.TButton',
                                     state="disabled")
        self.convert_btn.pack(side=tk.RIGHT, padx=(10, 0))
        
        self.reset_btn = ttk.Button(button_frame,
                                   text="Clear",
                                   command=self.reset_converter,
                                   style='Secondary.TButton')
        self.reset_btn.pack(side=tk.RIGHT)
        
        log_card = tk.Frame(self.upload_tab, bg='white', relief='raised', borderwidth=1)
        log_card.pack(fill=tk.BOTH, expand=True)
        
        log_header = tk.Frame(log_card, bg='white')
        log_header.pack(fill=tk.X, padx=20, pady=(15, 10))
        
        log_icon = tk.Label(log_header, text="📝", font=('Arial', 14), bg='white')
        log_icon.pack(side=tk.LEFT)
        
        log_title = tk.Label(log_header,
                            text="Conversion Log",
                            font=('Arial', 12, 'bold'),
                            bg='white',
                            fg=self.dark_text)
        log_title.pack(side=tk.LEFT, padx=(10, 0))
        
        log_content = tk.Frame(log_card, bg='white')
        log_content.pack(fill=tk.BOTH, expand=True, padx=20, pady=(0, 20))
        
        text_frame = tk.Frame(log_content, bg='white')
        text_frame.pack(fill=tk.BOTH, expand=True)
        
        self.log_text = tk.Text(text_frame, 
                               height=8, 
                               wrap=tk.WORD,
                               font=('Arial', 9),
                               bg='#f8f9fa',
                               fg=self.dark_text,
                               borderwidth=1,
                               relief='solid',
                               padx=10,
                               pady=10)
        
        scrollbar = ttk.Scrollbar(text_frame, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)
        
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

    def create_kpi_tab(self):
        """Create the KPI Analysis tab"""
        # KPI Card
        kpi_card = tk.Frame(self.kpi_tab, bg='white', relief='raised', borderwidth=1)
        kpi_card.pack(fill=tk.BOTH, expand=True, pady=(0, 15))

        # KPI header
        kpi_header = tk.Frame(kpi_card, bg='white')
        kpi_header.pack(fill=tk.X, padx=20, pady=(15, 10))

        kpi_icon = tk.Label(kpi_header, 
                    text="📊", 
                    font=('Arial', 16),
                    bg='white')
        kpi_icon.pack(side=tk.LEFT)

        kpi_title = tk.Label(kpi_header,
                        text="General KPI Analysis",
                        font=('Arial', 14, 'bold'),
                        bg='white',
                        fg=self.dark_text)
        kpi_title.pack(side=tk.LEFT, padx=(10, 0))

        self.kpi_status = tk.Label(kpi_header,
                            text="No data available for analysis",
                            font=('Arial', 10),
                            bg='white',
                            fg='#6c757d')
        self.kpi_status.pack(side=tk.RIGHT)

        # KPI content
        kpi_content = tk.Frame(kpi_card, bg='white')
        kpi_content.pack(fill=tk.BOTH, expand=True, padx=20, pady=(0, 20))

        # KPI controls frame
        kpi_controls = tk.Frame(kpi_content, bg='white')
        kpi_controls.pack(fill=tk.X, pady=(0, 15))
        
        # Column selection for KPI calculation
        column_frame = tk.Frame(kpi_controls, bg='white')
        column_frame.pack(fill=tk.X, pady=(0, 10))
        
        tk.Label(column_frame, text="Select column for KPI analysis:",
                font=('Arial', 10, 'bold'), bg='white').pack(anchor='w')
        
        self.kpi_column_var = tk.StringVar()
        self.kpi_column_combo = ttk.Combobox(column_frame, 
                                            textvariable=self.kpi_column_var,
                                            state="readonly",
                                            font=('Arial', 10))
        self.kpi_column_combo.pack(fill=tk.X, pady=(5, 0))
        
        # KPI calculation buttons
        kpi_buttons = tk.Frame(kpi_controls, bg='white')
        kpi_buttons.pack(fill=tk.X, pady=(10, 0))
        
        self.calculate_kpi_btn = ttk.Button(kpi_buttons,
                                        text="🧮 Calculate KPIs",
                                        command=self.calculate_kpis,
                                        style='Primary.TButton',
                                        state="disabled")
        self.calculate_kpi_btn.pack(side=tk.LEFT, padx=(0, 10))
        
        self.export_kpi_btn = ttk.Button(kpi_buttons,
                                    text="💾 Export KPI Report",
                                    command=self.export_kpi_report,
                                    style='Success.TButton',
                                    state="disabled")
        self.export_kpi_btn.pack(side=tk.LEFT)
        
        # KPI Results Frame
        results_frame = tk.Frame(kpi_content, bg='white')
        results_frame.pack(fill=tk.BOTH, expand=True)
        
        # Create scrollbars for KPI results
        kpi_v_scrollbar = ttk.Scrollbar(results_frame, orient="vertical")
        kpi_h_scrollbar = ttk.Scrollbar(results_frame, orient="horizontal")
        
        # Create Treeview for KPI results
        self.kpi_results_table = ttk.Treeview(results_frame, 
                                            yscrollcommand=kpi_v_scrollbar.set,
                                            xscrollcommand=kpi_h_scrollbar.set,
                                            show='tree headings',
                                            height=12)
        
        kpi_v_scrollbar.config(command=self.kpi_results_table.yview)
        kpi_h_scrollbar.config(command=self.kpi_results_table.xview)
        
        # Pack KPI table
        self.kpi_results_table.grid(row=0, column=0, sticky='nsew')
        kpi_v_scrollbar.grid(row=0, column=1, sticky='ns')
        kpi_h_scrollbar.grid(row=1, column=0, sticky='ew')
        
        results_frame.grid_rowconfigure(0, weight=1)
        results_frame.grid_columnconfigure(0, weight=1)
        
        # Configure KPI table columns
        self.kpi_results_table['columns'] = ('Value')
        self.kpi_results_table.heading('#0', text='KPI Metric')
        self.kpi_results_table.heading('Value', text='Value')
        self.kpi_results_table.column('#0', width=250, minwidth=200)
        self.kpi_results_table.column('Value', width=150, minwidth=100)
    
    def alternative_column_detection(self):
        """Alternative column detection using position-based matching"""
        column_mapping = {}
        
        # Get the actual column names from the dataframe
        columns = list(self.current_dataframe.columns)
        self.log_message(f"Available columns for alternative detection: {columns}")
        
        # Position-based matching (based on your image)
        if len(columns) >= 5:
            # Column A: Agent name (usually first column)
            column_mapping['agent_name'] = columns[0]
            
            # Column B: Average First response time (usually second column)
            column_mapping['first_response_time'] = columns[1]
            
            # Column C: Average Next response time (usually third column)
            column_mapping['next_response_time'] = columns[2]
            
            # Column D: Total First response SLA violated tickets (usually fourth column)
            if len(columns) >= 4:
                column_mapping['first_sla_violations'] = columns[3]
            
            # Column E: Total Next Response violated tickets (usually fifth column)
            if len(columns) >= 5:
                column_mapping['next_sla_violations'] = columns[4]
            
            self.log_message(f"Alternative detection result: {column_mapping}")
            return column_mapping
        
        return None
    
    def analyze_agent_performance(self):
        """Analyze agent performance based on the report format - for Agent Analysis tab"""
        if self.current_dataframe is None or self.current_dataframe.empty:
            messagebox.showerror("Error", "No data available for agent analysis")
            return
        
        try:
            # First try standard detection
            column_mapping = self.detect_agent_columns()
            
            # If standard detection fails, show available columns and try alternative
            if not column_mapping:
                available_columns = list(self.current_dataframe.columns)
                self.log_message(f"Available columns: {available_columns}")
                
                # Try alternative detection
                column_mapping = self.alternative_column_detection()
                
                if not column_mapping:
                    # Show user what columns are available
                    column_list = "\n".join([f"- {col}" for col in available_columns])
                    messagebox.showerror(
                        "Column Detection Failed", 
                        f"Could not automatically detect agent performance columns.\n\n"
                        f"Available columns:\n{column_list}\n\n"
                        f"Please ensure your data has columns for:\n"
                        f"- Agent names\n"
                        f"- First response times\n" 
                        f"- Next response times\n"
                        f"- SLA violation counts"
                    )
                    return
            
            self.log_message("Starting agent performance analysis...")
            
            # Clear previous results from AGENT table (not KPI table)
            for item in self.agent_results_table.get_children():
                self.agent_results_table.delete(item)
            
            # Calculate agent performance metrics
            agent_results = self.calculate_agent_metrics(column_mapping)
            
            # Display results in AGENT table (not KPI table)
            self.display_agent_performance(agent_results, column_mapping)
            
            self.agent_status.config(text="Agent performance analysis completed")  # Update agent status
            self.export_performance_btn.config(state="normal")
            self.refresh_agents_btn.config(state="normal")
            self.log_message("✓ Agent performance analysis completed")
            
        except Exception as e:
            error_msg = f"Agent analysis failed: {str(e)}"
            self.log_message(f"✗ ERROR: {error_msg}")
            self.log_message(f"Full error: {traceback.format_exc()}")
            messagebox.showerror("Analysis Error", 
                            f"An error occurred during agent analysis:\n\n{error_msg}")

    def detect_agent_columns(self):
        """Detect and map agent performance report columns"""
        column_mapping = {}
        
        for col in self.current_dataframe.columns:
            col_lower = str(col).lower()
            
            # Detect agent name column - more flexible matching
            if any(keyword in col_lower for keyword in ['agent', 'name', 'agent name']):
                column_mapping['agent_name'] = col
            
            # Detect first response time column - match your exact format
            elif any(keyword in col_lower for keyword in ['first response', 'first response time', 'average first response']):
                column_mapping['first_response_time'] = col
            
            # Detect next response time column - match your exact format  
            elif any(keyword in col_lower for keyword in ['next response', 'next response time', 'average next response']):
                column_mapping['next_response_time'] = col
            
            # Detect first response SLA violations - match your exact format
            elif any(keyword in col_lower for keyword in ['first response sla', 'first sla', 'total first response sla']):
                column_mapping['first_sla_violations'] = col
            
            # Detect next response SLA violations - match your exact format
            elif any(keyword in col_lower for keyword in ['next response sla', 'next sla', 'total next response']):
                column_mapping['next_sla_violations'] = col
        
        # Log what we found for debugging
        self.log_message(f"Column detection results: {column_mapping}")
        self.log_message(f"Available columns: {list(self.current_dataframe.columns)}")
        
        # Validate we have the essential columns
        essential_cols = ['agent_name', 'first_response_time', 'next_response_time']
        missing_cols = [col for col in essential_cols if col not in column_mapping]
        
        if missing_cols:
            self.log_message(f"Missing essential columns: {missing_cols}")
            # Try alternative detection if main detection fails
            return self.alternative_column_detection()
        
        self.log_message(f"Detected agent report format: {column_mapping}")
        return column_mapping


    def calculate_agent_metrics(self, column_mapping):
        """Calculate performance metrics for each agent"""
        results = {
            'agents': [],
            'performance_scores': [],
            'first_response_scores': [],
            'next_response_scores': [],
            'sla_compliance_scores': []
        }
        
        for index, row in self.current_dataframe.iterrows():
            agent_name = row[column_mapping['agent_name']]
            
            # Calculate response time scores
            first_response_score = self.score_response_time(row[column_mapping['first_response_time']])
            next_response_score = self.score_response_time(row[column_mapping['next_response_time']])
            
            # Calculate SLA compliance scores
            sla_score = self.score_sla_compliance(
                row.get(column_mapping.get('first_sla_violations', ''), 0),
                row.get(column_mapping.get('next_sla_violations', ''), 0)
            )
            
            # Calculate overall performance score (weighted)
            overall_score = (
                first_response_score * 0.4 +  # 40% weight for first response
                next_response_score * 0.3 +   # 30% weight for next response  
                sla_score * 0.3               # 30% weight for SLA compliance
            )
            
            results['agents'].append(agent_name)
            results['performance_scores'].append(overall_score)
            results['first_response_scores'].append(first_response_score)
            results['next_response_scores'].append(next_response_score)
            results['sla_compliance_scores'].append(sla_score)
        
        return results

    def score_response_time(self, time_str):
        """Convert time string to performance score (0-100)"""
        try:
            # Convert time string to total minutes
            total_minutes = self.time_to_minutes(str(time_str))
            
            # Score based on response time (lower is better)
            if total_minutes <= 30:  # Under 30 minutes = perfect score
                return 100
            elif total_minutes <= 60:  # 30-60 minutes = 80-99 score
                return max(80, 100 - (total_minutes - 30) * 0.5)
            elif total_minutes <= 120:  # 1-2 hours = 60-79 score
                return max(60, 80 - (total_minutes - 60) * 0.3)
            elif total_minutes <= 240:  # 2-4 hours = 40-59 score
                return max(40, 60 - (total_minutes - 120) * 0.2)
            else:  # Over 4 hours = 0-39 score
                return max(0, 40 - (total_minutes - 240) * 0.1)
        except:
            return 50  # Default score for invalid data

    def time_to_minutes(self, time_str):
        """Convert time string like '1h 27m 49s' to total minutes - more robust version"""
        try:
            time_str = str(time_str).strip().lower()
            
            # Handle empty or invalid strings
            if not time_str or time_str in ['nan', 'none', '']:
                return 480  # Default to 8 hours
            
            # Remove any extra spaces and normalize
            time_str = ' '.join(time_str.split())
            
            hours = 0
            minutes = 0
            seconds = 0
            
            # Extract hours
            if 'h' in time_str:
                hours_part = time_str.split('h')[0]
                # Extract the last number before 'h'
                hours_match = ''.join(filter(str.isdigit, hours_part.split()[-1] if ' ' in hours_part else hours_part))
                hours = float(hours_match) if hours_match else 0
                time_str = time_str.split('h', 1)[1]
            
            # Extract minutes
            if 'm' in time_str:
                minutes_part = time_str.split('m')[0]
                # Extract the last number before 'm'
                minutes_match = ''.join(filter(str.isdigit, minutes_part.split()[-1] if ' ' in minutes_part else minutes_part))
                minutes = float(minutes_match) if minutes_match else 0
                time_str = time_str.split('m', 1)[1]
            
            # Extract seconds
            if 's' in time_str:
                seconds_part = time_str.split('s')[0]
                # Extract the last number before 's'
                seconds_match = ''.join(filter(str.isdigit, seconds_part.split()[-1] if ' ' in seconds_part else seconds_part))
                seconds = float(seconds_match) if seconds_match else 0
            
            total_minutes = hours * 60 + minutes + seconds / 60
            self.log_message(f"Converted '{time_str}' to {total_minutes:.2f} minutes")
            return total_minutes
            
        except Exception as e:
            self.log_message(f"Time conversion error for '{time_str}': {str(e)}")
            return 480  # Default to 8 hours if conversion fails

    def score_sla_compliance(self, first_sla_violations=0, next_sla_violations=0):
        """Calculate SLA compliance score based on violation counts"""
        try:
            total_violations = float(first_sla_violations or 0) + float(next_sla_violations or 0)
            
            if total_violations == 0:
                return 100  # Perfect score for no violations
            elif total_violations <= 2:
                return 80   # Good score for 1-2 violations
            elif total_violations <= 5:
                return 60   # Average score for 3-5 violations
            elif total_violations <= 10:
                return 40   # Poor score for 6-10 violations
            else:
                return 20   # Very poor score for more than 10 violations
        except:
            return 50  # Default score for invalid data

    def display_agent_performance(self, results, column_mapping):
        """Display agent performance results in the AGENT table (not KPI table)"""
        # Overall statistics
        overall_item = self.agent_results_table.insert('', 'end', text='--- Overall Performance ---', values=('',))
        
        avg_performance = sum(results['performance_scores']) / len(results['performance_scores'])
        self.agent_results_table.insert(overall_item, 'end', text='Average Performance Score', values=(f"{avg_performance:.1f}%"))
        
        top_performer_idx = results['performance_scores'].index(max(results['performance_scores']))
        self.agent_results_table.insert(overall_item, 'end', text='Top Performer', 
                                    values=(f"{results['agents'][top_performer_idx]} ({max(results['performance_scores']):.1f}%)"))
        
        lowest_performer_idx = results['performance_scores'].index(min(results['performance_scores']))
        self.agent_results_table.insert(overall_item, 'end', text='Needs Improvement', 
                                    values=(f"{results['agents'][lowest_performer_idx]} ({min(results['performance_scores']):.1f}%)"))
        
        # Performance distribution
        distribution_item = self.agent_results_table.insert('', 'end', text='--- Performance Distribution ---', values=('',))
        
        excellent_count = sum(1 for score in results['performance_scores'] if score >= 90)
        good_count = sum(1 for score in results['performance_scores'] if 75 <= score < 90)
        average_count = sum(1 for score in results['performance_scores'] if 60 <= score < 75)
        needs_improvement_count = sum(1 for score in results['performance_scores'] if 40 <= score < 60)
        poor_count = sum(1 for score in results['performance_scores'] if score < 40)
        
        self.agent_results_table.insert(distribution_item, 'end', text='Excellent (90-100%)', values=(f"{excellent_count} agents"))
        self.agent_results_table.insert(distribution_item, 'end', text='Good (75-89%)', values=(f"{good_count} agents"))
        self.agent_results_table.insert(distribution_item, 'end', text='Average (60-74%)', values=(f"{average_count} agents"))
        self.agent_results_table.insert(distribution_item, 'end', text='Needs Improvement (40-59%)', values=(f"{needs_improvement_count} agents"))
        self.agent_results_table.insert(distribution_item, 'end', text='Poor (<40%)', values=(f"{poor_count} agents"))
        
        # Individual agent performance
        agents_item = self.agent_results_table.insert('', 'end', text='--- Agent Rankings ---', values=('',))
        
        # Sort agents by performance score
        sorted_indices = sorted(range(len(results['performance_scores'])), 
                            key=lambda i: results['performance_scores'][i], reverse=True)
        
        for i, idx in enumerate(sorted_indices):
            rank = i + 1
            agent_name = results['agents'][idx]
            score = results['performance_scores'][idx]
            
            performance_level = "Excellent" if score >= 90 else \
                            "Good" if score >= 75 else \
                            "Average" if score >= 60 else \
                            "Needs Improvement" if score >= 40 else "Poor"
            
            self.agent_results_table.insert(agents_item, 'end', 
                                        text=f"{rank}. {agent_name}", 
                                        values=(f"{score:.1f}% ({performance_level})"))

    def create_edit_tab(self):
        editor_card = tk.Frame(self.edit_tab, bg='white', relief='raised', borderwidth=1)
        editor_card.pack(fill=tk.BOTH, expand=True, pady=(0, 15))
        
        editor_header = tk.Frame(editor_card, bg='white')
        editor_header.pack(fill=tk.X, padx=20, pady=(15, 10))
        
        editor_icon = tk.Label(editor_header, 
                              text="✏️", 
                              font=('Arial', 16),
                              bg='white')
        editor_icon.pack(side=tk.LEFT)
        
        editor_title = tk.Label(editor_header,
                               text="Data Editor",
                               font=('Arial', 14, 'bold'),
                               bg='white',
                               fg=self.dark_text)
        editor_title.pack(side=tk.LEFT, padx=(10, 0))
        
        self.editor_status = tk.Label(editor_header,
                                    text="No data loaded",
                                    font=('Arial', 10),
                                    bg='white',
                                    fg='#6c757d')
        self.editor_status.pack(side=tk.RIGHT)
        
        editor_content = tk.Frame(editor_card, bg='white')
        editor_content.pack(fill=tk.BOTH, expand=True, padx=20, pady=(0, 20))
        
        table_frame = tk.Frame(editor_content, bg='white')
        table_frame.pack(fill=tk.BOTH, expand=True)
        
        v_scrollbar = ttk.Scrollbar(table_frame, orient="vertical")
        h_scrollbar = ttk.Scrollbar(table_frame, orient="horizontal")
        
        self.data_table = ttk.Treeview(table_frame, 
                                      yscrollcommand=v_scrollbar.set,
                                      xscrollcommand=h_scrollbar.set,
                                      show='headings')
        
        v_scrollbar.config(command=self.data_table.yview)
        h_scrollbar.config(command=self.data_table.xview)
        
        self.data_table.grid(row=0, column=0, sticky='nsew')
        v_scrollbar.grid(row=0, column=1, sticky='ns')
        h_scrollbar.grid(row=1, column=0, sticky='ew')
        
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)
        
        editor_buttons = tk.Frame(editor_content, bg='white')
        editor_buttons.pack(fill=tk.X, pady=(15, 0))
        
        self.save_pdf_btn = ttk.Button(editor_buttons,
                                      text="📄 Save as PDF",
                                      command=self.save_as_pdf,
                                      style='Primary.TButton',
                                      state="disabled")
        self.save_pdf_btn.pack(side=tk.RIGHT, padx=(10, 0))
        
        self.save_edit_btn = ttk.Button(editor_buttons,
                                       text="💾 Save Changes",
                                       command=self.save_edits,
                                       style='Success.TButton',
                                       state="disabled")
        self.save_edit_btn.pack(side=tk.RIGHT, padx=(10, 0))
        
        self.add_column_btn = ttk.Button(editor_buttons,
                                        text="➕ Add Column",
                                        command=self.add_column,
                                        style='Primary.TButton',
                                        state="disabled")
        self.add_column_btn.pack(side=tk.RIGHT, padx=(10, 0))
        
        self.add_row_btn = ttk.Button(editor_buttons,
                                     text="➕ Add Row",
                                     command=self.add_row,
                                     style='Primary.TButton',
                                     state="disabled")
        self.add_row_btn.pack(side=tk.RIGHT, padx=(10, 0))
        
        self.delete_row_btn = ttk.Button(editor_buttons,
                                        text="🗑️ Delete Row",
                                        command=self.delete_row,
                                        style='Secondary.TButton',
                                        state="disabled")
        self.delete_row_btn.pack(side=tk.RIGHT, padx=(10, 0))
        
        self.data_table.bind('<Double-1>', self.on_cell_double_click)
    
    def calculate_kpis(self):
        """Calculate various KPIs for the selected column (supports both numeric and time columns)"""
        if self.current_dataframe is None or self.current_dataframe.empty:
            messagebox.showerror("Error", "No data available for KPI analysis")
            return
        
        selected_column = self.kpi_column_var.get()
        if not selected_column:
            messagebox.showerror("Error", "Please select a column for KPI analysis")
            return
        
        try:
            self.log_message(f"Calculating KPIs for column: {selected_column}")
            
            # Clear previous results
            for item in self.kpi_results_table.get_children():
                self.kpi_results_table.delete(item)
            
            # Check if this is a time column
            is_time_column = False
            sample_value = str(self.current_dataframe[selected_column].iloc[0]) if len(self.current_dataframe) > 0 else ""
            if any(time_unit in sample_value.lower() for time_unit in ['h', 'm', 's']):
                is_time_column = True
                # Convert time strings to minutes
                numeric_data = self.current_dataframe[selected_column].apply(
                    lambda x: self.time_to_minutes(str(x)) if pd.notna(x) else float('nan')
                )
                numeric_data = numeric_data.dropna()
                unit = "minutes"
            else:
                # Convert to numeric for regular columns
                numeric_data = pd.to_numeric(self.current_dataframe[selected_column], errors='coerce')
                numeric_data = numeric_data.dropna()
                unit = "units"
            
            if len(numeric_data) == 0:
                messagebox.showerror("Error", f"No valid data found in column '{selected_column}'")
                return
            
            # Calculate basic statistics
            if is_time_column:
                kpi_results = {
                    'Total Records': len(numeric_data),
                    'Valid Records': f"{len(numeric_data)}",
                    'Sum': f"{numeric_data.sum():.2f} {unit}",
                    'Average (Mean)': f"{numeric_data.mean():.2f} {unit}",
                    'Median': f"{numeric_data.median():.2f} {unit}",
                    'Minimum Value': f"{numeric_data.min():.2f} {unit}",
                    'Maximum Value': f"{numeric_data.max():.2f} {unit}",
                    'Range': f"{numeric_data.max() - numeric_data.min():.2f} {unit}",
                    'Standard Deviation': f"{numeric_data.std():.2f} {unit}",
                }
            else:
                kpi_results = {
                    'Total Records': len(numeric_data),
                    'Valid Numeric Records': f"{len(numeric_data)}",
                    'Sum': f"{numeric_data.sum():,.2f}",
                    'Average (Mean)': f"{numeric_data.mean():,.2f}",
                    'Median': f"{numeric_data.median():,.2f}",
                    'Minimum Value': f"{numeric_data.min():,.2f}",
                    'Maximum Value': f"{numeric_data.max():,.2f}",
                    'Range': f"{numeric_data.max() - numeric_data.min():,.2f}",
                    'Standard Deviation': f"{numeric_data.std():,.2f}",
                    'Variance': f"{numeric_data.var():,.2f}",
                }
            
            # Add to table
            for metric, value in kpi_results.items():
                self.kpi_results_table.insert('', 'end', text=metric, values=(value,))
            
            # Calculate percentiles
            percentiles = {
                '25th Percentile (Q1)': numeric_data.quantile(0.25),
                '50th Percentile (Median)': numeric_data.quantile(0.5),
                '75th Percentile (Q3)': numeric_data.quantile(0.75),
                '90th Percentile': numeric_data.quantile(0.9),
                '95th Percentile': numeric_data.quantile(0.95),
            }
            
            # Add percentiles section
            percentiles_item = self.kpi_results_table.insert('', 'end', text='--- Percentiles ---', values=('',))
            for metric, value in percentiles.items():
                if is_time_column:
                    formatted_value = f"{value:.2f} {unit}"
                else:
                    formatted_value = f"{value:,.2f}"
                self.kpi_results_table.insert(percentiles_item, 'end', text=metric, values=(formatted_value,))
            
            if not is_time_column:
                # Calculate additional business KPIs for numeric columns
                business_kpis = {
                    'Growth Rate (Max/Min)': f"{(numeric_data.max() / numeric_data.min() - 1) * 100:.2f}%" if numeric_data.min() > 0 else "N/A",
                    'Coefficient of Variation': f"{(numeric_data.std() / numeric_data.mean() * 100):.2f}%" if numeric_data.mean() != 0 else "N/A",
                    'Data Quality Score': f"{(len(numeric_data) / len(self.current_dataframe[selected_column]) * 100):.1f}%",
                }
                
                # Add business KPIs section
                business_item = self.kpi_results_table.insert('', 'end', text='--- Business KPIs ---', values=('',))
                for metric, value in business_kpis.items():
                    self.kpi_results_table.insert(business_item, 'end', text=metric, values=(value,))
            
            self.kpi_status.config(text=f"KPIs calculated for: {selected_column}")
            self.export_kpi_btn.config(state="normal")
            self.log_message(f"✓ KPI analysis completed for {selected_column}")
            
        except Exception as e:
            error_msg = f"KPI calculation failed: {str(e)}"
            self.log_message(f"✗ ERROR: {error_msg}")
            messagebox.showerror("KPI Calculation Error", 
                            f"An error occurred during KPI calculation:\n\n{error_msg}")
   
    def export_kpi_report(self):
        """Export KPI results to Excel"""
        if not self.kpi_results_table.get_children():
            messagebox.showerror("Error", "No KPI results to export")
            return
        
        try:
            default_name = os.path.splitext(os.path.basename(self.current_file))[0] + "_kpi_report.xlsx"
            output_path = filedialog.asksaveasfilename(
                title="Save KPI Report As",
                defaultextension=".xlsx",
                initialfile=default_name,
                filetypes=[("Excel Files", "*.xlsx"), ("All Files", "*.*")]
            )
            
            if output_path:
                # Collect KPI data from treeview
                kpi_data = []
                for item in self.kpi_results_table.get_children():
                    metric = self.kpi_results_table.item(item, 'text')
                    value = self.kpi_results_table.item(item, 'values')[0] if self.kpi_results_table.item(item, 'values') else ""
                    
                    # Skip section headers
                    if not metric.startswith('---'):
                        kpi_data.append({'KPI Metric': metric, 'Value': value})
                    
                    # Handle child items (percentiles, business KPIs)
                    for child in self.kpi_results_table.get_children(item):
                        child_metric = self.kpi_results_table.item(child, 'text')
                        child_value = self.kpi_results_table.item(child, 'values')[0] if self.kpi_results_table.item(child, 'values') else ""
                        kpi_data.append({'KPI Metric': child_metric, 'Value': child_value})
                
                # Create DataFrame and save to Excel
                kpi_df = pd.DataFrame(kpi_data)
                
                with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                    # KPI Summary sheet
                    kpi_df.to_excel(writer, sheet_name='KPI Summary', index=False)
                    
                    # Raw Data sheet
                    self.current_dataframe.to_excel(writer, sheet_name='Raw Data', index=False)
                    
                    # Get workbook for formatting
                    workbook = writer.book
                    kpi_sheet = writer.sheets['KPI Summary']
                    
                    # Auto-adjust column widths
                    for column in kpi_sheet.columns:
                        max_length = 0
                        column_letter = column[0].column_letter
                        for cell in column:
                            try:
                                if len(str(cell.value)) > max_length:
                                    max_length = len(str(cell.value))
                            except:
                                pass
                        adjusted_width = min(max_length + 2, 50)
                        kpi_sheet.column_dimensions[column_letter].width = adjusted_width
                    
                    # Format header
                    for cell in kpi_sheet[1]:
                        cell.font = Font(bold=True)
                
                self.log_message("✓ KPI report exported successfully!")
                
                if messagebox.askyesno("Success", 
                                    f"KPI report saved successfully!\n\n"
                                    f"Location: {output_path}\n\n"
                                    f"Would you like to open the file?"):
                    try:
                        os.startfile(output_path)
                    except:
                        self.log_message("Could not open file automatically")
                        
        except Exception as e:
            error_msg = f"KPI export failed: {str(e)}"
            self.log_message(f"✗ ERROR: {error_msg}")
            messagebox.showerror("Export Error", 
                            f"An error occurred while exporting KPI report:\n\n{error_msg}")
    
    def export_performance_report(self):
        """Export agent performance report to Excel - using agent table data"""
        if not self.agent_results_table.get_children():
            messagebox.showerror("Error", "No performance results to export")
            return
        
        try:
            default_name = os.path.splitext(os.path.basename(self.current_file))[0] + "_performance_report.xlsx"
            output_path = filedialog.asksaveasfilename(
                title="Save Performance Report As",
                defaultextension=".xlsx",
                initialfile=default_name,
                filetypes=[("Excel Files", "*.xlsx"), ("All Files", "*.*")]
            )
            
            if output_path:
                # Collect performance data from AGENT table (not KPI table)
                performance_data = []
                for item in self.agent_results_table.get_children():
                    metric = self.agent_results_table.item(item, 'text')
                    value = self.agent_results_table.item(item, 'values')[0] if self.agent_results_table.item(item, 'values') else ""
                    
                    if metric and value:
                        performance_data.append({'Metric': metric, 'Value': value})
                    
                    # Handle child items
                    for child in self.agent_results_table.get_children(item):
                        child_metric = self.agent_results_table.item(child, 'text')
                        child_value = self.agent_results_table.item(child, 'values')[0] if self.agent_results_table.item(child, 'values') else ""
                        if child_metric and child_value:
                            performance_data.append({'Metric': child_metric, 'Value': child_value})
                
                # Create DataFrame and save to Excel
                performance_df = pd.DataFrame(performance_data)
                
                with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                    # Performance Summary sheet
                    performance_df.to_excel(writer, sheet_name='Performance Summary', index=False)
                    
                    # Raw Data sheet
                    self.current_dataframe.to_excel(writer, sheet_name='Raw Data', index=False)
                    
                    # Get workbook for formatting
                    workbook = writer.book
                    performance_sheet = writer.sheets['Performance Summary']
                    
                    # Auto-adjust column widths
                    for column in performance_sheet.columns:
                        max_length = 0
                        column_letter = column[0].column_letter
                        for cell in column:
                            try:
                                if len(str(cell.value)) > max_length:
                                    max_length = len(str(cell.value))
                            except:
                                pass
                        adjusted_width = min(max_length + 2, 50)
                        performance_sheet.column_dimensions[column_letter].width = adjusted_width
                    
                    # Format header
                    for cell in performance_sheet[1]:
                        cell.font = Font(bold=True)
                
                self.log_message("✓ Performance report exported successfully!")
                
                if messagebox.askyesno("Success", 
                                    f"Performance report saved successfully!\n\n"
                                    f"Location: {output_path}\n\n"
                                    f"Would you like to open the file?"):
                    try:
                        os.startfile(output_path)
                    except:
                        self.log_message("Could not open file automatically")
                        
        except Exception as e:
            error_msg = f"Performance export failed: {str(e)}"
            self.log_message(f"✗ ERROR: {error_msg}")
            messagebox.showerror("Export Error", 
                            f"An error occurred while exporting performance report:\n\n{error_msg}")
    def upload_pdf(self):
        file_path = filedialog.askopenfilename(
            title="Select PDF File",
            filetypes=[("PDF Files", "*.pdf"), ("All Files", "*.*")]
        )
        
        if file_path:
            self.current_file = file_path
            file_size = os.path.getsize(file_path) / (1024 * 1024)
            
            self.file_label.config(text=f"{os.path.basename(file_path)} ({file_size:.2f} MB)")
            self.file_info_frame.pack(fill=tk.X, pady=(10, 0))
            
            self.extract_btn.config(state="normal")
            self.convert_btn.config(state="disabled")
            self.status_label.config(text="Ready to extract data")
            self.log_message(f"PDF file loaded: {os.path.basename(file_path)}")

    def extract_and_edit(self):
        if not self.current_file:
            return
        
        try:
            self.extract_btn.config(state="disabled")
            self.progress.start(10)
            self.status_label.config(text="Extracting data from PDF...")
            
            self.log_message("Starting PDF data extraction...")
            
            all_tables = []
            
            with pdfplumber.open(self.current_file) as pdf:
                total_pages = len(pdf.pages)
                self.log_message(f"Processing {total_pages} pages...")
                
                for page_num, page in enumerate(pdf.pages, 1):
                    self.log_message(f"Analyzing page {page_num}...")
                    
                    table_settings = {
                        "vertical_strategy": "lines", 
                        "horizontal_strategy": "lines",
                        "explicit_vertical_lines": [],
                        "explicit_horizontal_lines": [],
                        "snap_tolerance": 3,
                        "join_tolerance": 3,
                        "edge_min_length": 3,
                        "min_words_vertical": 3,
                        "min_words_horizontal": 1,
                    }
                    
                    tables = page.extract_tables(table_settings)
                    
                    for table_num, table in enumerate(tables):
                        if table and any(any(cell is not None and str(cell).strip() for cell in row) for row in table):
                            cleaned_table = []
                            for row in table:
                                cleaned_row = [str(cell).strip() if cell is not None and str(cell).strip() else "" for cell in row]
                                if any(cleaned_row):
                                    cleaned_table.append(cleaned_row)
                            
                            if cleaned_table:
                                all_tables.append(cleaned_table)
                                self.log_message(f"Found table {len(all_tables)} on page {page_num}")
            
            if not all_tables:
                self.log_message("Warning: No tables detected in PDF")
                messagebox.showwarning("No Tables Found", 
                                      "No table data was found in the PDF.")
                return
            
            main_table = max(all_tables, key=len)
            self.log_message(f"Extracted table with {len(main_table)} rows")
            
            if len(main_table) > 0:
                first_row = main_table[0]
                non_empty_cells = sum(1 for cell in first_row if cell and str(cell).strip())
                
                if non_empty_cells >= len(first_row) * 0.5:
                    headers = first_row
                    data_rows = main_table[1:]
                    self.log_message("Using first row as table headers")
                else:
                    headers = [f"Column {chr(65+i)}" for i in range(len(main_table[0]))]
                    data_rows = main_table
                    self.log_message("Using generic column headers")
                
                self.current_dataframe = pd.DataFrame(data_rows, columns=headers)
                self.current_dataframe = self.current_dataframe.dropna(how='all')
                
                self.log_message(f"Created DataFrame with {len(self.current_dataframe)} rows and {len(self.current_dataframe.columns)} columns")
                
                self.notebook.select(1)
                self.populate_editor()
                self.convert_btn.config(state="normal")
                
                self.status_label.config(text="Data extracted - ready for editing!")
                self.log_message("✓ Data extraction completed - you can now edit the data")
                
            else:
                self.current_dataframe = pd.DataFrame()
                self.log_message("Warning: Table is empty")
            
        except Exception as e:
            error_msg = f"Extraction failed: {str(e)}"
            self.log_message(f"✗ ERROR: {error_msg}")
            messagebox.showerror("Extraction Error", 
                                f"An error occurred during extraction:\n\n{error_msg}")
            self.status_label.config(text="Extraction failed")
        
        finally:
            self.progress.stop()
            self.extract_btn.config(state="normal")

    def convert_to_excel(self):
        if self.current_dataframe is None or self.current_dataframe.empty:
            messagebox.showerror("Error", "No data available for conversion")
            return
        
        try:
            self.convert_btn.config(state="disabled")
            self.progress.start(10)
            self.status_label.config(text="Saving to Excel...")
            
            self.log_message("Starting Excel conversion...")
            
            default_name = os.path.splitext(os.path.basename(self.current_file))[0] + "_converted.xlsx"
            output_path = filedialog.asksaveasfilename(
                title="Save Excel File As",
                defaultextension=".xlsx",
                initialfile=default_name,
                filetypes=[("Excel Files", "*.xlsx"), ("All Files", "*.*")]
            )
            
            if output_path:
                self.log_message(f"Saving to: {output_path}")
                
                with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                    sheet_name = "Table_Data"
                    self.current_dataframe.to_excel(writer, sheet_name=sheet_name, index=False)
                    
                    workbook = writer.book
                    worksheet = writer.sheets[sheet_name]
                    
                    for column in worksheet.columns:
                        max_length = 0
                        column_letter = column[0].column_letter
                        for cell in column:
                            try:
                                if len(str(cell.value)) > max_length:
                                    max_length = len(str(cell.value))
                            except:
                                pass
                        adjusted_width = min(max_length + 2, 50)
                        worksheet.column_dimensions[column_letter].width = adjusted_width
                    
                    thin_border = Border(left=Side(style='thin'), 
                                        right=Side(style='thin'), 
                                        top=Side(style='thin'), 
                                        bottom=Side(style='thin'))
                    
                    for row in worksheet.iter_rows(min_row=1, max_row=len(self.current_dataframe)+1, 
                                                  min_col=1, max_col=len(self.current_dataframe.columns)):
                        for cell in row:
                            cell.border = thin_border
                    
                    for cell in worksheet[1]:
                        cell.font = Font(bold=True)
                
                self.status_label.config(text="Conversion completed!")
                self.log_message("✓ Conversion completed successfully!")
                self.log_message(f"✓ Table saved with {len(self.current_dataframe)} rows and {len(self.current_dataframe.columns)} columns")
                
                if messagebox.askyesno("Success", 
                                      f"Excel table saved successfully!\n\n"
                                      f"Location: {output_path}\n"
                                      f"Rows: {len(self.current_dataframe)}\n"
                                      f"Columns: {len(self.current_dataframe.columns)}\n\n"
                                      f"Would you like to open the file?"):
                    try:
                        os.startfile(output_path)
                    except:
                        import subprocess
                        import sys
                        try:
                            if os.name == 'nt':
                                os.startfile(output_path)
                            elif os.name == 'posix':
                                subprocess.call(('open', output_path) if sys.platform == 'darwin' else ('xdg-open', output_path))
                        except:
                            self.log_message("Could not open file automatically")
                
        except Exception as e:
            error_msg = f"Conversion failed: {str(e)}"
            self.log_message(f"✗ ERROR: {error_msg}")
            self.log_message(traceback.format_exc())
            messagebox.showerror("Conversion Error", 
                                f"An error occurred during conversion:\n\n{error_msg}")
            self.status_label.config(text="Conversion failed")
        
        finally:
            self.progress.stop()
            self.convert_btn.config(state="normal")

    def save_as_pdf(self):
        if self.current_dataframe is None or self.current_dataframe.empty:
            messagebox.showerror("Error", "No data available to save as PDF")
            return
        
        try:
            default_name = os.path.splitext(os.path.basename(self.current_file))[0] + "_edited.pdf"
            output_path = filedialog.asksaveasfilename(
                title="Save PDF File As",
                defaultextension=".pdf",
                initialfile=default_name,
                filetypes=[("PDF Files", "*.pdf"), ("All Files", "*.*")]
            )
            
            if not output_path:
                return
            
            self.log_message("Creating PDF file...")
            
            doc = SimpleDocTemplate(output_path, pagesize=A4)
            elements = []
            
            styles = getSampleStyleSheet()
            title_style = styles['Heading1']
            title_text = f"Extracted Table Data\nFrom: {os.path.basename(self.current_file)}"
            title = Paragraph(title_text, title_style)
            elements.append(title)
            
            table_data = []
            
            headers = list(self.current_dataframe.columns)
            table_data.append(headers)
            
            for index, row in self.current_dataframe.iterrows():
                table_row = [str(row[col]) for col in headers]
                table_data.append(table_row)
            
            table = Table(table_data)
            
            table_style = TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor(self.primary_color)),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, 0), 12),
                
                ('BACKGROUND', (0, 1), (-1, -1), colors.white),
                ('TEXTCOLOR', (0, 1), (-1, -1), colors.black),
                ('ALIGN', (0, 1), (-1, -1), 'LEFT'),
                ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
                ('FONTSIZE', (0, 1), (-1, -1), 10),
                
                ('GRID', (0, 0), (-1, -1), 1, colors.gray),
                ('LINEBELOW', (0, 0), (-1, 0), 2, colors.darkgray),
                
                ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#f8f9fa')]),
            ])
            
            table.setStyle(table_style)
            elements.append(table)
            
            doc.build(elements)
            
            self.log_message("✓ PDF file created successfully!")
            self.log_message(f"✓ PDF saved with {len(self.current_dataframe)} rows and {len(headers)} columns")
            
            if messagebox.askyesno("Success", 
                                  f"PDF file saved successfully!\n\n"
                                  f"Location: {output_path}\n"
                                  f"Rows: {len(self.current_dataframe)}\n"
                                  f"Columns: {len(headers)}\n\n"
                                  f"Would you like to open the file?"):
                try:
                    os.startfile(output_path)
                except:
                    import subprocess
                    import sys
                    try:
                        if os.name == 'nt':
                            os.startfile(output_path)
                        elif os.name == 'posix':
                            subprocess.call(('open', output_path) if sys.platform == 'darwin' else ('xdg-open', output_path))
                    except:
                        self.log_message("Could not open file automatically")
        
        except Exception as e:
            error_msg = f"PDF creation failed: {str(e)}"
            self.log_message(f"✗ ERROR: {error_msg}")
            messagebox.showerror("PDF Creation Error", 
                                f"An error occurred while creating PDF:\n\n{error_msg}")

    def refresh_agent_analysis(self):
        """Refresh the agent analysis"""
        if self.current_dataframe is not None:
            self.analyze_agent_performance()

    def on_tab_changed(self, event):
        current_tab = self.notebook.index(self.notebook.select())
        if current_tab == 1:  # Edit tab
            if self.current_dataframe is not None:
                self.populate_editor()
        elif current_tab == 2:  # Agent Analysis tab
            if self.current_dataframe is not None:
                # Enable the analyze button when switching to agent tab
                self.analyze_agents_btn.config(state="normal")
                self.refresh_agents_btn.config(state="normal")
        elif current_tab == 3:  # KPI tab
            if self.current_dataframe is not None:
                self.populate_kpi_columns()

    def populate_kpi_columns(self):
        """Populate the KPI column selector with all analyzable columns including time columns"""
        if self.current_dataframe is None:
            return
        
        # Find all analyzable columns (numeric + time columns)
        analyzable_columns = []
        
        for col in self.current_dataframe.columns:
            col_str = str(col).lower()
            
            # Check if it's a numeric column
            try:
                numeric_data = pd.to_numeric(self.current_dataframe[col], errors='coerce')
                if numeric_data.notna().sum() > 0:  # At least some numeric values
                    analyzable_columns.append(col)
                    continue
            except:
                pass
            
            # Check if it's a time column (contains time-related keywords)
            if any(keyword in col_str for keyword in ['time', 'response', 'hour', 'minute', 'second', 'h', 'm', 's']):
                # Test if the column contains time format data
                sample_value = str(self.current_dataframe[col].iloc[0]) if len(self.current_dataframe) > 0 else ""
                if any(time_unit in sample_value.lower() for time_unit in ['h', 'm', 's']):
                    analyzable_columns.append(col)
                    continue
        
        if analyzable_columns:
            self.kpi_column_combo['values'] = analyzable_columns
            self.kpi_column_combo.set(analyzable_columns[0])  # Set first analyzable column as default
            self.calculate_kpi_btn.config(state="normal")
            self.kpi_status.config(text=f"Found {len(analyzable_columns)} analyzable columns")
            self.log_message(f"Analyzable columns: {analyzable_columns}")
        else:
            self.kpi_column_combo['values'] = []
            self.kpi_column_combo.set('')
            self.calculate_kpi_btn.config(state="disabled")
            self.kpi_status.config(text="No analyzable columns found")

    def populate_editor(self):
        if self.current_dataframe is None:
            return
        
        for item in self.data_table.get_children():
            self.data_table.delete(item)
        
        columns = list(self.current_dataframe.columns)
        self.data_table['columns'] = columns
        
        for col in columns:
            self.data_table.heading(col, text=col)
            self.data_table.column(col, width=100, minwidth=50)
        
        for index, row in self.current_dataframe.iterrows():
            values = [str(row[col]) for col in columns]
            self.data_table.insert('', 'end', values=values)
        
        self.editor_status.config(text=f"Loaded: {len(self.current_dataframe)} rows, {len(columns)} columns")
        
        self.save_edit_btn.config(state="normal")
        self.add_row_btn.config(state="normal")
        self.add_column_btn.config(state="normal")
        self.delete_row_btn.config(state="normal")
        self.save_pdf_btn.config(state="normal")
        
        self.editor_modified = False

    def on_cell_double_click(self, event):
        item = self.data_table.selection()[0]
        column = self.data_table.identify_column(event.x)
        col_index = int(column[1:]) - 1
        
        current_value = self.data_table.item(item, 'values')[col_index]
        self.create_edit_window(item, col_index, current_value)

    def create_edit_window(self, item, col_index, current_value):
        edit_win = tk.Toplevel(self.root)
        edit_win.title("Edit Cell")
        edit_win.geometry("300x150")
        edit_win.configure(bg='white')
        edit_win.resizable(False, False)
        
        edit_win.transient(self.root)
        edit_win.grab_set()
        
        columns = list(self.current_dataframe.columns)
        col_name = columns[col_index]
        
        tk.Label(edit_win, text=f"Edit {col_name}:", font=('Arial', 11, 'bold'), 
                bg='white').pack(pady=(20, 5))
        
        entry_var = tk.StringVar(value=current_value)
        entry = tk.Entry(edit_win, textvariable=entry_var, font=('Arial', 11),
                        width=30)
        entry.pack(pady=10, padx=20)
        entry.select_range(0, tk.END)
        entry.focus()
        
        def save_edit():
            new_value = entry_var.get()
            current_values = list(self.data_table.item(item, 'values'))
            current_values[col_index] = new_value
            self.data_table.item(item, values=current_values)
            
            self.editor_modified = True
            self.editor_status.config(text=f"Modified: {len(self.current_dataframe)} rows, {len(columns)} columns")
            
            edit_win.destroy()
        
        def cancel_edit():
            edit_win.destroy()
        
        btn_frame = tk.Frame(edit_win, bg='white')
        btn_frame.pack(pady=10)
        
        ttk.Button(btn_frame, text="Save", command=save_edit, 
                  style='Success.TButton').pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Cancel", command=cancel_edit,
                  style='Secondary.TButton').pack(side=tk.LEFT, padx=5)
        
        entry.bind('<Return>', lambda e: save_edit())
        entry.bind('<Escape>', lambda e: cancel_edit())

    def add_row(self):
        if self.current_dataframe is None:
            return
        
        columns = list(self.current_dataframe.columns)
        empty_values = [""] * len(columns)
        self.data_table.insert('', 'end', values=empty_values)
        
        self.editor_modified = True
        self.editor_status.config(text=f"Modified: {len(self.data_table.get_children())} rows, {len(columns)} columns")

    def delete_row(self):
        selected = self.data_table.selection()
        if selected:
            self.data_table.delete(selected)
            self.editor_modified = True
            self.editor_status.config(text=f"Modified: {len(self.data_table.get_children())} rows, {len(self.current_dataframe.columns)} columns")

    def add_column(self):
        if self.current_dataframe is None:
            return
        
        self.create_add_column_window()

    def create_add_column_window(self):
        add_col_win = tk.Toplevel(self.root)
        add_col_win.title("Add New Column")
        add_col_win.geometry("350x200")
        add_col_win.configure(bg='white')
        add_col_win.resizable(False, False)
        
        add_col_win.transient(self.root)
        add_col_win.grab_set()
        
        tk.Label(add_col_win, text="Add New Column", 
                font=('Arial', 14, 'bold'), bg='white').pack(pady=(20, 10))
        
        tk.Label(add_col_win, text="Enter column name:", 
                font=('Arial', 10), bg='white').pack(pady=(5, 5))
        
        col_name_var = tk.StringVar(value=f"Column_{len(self.current_dataframe.columns) + 1}")
        entry = tk.Entry(add_col_win, textvariable=col_name_var, 
                        font=('Arial', 11), width=30)
        entry.pack(pady=10, padx=20)
        entry.select_range(0, tk.END)
        entry.focus()
        
        default_frame = tk.Frame(add_col_win, bg='white')
        default_frame.pack(pady=5)
        
        tk.Label(default_frame, text="Default value:", 
                font=('Arial', 10), bg='white').pack(side=tk.LEFT)
        
        default_value_var = tk.StringVar(value="")
        default_entry = tk.Entry(default_frame, textvariable=default_value_var,
                               font=('Arial', 10), width=15)
        default_entry.pack(side=tk.LEFT, padx=(5, 0))
        
        def add_new_column():
            col_name = col_name_var.get().strip()
            default_value = default_value_var.get()
            
            if not col_name:
                messagebox.showerror("Error", "Column name cannot be empty!")
                return
            
            if col_name in self.current_dataframe.columns:
                messagebox.showerror("Error", f"Column '{col_name}' already exists!")
                return
            
            self.current_dataframe[col_name] = default_value
            
            self.populate_editor()
            
            self.editor_modified = True
            self.editor_status.config(text=f"Modified: {len(self.current_dataframe)} rows, {len(self.current_dataframe.columns)} columns")
            
            self.log_message(f"✓ Added new column: '{col_name}'")
            add_col_win.destroy()
        
        def cancel_add():
            add_col_win.destroy()
        
        btn_frame = tk.Frame(add_col_win, bg='white')
        btn_frame.pack(pady=15)
        
        ttk.Button(btn_frame, text="Add Column", command=add_new_column, 
                  style='Success.TButton').pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Cancel", command=cancel_add,
                  style='Secondary.TButton').pack(side=tk.LEFT, padx=5)
        
        entry.bind('<Return>', lambda e: add_new_column())
        entry.bind('<Escape>', lambda e: cancel_add())

    def save_edits(self):
        if self.current_dataframe is None:
            return
        
        columns = list(self.current_dataframe.columns)
        new_data = []
        
        for item in self.data_table.get_children():
            values = self.data_table.item(item, 'values')
            new_data.append(values)
        
        self.current_dataframe = pd.DataFrame(new_data, columns=columns)
        
        self.editor_modified = False
        self.editor_status.config(text=f"Changes saved: {len(self.current_dataframe)} rows, {len(columns)} columns")
        self.log_message("✓ Editor changes saved")
        
        self.convert_btn.config(state="normal")

    def reset_converter(self):
        """Reset the converter to initial state"""
        self.current_file = None
        self.current_dataframe = None
        self.extracted_data = None
        self.file_label.config(text="No file selected")
        self.file_info_frame.pack_forget()
        self.extract_btn.config(state="disabled")
        self.convert_btn.config(state="disabled")
        self.status_label.config(text="Ready to convert")
        
        # Clear editor
        for item in self.data_table.get_children():
            self.data_table.delete(item)
        
        # Clear KPI results
        for item in self.kpi_results_table.get_children():
            self.kpi_results_table.delete(item)
        
        # Disable all buttons
        self.save_edit_btn.config(state="disabled")
        self.add_row_btn.config(state="disabled")
        self.add_column_btn.config(state="disabled")
        self.delete_row_btn.config(state="disabled")
        self.save_pdf_btn.config(state="disabled")
        self.calculate_kpi_btn.config(state="disabled")
        self.export_kpi_btn.config(state="disabled")
        self.editor_status.config(text="No data loaded")
        self.kpi_status.config(text="No data available for analysis")
        
        self.log_text.delete(1.0, tk.END)
        self.progress.stop()
        self.log_message("Converter reset - ready for new file")

    def log_message(self, message):
        timestamp = datetime.now().strftime("%H:%M:%S")
        
        if message.startswith("✓"):
            tag = "success"
            color = "#28a745"
        elif message.startswith("✗") or "ERROR" in message:
            tag = "error"
            color = "#dc3545"
        elif "Warning" in message:
            tag = "warning"
            color = "#ffc107"
        else:
            tag = "info"
            color = "#17a2b8"
        
        self.log_text.tag_configure(tag, foreground=color)
        
        self.log_text.insert(tk.END, f"[{timestamp}] ", "info")
        self.log_text.insert(tk.END, f"{message}\n", tag)
        self.log_text.see(tk.END)
        self.root.update()

    def run(self):
        self.root.after(100, self.position_window)
        self.root.mainloop()

    def position_window(self):
        """Position window slightly below top center"""
        self.root.update_idletasks()
        
        width = self.root.winfo_width()
        height = self.root.winfo_height()
        
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        
        # Calculate position (centered, 100px from top)
        x = (screen_width - width) // 2
        y = 100
        
        self.root.geometry(f"+{x}+{y}")
        self.root.deiconify()  # Ensure window is visible

    def on_closing(self):
        """Handle application closing"""
        if messagebox.askokcancel("Quit", "Do you want to quit the application?"):
            self.root.destroy()

if __name__ == "__main__":
    try:
        import pdfplumber
        import pandas as pd
        import openpyxl
        app = PDFToExcelConverter()
        app.run()
    except ImportError as e:
        print(f"Missing required package: {e}")
        print("Please install required packages:")
        print("pip install pdfplumber pandas openpyxl reportlab")
        input("Press Enter to exit...")