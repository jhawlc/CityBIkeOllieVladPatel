import tkinter as tk
from tkinter import filedialog, ttk, messagebox, Menu
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
import matplotlib.pyplot as plt
import pandas as pd
import seaborn as sns
import os, datetime
import colorsys

class XLSXMultiSourceApp:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("XLSX Dual-Source PivotChart App (Seaborn Edition)")
        self.root.geometry("1600x900")
        
        # --- SEABORN & STYLE SETUP ---
        sns.set_theme(style="whitegrid")
        self.current_theme_mode = "Default"
        self.rainbow_active = False
        self.hue = 0  # For rainbow cycle
        
        # Initialize TTK Style
        self.style = ttk.Style()
        self.style.theme_use('clam') # 'clam' allows easier color customization than 'vista'
        
        # --- MENU BAR ---
        self.setup_menu()

        # --- MAIN CONTAINER & SCROLLBAR ---
        self.main_frame = tk.Frame(self.root)
        self.main_frame.pack(fill="both", expand=True)

        self.canvas = tk.Canvas(self.main_frame, highlightthickness=0)
        self.canvas.pack(side="left", fill="both", expand=True)

        self.scrollbar = ttk.Scrollbar(self.main_frame, orient="vertical", command=self.canvas.yview)
        self.scrollbar.pack(side="right", fill="y")

        self.canvas.configure(yscrollcommand=self.scrollbar.set)

        self.scroll_content = tk.Frame(self.canvas)
        self.canvas_window_id = self.canvas.create_window(
            (0, 0), window=self.scroll_content, anchor="nw"
        )

        # --- BINDINGS ---
        self.scroll_content.bind("<Configure>", self.on_content_configure)
        self.canvas.bind("<Configure>", self.on_canvas_configure)

        # --- GRID WEIGHTS ---
        for i in range(5):
            self.scroll_content.grid_columnconfigure(i, weight=1 if i > 2 else 0)
        
        self.scroll_content.grid_rowconfigure(0, weight=1) 
        self.scroll_content.grid_rowconfigure(2, weight=1)

        self.data_sources = {1: None, 2: None}
        self.PAD_X = 5
        self.PAD_Y = 2

        # =========================================================
        # ROW 0: DATA SOURCE 1
        # =========================================================
        self.file_frame_1 = ttk.LabelFrame(self.scroll_content, text="File Source 1", padding=5)
        self.file_frame_1.grid(row=0, column=0, padx=self.PAD_X, pady=self.PAD_Y, sticky="nsew")

        self.settings_frame_1 = ttk.LabelFrame(self.scroll_content, text="Settings 1", padding=5)
        self.settings_frame_1.grid(row=0, column=1, padx=self.PAD_X, pady=self.PAD_Y, sticky="nsew")
        
        self.settings_frame_2 = ttk.LabelFrame(self.scroll_content, text="Settings 2", padding=5)
        self.settings_frame_2.grid(row=0, column=2, padx=self.PAD_X, pady=self.PAD_Y, sticky="nsew")

        self.graph_frame_1 = ttk.LabelFrame(self.scroll_content, text="Graph 1", padding=5)
        self.graph_frame_1.grid(row=0, column=3, padx=self.PAD_X, pady=self.PAD_Y, sticky="nsew")
        
        self.graph_frame_2 = ttk.LabelFrame(self.scroll_content, text="Graph 2", padding=5)
        self.graph_frame_2.grid(row=0, column=4, padx=self.PAD_X, pady=self.PAD_Y, sticky="nsew")

        # =========================================================
        # SEPARATOR
        # =========================================================
        sep = ttk.Separator(self.scroll_content, orient='horizontal')
        sep.grid(row=1, column=0, columnspan=5, sticky="ew", pady=5)

        # =========================================================
        # ROW 2: DATA SOURCE 2
        # =========================================================
        self.file_frame_2 = ttk.LabelFrame(self.scroll_content, text="File Source 2", padding=5)
        self.file_frame_2.grid(row=2, column=0, padx=self.PAD_X, pady=self.PAD_Y, sticky="nsew")

        self.settings_frame_3 = ttk.LabelFrame(self.scroll_content, text="Settings 3", padding=5)
        self.settings_frame_3.grid(row=2, column=1, padx=self.PAD_X, pady=self.PAD_Y, sticky="nsew")
        
        self.settings_frame_4 = ttk.LabelFrame(self.scroll_content, text="Settings 4", padding=5)
        self.settings_frame_4.grid(row=2, column=2, padx=self.PAD_X, pady=self.PAD_Y, sticky="nsew")

        self.graph_frame_3 = ttk.LabelFrame(self.scroll_content, text="Graph 3", padding=5)
        self.graph_frame_3.grid(row=2, column=3, padx=self.PAD_X, pady=self.PAD_Y, sticky="nsew")
        
        self.graph_frame_4 = ttk.LabelFrame(self.scroll_content, text="Graph 4", padding=5)
        self.graph_frame_4.grid(row=2, column=4, padx=self.PAD_X, pady=self.PAD_Y, sticky="nsew")
        
        # --- INITIALIZE WIDGETS ---
        self.setup_file_frame(1)
        self.setup_file_frame(2)

        for i in range(1, 5):
            self.setup_settings_widgets(i)
            self.setup_graph_widgets(i)

        # Apply default theme
        self.apply_theme("Default")

    # --- MENU & THEME LOGIC ---
    def setup_menu(self):
        menubar = Menu(self.root)
        
        # Settings Menu
        settings_menu = Menu(menubar, tearoff=0)
        settings_menu.add_command(label="System Default", command=lambda: self.apply_theme("Default"))
        settings_menu.add_command(label="Light Mode", command=lambda: self.apply_theme("Light"))
        settings_menu.add_command(label="Dark Mode", command=lambda: self.apply_theme("Dark"))
        settings_menu.add_separator()
        settings_menu.add_command(label="Rainbow Mode", command=lambda: self.apply_theme("Rainbow"))
        
        menubar.add_cascade(label="Settings", menu=settings_menu)
        
        # Help Menu
        help_menu = Menu(menubar, tearoff=0)
        help_menu.add_command(label="About", command=self.show_about)
        menubar.add_cascade(label="Help", menu=help_menu)
        
        self.root.config(menu=menubar)

    def show_about(self):
        messagebox.showinfo("About", "XLSX Seaborn App\nVersion 3.0\n\nFeatures:\n- Dual Data Sources\n- Seaborn Visualization\n- Theme Engine")

    def apply_theme(self, mode):
        self.current_theme_mode = mode
        self.rainbow_active = False # Stop rainbow if running
        
        # Common colors
        bg_color = "#f0f0f0"
        fg_color = "black"
        entry_bg = "white"
        entry_fg = "black"
        listbox_bg = "white"
        listbox_fg = "black"
        graph_face = "white"

        if mode == "Dark":
            bg_color = "#2b2b2b"
            fg_color = "#ffffff"
            entry_bg = "#404040"
            entry_fg = "#ffffff"
            listbox_bg = "#404040"
            listbox_fg = "#ffffff"
            graph_face = "#3c3f41"
            sns.set_style("darkgrid", {"axes.facecolor": ".2"})
        elif mode == "Light":
            bg_color = "#ffffff"
            fg_color = "#000000"
            entry_bg = "#f9f9f9"
            graph_face = "#ffffff"
            sns.set_style("whitegrid")
        elif mode == "Default":
            sns.set_style("whitegrid")
        elif mode == "Rainbow":
            self.rainbow_active = True
            self.rainbow_loop()
            return # Rainbow loop handles the rest

        # Apply to basic TK widgets
        self.root.configure(bg=bg_color)
        self.main_frame.configure(bg=bg_color)
        self.canvas.configure(bg=bg_color)
        self.scroll_content.configure(bg=bg_color)
        
        # Configure TTK Styles
        self.style.configure("TFrame", background=bg_color)
        self.style.configure("TLabelframe", background=bg_color, foreground=fg_color)
        self.style.configure("TLabelframe.Label", background=bg_color, foreground=fg_color)
        self.style.configure("TLabel", background=bg_color, foreground=fg_color)
        self.style.configure("TButton", background=bg_color)
        
        # Recursively update non-TTK widgets (Entry, Listbox)
        self.update_widget_colors(self.root, bg_color, fg_color, entry_bg, entry_fg, listbox_bg, listbox_fg)

    def update_widget_colors(self, widget, bg, fg, entry_bg, entry_fg, lb_bg, lb_fg):
        # Helper to traverse widget tree
        try:
            wtype = widget.winfo_class()
            if wtype == 'Listbox':
                widget.configure(bg=lb_bg, fg=lb_fg)
            elif wtype == 'Entry': # TTK Entry doesn't support direct config easily, but TK Entry does. 
                pass # TTK Entry handled by style usually, or system default.
            elif wtype == 'Label': # Standard tk Label
                widget.configure(bg=bg, fg=fg)
            elif wtype == 'Frame': # Standard tk Frame
                widget.configure(bg=bg)
        except:
            pass
        
        for child in widget.winfo_children():
            self.update_widget_colors(child, bg, fg, entry_bg, entry_fg, lb_bg, lb_fg)

    def rainbow_loop(self):
        if not self.rainbow_active:
            return
        
        # Generate RGB from HSV
        rgb = colorsys.hsv_to_rgb(self.hue, 0.5, 0.95) # Saturation 0.5 (Pastel), Value 0.95 (Bright)
        hex_color = '#%02x%02x%02x' % (int(rgb[0]*255), int(rgb[1]*255), int(rgb[2]*255))
        
        self.hue += 0.005
        if self.hue > 1: self.hue = 0

        # Apply only to backgrounds to prevent seizure-inducing flashing of text
        self.root.configure(bg=hex_color)
        self.main_frame.configure(bg=hex_color)
        self.canvas.configure(bg=hex_color)
        self.scroll_content.configure(bg=hex_color)
        
        self.style.configure("TFrame", background=hex_color)
        self.style.configure("TLabelframe", background=hex_color)
        self.style.configure("TLabelframe.Label", background=hex_color, foreground="black")
        self.style.configure("TLabel", background=hex_color, foreground="black")

        self.root.after(50, self.rainbow_loop)

    # --- LAYOUT LOGIC ---
    def on_content_configure(self, event):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def on_canvas_configure(self, event):
        req_height = self.scroll_content.winfo_reqheight()
        new_height = max(req_height, event.height)
        self.canvas.itemconfig(self.canvas_window_id, width=event.width, height=new_height)

    def on_graph_resize(self, event, chart_id):
        canvas = getattr(self, f"canvas_{chart_id}", None)
        figure = getattr(self, f"figure_{chart_id}", None)
        if canvas and figure and event.width > 1 and event.height > 1:
            w_inches = event.width / 100
            h_inches = event.height / 100
            figure.set_size_inches(w_inches, h_inches)
            canvas.draw_idle()

    # --- WIDGET SETUP ---
    def setup_file_frame(self, file_group_id):
        frame = getattr(self, f"file_frame_{file_group_id}")
        drop_label = tk.Label(frame, text=f"Click to Load File {file_group_id}", relief="groove", height=4, bg="#e1e1e1")
        drop_label.pack(fill="x", pady=(0, 5))
        drop_label.bind("<Button-1>", lambda e, gid=file_group_id: self.browse_file(gid))
        
        for txt, var_name in [("File:", "name"), ("Date:", "date"), ("Author:", "auth")]:
            var = tk.StringVar()
            setattr(self, f"file_{var_name}_var_{file_group_id}", var)
            container = tk.Frame(frame)
            container.pack(fill="x", pady=1)
            tk.Label(container, text=txt, width=7, anchor="w").pack(side="left")
            ttk.Entry(container, textvariable=var, state="readonly").pack(side="left", fill="x", expand=True)

    def setup_settings_widgets(self, chart_id):
        frame = getattr(self, f"settings_frame_{chart_id}")
        
        tk.Label(frame, text="Chart Type:", anchor="w").pack(fill="x")
        chart_var = tk.StringVar(value="Column Charts")
        setattr(self, f"chart_type_{chart_id}", chart_var)
        ttk.Combobox(frame, textvariable=chart_var, values=["Column Charts", "Bar Charts", "Pie Charts", "Line Charts"], state="readonly").pack(fill="x", pady=(0,5))

        pivot_frame = ttk.Frame(frame)
        pivot_frame.pack(fill="both", expand=True)
        LB_HEIGHT = 3 

        tk.Label(pivot_frame, text="Legend (Hue):", anchor="w", font=("Arial", 8)).pack(fill="x")
        legend_lb = tk.Listbox(pivot_frame, selectmode="single", height=LB_HEIGHT, exportselection=False)
        legend_lb.pack(fill="x")
        setattr(self, f"legend_listbox_{chart_id}", legend_lb)

        tk.Label(pivot_frame, text="X-Axis (Category):", anchor="w", font=("Arial", 8)).pack(fill="x", pady=(5,0))
        row_lb = tk.Listbox(pivot_frame, selectmode="single", height=LB_HEIGHT, exportselection=False)
        row_lb.pack(fill="x")
        setattr(self, f"row_listbox_{chart_id}", row_lb)

        val_frame = tk.Frame(pivot_frame)
        val_frame.pack(fill="x", pady=(5,0))
        tk.Label(val_frame, text="Y-Axis (Values):", anchor="w", font=("Arial", 8)).pack(side="left")
        
        agg_var = tk.StringVar(value="sum")
        setattr(self, f"agg_func_{chart_id}", agg_var)
        ttk.Combobox(val_frame, textvariable=agg_var, values=["sum", "mean", "max", "min", "count"], state="readonly", width=6).pack(side="right")
        
        val_lb = tk.Listbox(pivot_frame, selectmode="multiple", height=LB_HEIGHT, exportselection=False)
        val_lb.pack(fill="x")
        setattr(self, f"value_listbox_{chart_id}", val_lb)

        ttk.Button(frame, text="Generate (Seaborn)", command=lambda: self.update_graph(chart_id)).pack(pady=10, fill='x')

    def setup_graph_widgets(self, chart_id):
        frame = getattr(self, f"graph_frame_{chart_id}")
        figure = Figure(figsize=(2, 2), dpi=100) 
        # ax will be created fresh on plot
        setattr(self, f"figure_{chart_id}", figure)
        
        canvas = FigureCanvasTkAgg(figure, master=frame)
        canvas_widget = canvas.get_tk_widget()
        setattr(self, f"canvas_{chart_id}", canvas)
        canvas_widget.grid(row=0, column=0, sticky="nsew") 
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(0, weight=1)
        frame.bind("<Configure>", lambda e, id=chart_id: self.on_graph_resize(e, id))

    # --- DATA LOGIC ---
    def browse_file(self, file_group_id):
        path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
        if path:
            try:
                getattr(self, f"file_name_var_{file_group_id}").set(path.split("/")[-1])
                stat = os.stat(path)
                getattr(self, f"file_date_var_{file_group_id}").set(str(datetime.datetime.fromtimestamp(stat.st_ctime))[:16])
                getattr(self, f"file_auth_var_{file_group_id}").set("Unknown")
                
                df = pd.read_excel(path)
                self.data_sources[file_group_id] = df
                cols = list(df.columns)
                
                target_charts = [1, 2] if file_group_id == 1 else [3, 4]
                for chart_id in target_charts:
                    for lb_name in ["legend", "row", "value"]:
                        lb = getattr(self, f"{lb_name}_listbox_{chart_id}")
                        lb.delete(0, tk.END)
                        for col in cols: lb.insert(tk.END, col)
                messagebox.showinfo("Success", f"File loaded for Source {file_group_id}!")
            except Exception as e:
                messagebox.showerror("Error", str(e))

    def update_graph(self, chart_id):
        # 1. Validation & Data Prep
        source_key = 1 if chart_id <= 2 else 2
        df = self.data_sources[source_key]
        if df is None: return messagebox.showwarning("No Data", f"Load file {source_key} first.")

        legend_lb = getattr(self, f"legend_listbox_{chart_id}")
        row_lb = getattr(self, f"row_listbox_{chart_id}")
        value_lb = getattr(self, f"value_listbox_{chart_id}")
        
        row_sel = [row_lb.get(i) for i in row_lb.curselection()]
        col_sel = [legend_lb.get(i) for i in legend_lb.curselection()]
        val_sel = [value_lb.get(i) for i in value_lb.curselection()]
        agg_func = getattr(self, f"agg_func_{chart_id}").get()
        chart_type = getattr(self, f"chart_type_{chart_id}").get()

        if not row_sel or not val_sel: return messagebox.showwarning("Missing Input", "Select X and Y Axis")
        if len(row_sel) > 1 or len(col_sel) > 1: return messagebox.showwarning("Limit", "Single Col for Rows/Legend")

        row_col = row_sel[0]
        col_col = col_sel[0] if col_sel else None

        # 2. Pivot & Melt (Tidy Data for Seaborn)
        try:
            req = [c for c in [row_col, col_col] if c] + val_sel
            temp_df = df[req].copy()
            
            # Pivot first to aggregate
            if col_col:
                pvt = pd.pivot_table(temp_df, index=row_col, columns=col_col, values=val_sel, aggfunc=agg_func).fillna(0)
            else:
                pvt = pd.pivot_table(temp_df, index=row_col, values=val_sel, aggfunc=agg_func).fillna(0)
            
            # Reset index to make the X-axis a real column
            pvt = pvt.reset_index()

            # Melt for Seaborn (Tidy Format)
            # id_vars is the X-axis. Everything else is melted into "Variable" (Series) and "Value"
            melted_df = pvt.melt(id_vars=row_col, var_name="Series", value_name="Value")
            
        except Exception as e:
            return messagebox.showerror("Data Error", str(e))

        # 3. Plotting
        figure = getattr(self, f"figure_{chart_id}")
        figure.clear()
        ax = figure.add_subplot(111)

        try:
            if chart_type == "Column Charts":
                sns.barplot(data=melted_df, x=row_col, y="Value", hue="Series", ax=ax, palette="viridis")
                ax.set_xticklabels(ax.get_xticklabels(), rotation=45, ha='right')

            elif chart_type == "Bar Charts":
                # Swap X and Y for horizontal
                sns.barplot(data=melted_df, x="Value", y=row_col, hue="Series", ax=ax, palette="viridis", orient='h')
            
            elif chart_type == "Line Charts":
                sns.lineplot(data=melted_df, x=row_col, y="Value", hue="Series", ax=ax, marker='o', palette="viridis")
                ax.set_xticklabels(ax.get_xticklabels(), rotation=45, ha='right')

            elif chart_type == "Pie Charts":
                # Seaborn doesn't do pies, fall back to Matplotlib but use seaborn colors
                if len(val_sel) > 1 and not col_col:
                     # Pie of multiple value columns
                     data_to_plot = pvt[val_sel].sum() # Sum of sums
                     labels = val_sel
                elif len(pvt) > 0:
                     # Pie of rows (Standard)
                     # For simplicity in this demo, take the first value column
                     target_val = melted_df['Series'].unique()[0]
                     subset = melted_df[melted_df['Series'] == target_val]
                     data_to_plot = subset['Value']
                     labels = subset[row_col]
                
                colors = sns.color_palette("pastel")[0:len(labels)]
                ax.pie(data_to_plot, labels=labels.astype(str), colors=colors, autopct='%1.1f%%', startangle=90)
            
            # Labels
            ax.set_title(f"{agg_func.upper()} of Values by {row_col}")
            if chart_type != "Pie Charts":
                ax.set_xlabel(row_col)
                ax.set_ylabel(agg_func)
                # Handle Legend placement
                ax.legend(bbox_to_anchor=(1.05, 1), loc='upper left', borderaxespad=0.)

            figure.tight_layout()
            getattr(self, f"canvas_{chart_id}").draw()

        except Exception as e:
            messagebox.showerror("Plot Error", f"Seaborn failed: {e}")

    def run(self):
        self.root.mainloop()

if __name__ == "__main__":
    app = XLSXMultiSourceApp()
    app.run()