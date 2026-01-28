import json
import os
import asyncio
import aiohttp
import nest_asyncio
import logging
import pandas as pd
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.oxml.ns import nsdecls
from docx.oxml import parse_xml
import matplotlib.pyplot as plt
from wordcloud import WordCloud
import datetime
import urllib.request
from nltk.corpus import stopwords
import nltk
import re
import tkinter as tk
from tkinter import filedialog
import getpass
from importlib import resources

# Rich for enhanced console output
from rich.console import Console
from rich.table import Table
console = Console()

nltk.download("stopwords", quiet=True)
nest_asyncio.apply()

logging.basicConfig(
    filename="seo_content_generation.log",
    filemode="a",
    format="%(asctime)s - %(levelname)s - %(message)s",
    level=logging.INFO
)


class SEOContentGenerator:
    """
    Docky (Fabric Digital)
    A terminal-driven SEO content generator that turns a SEMrush Keyword Strategy Builder CSV
    into a client DOCX, with save/resume and interactive review.
    """

    def __init__(self):
        # ───────────────────────────────────────────────────────────
        # Config folder (for API key + user-specific files)
        # ───────────────────────────────────────────────────────────
        self.config_dir = self.get_config_dir()
        os.makedirs(self.config_dir, exist_ok=True)

        self.api_key_file = os.path.join(self.config_dir, "openrouter_api_key.txt")
        self.api_key = self.load_or_prompt_api_key()

        # Create (if needed) and load the list of limited words
        self.limited_words = self.initialize_limited_words()

        self.model = "openai/gpt-4o-mini"
        self.headers = {
            "Authorization": f"Bearer {self.api_key}",
            "Content-Type": "application/json",
            "HTTP-Referer": "https://localhost:8000",
            "X-Title": "Docky SEO Content Generator",
            "X-User-ID": "seo@fabricdigital"
        }
        self.session = None
        self.semaphore = asyncio.Semaphore(3)
        self.stop_words = set(stopwords.words("english"))
        self.header_logo_url = "https://fabricdigital.co.nz/img/fabric-new-black.png"
        self.header_logo_path = "fabric_logo.png"
        self.tone_of_voice_guide_text = ""
        self.additional_info_mode = "none"
        self.single_additional_info = ""
        self.page_specific_info = {}
        self.font_path = self.get_packaged_font_path("Roboto-Black.ttf") or ""
        self.exact_match_highlighting = False
        self.use_exact_location_phrases = False
        self.selected_writing_style = ""
        self.save_file = None
        self.state = {"setup": {}, "pages": {}}

        self.content_keyword_color = "FF4500"
        self.terminal_highlight_color_code = "91"

        self.system_instructions = (
            "You are a helpful AI that writes New Zealand / UK / Australian English. "
            "Always spell with -ise endings (specialise, optimise), and use colour not color. "
            "Severely limit usage of words like " + ", ".join(self.limited_words) + " unless truly necessary. "
            "Never begin any title with 'Title:' or 'title:'. "
            "Never begin any meta description with 'Meta Description:' or 'meta description:'. "
            "Only provide the finished paragraphs or lines—no labels. "
            "Obey all user-provided constraints with accuracy."
        )

    def get_config_dir(self):
        """Windows-friendly per-user config folder."""
        appdata = os.getenv("APPDATA")
        if appdata:
            return os.path.join(appdata, "Docky")
        return os.path.join(os.path.expanduser("~"), ".docky")

    def get_packaged_font_path(self, filename):
        """Return a real filesystem path to a packaged font (wheel installs to disk)."""
        try:
            font = resources.files("docky").joinpath("fonts").joinpath(filename)
            with resources.as_file(font) as p:
                return str(p)
        except Exception as e:
            logging.warning(f"Could not load packaged font {filename}: {e}")
            return None

    def load_or_prompt_api_key(self):
        """
        Get the OpenRouter API key.
        Priority:
        1) API_KEY environment variable
        2) Saved key file in config folder
        3) Prompt once, then save
        """
        env_key = os.getenv("API_KEY")
        if env_key and env_key.strip():
            return env_key.strip()

        try:
            if os.path.exists(self.api_key_file):
                with open(self.api_key_file, "r", encoding="utf-8") as f:
                    file_key = f.read().strip()
                if file_key:
                    return file_key
        except Exception as e:
            logging.error(f"Failed reading API key file: {e}")

        try:
            key = getpass.getpass("Enter OpenRouter API key: ").strip()
        except Exception:
            key = input("Enter OpenRouter API key: ").strip()

        if not key:
            raise ValueError("API key not provided.")

        try:
            with open(self.api_key_file, "w", encoding="utf-8") as f:
                f.write(key)
            try:
                os.chmod(self.api_key_file, 0o600)
            except Exception:
                pass
        except Exception as e:
            logging.error(f"Failed saving API key file: {e}")

        return key

    # ───────────────────────────────────────────────────────────
    # STATE
    # ───────────────────────────────────────────────────────────
    def initialize_limited_words(self):
        filename = "limited_words.txt"
        default_words = [
            "amazing", "exciting", "remarkable", "revolutionary", "transformative", "groundbreaking",
            "cutting-edge", "mind-boggling", "inspiring", "captivating", "aims", "becomes", "continues",
            "drive", "explore", "hold", "implement", "integrate", "leverage", "utilise",
            "demonstrate", "facilitate", "unlock", "uncover", "underscore",
            "embarked", "delved", "invaluable", "relentless", "endeavour", "enlightening", "insights", "esteemed",
            "shed light", "deep understanding", "crucial", "delving", "elevate", "resonate", "expertise", "offerings",
            "valuable", "intricate", "tapestry", "systemic", "inherent", "treasure trove", "testament", "peril",
            "landscape", "delve", "pertinent", "synergy", "empower", "unleash", "pivotal", "cognisant"
        ]
        default_words = list(set(default_words))
        if not os.path.exists(filename):
            with open(filename, "w", encoding="utf-8") as f:
                for word in sorted(default_words):
                    f.write(word + "\n")
        with open(filename, "r", encoding="utf-8") as f:
            words = [line.strip() for line in f if line.strip()]
        return words

    def save_state(self):
        if not self.save_file:
            return
        if "setup" not in self.state:
            self.state["setup"] = {}
        if "pages" not in self.state:
            self.state["pages"] = {}
        with open(self.save_file, "w", encoding="utf-8") as f:
            json.dump(self.state, f, indent=4)
        logging.info(f"State saved to {self.save_file}")

    def load_state(self):
        if not os.path.exists(self.save_file):
            self.state = {"setup": {}, "pages": {}}
            return

        try:
            with open(self.save_file, "r", encoding="utf-8") as f:
                data = json.load(f)
        except json.JSONDecodeError:
            console.print("[yellow]Session file could not be parsed – starting fresh.[/yellow]")
            self.state = {"setup": {}, "pages": {}}
            return

        if "setup" not in data or "pages" not in data:
            console.print("[yellow]Old session format detected – converting…[/yellow]")
            new_state = {"setup": {}, "pages": {}}
            for k, v in data.items():
                if isinstance(v, dict) and all(x in v for x in ("title_conversation", "meta_conversation")):
                    new_state["pages"][k] = v
                else:
                    new_state["setup"][k] = v
            self.state = new_state
            self.save_state()
        else:
            self.state = data
        console.print("[green]Successfully loaded session state.[/green]")

    # ───────────────────────────────────────────────────────────
    # ASYNC SESSION
    # ───────────────────────────────────────────────────────────
    async def init_session(self):
        self.session = aiohttp.ClientSession()

    async def close_session(self):
        if self.session:
            await self.session.close()

    # ───────────────────────────────────────────────────────────
    # KEYWORD HELPERS
    # ───────────────────────────────────────────────────────────
    def get_words_from_keywords(self, keywords):
        words = set()
        for kw in keywords:
            for w in re.findall(r"[A-Za-z']+", kw.lower()):
                if w not in self.stop_words:
                    words.add(w)
        return words

    def analyze_keyword_inclusion(self, content, keywords):
        content_lower = content.lower()
        exact, partial, missing = [], [], []
        for kw in keywords:
            kw_lower = kw.lower()
            if kw_lower in content_lower:
                exact.append(kw)
            else:
                words = [w for w in re.findall(r"[A-Za-z']+", kw_lower) if w not in self.stop_words]
                present = [w for w in words if re.search(r"\b" + re.escape(w) + r"\b", content_lower)]
                if present:
                    absent = [w for w in words if w not in present]
                    partial.append((kw, absent))
                else:
                    missing.append(kw)
        return exact, partial, missing

    # ───────────────────────────────────────────────────────────
    # HIGHLIGHTING
    # ───────────────────────────────────────────────────────────
    def highlight_text(self, text, keywords, color_code):
        words = self.get_words_from_keywords(keywords)
        if not words:
            return text
        pattern = r"\b(" + "|".join(map(re.escape, words)) + r")\b"

        def repl(m):
            return f"\033[{color_code}m{m.group(0)}\033[0m"

        return re.sub(pattern, repl, text, flags=re.IGNORECASE)

    def highlight_keywords(self, paragraph, all_keywords):
        fill_color = self.content_keyword_color
        words_to_highlight = self.get_words_from_keywords(all_keywords)
        if not words_to_highlight:
            return
        pattern = r"\b(" + "|".join(map(re.escape, words_to_highlight)) + r")\b"
        self.apply_highlight(paragraph, pattern, fill_color)

    def apply_highlight(self, paragraph, pattern, fill_color):
        if not pattern:
            return
        regex = re.compile(pattern, re.IGNORECASE)
        runs_data = [(run.text, run) for run in paragraph.runs]
        p_element = paragraph._p
        for run in paragraph.runs:
            p_element.remove(run._element)
        for text, run in runs_data:
            pos = 0
            matches = list(regex.finditer(text))
            if not matches:
                new_run = paragraph.add_run(text)
                self.copy_run_formatting(new_run, run)
                continue
            for match in matches:
                start, end = match.span()
                if start > pos:
                    before = paragraph.add_run(text[pos:start])
                    self.copy_run_formatting(before, run)
                match_run = paragraph.add_run(text[start:end])
                self.copy_run_formatting(match_run, run)
                shading_elm = parse_xml(
                    f'<w:shd {nsdecls("w")} w:val="clear" w:colour="auto" w:fill="{fill_color}"/>'
                )
                match_run._r.get_or_add_rPr().append(shading_elm)
                pos = end
            if pos < len(text):
                after = paragraph.add_run(text[pos:])
                self.copy_run_formatting(after, run)

    def copy_run_formatting(self, target_run, source_run):
        target_run.bold = source_run.bold
        target_run.italic = source_run.italic
        target_run.underline = source_run.underline
        target_run.font.size = source_run.font.size
        if source_run.font.color.rgb:
            target_run.font.color.rgb = source_run.font.color.rgb
        target_run.font.name = source_run.font.name
        target_run.style = source_run.style

    # ───────────────────────────────────────────────────────────
    # MISC UTILS
    # ───────────────────────────────────────────────────────────
    def get_image(self, image_input, default_filename):
        if image_input.startswith("http"):
            try:
                urllib.request.urlretrieve(image_input, default_filename)
                return default_filename
            except Exception as e:
                logging.error(f"Failed to download image: {e}")
                return None
        return image_input if os.path.exists(image_input) else None

    def browse_file(self, title="Select a file", filetypes=(("All files", "*.*"),)):
        root = tk.Tk()
        root.withdraw()
        file_path = filedialog.askopenfilename(title=title, filetypes=filetypes)
        root.destroy()
        return file_path

    def fix_location_keywords(self, text, additional_locations):
        possible_locations = set(
            loc.lower().strip() for loc in additional_locations.split(",") if loc.strip()
        )
        possible_locations.update(["nz", "auckland"])
        text = re.sub(r"\bnz\b", "NZ", text, flags=re.IGNORECASE)
        text = re.sub(r"\bin in\b", "in", text, flags=re.IGNORECASE)
        return text

    def optimise_table_row_heights(self, table):
        for row in table.rows:
            row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
            row.height = Pt(12)
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    paragraph.paragraph_format.space_before = Pt(0)
                    paragraph.paragraph_format.space_after = Pt(0)
                    paragraph.paragraph_format.line_spacing = 1
        tbl = table._tbl
        tblPr = tbl.tblPr
        for child in list(tblPr):
            if child.tag.endswith("tblCellMar"):
                tblPr.remove(child)
        cell_margins = parse_xml(
            '<w:tblCellMar xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:top w:w="10" w:type="dxa"/><w:left w:w="10" w:type="dxa"/>'
            '<w:bottom w:w="10" w:type="dxa"/><w:right w:w="10" w:type="dxa"/>'
            "</w:tblCellMar>"
        )
        tblPr.append(cell_margins)

    def create_wordcloud(self, keywords, volumes, output_path):
        freq = {k: max(int(v), 1) for k, v in zip(keywords, volumes)}
        wc_kwargs = {"width": 1600, "height": 800, "background_color": "white"}
        if self.font_path and os.path.exists(self.font_path):
            wc_kwargs["font_path"] = self.font_path
        wc = WordCloud(**wc_kwargs)
        wc.generate_from_frequencies(freq)
        plt.figure(figsize=(16, 8))
        plt.imshow(wc, interpolation="bilinear")
        plt.axis("off")
        plt.tight_layout(pad=0)
        plt.savefig(output_path)
        plt.close()

    def generate_feedback(self, text, min_len, max_len, item_type, business_name):
        length = len(text)
        if length < min_len:
            return f"{item_type.capitalize()} too short ({length} chars, min {min_len})."
        if length > max_len:
            return f"{item_type.capitalize()} too long ({length} chars, max {max_len})."
        if business_name.lower() not in text.lower():
            console.print(
                f"[yellow]{item_type.capitalize()} does not contain the business name "
                f'"{business_name}" (optional).[/yellow]'
            )
        return ""

    # ───────────────────────────────────────────────────────────
    # API
    # ───────────────────────────────────────────────────────────
    async def make_api_request_async(self, conversation, max_tokens=1500, max_retries=3):
        url = "https://openrouter.ai/api/v1/chat/completions"
        data = {
            "model": self.model,
            "messages": conversation,
            "temperature": 0.7,
            "max_tokens": max_tokens,
        }
        for attempt in range(max_retries):
            try:
                async with self.semaphore:
                    async with self.session.post(url, headers=self.headers, json=data, timeout=60) as response:
                        if response.status == 200:
                            response_data = await response.json()
                            ai_response = response_data["choices"][0]["message"]["content"].strip()
                            conversation.append({"role": "assistant", "content": ai_response})
                            return ai_response
                        else:
                            logging.error(f"API error: {await response.text()}")
                            if attempt < max_retries - 1:
                                await asyncio.sleep(2 ** attempt)
            except Exception as e:
                logging.error(f"Error: {e}")
                if attempt < max_retries - 1:
                    await asyncio.sleep(2 ** attempt)
        return ""

    # ───────────────────────────────────────────────────────────
    # INTERACTIVE REVIEW
    # ───────────────────────────────────────────────────────────
    async def review_and_refine_content(
        self,
        conversation,
        business_name,
        keywords_df,
        num_paragraphs,
        page_tag,
        additional_info,
    ):
        while True:
            if not conversation or conversation[-1]["role"] != "assistant":
                if not any("Create SEO-friendly content" in m["content"] for m in conversation if m["role"] == "user"):
                    content_prompt = f"""
Create SEO-friendly content for page "{page_tag}" in New Zealand English.
• Keywords: {', '.join(keywords_df['Keyword'].tolist())}
• Business: {business_name}
• Additional info: {additional_info}
• Paragraph count: {num_paragraphs}
• Tone: {"tone of voice guide in following text" if self.tone_of_voice_guide_text else self.selected_writing_style}

Keyword Integration Strategy:
1  When using location phrases, weave them naturally.
2  It is acceptable to split phrases for readability.
3  Prioritise smooth, reader-first text. Avoid awkward stuffing.

Return only the paragraphs.
"""
                    conversation.append({"role": "user", "content": content_prompt})

                await self.make_api_request_async(conversation, max_tokens=1200)

            generated = conversation[-1]["content"]

            exact, partial, missing = self.analyze_keyword_inclusion(
                generated, keywords_df["Keyword"].tolist()
            )

            console.print("\n[bold magenta]Keyword analysis[/bold magenta]")

            def show_table(title, rows):
                table = Table(title=title, show_header=False, box=None)
                for r in rows:
                    if isinstance(r, tuple):
                        kw, missing_words = r
                        table.add_row(kw, f"Missing -> {', '.join(missing_words)}")
                    else:
                        table.add_row(r)
                console.print(table)

            show_table("Exact", exact)
            show_table("Partial", partial)
            show_table("Missing", missing)

            highlighted = self.highlight_text(
                generated,
                keywords_df["Keyword"].tolist(),
                self.terminal_highlight_color_code,
            )
            console.print("\n[bold yellow]CONTENT CANDIDATE:[/bold yellow]\n")
            print(highlighted + "\n")

            console.print("(a)ccept  (f)ix missing  (r)egenerate  (p)rompt", style="cyan")
            choice = input("Choice: ").lower().strip()

            if choice == "a":
                console.print("[green]Content accepted.[/green]")
                return generated

            if choice == "f":
                if not missing and not partial:
                    console.print("[yellow]Nothing missing – generating small improvement anyway.[/yellow]")
                else:
                    missing_phrases = [kw for kw in missing]
                    missing_parts = [f"{kw} (needs {', '.join(words)})" for kw, words in partial]
                    combine = ", ".join(missing_phrases + missing_parts)
                    fix_prompt = (
                        "Please revise the previous content so that it naturally incorporates the following gaps "
                        f"without breaking the flow: {combine}. Keep paragraph count roughly {num_paragraphs}."
                    )
                    conversation.append({"role": "user", "content": fix_prompt})
                continue

            if choice == "r":
                conversation.append(
                    {"role": "user", "content": "Please generate a completely fresh draft with a different approach."}
                )
                continue

            if choice == "p":
                custom = input("Enter custom prompt: ")
                conversation.append({"role": "user", "content": custom})
                continue

            console.print("[yellow]Unknown option – please try again.[/yellow]")

    async def get_approved_item(
        self,
        conversation,
        item_type,
        business_name,
        keywords_df=None,
        min_len=None,
        max_len=None,
    ):
        while True:
            max_tokens_for_request = 1500 if item_type == "content" else 200
            ai_result = await self.make_api_request_async(conversation, max_tokens_for_request)
            if not ai_result:
                console.print(f"Failed to generate {item_type}. Retrying...", style="red")
                await asyncio.sleep(1)
                continue

            if min_len is not None and max_len is not None:
                feedback = self.generate_feedback(ai_result, min_len, max_len, item_type, business_name)
                if feedback:
                    console.print(feedback, style="yellow")
                    conversation.append(
                        {
                            "role": "user",
                            "content": (
                                f"The previous {item_type} was not suitable. "
                                f"Please try again. Feedback: {feedback}"
                            ),
                        }
                    )
                    self.save_state()
                    continue

            if keywords_df is not None:
                console.print(f"\n--- Keywords for {item_type} ---", style="bold magenta")
                table = Table(show_header=True, header_style="bold cyan")
                table.add_column("Keyword")
                table.add_column("Monthly Traffic")
                table.add_column("Keyword Difficulty")
                for _, row_data in keywords_df.iterrows():
                    table.add_row(
                        str(row_data["Keyword"]),
                        str(row_data["Monthly Traffic"]),
                        str(row_data["Keyword Difficulty"]),
                    )
                console.print(table)
                console.print("-------------------------------", style="bold magenta")

            highlighted_result = self.highlight_text(
                ai_result,
                keywords_df["Keyword"].tolist() if keywords_df is not None else [],
                self.terminal_highlight_color_code,
            )
            print(f"\n\033[1m\033[93m{item_type.upper()} CANDIDATE:\033[0m\n{highlighted_result}\n")
            user_choice = input(f"Do you like this {item_type}? (y/n/p): ").strip().lower()
            if user_choice == "y":
                console.print(f"✅ {item_type.capitalize()} accepted!", style="bold green")
                return ai_result
            if user_choice == "n":
                conversation.append(
                    {
                        "role": "user",
                        "content": f"The user did not like the {item_type}. Generate a new one with a different approach.",
                    }
                )
            elif user_choice == "p":
                custom_prompt = input("Enter custom prompt: ").strip()
                conversation.append({"role": "user", "content": custom_prompt})
            else:
                console.print("Invalid choice. Please enter y, n, or p.", style="yellow")
            self.save_state()

    # ───────────────────────────────────────────────────────────
    # RUN LOOP
    # ───────────────────────────────────────────────────────────
    async def run(self):
        session_folder = "sessions"
        if not os.path.exists(session_folder):
            os.makedirs(session_folder)

        resume_choice = input("Do you want to resume a session? (y/n): ").strip().lower()
        if resume_choice == "y":
            sessions = [f for f in os.listdir(session_folder) if f.endswith(".json")]
            if sessions:
                console.print("Available sessions:", style="bold magenta")
                for i, sess in enumerate(sessions, start=1):
                    console.print(f"{i}. {sess}", style="cyan")
                while True:
                    choice = input("Enter the number of the session to resume: ").strip()
                    if choice.isdigit() and 1 <= int(choice) <= len(sessions):
                        self.save_file = os.path.join(session_folder, sessions[int(choice) - 1])
                        self.load_state()
                        console.print(f"Resuming session [bold green]{self.save_file}[/bold green]")
                        break
                    console.print("Invalid choice.", style="yellow")
            else:
                console.print("No sessions found. Starting new.", style="yellow")

        if not self.save_file:
            new_name = input("Enter a name for this new session: ").strip().replace(" ", "_")
            self.save_file = os.path.join(session_folder, f"{new_name}.json")
            self.save_state()
            console.print("Starting a new session...", style="bold green")

        setup = self.state["setup"]

        def ensure_setup(key, prompt, cast=str):
            if key.endswith("_file_path") or "file path" in prompt.lower():
                if key in setup and setup[key]:
                    console.print(f"{prompt}: [cyan]{setup[key]}[/cyan]")
                    return setup[key]
                console.print(f"{prompt} – browse to select.", style="bold magenta")
                ft = [("CSV files", "*.csv")] if key == "csv_file_path" else [("All files", "*.*")]
                val = self.browse_file(prompt, ft)
                setup[key] = val
                self.save_state()
                return val

            if key in setup and setup[key]:
                console.print(f"{prompt}: [cyan]{setup[key]}[/cyan]")
                return setup[key]
            val = input(f"{prompt}: ").strip()
            if cast is int:
                val = int(val)
            setup[key] = val
            self.save_state()
            return val

        csv_file_path = ensure_setup("csv_file_path", "CSV file path (browse dialog opens thereafter)")
        if not os.path.exists(csv_file_path):
            csv_file_path = self.browse_file("Select the CSV file", [("CSV files", "*.csv")])
            setup["csv_file_path"] = csv_file_path
            self.save_state()

        console.print(f"Using CSV: [cyan]{csv_file_path}[/cyan]")
        df_new = pd.read_csv(csv_file_path)

        df_filtered_new = df_new[["Tags", "Keyword", "Volume", "Keyword Difficulty"]].rename(
            columns={
                "Tags": "Tag",
                "Volume": "Monthly Traffic",
                "Keyword Difficulty": "Keyword Difficulty",
            }
        )
        df_filtered_new["Monthly Traffic"] = df_filtered_new["Monthly Traffic"].fillna(0).astype(int)
        df_filtered_new["Keyword Difficulty"] = df_filtered_new["Keyword Difficulty"].fillna(0)
        df_filtered_new["Keyword"] = df_filtered_new["Keyword"].str.lower()
        df_filtered_new = df_filtered_new.sort_values(by=["Tag", "Monthly Traffic"], ascending=[True, False])

        df_filtered_new["sort"] = df_filtered_new["Tag"].str.lower().eq("home")
        df_filtered_new = (
            df_filtered_new.sort_values(by=["sort", "Tag", "Monthly Traffic"], ascending=[False, True, False])
            .drop(columns="sort")
        )

        business_name = ensure_setup("business_name", "Business name")
        output_file_name = ensure_setup("output_file_name", "Output DOCX file (without extension)")
        if not str(output_file_name).lower().endswith(".docx"):
            output_file_name += ".docx"
            setup["output_file_name"] = output_file_name
            self.save_state()

        add_urls = ensure_setup("add_urls", "Add URLs? (y/n)").lower()
        urls = setup.get("urls", {})
        if add_urls == "y":
            for tag in df_filtered_new["Tag"].unique():
                if tag not in urls or not urls[tag]:
                    urls[tag] = input(f"URL for {tag}: ").strip()
                    self.save_state()
            setup["urls"] = urls
        else:
            urls = {}

        num_paragraphs = ensure_setup("num_paragraphs", "Number of paragraphs per page", int)
        additional_locations = ensure_setup("additional_locations", "Additional locations (comma-separated)")
        homepage_url = ensure_setup("homepage_url", "Homepage URL")

        use_tov = ensure_setup("use_tone_of_voice", "Use tone of voice guide? (y/n)").lower()
        if use_tov == "y":
            tone_file_path = setup.get("tone_file_path")
            if not tone_file_path:
                tone_file_path = self.browse_file(
                    "Tone of Voice Guide", [("Text files", "*.txt"), ("All files", "*.*")]
                )
                setup["tone_file_path"] = tone_file_path
                self.save_state()
            if tone_file_path and os.path.exists(tone_file_path):
                with open(tone_file_path, "r", encoding="utf-8") as f:
                    self.tone_of_voice_guide_text = f.read()
        else:
            if "selected_writing_style" not in setup:
                styles = [
                    "Friendly and Approachable",
                    "Professional and Formal",
                    "Playful and Humorous",
                    "Luxurious and High-end",
                    "Bold and Adventurous",
                    "Quietly Confident",
                    "Warm and Reassuring",
                    "Trend-focused and Modern",
                    "Minimalist and Crisp",
                    "Story-driven and Engaging",
                ]
                console.print("\nSelect a writing style:", style="bold magenta")
                for i, style in enumerate(styles, 1):
                    console.print(f"{i}. {style}", style="cyan")
                while True:
                    ch = input("Enter a number (1-10): ").strip()
                    if ch.isdigit() and 1 <= int(ch) <= 10:
                        setup["selected_writing_style"] = styles[int(ch) - 1]
                        self.save_state()
                        break
                    console.print("Please enter 1-10.", style="yellow")
            self.selected_writing_style = setup["selected_writing_style"]

        additional_info_mode = ensure_setup("additional_info_mode", "Additional info? 'none','single','page'")
        self.additional_info_mode = additional_info_mode
        if additional_info_mode == "single":
            self.single_additional_info = ensure_setup("single_additional_info", "Single additional info")
        elif additional_info_mode == "page":
            if "page_specific_info" not in setup:
                setup["page_specific_info"] = {}
            for tag in df_filtered_new["Tag"].unique():
                if tag not in setup["page_specific_info"] or not setup["page_specific_info"][tag]:
                    setup["page_specific_info"][tag] = input(f"Info for {tag}: ").strip()
                    self.save_state()
            self.page_specific_info = setup["page_specific_info"]

        self.get_image(self.header_logo_url, self.header_logo_path)

        use_main_logo = ensure_setup("use_main_logo", "Use client logo? (y/n)").lower()
        main_logo_path = None
        if use_main_logo == "y":
            logo_source = ensure_setup("logo_source", "Logo from url/file?").lower()
            if logo_source == "url":
                logo_url = ensure_setup("logo_url", "Logo URL")
                main_logo_path = self.get_image(logo_url, "main_logo.png")
            else:
                logo_path = setup.get("main_logo_path")
                if not logo_path:
                    logo_path = self.browse_file("Client Logo", [("Image files", "*.png;*.jpg;*.jpeg;*.gif")])
                    setup["main_logo_path"] = logo_path
                    self.save_state()
                main_logo_path = logo_path

        signature_name = ensure_setup("signature_name", "Signature name & position")

        self.exact_match_highlighting = (
            ensure_setup("exact_match_highlighting", "Highlight exact matches? (y/n)").lower() == "y"
        )
        self.use_exact_location_phrases = (
            ensure_setup("use_exact_location_phrases", "Use exact location phrases? (y/n)").lower() == "y"
        )
        generate_content_flag = ensure_setup("generate_content", "Generate content paragraphs? (y/n)").lower()

        await self.init_session()

        try:
            doc = Document()
            style = doc.styles["Normal"]
            style.font.name = "Roboto"

            if os.path.exists(self.header_logo_path):
                for section in doc.sections:
                    header = section.header.paragraphs[0]
                    header.alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
                    header.add_run().add_picture(self.header_logo_path, width=Inches(1.5))

            for section in doc.sections:
                footer = section.footer.paragraphs[0]
                footer.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                f_run = footer.add_run("Phone: 0800 032 248\nAddress: a3/34 Triton Drive, Rosedale, Auckland 0632")
                f_run.font.size = Pt(9)
                f_run.font.name = "Roboto"

            if main_logo_path and os.path.exists(main_logo_path):
                centre = doc.add_paragraph()
                centre.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                centre.add_run().add_picture(main_logo_path, width=Inches(2.5))
            else:
                heading = doc.add_paragraph(business_name.upper())
                heading.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                heading.runs[0].bold = True
                heading.runs[0].font.size = Pt(28)

            h_para = doc.add_paragraph(homepage_url)
            h_para.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            h_para.runs[0].italic = True
            h_para.runs[0].font.size = Pt(10)

            subheading = doc.add_paragraph("KEYWORD RESEARCH & ORGANISED CONTENT")
            subheading.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            subheading.runs[0].bold = True
            subheading.runs[0].font.size = Pt(10)

            intro_para = doc.add_paragraph(
                f"Welcome to your customised content strategy document for {business_name}. "
                f"This resource showcases targeted keyword research, optimised page content, and insights "
                f"to lift your online presence.\n\nIn this document you’ll find:\n"
                f"- Carefully researched keywords mapped to intent\n"
                f"- Page content written around those keywords\n"
                f"- Clear instructions for your review\n\n"
                f"Please review the content below. "
            )
            avoid_run = intro_para.add_run("Avoid editing words highlighted in grey")
            avoid_run.bold = True
            grey = parse_xml(
                r'<w:shd {} w:val="clear" w:colour="auto" w:fill="D9D9D9"/>'.format(nsdecls("w"))
            )
            avoid_run._r.get_or_add_rPr().append(grey)
            intro_para.add_run(".\n\n")
            date_str = datetime.datetime.now().strftime("%d %B %Y")
            intro_para.add_run(f"Document Sent: {date_str}\n")
            appr = intro_para.add_run("Requested Approval By: [Date]")
            appr.bold = True
            appr.font.color.rgb = RGBColor(255, 0, 0)
            intro_para.add_run("\nIf no feedback is given by the date above, we’ll press on with this version.\n\n")
            intro_para.add_run(signature_name)

            why = doc.add_heading("WHY ON-PAGE SEO IS IMPORTANT", level=1)
            for r in why.runs:
                r.font.name = "Roboto"
                r.bold = True
                r.font.size = Pt(16)
            doc.add_paragraph(
                "On-page SEO makes every heading, meta tag and sentence earn its keep. "
                "When you weave relevant keywords into helpful, readable copy, search engines understand your pages "
                "and real people stay to read them. Better on-page work leads to higher rankings, more engaged "
                "visitors and stronger conversions."
            )
            doc.add_page_break()

            kw_summary_head = doc.add_heading("KEYWORD SUMMARY", level=1)
            for r in kw_summary_head.runs:
                r.font.name = "Roboto"
                r.bold = True
                r.font.size = Pt(16)

            sorted_kws = df_filtered_new.sort_values(by=["Monthly Traffic", "Keyword Difficulty"], ascending=[False, True])
            top_kw = sorted_kws.head(5)

            summary_prompt = (
                "Write three short paragraphs in New Zealand English explaining:\n"
                "1) Why these keywords matter to the client.\n"
                "2) The benefit of aiming for high-volume but manageable difficulty.\n"
                "3) How ranking for them attracts the right customers.\n"
                f"Keywords: {top_kw.to_dict('records')}"
            )
            summary_convo = [
                {"role": "system", "content": self.system_instructions},
                {"role": "user", "content": summary_prompt},
            ]
            keyword_summary_text = await self.make_api_request_async(summary_convo, max_tokens=400)
            for line in keyword_summary_text.split("\n"):
                if line.strip():
                    doc.add_paragraph(line.strip())

            kws_all = df_filtered_new["Keyword"].tolist()
            vols_all = df_filtered_new["Monthly Traffic"].tolist()
            self.create_wordcloud(kws_all, vols_all, "wordcloud.png")
            if os.path.exists("wordcloud.png"):
                doc.add_picture("wordcloud.png", width=Inches(6))
            doc.add_page_break()

            for tag, group in df_filtered_new.groupby("Tag"):
                console.print(f"\n[bold magenta]--- {tag.upper()} ---[/bold magenta]")

                if tag not in self.state["pages"]:
                    self.state["pages"][tag] = {
                        "title_conversation": [{"role": "system", "content": self.system_instructions}],
                        "meta_conversation": [{"role": "system", "content": self.system_instructions}],
                        "content_conversation": [{"role": "system", "content": self.system_instructions}],
                        "final_title": None,
                        "final_meta": None,
                        "final_content": None,
                    }
                page_state = self.state["pages"][tag]

                if not page_state["final_title"]:
                    title_prompt = f"""
Create an SEO-friendly title (53-61 characters) for page "{tag}".
• Keywords: {', '.join(group['Keyword'].tolist())}
• Business: {business_name}
• Write in NZ English, spell optimise/colour/specialise.
• Start with the main keyword if possible, include a pipe "|" if helpful, and end with the business name if room.
"""
                    if not any(m for m in page_state["title_conversation"] if m["content"] == title_prompt):
                        page_state["title_conversation"].append({"role": "user", "content": title_prompt})

                    page_state["final_title"] = await self.get_approved_item(
                        page_state["title_conversation"],
                        "title",
                        business_name,
                        keywords_df=group,
                        min_len=53,
                        max_len=61,
                    )
                    self.save_state()

                if not page_state["final_meta"]:
                    meta_prompt = f"""
Write a meta description (130-142 characters) for "{tag}" in NZ English.
Include the main keyword and '{business_name}' exactly once if space permits.
Avoid any label, write naturally.
"""
                    if not any(m for m in page_state["meta_conversation"] if m["content"] == meta_prompt):
                        page_state["meta_conversation"].append({"role": "user", "content": meta_prompt})

                    page_state["final_meta"] = await self.get_approved_item(
                        page_state["meta_conversation"],
                        "meta description",
                        business_name,
                        keywords_df=group,
                        min_len=130,
                        max_len=142,
                    )
                    self.save_state()

                add_info = (
                    self.single_additional_info
                    if self.additional_info_mode == "single"
                    else self.page_specific_info.get(tag, "")
                )
                if generate_content_flag == "y" and not page_state["final_content"]:
                    page_state["final_content"] = await self.review_and_refine_content(
                        page_state["content_conversation"],
                        business_name,
                        group,
                        num_paragraphs,
                        tag,
                        add_info,
                    )
                    self.save_state()

                final_title = self.fix_location_keywords(page_state["final_title"], additional_locations)
                final_meta = self.fix_location_keywords(page_state["final_meta"], additional_locations)
                final_content = self.fix_location_keywords(page_state["final_content"] or "", additional_locations)

                page_head = doc.add_heading(tag.upper(), level=1)
                for r in page_head.runs:
                    r.font.size = Pt(16)
                    r.font.name = "Roboto"
                    r.bold = True

                doc.add_paragraph()

                table = doc.add_table(rows=1, cols=3)
                hdrs = ["Keyword", "Monthly Traffic", "Keyword Difficulty"]
                hdr_cells = table.rows[0].cells
                for i, h in enumerate(hdrs):
                    p = hdr_cells[i].paragraphs[0]
                    p.text = h
                    p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                    p.runs[0].bold = True
                    p.runs[0].font.size = Pt(10)
                    sh = parse_xml(
                        r'<w:shd {} w:val="clear" w:colour="auto" w:fill="D9D9D9"/>'.format(nsdecls("w"))
                    )
                    hdr_cells[i]._tc.get_or_add_tcPr().append(sh)

                for _, row in group.iterrows():
                    cells = table.add_row().cells
                    cells[0].text = str(row["Keyword"])
                    cells[1].text = str(row["Monthly Traffic"])
                    cells[2].text = str(row["Keyword Difficulty"])
                    for c in cells:
                        c.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                        c.paragraphs[0].runs[0].font.size = Pt(10)

                self.optimise_table_row_heights(table)

                borders = parse_xml(
                    '<w:tblBorders xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                    '<w:top w:val="single" w:sz="8" w:colour="000000"/>'
                    '<w:left w:val="single" w:sz="8" w:colour="000000"/>'
                    '<w:bottom w:val="single" w:sz="8" w:colour="000000"/>'
                    '<w:right w:val="single" w:sz="8" w:colour="000000"/>'
                    '<w:insideH w:val="single" w:sz="8" w:colour="000000"/>'
                    '<w:insideV w:val="single" w:sz="8" w:colour="000000"/>'
                    "</w:tblBorders>"
                )
                table._tbl.tblPr.append(borders)

                doc.add_paragraph()

                snippet = doc.add_paragraph("Google search snippet preview.")
                snippet.runs[0].italic = True
                snippet.runs[0].font.color.rgb = RGBColor(169, 169, 169)

                url_text = urls.get(tag, "https://yourwebsite.co.nz")
                u = doc.add_paragraph(url_text)
                u.runs[0].font.size = Pt(10)
                u.runs[0].font.name = "Arial"
                u.runs[0].font.color.rgb = RGBColor(0, 102, 39)

                tpara = doc.add_paragraph(final_title)
                tpara.runs[0].font.size = Pt(15)
                tpara.runs[0].font.name = "Arial"
                tpara.runs[0].font.color.rgb = RGBColor(25, 6, 167)

                mpara = doc.add_paragraph(final_meta)
                mpara.runs[0].font.size = Pt(10)
                mpara.runs[0].font.name = "Arial"
                mpara.runs[0].font.color.rgb = RGBColor(84, 84, 84)

                doc.add_paragraph()

                if generate_content_flag == "y":
                    head = doc.add_heading("PAGE CONTENT", level=2)
                    for r in head.runs:
                        r.font.size = Pt(14)
                        r.font.name = "Roboto"
                        r.bold = True
                    content_para = doc.add_paragraph(final_content)
                    self.highlight_keywords(content_para, group["Keyword"].tolist())

                doc.add_page_break()

            doc.save(output_file_name)
            console.print(f"[bold green]Document saved: {output_file_name}[/bold green]")

        finally:
            await self.close_session()
            console.print("[bold green]Done.[/bold green]")
