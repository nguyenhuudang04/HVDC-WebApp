import os
import sys
import json
import pdfplumber
import pandas as pd
import re
from datetime import datetime
from typing import Optional, Dict, Any, List, Tuple
import logging
import asyncio
import aiohttp
import time
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from dotenv import load_dotenv
load_dotenv()
# Setup logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# === CLAUDE API CONFIGURATION ===
CLAUDE_API_KEY = os.getenv("CLAUDE_API_KEY")
CLAUDE_BASE_URL: str = "https://api.anthropic.com"
CLAUDE_MODEL: str = "claude-sonnet-4-20250514"  # Latest model


class HVdCDreamCoder:
    def __init__(self, input_folder: str = "pdf_files", output_file: str = "hvdc_coded_dreams.xlsx"):
        self.input_folder = input_folder
        self.output_file = output_file
        self.person_dream_counts = {}
        self.person_case_ids = {}
        
        # Pre-compile regex patterns
        self.name_patterns = [
            re.compile(r'(?:Student[,:]?\s*|Name[,:]?\s*|Author[,:]?\s*)([A-Z][a-z]+(?:\s+[A-Z][a-z]+)*)', re.MULTILINE),
            re.compile(r'^([A-Z][a-z]+\s+[A-Z][a-z]+)', re.MULTILINE),
        ]
        
        self.date_patterns = [
            re.compile(r'(\w+day),\s+(\w+)\s+(\d{1,2}),\s+(\d{4})', re.IGNORECASE),
            re.compile(r'(\d{1,2})[/-](\d{1,2})[/-](\d{4})'),
            re.compile(r'(\d{4})[/-](\d{1,2})[/-](\d{1,2})'),
        ]
        
        self.year_pattern = re.compile(r'\b(20\d{2})\b')
        self.month_names = {
            'january': '01', 'february': '02', 'march': '03', 'april': '04',
            'may': '05', 'june': '06', 'july': '07', 'august': '08',
            'september': '09', 'october': '10', 'november': '11', 'december': '12'
        }

    def create_initials(self, full_name: str) -> str:
        words = full_name.strip().split()
        if len(words) >= 2:
            return words[0][0].upper() + words[-1][0].upper()
        elif len(words) == 1:
            return words[0][:2].upper()
        return "UN"

    def normalize_person_name(self, name: str) -> str:
        if not name:
            return "unknown"
        cleaned = re.sub(r"[^A-Za-z\s]", " ", name)
        return re.sub(r"\s+", " ", cleaned).strip().title()

    def get_case_id_and_dream_id(self, person_name: str) -> Tuple[str, str]:
        key_name = self.normalize_person_name(person_name)
        if key_name in self.person_case_ids:
            case_id = self.person_case_ids[key_name]
        else:
            initials = self.create_initials(key_name)
            case_number = len(self.person_case_ids) + 1
            case_id = f"{initials}{case_number:02d}"
            self.person_case_ids[key_name] = case_id
        
        if key_name not in self.person_dream_counts:
            self.person_dream_counts[key_name] = 0
        self.person_dream_counts[key_name] += 1
        
        dream_id = f"D{self.person_dream_counts[key_name]:03d}"
        return case_id, dream_id

    def extract_name_from_pdf(self, full_text: str, filename: str) -> str:
        for pattern in self.name_patterns:
            matches = pattern.findall(full_text)
            for match in matches:
                if not any(word.lower() in {'good', 'thank', 'morning', 'professor'} for word in match.split()):
                    if len(match.split()) >= 2:
                        return match.strip()
        
        base_name = os.path.splitext(filename)[0]
        clean_name = re.sub(r'[0-9_\-\.]+', ' ', base_name).strip()
        return clean_name.title() if clean_name else "Unknown Person"

    def extract_full_pdf_content(self, pdf_path: str) -> str:
        full_text = ""
        try:
            with pdfplumber.open(pdf_path) as pdf:
                for page in pdf.pages:
                    text = page.extract_text()
                    if text:
                        full_text += text.encode('utf-8', errors='ignore').decode('utf-8') + "\n"
            return full_text
        except Exception as e:
            logger.error(f"Error reading PDF {pdf_path}: {e}")
            return ""

    def extract_dream_analysis(self, full_text: str) -> str:
        start_keys = ["Dream and Analysis:", "Dream and analysis:", "Dream Analysis:", "Dream analysis:"]
        start_idx = -1
        for key in start_keys:
            start_idx = full_text.find(key)
            if start_idx != -1:
                content = full_text[start_idx + len(key):]
                break
        
        if start_idx == -1:
            return "[Dream content not found]"
        
        end_patterns = ["Student note:", "Revision", "Status By Date", "https://irss.ucm.ca"]
        end_idx = len(content)
        for pattern in end_patterns:
            idx = content.find(pattern)
            if idx != -1 and idx < end_idx:
                end_idx = idx
        
        return content[:end_idx].strip()

    def extract_date_from_text(self, text: str) -> str:
        for pattern in self.date_patterns:
            match = pattern.search(text)
            if match:
                groups = match.groups()
                if len(groups) == 4:
                    _, month_name, day, year = groups
                    month = self.month_names.get(month_name.lower(), '01')
                    return f"{year}-{month}-{day.zfill(2)}"
                elif len(groups) == 3:
                    if groups[0].startswith(('19', '20')):
                        return f"{groups[0]}-{groups[1].zfill(2)}-{groups[2].zfill(2)}"
                    else:
                        return f"{groups[2]}-{groups[1].zfill(2)}-{groups[0].zfill(2)}"
        return datetime.now().strftime("%Y-%m-%d")

    def build_clean_dream_prompt(self, raw_text: str) -> str:
        """SIMPLE prompt: ONLY fix corrupted characters, PRESERVE 100% content"""
        return f"""You are a text cleaning specialist. Your ONLY task is to fix corrupted characters while preserving 100% of the original content.

Rules
======================

❌ REMOVE:
- Lists of symbols
- Any line starting with '+' or '-'
- Any "Show interpretations" markup
- Character markers, formatting artifacts

======================
Also apply these cleanups:
======================
- Fix duplicated/corrupted characters
- Fix punctuation spacing ('.', ',', '?', '!')
- Merge broken lines inside sentences (one sentence = one proper line)
- Keep the original meaning 100%


======================

**Raw text:**
{raw_text}

**Cleaned text (same content, fixed characters only):**"""

    def build_hvdc_coding_prompt(self, clean_dream: str) -> str:
        """HVdC coding prompt in English based on documentation"""
        return f"""You are an expert in the Hall and Van de Castle (HVdC) dream content coding system.

**TASK:** Analyze the following dream and code it according to HVdC categories (Big Five + additional elements).

**CODING CATEGORIES:**

### 1. CHARACTERS
Count all distinct characters that appear in the dream:
- **Male adults** (18+ years old)
- **Female adults** (18+ years old)
- **Children** (under 18 years old)
- **Animals** (any animal)
- **Mythical creatures** (dragons, monsters, supernatural beings)
- **Familiar** (people the dreamer knows by name/can identify)
- **Strangers** (unknown people)
- **Total characters**

### 2. SOCIAL INTERACTIONS

**A. AGGRESSION (8 subtypes - code ALL that apply):**
- **A1: Hostile thoughts** - thinking negatively about someone
- **A2: Criticism/rejection** - verbal criticism, rejection, refusal
- **A3: Verbal threats** - threatening words
- **A4: Being chased** - running away from someone/something pursuing
- **A5: Physical assault** - hitting, pushing, kicking, fighting
- **A6: Murder/death** - killing or dying
- **Total aggression count**

**B. FRIENDLINESS:**
- **F1: Helpful acts** - assisting, helping someone
- **F2: Comforting/support** - emotional support, consolation
- **F3: Gift giving** - giving or receiving gifts
- **Total friendliness count**

**C. SEXUALITY:**
- **S1: Attraction** - romantic interest, flirting
- **S2: Physical intimacy** - hugging, kissing, touching
- **S3: Sexual acts** - explicit sexual activity
- **Total sexuality count**

### 3. EMOTIONS - Code ONLY when EXPLICITLY stated
- **Anger** (mad, furious, angry)
- **Anxiety/Fear** (scared, afraid, worried, anxious, terrified)
- **Sadness** (sad, depressed, crying)
- **Happiness/Joy** (happy, joyful, excited, delighted)
- **Confusion** (confused, bewildered, disoriented)

### 4. MISFORTUNES - Negative events BEYOND CONTROL (not aggression/failure)
- **M1: Accidents** - falling, crashing, colliding
- **M2: Illness/injury** - getting sick, hurt (non-aggressive)
- **M3: Loss of objects** - losing possessions
- **M4: Natural disasters** - floods, earthquakes, storms
- **Total misfortunes**

### 5. GOOD FORTUNES - Positive events NOT earned through effort
- **G1: Miraculous healing** - sudden recovery
- **G2: Receiving gifts** - unexpected gifts from fate/luck
- **G3: Lucky events** - winning lottery, finding treasure
- **Total good fortunes**

### 6. SUCCESS/FAILURE - Goal-directed actions
- **Success** - achieving a goal (passing test, winning competition)
- **Failure** - not achieving a goal (failing exam, losing game)

### 7. CONTENT INDICATORS (calculated ratios)
- **Male percent** = Male adults / (Male adults + Female adults) × 100
- **Aggression per character** = Total aggression / Total characters
- **Friendliness per character** = Total friendliness / Total characters

**IMPORTANT CODING RULES:**
1. Count EACH occurrence separately (if chased 3 times = A4: 3)
2. Code initiator and recipient when clear (note in JSON)
3. Males typically dream 67% male characters
4. Only code emotions explicitly mentioned in text
5. Minimum 50 words required for valid HVdC analysis
6. Be conservative - when in doubt, don't code

**DREAM TEXT:**
{clean_dream}

**OUTPUT FORMAT (JSON ONLY):**
```json
{{
  "characters": {{
    "male_adults": <count>,
    "female_adults": <count>,
    "children": <count>,
    "animals": <count>,
    "mythical": <count>,
    "familiar": <count>,
    "strangers": <count>,
    "total": <count>
  }},
  "social_interactions": {{
    "aggression": {{
      "A1_hostile_thoughts": <count>,
      "A2_criticism": <count>,
      "A3_threats": <count>,
      "A4_chased": <count>,
      "A5_assault": <count>,
      "A6_murder": <count>,
      "total": <count>
    }},
    "friendliness": {{
      "F1_helpful": <count>,
      "F2_comfort": <count>,
      "F3_gifts": <count>,
      "total": <count>
    }},
    "sexuality": {{
      "S1_attraction": <count>,
      "S2_intimacy": <count>,
      "S3_sexual": <count>,
      "total": <count>
    }}
  }},
  "emotions": {{
    "anger": <count>,
    "anxiety_fear": <count>,
    "sadness": <count>,
    "happiness": <count>,
    "confusion": <count>
  }},
  "misfortunes": {{
    "M1_accidents": <count>,
    "M2_illness": <count>,
    "M3_loss": <count>,
    "M4_disaster": <count>,
    "total": <count>
  }},
  "good_fortunes": {{
    "G1_healing": <count>,
    "G2_gifts": <count>,
    "G3_luck": <count>,
    "total": <count>
  }},
  "success_failure": {{
    "success": <count>,
    "failure": <count>
  }},
  "content_indicators": {{
    "male_percent": <percentage>,
    "aggression_per_character": <ratio>,
    "friendliness_per_character": <ratio>
  }}
}}
```

Provide ONLY the JSON output, no explanation or markdown formatting."""

    async def claude_api_call(self, session: aiohttp.ClientSession, prompt: str, 
                             system_msg: str = "You are a professional assistant.", 
                             temperature: float = 0.0) -> str:
        """Call Claude API using Anthropic's Messages API"""
        url = f"{CLAUDE_BASE_URL}/v1/messages"
        headers = {
            "x-api-key": CLAUDE_API_KEY,
            "anthropic-version": "2023-06-01",
            "content-type": "application/json"
        }
        payload = {
            "model": CLAUDE_MODEL,
            "max_tokens": 4096,
            "temperature": temperature,
            "system": system_msg,
            "messages": [
                {"role": "user", "content": prompt}
            ]
        }
        
        try:
            async with session.post(url, headers=headers, json=payload, timeout=120) as resp:
                if resp.status != 200:
                    error_text = await resp.text()
                    logger.error(f"Claude API Error {resp.status}: {error_text}")
                    return f"[API Error {resp.status}]"
                
                data = await resp.json()
                return data["content"][0]["text"].strip()
        except Exception as e:
            logger.error(f"Claude API Exception: {e}")
            return f"[API Error: {str(e)}]"

    async def process_single_pdf(self, session: aiohttp.ClientSession, pdf_path: str) -> List[Dict[str, Any]]:
        logger.info(f"Processing: {pdf_path}")
        
        full_text = self.extract_full_pdf_content(pdf_path)
        if not full_text:
            return []

        filename = os.path.basename(pdf_path)
        person_name = self.extract_name_from_pdf(full_text, filename)
        raw_dream = self.extract_dream_analysis(full_text)
        
        if "[Dream content not found]" in raw_dream:
            logger.warning(f"  ⚠ No dream content found in {filename}")
            return []

        date = self.extract_date_from_text(full_text)

        # STEP 1: CLEAN DREAM TEXT (only fix corrupted characters)
        logger.info(f"  → Cleaning dream text...")
        clean_prompt = self.build_clean_dream_prompt(raw_dream)
        cleaned_dream = await self.claude_api_call(
            session, 
            clean_prompt,
            system_msg="You are a text cleaning specialist. Fix only corrupted characters, preserve all content.",
            temperature=0.0
        )

        # Split multiple dreams if present
        dream_sections = re.split(r'\n(?=Dream \d+:?)', cleaned_dream)
        dream_sections = [s.strip() for s in dream_sections if s.strip()]
        if not dream_sections:
            dream_sections = [cleaned_dream]

        results = []
        for dream_text in dream_sections:
            word_count = len(dream_text.split())
            if word_count < 50:  # HVdC requires minimum 50 words
                logger.warning(f"  ⚠ Dream text too short ({word_count} words < 50), skipping")
                continue
            
            case_id, dream_id = self.get_case_id_and_dream_id(person_name)
            
            # STEP 2: HVdC CODING
            logger.info(f"  → HVdC coding for {dream_id}...")
            hvdc_prompt = self.build_hvdc_coding_prompt(dream_text)
            hvdc_json = await self.claude_api_call(
                session, 
                hvdc_prompt, 
                system_msg="You are an expert HVdC dream content coder.",
                temperature=0.0
            )
            
            # Parse JSON
            try:
                hvdc_json_clean = re.sub(r'```json|```', '', hvdc_json).strip()
                hvdc_data = json.loads(hvdc_json_clean)
            except Exception as e:
                logger.error(f"  ✗ JSON parse error: {e}")
                logger.error(f"  Response: {hvdc_json[:200]}...")
                hvdc_data = {}

            entry = {
                'case_id': case_id,
                'dream_id': dream_id,
                'date': date,
                'person_name': person_name,
                'dream_text_cleaned': dream_text,
                'word_count': word_count,
                'hvdc_coding': json.dumps(hvdc_data, ensure_ascii=False, indent=2)
            }
            
            # Flatten HVdC data into separate columns
            if hvdc_data:
                chars = hvdc_data.get('characters', {})
                entry.update({
                    'char_male': chars.get('male_adults', 0),
                    'char_female': chars.get('female_adults', 0),
                    'char_children': chars.get('children', 0),
                    'char_animals': chars.get('animals', 0),
                    'char_mythical': chars.get('mythical', 0),
                    'char_familiar': chars.get('familiar', 0),
                    'char_strangers': chars.get('strangers', 0),
                    'char_total': chars.get('total', 0)
                })
                
                aggr = hvdc_data.get('social_interactions', {}).get('aggression', {})
                entry.update({
                    'aggr_A1_hostile': aggr.get('A1_hostile_thoughts', 0),
                    'aggr_A2_criticism': aggr.get('A2_criticism', 0),
                    'aggr_A3_threats': aggr.get('A3_threats', 0),
                    'aggr_A4_chased': aggr.get('A4_chased', 0),
                    'aggr_A5_assault': aggr.get('A5_assault', 0),
                    'aggr_A6_murder': aggr.get('A6_murder', 0),
                    'aggr_total': aggr.get('total', 0)
                })
                
                friend = hvdc_data.get('social_interactions', {}).get('friendliness', {})
                entry.update({
                    'friend_F1_helpful': friend.get('F1_helpful', 0),
                    'friend_F2_comfort': friend.get('F2_comfort', 0),
                    'friend_F3_gifts': friend.get('F3_gifts', 0),
                    'friend_total': friend.get('total', 0)
                })
                
                sex = hvdc_data.get('social_interactions', {}).get('sexuality', {})
                entry.update({
                    'sex_S1_attraction': sex.get('S1_attraction', 0),
                    'sex_S2_intimacy': sex.get('S2_intimacy', 0),
                    'sex_S3_sexual': sex.get('S3_sexual', 0),
                    'sex_total': sex.get('total', 0)
                })
                
                emot = hvdc_data.get('emotions', {})
                entry.update({
                    'emot_anger': emot.get('anger', 0),
                    'emot_fear': emot.get('anxiety_fear', 0),
                    'emot_sadness': emot.get('sadness', 0),
                    'emot_happiness': emot.get('happiness', 0),
                    'emot_confusion': emot.get('confusion', 0)
                })
                
                misf = hvdc_data.get('misfortunes', {})
                entry.update({
                    'misf_M1_accidents': misf.get('M1_accidents', 0),
                    'misf_M2_illness': misf.get('M2_illness', 0),
                    'misf_M3_loss': misf.get('M3_loss', 0),
                    'misf_M4_disaster': misf.get('M4_disaster', 0),
                    'misf_total': misf.get('total', 0)
                })
                
                good = hvdc_data.get('good_fortunes', {})
                entry.update({
                    'good_G1_healing': good.get('G1_healing', 0),
                    'good_G2_gifts': good.get('G2_gifts', 0),
                    'good_G3_luck': good.get('G3_luck', 0),
                    'good_total': good.get('total', 0)
                })
                
                succ = hvdc_data.get('success_failure', {})
                entry.update({
                    'success': succ.get('success', 0),
                    'failure': succ.get('failure', 0)
                })
                
                indicators = hvdc_data.get('content_indicators', {})
                entry.update({
                    'male_percent': indicators.get('male_percent', 0),
                    'aggr_per_char': indicators.get('aggression_per_character', 0),
                    'friend_per_char': indicators.get('friendliness_per_character', 0)
                })
            
            results.append(entry)
        
        logger.info(f"✅ Completed {pdf_path} - {len(results)} dreams coded")
        return results

    async def process_all_pdfs_async(self, pdf_files: List[str], batch_size: int = 2) -> List[Dict[str, Any]]:
        """Process PDFs in small batches to avoid rate limits"""
        async with aiohttp.ClientSession() as session:
            all_results = []
            for i in range(0, len(pdf_files), batch_size):
                batch = pdf_files[i:i + batch_size]
                tasks = [
                    asyncio.create_task(self.process_single_pdf(session, os.path.join(self.input_folder, f)))
                    for f in batch
                ]
                batch_results = await asyncio.gather(*tasks, return_exceptions=True)
                for res in batch_results:
                    if isinstance(res, list):
                        all_results.extend(res)
                    elif isinstance(res, Exception):
                        logger.error(f"Batch processing error: {res}")
                
                # Rate limiting between batches
                if i + batch_size < len(pdf_files):
                    await asyncio.sleep(2)
                logger.info(f"Batch {i//batch_size + 1}/{(len(pdf_files)-1)//batch_size + 1} completed")
            return all_results

    def export_to_excel(self, data: List[Dict[str, Any]]) -> None:
        if not data:
            logger.warning("No data to export!")
            return

        df = pd.DataFrame(data)
        
        # Define column order
        cols = [
            'case_id', 'dream_id', 'date', 'person_name', 'word_count',
            'dream_text_cleaned',
            # Characters
            'char_male', 'char_female', 'char_children', 'char_animals', 'char_mythical',
            'char_familiar', 'char_strangers', 'char_total',
            # Aggression
            'aggr_A1_hostile', 'aggr_A2_criticism', 'aggr_A3_threats', 'aggr_A4_chased',
            'aggr_A5_assault', 'aggr_A6_murder', 'aggr_total',
            # Friendliness
            'friend_F1_helpful', 'friend_F2_comfort', 'friend_F3_gifts', 'friend_total',
            # Sexuality
            'sex_S1_attraction', 'sex_S2_intimacy', 'sex_S3_sexual', 'sex_total',
            # Emotions
            'emot_anger', 'emot_fear', 'emot_sadness', 'emot_happiness', 'emot_confusion',
            # Misfortunes
            'misf_M1_accidents', 'misf_M2_illness', 'misf_M3_loss', 'misf_M4_disaster', 'misf_total',
            # Good fortunes
            'good_G1_healing', 'good_G2_gifts', 'good_G3_luck', 'good_total',
            # Success/Failure
            'success', 'failure',
            # Indicators
            'male_percent', 'aggr_per_char', 'friend_per_char',
            # Full JSON
            'hvdc_coding'
        ]
        
        for col in cols:
            if col not in df.columns:
                df[col] = ''
        df = df[cols]

        with pd.ExcelWriter(self.output_file, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='HVdC Coded Dreams', index=False)
            ws = writer.sheets['HVdC Coded Dreams']
            
            # Styling
            header_font = Font(bold=True, color='FFFFFF', size=11)
            header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
            thin_border = Border(
                left=Side(style='thin'), right=Side(style='thin'),
                top=Side(style='thin'), bottom=Side(style='thin')
            )
            
            for cell in ws[1]:
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.border = thin_border
            
            # Column widths
            ws.column_dimensions['A'].width = 10  # case_id
            ws.column_dimensions['B'].width = 10  # dream_id
            ws.column_dimensions['C'].width = 12  # date
            ws.column_dimensions['D'].width = 20  # person_name
            ws.column_dimensions['E'].width = 10  # word_count
            ws.column_dimensions['F'].width = 80  # dream_text_cleaned
            
            # Set other columns to reasonable width
            for col in ws.columns:
                if col[0].column_letter not in ['A', 'B', 'C', 'D', 'E', 'F']:
                    ws.column_dimensions[col[0].column_letter].width = 12
            
            # Last column (JSON) wider
            last_col_letter = ws.cell(1, len(cols)).column_letter
            ws.column_dimensions[last_col_letter].width = 60
            
            # Wrap text for dream_text and JSON columns
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                row[5].alignment = Alignment(wrap_text=True, vertical='top')  # dream_text
                row[-1].alignment = Alignment(wrap_text=True, vertical='top')  # hvdc_coding JSON

        logger.info(f"✅ Exported {len(data)} dreams to {self.output_file}")
        logger.info(f"📊 Total unique dreamers: {len(set(d['person_name'] for d in data))}")


def main():
    if not CLAUDE_API_KEY or CLAUDE_API_KEY == "YOUR_CLAUDE_API_KEY_HERE":
        logger.error("❌ Please set your CLAUDE_API_KEY in the code")
        sys.exit(1)

    input_folder = "pdf_files"
    if not os.path.exists(input_folder):
        os.makedirs(input_folder)
        logger.info(f"Created folder {input_folder}. Please add PDF files there.")
        return

    coder = HVdCDreamCoder(input_folder=input_folder)
    
    pdf_files = sorted([f for f in os.listdir(input_folder) if f.lower().endswith('.pdf')])
    if not pdf_files:
        logger.warning(f"No PDF files found in {input_folder}")
        return

    logger.info(f"🚀 Starting to process {len(pdf_files)} PDFs")
    logger.info("  Step 1: Clean dream text (fix corrupted characters only)")
    logger.info("  Step 2: HVdC coding (Hall & Van de Castle system)")
    
    start = time.time()
    results = asyncio.run(coder.process_all_pdfs_async(pdf_files, batch_size=2))
    
    if results:
        coder.export_to_excel(results)
        logger.info(f"🎉 COMPLETED in {time.time()-start:.2f}s")
    else:
        logger.warning("❌ No data to export")


if __name__ == "__main__":
    main()