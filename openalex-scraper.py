#!/usr/bin/env python3
"""
OpenAlex Research Data Scraper

A tool for collecting academic researcher data from OpenAlex API.
Supports filtering by institution, h-index, publication year, and research topics.

Features:
- Multi-threaded processing (3 institutions simultaneously)
- Auto-save progress (resume if interrupted)
- Export to Excel
"""

import os
import time
import requests
from typing import List, Dict, Set
import pandas as pd
from concurrent.futures import ThreadPoolExecutor, as_completed
import threading

EMAIL = "shaqayeq.ti@gmail.com"
BASE = "https://api.openalex.org"

# Target institutions
UNIVERSITIES = [
    # Netherlands
    {"name": "Radboud University", "country": "Netherlands"},
    {"name": "Utrecht University", "country": "Netherlands"},
    {"name": "University of Groningen", "country": "Netherlands"},
    {"name": "Maastricht University", "country": "Netherlands"},
    {"name": "University of Amsterdam", "country": "Netherlands"},
    {"name": "VU Amsterdam", "country": "Netherlands"},
    {"name": "Leiden University", "country": "Netherlands"},
    {"name": "Erasmus University Rotterdam", "country": "Netherlands"},
    
    # Switzerland
    {"name": "ETH Zurich", "country": "Switzerland"},
    {"name": "University of Zurich", "country": "Switzerland"},
    {"name": "EPFL", "country": "Switzerland"},
    {"name": "University of Geneva", "country": "Switzerland"},
    
    # Austria
    {"name": "IST Austria", "country": "Austria"},
    {"name": "Medical University of Vienna", "country": "Austria"},
    {"name": "University of Vienna", "country": "Austria"},
    {"name": "Innsbruck Medical University", "country": "Austria"},
    {"name": "University of Innsbruck", "country": "Austria"},
    {"name": "Medical University of Graz", "country": "Austria"},
    {"name": "University of Graz", "country": "Austria"},
    
    # Spain
    {"name": "University of Barcelona", "country": "Spain"},
    {"name": "Autonomous University of Barcelona", "country": "Spain"},
    {"name": "Pompeu Fabra University", "country": "Spain"},
    {"name": "Complutense University of Madrid", "country": "Spain"},
    {"name": "Autonomous University of Madrid", "country": "Spain"},
    {"name": "University of Valencia", "country": "Spain"},
    {"name": "University of Seville", "country": "Spain"},
    {"name": "University of Granada", "country": "Spain"},
    {"name": "University of the Basque Country", "country": "Spain"},
    {"name": "University of Santiago de Compostela", "country": "Spain"},
    {"name": "Cajal Institute", "country": "Spain"},
    
    # Portugal
    {"name": "University of Porto", "country": "Portugal"},
    {"name": "University of Lisbon", "country": "Portugal"},
    {"name": "Champalimaud Foundation", "country": "Portugal"},
    {"name": "University of Coimbra", "country": "Portugal"},
    {"name": "University of Minho", "country": "Portugal"},
    
    # France
    {"name": "Aix-Marseille University", "country": "France"},
    
    # Belgium
    {"name": "KU Leuven", "country": "Belgium"},
    {"name": "Ghent University", "country": "Belgium"},
    {"name": "Université Libre de Bruxelles", "country": "Belgium"},
    
    # Italy
    {"name": "University of Milan", "country": "Italy"},
    {"name": "Sapienza University of Rome", "country": "Italy"},
    {"name": "University of Padua", "country": "Italy"},
    
    # Ireland
    {"name": "Trinity College Dublin", "country": "Ireland"},
    {"name": "University College Dublin", "country": "Ireland"},
    {"name": "Royal College of Surgeons in Ireland", "country": "Ireland"},
]

# Research keywords for neuroscience
KEYWORDS = [
    # Brain structures
    "hippocampus", "amygdala", "prefrontal cortex", "thalamus",
    "basal ganglia", "cerebellum", "striatum", "hypothalamus",
    
    # Cellular
    "neuron", "synapse", "astrocyte", "microglia", "oligodendrocyte",
    "axon", "dendrite", "synaptic plasticity", "neurogenesis",
    
    # Molecular
    "dopamine", "serotonin", "glutamate", "GABA", "acetylcholine",
    "BDNF", "neurotransmitter", "ion channel",
    
    # Techniques
    "fMRI", "EEG", "electrophysiology", "optogenetics", "calcium imaging",
    "patch clamp", "neuroimaging", "PET scan brain",
    
    # Disorders
    "Alzheimer", "Parkinson", "epilepsy", "stroke brain",
    "cerebral ischemia", "neurodegeneration", "dementia",
    
    # Mechanisms
    "neuroinflammation", "neuroprotection", "excitotoxicity",
    "long-term potentiation", "neural circuit", "brain connectivity",
    
    # Behavioral/Cognitive
    "working memory", "spatial memory", "fear conditioning",
    "reward system", "decision making brain",
]

# Keywords for topic filtering (inclusion)
NEURO_WORDS = [
    "neuro", "brain", "neural", "cortex", "hippocampus",
    "synap", "cognitiv", "dopamin", "serotonin", "glia",
    "alzheimer", "parkinson", "epilep", "stroke", "ischemi",
    "memory", "percept", "motor control", "sensory",
    "receptor", "circuit", "plasticity",
]

# Keywords for topic filtering (exclusion)
EXCLUDE_WORDS = [
    "epidemiology", "public health", "child development",
    "economic", "health system", "quality of life",
    "genetic association", "nursing", "rehabilitation",
    "education", "digital technology", "policy",
    "nutrition", "diet", "cardiac", "cancer", "oncology",
    "veterinary", "insect", "plant", "ecology",
]


class OpenAlexScraper:
    """Scraper for collecting researcher data from OpenAlex API."""
    
    def __init__(self, output_file="research_output.xlsx"):
        self.output_file = output_file
        self.found_authors: Set[str] = set()
        self.all_results: List[Dict] = []
        self.completed_institutions: Set[str] = set()
        self.lock = threading.Lock()
        
        # Load previous progress
        self.load_existing()
    
    def load_existing(self):
        """Load previously saved data to resume progress."""
        if os.path.exists(self.output_file):
            try:
                df = pd.read_excel(self.output_file)
                self.completed_institutions = set(df["University"].unique())
                self.all_results = df.to_dict('records')
                for row in self.all_results:
                    self.found_authors.add(row.get("Author_ID", ""))
                print(f"Resuming: {len(df)} records from {len(self.completed_institutions)} institutions")
            except:
                pass
    
    def save(self):
        """Save current results to Excel file."""
        with self.lock:
            if self.all_results:
                df = pd.DataFrame(self.all_results)
                df = df.drop_duplicates(subset=["Name", "University"], keep="first")
                df = df.sort_values("H_Index", ascending=False)
                df.to_excel(self.output_file, index=False, engine="openpyxl")
    
    def api_get(self, endpoint: str, params: Dict) -> Dict:
        """Make API request with retry logic."""
        session = requests.Session()
        params["mailto"] = EMAIL
        for _ in range(3):
            try:
                r = session.get(f"{BASE}/{endpoint}", params=params, timeout=30)
                if r.status_code == 200:
                    return r.json()
                elif r.status_code == 429:
                    time.sleep(5)
            except:
                time.sleep(2)
        return {}
    
    def get_institution_id(self, name: str) -> str:
        """Get OpenAlex institution ID by name."""
        data = self.api_get("institutions", {"search": name, "per_page": 1})
        if data.get("results"):
            return data["results"][0]["id"].replace("https://openalex.org/", "")
        return ""
    
    def process_institution(self, uni: Dict):
        """Process a single institution and collect researcher data."""
        uni_name = uni["name"]
        country = uni["country"]
        
        print(f"\n{'='*60}")
        print(f"Processing: {uni_name} ({country})")
        print(f"{'='*60}")
        
        inst_id = self.get_institution_id(uni_name)
        if not inst_id:
            print(f"   Not found in OpenAlex")
            return
        
        print(f"   ID: {inst_id}")
        
        result_count = 0
        
        for i, keyword in enumerate(KEYWORDS):
            print(f"\r   Searching [{i+1}/{len(KEYWORDS)}] {keyword}...", end="", flush=True)
            
            # Search works
            data = self.api_get("works", {
                "filter": f"authorships.institutions.id:{inst_id},publication_year:>2022",
                "search": keyword,
                "per_page": 50,
            })
            
            works = data.get("results", [])
            
            for work in works:
                for auth in work.get("authorships", []):
                    author = auth.get("author", {})
                    author_id = author.get("id", "").replace("https://openalex.org/", "")
                    name = author.get("display_name", "")
                    
                    if not author_id:
                        continue
                    
                    with self.lock:
                        if author_id in self.found_authors:
                            continue
                        self.found_authors.add(author_id)
                    
                    # Get author details
                    details = self.api_get(f"authors/{author_id}", {})
                    if not details:
                        continue
                    
                    # Check current institution
                    last_inst = details.get("last_known_institutions", [])
                    current_ids = [i.get("id", "").replace("https://openalex.org/", "") for i in last_inst]
                    if inst_id not in current_ids:
                        continue
                    
                    # Check h-index (minimum 15)
                    h_index = details.get("summary_stats", {}).get("h_index", 0)
                    if h_index < 15:
                        continue
                    
                    # Check latest publication year
                    works_data = self.api_get("works", {
                        "filter": f"authorships.author.id:{author_id},authorships.institutions.id:{inst_id}",
                        "per_page": 1,
                        "sort": "publication_year:desc",
                    })
                    recent = works_data.get("results", [])
                    if not recent:
                        continue
                    latest_year = recent[0].get("publication_year", 0)
                    if latest_year < 2024:
                        continue
                    
                    # Check research topics
                    topics = [t.get("display_name", "").lower() for t in details.get("topics", [])[:10]]
                    topics_str = " ".join(topics)
                    
                    has_relevant = any(w in topics_str for w in NEURO_WORDS)
                    has_excluded = any(w in topics_str for w in EXCLUDE_WORDS)
                    
                    if not has_relevant or has_excluded:
                        continue
                    
                    # Record passed all filters
                    topics_display = [t.get("display_name", "") for t in details.get("topics", [])[:5]]
                    recent_titles = [w.get("title", "")[:80] for w in recent[:3] if w.get("title")]
                    
                    record = {
                        "Name": details.get("display_name", name),
                        "University": uni_name,
                        "Country": country,
                        "H_Index": h_index,
                        "Latest_Year": latest_year,
                        "Topics": " | ".join(topics_display),
                        "Recent_Papers": " | ".join(recent_titles),
                        "Author_ID": author_id,
                    }
                    
                    with self.lock:
                        self.all_results.append(record)
                    result_count += 1
                    
                    print(f"\n   Found: {name} (H:{h_index}, {latest_year})")
                    
                    # Save immediately
                    self.save()
            
            time.sleep(0.1)
        
        print(f"\n\n   Total from {uni_name}: {result_count} researchers")
    
    def run(self):
        """Run the scraper on all institutions."""
        print("="*60)
        print("OpenAlex Research Data Scraper")
        print("="*60)
        print(f"Institutions: {len(UNIVERSITIES)}")
        print(f"Keywords: {len(KEYWORDS)}")
        print(f"Parallel workers: 3")
        print(f"Output: {self.output_file}")
        print()
        
        remaining = [u for u in UNIVERSITIES if u["name"] not in self.completed_institutions]
        print(f"Remaining: {len(remaining)} institutions")
        
        # Parallel execution
        with ThreadPoolExecutor(max_workers=3) as executor:
            futures = {executor.submit(self.process_institution, uni): uni for uni in remaining}
            for future in as_completed(futures):
                uni = futures[future]
                try:
                    future.result()
                except Exception as e:
                    print(f"Error processing {uni['name']}: {e}")
        
        # Final summary
        print(f"\n\n{'='*60}")
        print(f"Complete!")
        if self.all_results:
            df = pd.DataFrame(self.all_results)
            df = df.drop_duplicates(subset=["Name", "University"], keep="first")
            print(f"Total records: {len(df)}")
            print(f"Institutions: {df['University'].nunique()}")
            print(f"Output file: {self.output_file}")


if __name__ == "__main__":
    scraper = OpenAlexScraper()
    scraper.run()






























