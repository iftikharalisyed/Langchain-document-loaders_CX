import hashlib
import json
import os
import time
from langchain_community.document_loaders.sharepoint import SharePointLoader

STATE_FILE = "sharepoint_sync_state.json"
POLL_INTERVAL_SECONDS = 300  # 5 minutes

def load_state() -> dict:
    if os.path.exists(STATE_FILE):
        with open(STATE_FILE, "r") as f:
            return json.load(f)
    return {}

def save_state(state: dict):
    with open(STATE_FILE, "w") as f:
        json.dump(state, f, indent=2)

def get_content_hash(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8")).hexdigest()

def sync_sharepoint_folder():
    print("Polling SharePoint for changes...")
    loader = SharePointLoader(
        document_library_id="<library-id>",
        folder_path="/books",
        auth_with_token=True,  # Crucial: uses saved o365_token.txt without interactive prompts
    )

    docs = loader.load()
    previous_state = load_state()
    current_state = {}

    # Group loaded pages/chunks by file source/ID
    files_map = {}
    for doc in docs:
        # 'source' or 'id' in doc.metadata uniquely identifies the SharePoint file
        file_id = doc.metadata.get("id") or doc.metadata.get("source")
        files_map.setdefault(file_id, []).append(doc)

    # 1. Detect NEW and UPDATED files
    for file_id, file_docs in files_map.items():
        combined_text = "\n".join(d.page_content for d in file_docs)
        # Use last_modified metadata if present, or fall back to content hash
        version_sig = file_docs[0].metadata.get("last_modified") or get_content_hash(combined_text)
        current_state[file_id] = version_sig

        if file_id not in previous_state:
            print(f"[NEW] Ingesting: {file_id}")
            # TODO: Chunk file_docs and insert into your vector DB with metadata={"file_id": file_id}

        elif previous_state[file_id] != version_sig:
            print(f"[UPDATED] Re-ingesting: {file_id}")
            # TODO: Delete existing vectors where metadata.file_id == file_id
            # TODO: Chunk file_docs and insert updated vectors into your vector DB

    # 2. Detect DELETED files
    for old_file_id in previous_state:
        if old_file_id not in current_state:
            print(f"[DELETED] Removing from vector DB: {old_file_id}")
            # TODO: Delete existing vectors where metadata.file_id == old_file_id

    save_state(current_state)
    print("Sync complete.\n")

if __name__ == "__main__":
    while True:
        try:
            sync_sharepoint_folder()
        except Exception as e:
            print(f"Sync failed: {e}")
        time.sleep(POLL_INTERVAL_SECONDS)