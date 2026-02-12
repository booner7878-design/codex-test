readme.md
Build an MVP "Sales-to-Tech Job Packet Workflow" system for a Windows shared folder environment.

Requirements:
- Monitor \\SERVER\Jobs\01_INTAKE for new job folders.
- Generate Draft_Install_Pamphlet.pdf from notes.txt and photos.
- Track status in SQLite and status.json.
- Move folders through stages based on trigger files:
  APPROVED.txt
  MATERIALS_READY.txt
  SCHEDULED.txt
- Generate updated PDF packets at each stage.
- Email notification (MVP: create draft emails).
- Include README with Windows setup instructions.
- Include sample job folder for testing.
- Keep dependencies minimal.
