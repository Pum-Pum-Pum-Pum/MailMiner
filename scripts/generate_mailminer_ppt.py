from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from pathlib import Path
import sys

# Modern palette
NAVY = RGBColor(11, 19, 43)       # deep navy
SLATE = RGBColor(28, 37, 65)      # slate
BLUE = RGBColor(58, 80, 107)      # blue
CYAN = RGBColor(91, 192, 190)     # cyan accent
WHITE = RGBColor(255, 255, 255)
GREY = RGBColor(96, 125, 139)     # grey-blue for secondary buttons
LIGHT_BG = RGBColor(245, 247, 250)


def add_title_slide(prs, title, subtitle=None):
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = title
    if subtitle is not None:
        slide.placeholders[1].text = subtitle
    return slide


def add_title_content_slide(prs, title, bullets):
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = title
    tf = slide.shapes.placeholders[1].text_frame
    tf.clear()
    first = True
    for b in bullets:
        if first:
            p = tf.paragraphs[0]
            p.text = b
            first = False
        else:
            p = tf.add_paragraph()
            p.text = b
        p.level = 0
    return slide


def add_button(slide, text, left, top, width, height, fill_rgb=BLUE):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    fill = shape.fill
    fill.solid()
    fill.fore_color.rgb = fill_rgb
    shape.line.color.rgb = WHITE
    shape.line.width = Pt(1.5)

    tf = shape.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = text
    run.font.size = Pt(14)
    run.font.bold = True
    run.font.color.rgb = WHITE
    return shape, run


def add_image_or_note(slide, image_path: Path, left, top, width=None, height=None, note_text=None):
    try:
        if image_path.exists():
            slide.shapes.add_picture(str(image_path), left, top, width=width, height=height)
        else:
            if note_text:
                add_note(slide, note_text)
    except Exception:
        if note_text:
            add_note(slide, note_text)


def add_note(slide, text):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.8), Inches(6.6), Inches(3.0), Inches(0.65))
    shape.fill.solid()
    shape.fill.fore_color.rgb = LIGHT_BG
    shape.line.color.rgb = GREY
    tf = shape.text_frame
    tf.text = text
    tf.paragraphs[0].font.size = Pt(10)
    tf.paragraphs[0].font.color.rgb = GREY


def build_presentation(output_path: Path):
    prs = Presentation()

    slides = {}
    pending_links = []  # tuples of (run, target_key)

    # 1 Title & Hook (friendlier language)
    slides['title'] = add_title_slide(
        prs,
        title='MailMiner – The AI-Powered Email-to-Issue Log Pipeline',
        subtitle='From messy inbox to clean insights — automated by LLMs, safeguarded by engineering.'
    )
    s = slides['title']
    btn, run = add_button(s, 'Start ▶', Inches(7.0), Inches(5.0), Inches(2.0), Inches(0.8), fill_rgb=CYAN)
    pending_links.append((run, 'overview'))

    # 2 Problem (nicer copy)
    slides['problem'] = add_title_content_slide(prs, 'The Problem', [
        'Manual email triage steals hours and invites errors.',
        'Important updates get buried; duplicates sneak in.',
        'Teams need a reliable, auditable, and scalable way to keep issue logs current.'
    ])

    # 3 Meet MailMiner (friendlier tone + flowchart link)
    slides['overview'] = add_title_content_slide(prs, 'Meet MailMiner', [
        'Reads Outlook emails (oldest → newest) from a dedicated folder.',
        'AI turns long emails into crisp Issue Descriptions you can act on.',
        'Predicts Module/Submodule via LLM with strict JSON checks and thresholds.',
        'Writes safely to a password-protected Excel (append or update).',
        'Moves emails per outcome and logs structured diagnostics.'
    ])
    s = slides['overview']
    btn1, run1 = add_button(s, 'See Pipeline ▶', Inches(6.5), Inches(5.0), Inches(3.0), Inches(0.8))
    pending_links.append((run1, 'flow'))
    btn1b, run1b = add_button(s, 'Flowchart ▶', Inches(2.9), Inches(5.0), Inches(3.0), Inches(0.8), fill_rgb=GREY)
    pending_links.append((run1b, 'flowchart'))

    # 4 High-Level Pipeline Flow (polished micro-copy)
    slides['flow'] = add_title_content_slide(prs, 'Pipeline Flow (High Level)', [
        'Read + Clean → Filter → Extract External Log No → Early Duplicate Drop',
        'LLM Summarize (2–4 sentences) → LLM Classify (Module from LOV + concise Submodule)',
        'Plan writes → Batch apply via Excel COM → Move emails by result'
    ])
    s = slides['flow']
    btn2, run2 = add_button(s, 'Explore AI ▶', Inches(6.5), Inches(5.0), Inches(3.0), Inches(0.8))
    pending_links.append((run2, 'llm'))
    btn2b, run2b = add_button(s, 'Flowchart ▶', Inches(2.9), Inches(5.0), Inches(3.0), Inches(0.8), fill_rgb=GREY)
    pending_links.append((run2b, 'flowchart'))

    # 5 Flowchart (visual-first, try to embed FlowChart.png)
    slides['flowchart'] = add_title_content_slide(prs, 'Flowchart Overview', [
        'A glance at the journey from email to Issue Log.'
    ])
    add_image_or_note(
        slides['flowchart'],
        Path('FlowChart.png'),
        left=Inches(1.0), top=Inches(1.9), width=Inches(8.0), height=None,
        note_text='FlowChart.png not found — add to repo to embed the visual here.'
    )

    # 6 AI at the Core (expanded)
    slides['llm'] = add_title_content_slide(prs, 'AI at the Core: Summarization & Classification', [
        'Summarization distills noisy text into a story you can act on.',
        'Classification predicts Module (from LOV) + concise Submodule — validated as strict JSON.',
        'Confidence thresholding: low-confidence → “UserUpdateNeeded” (honest AI).',
        'Graceful fallbacks: if an LLM call fails, use truncated cleaned body.',
        'Prompts and model settings are configurable (app/config.ini, config.yaml).'
    ])
    s = slides['llm']
    b_ai1, r_ai1 = add_button(s, 'Soft Hints ▶', Inches(2.0), Inches(5.0), Inches(2.5), Inches(0.8), fill_rgb=GREY)
    pending_links.append((r_ai1, 'soft_hints'))
    b_ai2, r_ai2 = add_button(s, 'OCI ▶', Inches(4.7), Inches(5.0), Inches(2.0), Inches(0.8), fill_rgb=GREY)
    pending_links.append((r_ai2, 'oci'))
    b_ai3, r_ai3 = add_button(s, 'See Write Logic ▶', Inches(6.9), Inches(5.0), Inches(3.1), Inches(0.8), fill_rgb=BLUE)
    pending_links.append((r_ai3, 'excel'))

    # 7 Soft Hints from Historic Data (new)
    slides['soft_hints'] = add_title_content_slide(prs, 'Soft Hints from Historic Data', [
        'One-time “Classify from Excel” is not used at runtime — it mined historic logs offline.',
        'We derive Soft Hints: indicative terms per Module from your past data (non-binding).',
        'The hints gently steer the LLM in prompts — better precision without hard-coding.',
        'Keeps the model general while leveraging your domain language.',
        'Artifacts: classify_from_excel/, tag_hints.py, and prompts/*.json.'
    ])
    s = slides['soft_hints']
    back_ai, back_ai_run = add_button(s, 'Back to AI ▶', Inches(6.9), Inches(5.0), Inches(3.1), Inches(0.8), fill_rgb=GREY)
    pending_links.append((back_ai_run, 'llm'))

    # 8 OCI LLM Integration (new)
    slides['oci'] = add_title_content_slide(prs, 'OCI LLM Integration', [
        'OCI-hosted LLM with credentials in app/config.ini and app/oci_api_key.pem.',
        'app/main.py builds the OCI client, structures prompts, and makes the calls.',
        'Strict JSON schema parsing with retries/timeouts to guarantee valid output.',
        'Config-driven model choice, thresholds, and logging for transparency.'
    ])
    s = slides['oci']
    back_ai2, back_ai2_run = add_button(s, 'Back to AI ▶', Inches(6.9), Inches(5.0), Inches(3.1), Inches(0.8), fill_rgb=GREY)
    pending_links.append((back_ai2_run, 'llm'))

    # 9 Reliable Excel Batch Updates (tone upgrade)
    slides['excel'] = add_title_content_slide(prs, 'Reliable Excel Batch Updates', [
        'One Excel COM session for the whole batch: updates first, then appends.',
        'Decrypted temp copy → write → SaveAs protected original (password preserved).',
        'Fine-grained results (success/failed EntryIDs) drive precise email movement.',
        'Column mapping from config.yaml; OFSS Issue No auto-increments for appends.'
    ])

    # 10 Backups, Monitoring, and Logs (benefits language)
    slides['logging'] = add_title_content_slide(prs, 'Backups, Monitoring, and Logs', [
        'Daily safety snapshots with retries on file locks.',
        'Structured JSON logs (entry_id, sender, subject, outcome, duration).',
        'Daily summaries + error forensics for fast root-cause.'
    ])

    # 11 Movement Logic
    slides['movement'] = add_title_content_slide(prs, 'Movement Logic: Processed, Skipped, Failed', [
        'Duplicates → Skipped instantly (no LLM cost).',
        'Only successful Excel writes → Processed.',
        'Extraction failures handled per policy (can go to Failed).'
    ])

    # 12 What-if: Extraction Fails?
    slides['qa_extraction'] = add_title_content_slide(prs, 'What if Extraction Fails?', [
        'No External Log No? → on_failed policy (leave, or move to Failed).',
        'Logs capture context; cleaned body can be stored for review.',
        'Config-driven behavior keeps operations predictable.'
    ])

    # 13 What-if: Duplicate?
    slides['qa_duplicate'] = add_title_content_slide(prs, "What if it's a Duplicate?", [
        'External Log No already present → mark duplicate and move to Skipped.',
        'No LLM calls — saves cost and time.',
        'Duplicates tracked in logs and daily summary.'
    ])

    # 14 Config is King
    slides['config'] = add_title_content_slide(prs, 'Config is King', [
        'Single source of truth in config.yaml: Excel mapping, folders, filters, LLM, backups, flags.',
        'Change behavior without code: on_duplicate, move_on_skip, fail_policy.',
        'Adapt quickly to new LOV Modules and Excel schemas.'
    ])

    # 15 Streamlit Tester UI (polished)
    slides['streamlit'] = add_title_content_slide(prs, 'Streamlit Tester UI (Dry-Run)', [
        'Preview transformations safely — validate before you write.',
        'Manual tests, Outlook preview, logs view, LOV + config viewer.',
        'Perfect for demos, validation, and onboarding.'
    ])

    # 16 Setup & Run
    slides['setup'] = add_title_content_slide(prs, 'Setup & Run', [
        'Create venv → install requirements → configure OCI + config.yaml.',
        'Dry-run UI: .venv\\Scripts\\python -m streamlit run streamlit_app/Home.py',
        'Real run: set run.dry_run=false and run process_emails.py',
        'Backups in log/backup and logs under logs/ with daily summaries.'
    ])

    # 17 Next Steps (your five items)
    slides['next_steps'] = add_title_content_slide(prs, 'What\'s Next', [
        'Modularized and scalable across teams and mailboxes.',
        'Daily email issue tracker to keep KPIs on track.',
        'Aging alerts: flag items older than 3 days automatically.',
        'Auto-update status from email reply threads (smart parsing).',
        'Automate quarterly review packs: summaries, charts, and actions.'
    ])

    # 18 Impact & Metrics
    slides['impact'] = add_title_content_slide(prs, 'Impact & Metrics', [
        'Up to 90% manual-effort reduction via AI summarization and classification.',
        'Fewer errors, faster decisions, and a complete audit trail.',
        'Scales to larger volumes without linear headcount growth.'
    ])

    # 19 FAQ (AI & Reliability)
    slides['faq'] = add_title_content_slide(prs, 'FAQ (AI & Reliability)', [
        'Robustness: strict JSON parsing, thresholds, and fallbacks improve reliability.',
        'Privacy/Security: configurable; logs can omit sensitive data as needed.',
        'Excel locks: retries and safeguards around backups and writes.'
    ])

    # 20 Thank You
    slides['thanks'] = add_title_content_slide(prs, 'Thank You', [
        'MailMiner blends AI and solid engineering to tame your email-driven Issue Log.',
        'Try the Streamlit tester UI or launch the runner to see it live.',
        'Questions? Let\'s dive deeper into prompts, thresholds, or Excel automation.'
    ])

    # Bottom navigation buttons on most slides
    nav_targets = {
        'Home': 'title',
        'Pipeline': 'flow',
        'AI Focus': 'llm'
    }
    for key in [
        'problem','overview','flow','flowchart','llm','soft_hints','oci','excel','logging','movement',
        'qa_extraction','qa_duplicate','config','streamlit','setup','next_steps','impact','faq','thanks']:
        slide = slides[key]
        x = Inches(0.3)
        y = Inches(6.7)
        w = Inches(1.6)
        h = Inches(0.6)
        offset = 0
        for label, target in nav_targets.items():
            shape, run = add_button(slide, label, x + Inches(offset), y, w, h, fill_rgb=GREY)
            pending_links.append((run, target))
            offset += 1.8

    # Wire up internal links now that all slides exist
    for run, target_key in pending_links:
        target_slide = slides.get(target_key)
        if target_slide is not None:
            try:
                run.hyperlink.target_slide = target_slide
            except Exception:
                pass

    prs.save(str(output_path))


if __name__ == '__main__':
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else Path('MailMiner_Demo.pptx')
    build_presentation(out)
