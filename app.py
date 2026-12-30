import hmac
import io
import json
import re
from urllib.parse import quote_plus

import streamlit as st
from google import genai
from google.genai import types
from PIL import Image, ImageEnhance
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

# ---------------- Document Style & AI Settings ----------------

FONT_NAME = "Times New Roman"
PRIMARY_HEX = "1B5E3F"     # IUBAT-inspired deep academic green
ACCENT_HEX = "1E5D63"      # Subtle slate-teal accent
GOLD_HEX = "C98A2B"        # Restrained warm gold hairline
LIGHT_BG_HEX = "EFF5F1"    # Soft sage tint for table label cells
BORDER_HEX = "C9DAD0"
MUTED_HEX = "4B5B53"

PRIMARY_RGB = RGBColor(0x1B, 0x5E, 0x3F)
TEXT_RGB = RGBColor(0x1C, 0x2B, 0x24)
MUTED_RGB = RGBColor(0x4B, 0x5B, 0x53)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)
WARN_RGB = RGBColor(0x99, 0x1B, 0x1B)

CONTENT_WIDTH_IN = 6.87  # A4 (8.27 in) - 0.7 in left - 0.7 in right

MODELS_TO_TRY = [
    "gemini-3.5-flash-lite",
    "gemini-3.8-flash",
    "gemini-3.6-flash",
    "gemini-helium",
]

RETRYABLE_ERROR_CODES = (
    "503",
    "500",
    "429",
    "404",
    "NOT_FOUND",
    "UNAVAILABLE",
    "INTERNAL",
    "RESOURCE_EXHAUSTED",
)

AUTH_ERROR_CODES = (
    "401",
    "UNAUTHENTICATED",
    "API_KEY_INVALID",
)

HEADER_MODES = {
    "Full-Width Letterhead Banner (১টি চওড়া প্যাড ছবি — সেরা)": "banner",
    "Classic Official Pad (বামে-ডানে ২টি লোগো + মাঝে নাম)": "classic",
    "Centered Academic Header (সর্বোচ্চ ৩টি লোগো + নিচে নাম)": "centered",
}

CATEGORY_CONFIG = {
    "Title Sponsor — Civil & Construction (Navana, Concord, GPH, Anwar, bti ইত্যাদি)": {
        "slug": "Title_Civil",
        "role_hint": "Title Sponsor / Powered By Partner",
        "guidance": (
            "TARGET EXCLUSIVELY major civil engineering, construction, steel, cement, paint, building-material, "
            "and real estate companies operating in Bangladesh that actively run marketing or sponsor university "
            "events, engineering competitions, seminars, or student programs. "
            "Prioritize these user-specified brands FIRST across 1st Priority and 2nd Priority: "
            "Navana (Navana Real Estate / Navana Group), Concord (Concord Real Estate / Concord Group), "
            "GPH Ispat, Anwar Ispat, and bti (Building Technology & Ideas). "
            "Fill the remaining slots with other leading active Bangladesh construction/real-estate/building-material "
            "companies such as BSRM, AKS (Abul Khair Steel), KSRM, Shah Cement, Fresh Cement (MGI), Crown Cement, "
            "Premier Cement, Seven Rings Cement, LafargeHolcim Bangladesh, Bashundhara Cement, Berger Paints Bangladesh, "
            "Asian Paints Bangladesh, Sheltech, Shanta Holdings, Assure Group, or RFL Building Materials. "
            "Use 'Title Sponsor' or 'Powered By Partner' style naming. Focus requirements and deliverables on "
            "title naming rights, main stage/backdrop branding, banners, booth/talent visibility to future civil "
            "engineers and alumni, chief guest/speaker mention, and post-event media reach—never small freebie asks."
        ),
    },
    "Title Sponsor — অন্যান্য ডিপার্টমেন্ট/ইভেন্ট (নাম অনুযায়ী)": {
        "slug": "Title_General",
        "role_hint": "Title Sponsor / Powered By Partner",
        "guidance": (
            "Select major companies in Bangladesh that actively sponsor university programs matching the Event Name, "
            "Department/Club, and Event Type (for example: Banks/MFS/FMCG for business or cultural events; "
            "Telecom/ISP/Software/Electronics for CSE/Tech fests; Pharma/Healthcare for health/pharmacy events; "
            "Construction/Steel/Cement for Civil events). Frame requirements and deliverables around title naming "
            "rights, stage backdrop, banners, booth presence, and youth/campus brand reach."
        ),
    },
    "Noodles / Instant Food (Maggi, Mr. Noodles, Cocola ইত্যাদি)": {
        "slug": "Noodles",
        "role_hint": "Official Food / Instant Meal Partner",
        "guidance": (
            "Target popular noodles and instant food brands in Bangladesh suitable for campus sampling, live cooking "
            "stalls, breakfast/snack packs, or gift hampers. Consider Maggi (Nestlé Bangladesh), Mr. Noodles "
            "(PRAN-RFL Group), Cocola Noodles, and other well-known instant noodle brands operating in Bangladesh "
            "(e.g., Eggy, Doodles, Chopstick, Mama—write 'Verify parent company' if unsure of current ownership). "
            "Emphasize live tasting/sampling booth, student pack distribution, and brand visibility."
        ),
    },
    "Coffee / Hot Drinks (Nescafé, চা ও কফি)": {
        "slug": "Coffee_HotDrinks",
        "role_hint": "Official Coffee / Refreshment Partner",
        "guidance": (
            "Target popular coffee and hot-beverage brands in Bangladesh for morning sampling booths, cup branding, "
            "coffee corners, or gift sachets at seminars, fests, cultural galas, and picnics. Consider Nescafé "
            "(Nestlé Bangladesh), AMA Coffee, Ispahani Mirzapore Tea, Finlay Tea, Taaza, Seylon Tea, or other active "
            "coffee/tea brands in Bangladesh (write 'Verify parent company' if unsure). Emphasize branded cups, "
            "live coffee/tea booth, and student engagement."
        ),
    },
    "Beverage / Hydration (পানি ও ড্রিংকস)": {
        "slug": "Beverage",
        "role_hint": "Official Hydration / Beverage Partner",
        "guidance": (
            "Target active bottled water, soft drink, and packaged beverage brands in Bangladesh such as Mum, Fresh, "
            "Spa, Aquafina, Kinley, PRAN Drinking Water, Coca-Cola, Sprite, Pepsi, 7UP, Mojo, Clemon, Frutika, "
            "or RC Cola (verify parent company if unsure). Focus on bottle/can supply, cooling/serving point branding, "
            "and direct distribution to participants."
        ),
    },
    "T-Shirt / Apparel (টি-শার্ট ও জার্সি)": {
        "slug": "TShirt_Apparel",
        "role_hint": "Official Apparel / Merchandise Partner",
        "guidance": (
            "Target apparel, lifestyle, and sportswear brands active with youth in Bangladesh such as Fabrilife, "
            "Yellow, Sailor, Ecstasy, Twelve Clothing, Artisan, Sara Lifestyle, Apex, Lotto, Bata, or "
            "Richman/Infinity (verify parent company if unsure). Focus on co-branded event t-shirts/jerseys, "
            "logo placement on sleeves/chest, group photos, and youth reach."
        ),
    },
    "Snacks / Refreshment (সকালের নাস্তা ও স্ন্যাকস)": {
        "slug": "Snacks",
        "role_hint": "Official Snacks / Refreshment Partner",
        "guidance": (
            "Target biscuit, chips, bakery, and packaged snack brands in Bangladesh such as Olympic Industries "
            "(Energy Plus, Tip, Foodie), PRAN (All Time, Potata, Bisk Club), Bombay Sweets, IFAD, Dekko, Danish, "
            "Tasty Treat, Well Food, Cooper's, or Banoful (verify parent company if unsure). Focus on morning snack "
            "boxes, tasting stalls, and product sampling."
        ),
    },
    "Ice Cream / Dairy / Dessert (আইসক্রিম ও ডেইরি)": {
        "slug": "IceCream_Dairy",
        "role_hint": "Official Dessert / Dairy Partner",
        "guidance": (
            "Target ice cream and dairy brands in Bangladesh suitable for outdoor picnics, concerts, cultural galas, "
            "and sports days—such as Igloo, Polar, Savoy, Bellissimo, Aarong Dairy, PRAN Dairy, Farm Fresh, or "
            "Milk Vita (verify parent company if unsure). Focus on branded freezer/serving stall and direct sampling."
        ),
    },
    "Energy / Electrolyte / Sports Drink (স্পোর্টস ও এনার্জি)": {
        "slug": "Energy_Sports",
        "role_hint": "Official Energy / Hydration Partner",
        "guidance": (
            "Target electrolyte, glucose, and energy drink brands in Bangladesh well suited for tournaments, rallies, "
            "and outdoor picnics—such as SMC Plus / Orsaline, Speed, Mountain Dew, Tang, Glucon-D, or Drinko "
            "(verify parent company if unsure). Focus on hydration zones, banners, and player/participant sampling."
        ),
    },
    "Telecom / MFS / Banking (টেলিকম, ব্যাংক ও বিকাশ/নগদ)": {
        "slug": "Telecom_MFS_Bank",
        "role_hint": "Official Digital / Payment / Telecom Partner",
        "guidance": (
            "Target major telecom operators, mobile financial services, and youth-focused banks in Bangladesh such as "
            "bKash, Nagad, Rocket (DBBL), Upay, Grameenphone, Robi/Airtel, Banglalink, BRAC Bank, City Bank, EBL, "
            "Dutch-Bangla Bank, Prime Bank, or Mutual Trust Bank. Focus on campus activation booths, digital registration/payment "
            "branding, youth account/app sign-ups, and logo visibility."
        ),
    },
    "Tech / ISP / Electronics (টেক, আইএসপি ও ইলেকট্রনিক্স)": {
        "slug": "Tech_ISP",
        "role_hint": "Official Tech / Connectivity Partner",
        "guidance": (
            "Target electronics, computer retail, smartphone, and broadband ISP brands active in campus youth events in "
            "Bangladesh such as Walton, Ryans Computers, Star Tech, UCC, Amber IT, Link3, Carnival Internet, Dot Internet, "
            "Xiaomi, Realme, OPPO, vivo, or Samsung Bangladesh (verify parent company if unsure). Focus on gadget prizes, "
            "Wi-Fi/connectivity zone branding, demo booths, and tech-student outreach."
        ),
    },
    "Food Delivery / Restaurant / Cafe (রেস্টুরেন্ট ও ডেলিভারি)": {
        "slug": "Food_Delivery",
        "role_hint": "Official Food / Dining Partner",
        "guidance": (
            "Target food-delivery apps, QSR chains, and youth-popular cafes in Bangladesh such as Foodpanda, Pathao Food, "
            "Domino's Pizza, KFC, Pizza Hut, Chillox, Takeout, Crimson Cup, or North End Coffee Roasters "
            "(verify parent company if unsure). Focus on discount vouchers, coupon cards, food stalls, or meal catering."
        ),
    },
    "Stationery / Education / Career (স্টেশনারি, বই ও ক্যারিয়ার)": {
        "slug": "Stationery_Career",
        "role_hint": "Official Stationery / Learning / Career Partner",
        "guidance": (
            "Target stationery, edtech, career, and study-abroad organizations in Bangladesh such as Matador, Good Luck "
            "(RFL), Fresh Paper, Bdjobs, 10 Minute School, Shikho, Ostad, or reputable education consultancies "
            "(verify parent company if unsure). Focus on event kits (pads, pens, folders), workshop sessions, "
            "CV/career booths, and student registrations."
        ),
    },
    "Auto / Ride-Sharing / Logistics (রাইড, বাইক ও লজিস্টিকস)": {
        "slug": "Auto_Logistics",
        "role_hint": "Official Mobility / Logistics Partner",
        "guidance": (
            "Target ride-sharing, motorcycle/automobile, and logistics companies active in youth events in Bangladesh "
            "such as Pathao, Uber, Yamaha, Honda, TVS, Hero, Bajaj, Steadfast, RedX, or Paperfly "
            "(verify parent company if unsure). Focus on campus test-ride/promo zones, student ride vouchers, "
            "event transport/logistics branding, and banners."
        ),
    },
    "Media / Photography / Printing Partner (মিডিয়া ও প্রিন্টিং)": {
        "slug": "Media_Printing",
        "role_hint": "Official Media / Print Partner",
        "guidance": (
            "Target established newspapers, TV/digital news portals, youth platforms, and print/branding houses "
            "in Bangladesh such as The Daily Star, Prothom Alo, The Business Standard, Jamuna TV, Somoy TV, "
            "Independent TV, or established Dhaka print/branding studios (verify current active contact details). "
            "Focus on event coverage, press releases, logo credit, and print/banner co-branding."
        ),
    },
    "অন্যান্য (ইভেন্টের নাম ও বিবরণ অনুযায়ী AI সাজেস্ট করবে)": {
        "slug": "Custom",
        "role_hint": "Official Event Partner",
        "guidance": (
            "Analyze the Event Name, Department/Club, Event Type, and Specific Demand to select real, active "
            "companies in Bangladesh with the strongest natural marketing fit for this exact campus event."
        ),
    },
}

EVENT_TYPES = [
    "General Campus Event",
    "University Picnic / Annual Tour",
    "Engineering / Tech Fest / Competition",
    "Seminar / Conference / Workshop",
    "Cultural Gala / Concert / Farewell",
    "Sports Tournament",
    "Job Fair / Career Summit",
]

SPONSOR_SCHEMA = {
    "type": "object",
    "properties": {
        "sponsorship_title": {"type": "string"},
        "executive_summary": {"type": "string"},
        "requirements": {"type": "array", "items": {"type": "string"}},
        "deliverables": {"type": "array", "items": {"type": "string"}},
        "companies": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "priority": {"type": "string"},
                    "brand_name": {"type": "string"},
                    "parent_company": {"type": "string"},
                    "fit_reason_bn": {"type": "string"},
                    "google_query": {"type": "string"},
                    "linkedin_query": {"type": "string"},
                    "email_subject": {"type": "string"},
                    "email_body": {"type": "string"},
                },
                "required": [
                    "priority",
                    "brand_name",
                    "parent_company",
                    "fit_reason_bn",
                    "google_query",
                    "linkedin_query",
                    "email_subject",
                    "email_body",
                ],
            },
        },
        "call_script_bn": {"type": "string"},
    },
    "required": [
        "sponsorship_title",
        "executive_summary",
        "requirements",
        "deliverables",
        "companies",
        "call_script_bn",
    ],
}

SYSTEM_INSTRUCTION = """You write practical sponsorship proposals and outreach emails for university events in Bangladesh.

STRICT WRITING RULES (follow every rule):
1. Level: Clear B2-level English. Short, direct sentences with common words. A real university faculty member or student organizer should sound natural reading it out loud.
2. Zero exaggeration and zero AI-style polish: Do not inflate small facts, do not flatter the company with empty praise, and do not add dramatic claims. Every sentence and every word must earn its place.
3. Banned words and phrases: "I hope this email finds you well", "flagship", "groundbreaking", "unparalleled", "vibrant", "high-energy", "fantastic", "incredible", "amazing", "exciting", "thrilling", "seamlessly", "leverage", "synergy", "elevate", "unlock", "dynamic", "unique opportunity", "thriving", "massive", "immense", "esteemed", "prestigious", "delve", "testament", "paramount", "vital", "crucial", "pivotal", "landscape", "foster", "empower", "game-changer", "reaching out to explore".
4. Facts and tentative numbers: If the breakdown marks any group (such as Alumni) as not finalized, state it carefully (for example: "including invited alumni who work in the industry") rather than promising a fixed count.
5. Honesty about companies: List the exact number of real, well-known brands operating in Bangladesh requested in the prompt, grouped across "1st Priority", "2nd Priority", and "3rd Priority". Follow the category targeting instructions strictly. Never invent emails or phone numbers. If you are not sure of a brand's current parent company, write "Verify parent company" instead of guessing or mixing two unrelated groups.
6. Format of email_body: Plain English text only. No markdown asterisks, no brackets like [Your Name], no "Best regards" or signature at the end (the app adds the signature). Start with "Dear [Brand] Marketing Team," and keep each email short (about 110 to 145 words) and specific to that brand and category.
7. Bengali text ("fit_reason_bn" and "call_script_bn"): Plain, polite, natural Bengali. Avoid exaggerated words (no "দারুণ", "অবিশ্বাস্য", "চমৎকার সুযোগ").
8. Output format: Return strictly valid JSON only matching the requested schema, with no extra text or markdown fences."""


# ---------------- UI Styling ----------------

def inject_custom_css():
    st.markdown(
        """
        <style>
        .block-container {
            max-width: 1080px;
            padding-top: 1.4rem;
            padding-bottom: 2.5rem;
        }
        [data-testid="stSidebar"] {
            border-right: 1px solid #CFE0D6;
        }
        .hero-banner {
            background: linear-gradient(125deg, #145336 0%, #1B6B46 58%, #1E5D63 100%);
            color: #FFFFFF;
            padding: 1.35rem 1.75rem;
            border-radius: 14px;
            border-bottom: 4px solid #C98A2B;
            box-shadow: 0 6px 20px rgba(20, 83, 54, 0.12);
            margin-bottom: 1.25rem;
        }
        .hero-eyebrow {
            font-size: 0.78rem;
            font-weight: 600;
            letter-spacing: 0.08em;
            text-transform: uppercase;
            color: #D9EDE2;
            margin: 0 0 0.3rem 0;
        }
        .hero-title {
            font-size: 1.75rem;
            font-weight: 700;
            line-height: 1.22;
            color: #FFFFFF;
            margin: 0 0 0.4rem 0;
        }
        .hero-sub {
            font-size: 0.96rem;
            color: #EAF5EE;
            margin: 0 0 0.85rem 0;
            line-height: 1.45;
        }
        .hero-tags {
            display: flex;
            flex-wrap: wrap;
            gap: 0.45rem;
        }
        .hero-tag {
            background: rgba(255, 255, 255, 0.14);
            border: 1px solid rgba(255, 255, 255, 0.25);
            color: #FFFFFF;
            font-size: 0.78rem;
            font-weight: 500;
            padding: 0.2rem 0.65rem;
            border-radius: 999px;
        }
        .login-shell {
            max-width: 520px;
            margin: 1.8rem auto 0.6rem auto;
        }
        [data-testid="stForm"] {
            background: #FFFFFF;
            border: 1px solid #CFE0D6;
            border-top: 4px solid #1B6B46;
            border-radius: 14px;
            padding: 1.35rem 1.5rem 1.45rem 1.5rem;
            box-shadow: 0 4px 16px rgba(20, 83, 54, 0.06);
        }
        .section-heading {
            display: flex;
            align-items: center;
            gap: 0.55rem;
            font-size: 1.05rem;
            font-weight: 700;
            color: #145336;
            border-bottom: 1.5px solid #DCE8E1;
            padding-bottom: 0.35rem;
            margin: 0.45rem 0 0.7rem 0;
        }
        .section-badge {
            display: inline-flex;
            align-items: center;
            justify-content: center;
            width: 1.45rem;
            height: 1.45rem;
            border-radius: 6px;
            background: #1B6B46;
            color: #FFFFFF;
            font-size: 0.82rem;
            font-weight: 700;
        }
        .section-badge.teal {
            background: #1E5D63;
        }
        .section-badge.gold {
            background: #B57A22;
        }
        .summary-card {
            background: #FFFFFF;
            border: 1px solid #CFE0D6;
            border-left: 4px solid #1B6B46;
            border-radius: 10px;
            padding: 0.7rem 0.95rem;
            margin-bottom: 0.65rem;
        }
        .summary-card.teal {
            border-left-color: #1E5D63;
        }
        .summary-card.gold {
            border-left-color: #C98A2B;
        }
        .summary-label {
            font-size: 0.78rem;
            color: #4B5B53;
            margin: 0 0 0.15rem 0;
        }
        .summary-value {
            font-size: 1.02rem;
            font-weight: 700;
            color: #145336;
            margin: 0;
        }
        .sidebar-note {
            background: #FFFFFF;
            border: 1px solid #CFE0D6;
            border-left: 3px solid #1E5D63;
            border-radius: 8px;
            padding: 0.55rem 0.75rem;
            font-size: 0.82rem;
            color: #2B3B33;
            margin-bottom: 0.6rem;
        }
        [data-testid="stFormSubmitButton"] button {
            background: #1B6B46;
            color: #FFFFFF;
            border: none;
            border-radius: 8px;
            font-weight: 600;
            padding: 0.6rem 1rem;
        }
        [data-testid="stFormSubmitButton"] button:hover {
            background: #145336;
            color: #FFFFFF;
        }
        [data-testid="stDownloadButton"] button[kind="primary"] {
            background: #1B6B46;
            color: #FFFFFF;
            border: none;
            border-radius: 8px;
            font-weight: 600;
        }
        [data-testid="stDownloadButton"] button[kind="primary"]:hover {
            background: #145336;
        }
        [data-testid="stDownloadButton"] button[kind="secondary"] {
            background: #1E5D63;
            color: #FFFFFF;
            border: none;
            border-radius: 8px;
            font-weight: 600;
        }
        [data-testid="stDownloadButton"] button[kind="secondary"]:hover {
            background: #17494E;
            color: #FFFFFF;
        }
        [data-testid="stExpander"] {
            background: #FFFFFF;
            border: 1px solid #CFE0D6;
            border-radius: 10px;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def render_hero_banner():
    st.markdown(
        """
        <div class="hero-banner">
          <p class="hero-eyebrow">University Event Outreach Suite</p>
          <h1 class="hero-title">Campus Event Sponsorship Agent</h1>
          <p class="hero-sub">যেকোনো ডিপার্টমেন্ট, ক্লাব বা অফিসের জন্য স্পন্সর তালিকা, আলাদা ইমেইল, ১-ক্লিক কন্টাক্ট লিংক ও অফিসিয়াল প্যাড-স্টাইলের ২টি Word ফাইল (.docx)।</p>
          <div class="hero-tags">
            <span class="hero-tag">Title Sponsor & 15+ Categories</span>
            <span class="hero-tag">Official Letterhead Templates</span>
            <span class="hero-tag">B2 Natural English</span>
            <span class="hero-tag">Auto-Trimmed Logos</span>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_section_heading(badge_num, title, tone="green"):
    cls = f"section-badge {tone}" if tone != "green" else "section-badge"
    st.markdown(
        f'<div class="section-heading"><span class="{cls}">{badge_num}</span><span>{title}</span></div>',
        unsafe_allow_html=True,
    )


# ---------------- Secrets & Auth Helpers ----------------

def get_secret(key, default=""):
    try:
        val = st.secrets.get(key, default)
        return str(val).strip() if val is not None else default
    except Exception:
        return default


def require_password():
    app_password = get_secret("APP_PASSWORD")
    if not app_password:
        return False
    if st.session_state.get("authenticated", False):
        return True

    st.markdown('<div class="login-shell">', unsafe_allow_html=True)
    render_hero_banner()
    with st.form("login_form"):
        st.markdown("**অ্যাপটি ব্যবহার করতে পাসওয়ার্ড দিন**")
        entered_password = st.text_input("পাসওয়ার্ড", type="password", label_visibility="collapsed", placeholder="Password লিখুন...")
        login_btn = st.form_submit_button("প্রবেশ করুন", use_container_width=True)
    st.markdown("</div>", unsafe_allow_html=True)

    if login_btn:
        if hmac.compare_digest(
            entered_password.encode("utf-8"),
            app_password.encode("utf-8"),
        ):
            st.session_state["authenticated"] = True
            st.rerun()
        else:
            st.error("পাসওয়ার্ড সঠিক নয়। আবার চেষ্টা করুন।")
    st.stop()


# ---------------- Image & Word Formatting Helpers ----------------

def composite_on_white(img):
    if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
        rgba = img.convert("RGBA")
        bg = Image.new("RGB", rgba.size, (255, 255, 255))
        bg.paste(rgba, mask=rgba.split()[3])
        return bg
    return img.convert("RGB")


def trim_image_whitespace(img, threshold=244, pad_px=8):
    bg = composite_on_white(img)
    gray = bg.convert("L")
    mask = gray.point(lambda p: 255 if p < threshold else 0)
    bbox = mask.getbbox()
    if bbox:
        x0 = max(0, bbox[0] - pad_px)
        y0 = max(0, bbox[1] - pad_px)
        x1 = min(bg.width, bbox[2] + pad_px)
        y1 = min(bg.height, bbox[3] + pad_px)
        return bg.crop((x0, y0, x1, y1))
    return bg


def prepare_image_bytes(raw_bytes, max_w_in, max_h_in, auto_trim=True, pad_px=8, boost_contrast=False):
    try:
        img = Image.open(io.BytesIO(raw_bytes))
        img = trim_image_whitespace(img, pad_px=pad_px) if auto_trim else composite_on_white(img)
        if boost_contrast:
            img = ImageEnhance.Contrast(img).enhance(1.20)
            img = ImageEnhance.Color(img).enhance(1.25)
    except Exception as err:
        raise ValueError("আপলোড করা লোগো বা হেডার ব্যানার ফাইলটি পড়া যায়নি। অনুগ্রহ করে পরিষ্কার PNG বা JPG ফাইল দিন।") from err

    w_px, h_px = img.size
    scale = min(max_w_in / max(w_px, 1), max_h_in / max(h_px, 1))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf, w_px * scale, h_px * scale


def set_rfonts(rPr, font_name=FONT_NAME, set_cs=True):
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)
    if set_cs:
        rFonts.set(qn("w:cs"), font_name)


def set_run_size_xml(rPr, size_pt):
    val = str(int(size_pt * 2))
    for tag in ("w:sz", "w:szCs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set(qn("w:val"), val)


def style_run(run, size_pt=12, bold=False, italic=False, color=TEXT_RGB, set_cs=True):
    run.font.name = FONT_NAME
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    if color is not None:
        run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    set_rfonts(rPr, FONT_NAME, set_cs=set_cs)
    set_run_size_xml(rPr, size_pt)
    return run


def configure_normal_style(doc):
    normal = doc.styles["Normal"]
    normal.font.name = FONT_NAME
    normal.font.size = Pt(12)
    normal.font.color.rgb = TEXT_RGB
    rPr = normal.element.get_or_add_rPr()
    set_rfonts(rPr, FONT_NAME, set_cs=True)
    set_run_size_xml(rPr, 12)


def set_table_col_widths(table, widths_in):
    table.autofit = False
    tblPr = table._tbl.tblPr

    total_dxa = int(round(sum(widths_in) * 1440))
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(total_dxa))
    tblW.set(qn("w:type"), "dxa")

    tblLayout = tblPr.find(qn("w:tblLayout"))
    if tblLayout is None:
        tblLayout = OxmlElement("w:tblLayout")
        tblPr.append(tblLayout)
    tblLayout.set(qn("w:type"), "fixed")

    tblGrid = table._tbl.tblGrid
    if tblGrid is not None:
        for child in list(tblGrid):
            tblGrid.remove(child)
        for w in widths_in:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(int(round(w * 1440))))
            tblGrid.append(gc)

    for row in table.rows:
        for idx, w in enumerate(widths_in):
            cell = row.cells[idx]
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.append(tcW)
            tcW.set(qn("w:w"), str(int(round(w * 1440))))
            tcW.set(qn("w:type"), "dxa")


def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    old = tcPr.find(qn("w:shd"))
    if old is not None:
        tcPr.remove(old)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)


def set_table_borders(table, color=BORDER_HEX, sz="4"):
    tblPr = table._tbl.tblPr
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)


def add_paragraph_borders(paragraph, sides=("bottom",), color=PRIMARY_HEX, sz="8", space="3", val="single"):
    pPr = paragraph._p.get_or_add_pPr()
    old = pPr.find(qn("w:pBdr"))
    if old is not None:
        pPr.remove(old)
    ordered = [s for s in ("top", "left", "bottom", "right") if s in sides]
    inner = "".join(
        f'<w:{s} w:val="{val}" w:sz="{sz}" w:space="{space}" w:color="{color}"/>'
        for s in ordered
    )
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}>{inner}</w:pBdr>')
    pPr.append(pBdr)


def add_paragraph_border(paragraph, side="bottom", color=PRIMARY_HEX, sz="8", space="4", val="single"):
    add_paragraph_borders(paragraph, sides=(side,), color=color, sz=sz, space=space, val=val)


def set_cell_padding(cell, top=65, bottom=65, left=105, right=105):
    tcPr = cell._tc.get_or_add_tcPr()
    old = tcPr.find(qn("w:tcMar"))
    if old is not None:
        tcPr.remove(old)
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        '</w:tcMar>'
    )
    tcPr.append(tcMar)


def add_hyperlink(paragraph, text, url, color_hex=PRIMARY_HEX, size_pt=12):
    part = paragraph.part
    r_id = part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    set_rfonts(rPr, FONT_NAME, set_cs=True)
    set_run_size_xml(rPr, size_pt)

    c = OxmlElement("w:color")
    c.set(qn("w:val"), color_hex)
    rPr.append(c)

    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)

    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def build_signature_block(contact_name, contact_role, organizer, contact_phone, contact_email):
    lines = ["Best regards,", ""]
    if contact_name:
        lines.append(contact_name)
    if contact_role:
        lines.append(contact_role)
    if organizer:
        lines.append(organizer)
    if contact_phone:
        lines.append(f"Phone: {contact_phone}")
    if contact_email:
        lines.append(f"Email: {contact_email}")
    return "\n".join(lines)


def clean_plain_text(text):
    if text is None:
        return ""
    return str(text).replace("**", "").replace("__", "").strip()


# ---------------- Word Header Template Builders ----------------

def apply_proposal_header(section, info, header_cfg):
    header = section.header
    hp_first = header.paragraphs[0]
    hp_first.paragraph_format.space_before = Pt(0)
    hp_first.paragraph_format.space_after = Pt(0)

    mode = header_cfg["mode"]
    auto_trim = header_cfg["auto_trim"]
    boost = header_cfg["boost_contrast"]
    show_divider = header_cfg["show_divider"]
    banner_bytes = header_cfg.get("banner_bytes")
    logos = header_cfg.get("logos") or []
    h_title = (header_cfg.get("title") or info["organizer"]).strip()
    h_subtitle = (header_cfg.get("subtitle") or "").strip()

    section.header_distance = Inches(0.20)
    section.bottom_margin = Inches(0.62)
    section.footer_distance = Inches(0.22)

    # Mode 1: Full-Width Letterhead Banner
    if mode == "banner" and banner_bytes:
        buf, w_in, h_in = prepare_image_bytes(
            banner_bytes,
            max_w_in=CONTENT_WIDTH_IN,
            max_h_in=1.20,
            auto_trim=auto_trim,
            pad_px=6,
            boost_contrast=boost,
        )
        hp_first.alignment = WD_ALIGN_PARAGRAPH.CENTER
        hp_first.paragraph_format.space_after = Pt(2)
        hp_first.add_run().add_picture(buf, width=Inches(w_in), height=Inches(h_in))
        if show_divider:
            hp_rule = header.add_paragraph()
            hp_rule.paragraph_format.space_before = Pt(0)
            hp_rule.paragraph_format.space_after = Pt(0)
            style_run(hp_rule.add_run(""), size_pt=2)
            add_paragraph_border(hp_rule, "bottom", PRIMARY_HEX, sz="6", space="2")
            extra = 0.08
        else:
            extra = 0.0
        section.top_margin = Inches(max(0.95, 0.20 + h_in + 0.24 + extra))
        return

    # Mode 2: Classic Left-Right Official Pad
    if mode == "classic" or (mode == "banner" and not banner_bytes):
        left_logo = logos[0] if len(logos) >= 1 else None
        right_logo = logos[1] if len(logos) >= 2 else None
        max_logo_h = 0.0

        ht = header.add_table(rows=1, cols=3, width=Inches(CONTENT_WIDTH_IN))
        ht.alignment = WD_TABLE_ALIGNMENT.CENTER
        remove_table_borders(ht)
        set_table_col_widths(ht, [0.95, 4.97, 0.95])

        c_left, c_mid, c_right = ht.cell(0, 0), ht.cell(0, 1), ht.cell(0, 2)
        for cc in (c_left, c_mid, c_right):
            cc.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_padding(cc, top=0, bottom=25, left=0, right=0)

        if left_logo:
            buf, w_in, h_in = prepare_image_bytes(
                left_logo, max_w_in=0.88, max_h_in=0.72, auto_trim=auto_trim, pad_px=4, boost_contrast=boost
            )
            max_logo_h = max(max_logo_h, h_in)
            pl = c_left.paragraphs[0]
            pl.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pl.paragraph_format.space_after = Pt(0)
            pl.add_run().add_picture(buf, width=Inches(w_in), height=Inches(h_in))

        pm = c_mid.paragraphs[0]
        pm.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pm.paragraph_format.space_before = Pt(0)
        pm.paragraph_format.space_after = Pt(3 if h_subtitle else 0)
        pm.paragraph_format.line_spacing = 1.08
        title_pt = 11.5 if len(h_title) > 52 else 12.5
        style_run(pm.add_run(h_title), size_pt=title_pt, bold=True, color=PRIMARY_RGB)

        if h_subtitle:
            ps = c_mid.add_paragraph()
            ps.alignment = WD_ALIGN_PARAGRAPH.CENTER
            ps.paragraph_format.space_before = Pt(2)
            ps.paragraph_format.space_after = Pt(0)
            ps.paragraph_format.left_indent = Inches(0.35)
            ps.paragraph_format.right_indent = Inches(0.35)
            style_run(ps.add_run(h_subtitle), size_pt=9.5, italic=True, color=PRIMARY_RGB)
            add_paragraph_borders(ps, sides=("top", "bottom"), color=PRIMARY_HEX, sz="4", space="2")

        if right_logo:
            buf, w_in, h_in = prepare_image_bytes(
                right_logo, max_w_in=0.88, max_h_in=0.72, auto_trim=auto_trim, pad_px=4, boost_contrast=boost
            )
            max_logo_h = max(max_logo_h, h_in)
            pr = c_right.paragraphs[0]
            pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            pr.paragraph_format.space_after = Pt(0)
            pr.add_run().add_picture(buf, width=Inches(w_in), height=Inches(h_in))

        if show_divider:
            hp_rule = header.add_paragraph()
            hp_rule.paragraph_format.space_before = Pt(1)
            hp_rule.paragraph_format.space_after = Pt(0)
            style_run(hp_rule.add_run(""), size_pt=2)
            add_paragraph_border(hp_rule, "bottom", PRIMARY_HEX, sz="6", space="2", val="double")

        est_h = max(max_logo_h, 0.58 if h_subtitle else 0.42)
        section.top_margin = Inches(max(1.05, 0.20 + est_h + 0.34))
        return

    # Mode 3: Centered Academic Header (up to 3 logos)
    max_logo_h = 0.0
    if logos:
        lt = header.add_table(rows=1, cols=len(logos), width=Inches(CONTENT_WIDTH_IN))
        lt.alignment = WD_TABLE_ALIGNMENT.CENTER
        remove_table_borders(lt)
        widths = [CONTENT_WIDTH_IN / len(logos)] * len(logos)
        set_table_col_widths(lt, widths)
        for idx, raw_bytes in enumerate(logos):
            cell = lt.cell(0, idx)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_padding(cell, top=0, bottom=25, left=0, right=0)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            if len(logos) == 1:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            elif idx == 0:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            elif idx == len(logos) - 1:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            buf, w_in, h_in = prepare_image_bytes(
                raw_bytes, max_w_in=1.85, max_h_in=0.65, auto_trim=auto_trim, pad_px=4, boost_contrast=boost
            )
            max_logo_h = max(max_logo_h, h_in)
            p.add_run().add_picture(buf, width=Inches(w_in), height=Inches(h_in))

    hp_org = header.add_paragraph()
    hp_org.alignment = WD_ALIGN_PARAGRAPH.CENTER
    hp_org.paragraph_format.space_before = Pt(2)
    hp_org.paragraph_format.space_after = Pt(1 if h_subtitle else 0)
    style_run(hp_org.add_run(h_title), size_pt=11.5, bold=True, color=PRIMARY_RGB)

    if h_subtitle:
        hp_sub = header.add_paragraph()
        hp_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        hp_sub.paragraph_format.space_before = Pt(0)
        hp_sub.paragraph_format.space_after = Pt(0)
        style_run(hp_sub.add_run(h_subtitle), size_pt=9.5, italic=True, color=MUTED_RGB)
        if show_divider:
            add_paragraph_border(hp_sub, "bottom", PRIMARY_HEX, sz="8", space="3")
    elif show_divider:
        add_paragraph_border(hp_org, "bottom", PRIMARY_HEX, sz="8", space="3")

    est_h = max_logo_h + (0.48 if h_subtitle else 0.28)
    section.top_margin = Inches(max(0.95, 0.20 + est_h + 0.26))


# ---------------- AI Response Helpers ----------------

def parse_json_response(raw_text):
    if not raw_text or not raw_text.strip():
        raise ValueError("AI থেকে কোনো টেক্সট পাওয়া যায়নি। আবার চেষ্টা করুন।")
    cleaned = raw_text.strip()
    if cleaned.startswith("```"):
        cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned)
        cleaned = re.sub(r"\s*```$", "", cleaned)
    start = cleaned.find("{")
    end = cleaned.rfind("}")
    if start != -1 and end != -1 and end > start:
        cleaned = cleaned[start : end + 1]
    try:
        parsed = json.loads(cleaned, strict=False)
    except json.JSONDecodeError:
        fixed = re.sub(r",\s*([}\]])", r"\1", cleaned)
        parsed = json.loads(fixed, strict=False)

    if not isinstance(parsed, dict):
        raise ValueError("AI থেকে সঠিক JSON অবজেক্ট পাওয়া যায়নি।")
    if not isinstance(parsed.get("companies"), list) or not parsed.get("companies"):
        raise ValueError("AI থেকে স্পন্সর কোম্পানির তালিকা খালি এসেছে।")
    return parsed


def generate_sponsor_data(client, prompt):
    try:
        gen_config = types.GenerateContentConfig(
            system_instruction=SYSTEM_INSTRUCTION,
            response_mime_type="application/json",
            response_json_schema=SPONSOR_SCHEMA,
        )
    except TypeError:
        gen_config = types.GenerateContentConfig(
            system_instruction=SYSTEM_INSTRUCTION,
            response_mime_type="application/json",
        )

    last_err = None
    failed_models = []
    for m_name in MODELS_TO_TRY:
        try:
            response = client.models.generate_content(
                model=m_name,
                contents=prompt,
                config=gen_config,
            )
            data = parse_json_response(response.text)
            return data, m_name
        except (json.JSONDecodeError, ValueError) as err:
            last_err = err
            failed_models.append(m_name)
            continue
        except Exception as err:
            last_err = err
            err_text = str(err)
            if any(code in err_text for code in AUTH_ERROR_CODES):
                raise
            if any(code in err_text for code in RETRYABLE_ERROR_CODES):
                failed_models.append(m_name)
                continue
            raise

    raise RuntimeError(
        f"সবগুলো মডেল ({', '.join(failed_models)}) ব্যর্থ হয়েছে। শেষ এরর: {last_err}"
    )


# ---------------- Word Document Builders ----------------

def create_proposal_docx(data, info, header_cfg):
    doc = Document()
    configure_normal_style(doc)

    section = doc.sections[0]
    section.page_width = Inches(8.27)
    section.page_height = Inches(11.69)
    section.left_margin = Inches(0.7)
    section.right_margin = Inches(0.7)

    apply_proposal_header(section, info, header_cfg)

    # Footer
    footer = section.footer
    fp = footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.paragraph_format.space_before = Pt(2)
    fp.paragraph_format.space_after = Pt(0)
    add_paragraph_border(fp, "top", BORDER_HEX, sz="6", space="3")
    footer_parts = [info["organizer"]]
    if info["contact_phone"]:
        footer_parts.append(f"Phone: {info['contact_phone']}")
    if info["contact_email"]:
        footer_parts.append(f"Email: {info['contact_email']}")
    style_run(fp.add_run("  |  ".join(footer_parts)), size_pt=9.5, color=MUTED_RGB)

    # Optional Date line
    if info.get("proposal_date"):
        p_date = doc.add_paragraph()
        p_date.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_date.paragraph_format.space_before = Pt(0)
        p_date.paragraph_format.space_after = Pt(4)
        style_run(p_date.add_run(f"Date: {info['proposal_date']}"), size_pt=10.5, color=MUTED_RGB)

    # Restrained Title Block
    p_kicker = doc.add_paragraph()
    p_kicker.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_kicker.paragraph_format.space_before = Pt(6)
    p_kicker.paragraph_format.space_after = Pt(2)
    style_run(p_kicker.add_run("SPONSORSHIP PROPOSAL"), size_pt=11, bold=True, color=PRIMARY_RGB)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(3)
    style_run(p_title.add_run(info["event_name"]), size_pt=15, bold=True, color=TEXT_RGB)

    role_title = clean_plain_text(data.get("sponsorship_title") or "Official Partner")
    p_role = doc.add_paragraph()
    p_role.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_role.paragraph_format.space_before = Pt(0)
    p_role.paragraph_format.space_after = Pt(10)
    style_run(p_role.add_run(f"Proposed Role: {role_title}"), size_pt=12, italic=True, color=MUTED_RGB)
    add_paragraph_border(p_role, "bottom", GOLD_HEX, sz="8", space="5")

    # Opening Summary (Times New Roman 12, Justified)
    summary_text = clean_plain_text(data.get("executive_summary"))
    if summary_text:
        p_sum = doc.add_paragraph()
        p_sum.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_sum.paragraph_format.space_before = Pt(4)
        p_sum.paragraph_format.space_after = Pt(10)
        p_sum.paragraph_format.line_spacing = 1.15
        style_run(p_sum.add_run(summary_text), size_pt=12, color=TEXT_RGB)

    # Section 1: Event Overview Table
    h1 = doc.add_paragraph()
    h1.paragraph_format.space_before = Pt(2)
    h1.paragraph_format.space_after = Pt(4)
    h1.paragraph_format.keep_with_next = True
    style_run(h1.add_run("1. Event Overview"), size_pt=12, bold=True, color=PRIMARY_RGB)

    audience_line = info["audience_str"]
    if info["audience_breakdown"]:
        audience_line = f"{audience_line} ({info['audience_breakdown']})"

    overview_rows = [
        ("Event Name", info["event_name"]),
        ("Organized By", info["organizer"]),
    ]
    if info["department_unit"]:
        overview_rows.append(("Department / Club", info["department_unit"]))
    if info["event_type"] and info["event_type"] != "General Campus Event":
        overview_rows.append(("Event Type", info["event_type"]))
    overview_rows.extend(
        [
            ("Date and Venue", info["location_time"] or "To be confirmed"),
            ("Estimated Attendance", f"About {info['participants']} participants"),
            ("Audience Profile", audience_line),
            ("Partnership Role", role_title),
        ]
    )

    t1 = doc.add_table(rows=len(overview_rows), cols=2)
    t1.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t1, BORDER_HEX, sz="4")
    set_table_col_widths(t1, [2.05, 4.82])
    for i, (label, val) in enumerate(overview_rows):
        c0, c1 = t1.cell(i, 0), t1.cell(i, 1)
        set_cell_shading(c0, LIGHT_BG_HEX)
        set_cell_padding(c0, top=55, bottom=55, left=100, right=90)
        set_cell_padding(c1, top=55, bottom=55, left=100, right=100)
        c0.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        c1.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p0.paragraph_format.space_after = Pt(0)
        p0.paragraph_format.line_spacing = 1.12
        style_run(p0.add_run(label), size_pt=12, bold=True, color=TEXT_RGB)

        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p1.paragraph_format.space_after = Pt(0)
        p1.paragraph_format.line_spacing = 1.12
        style_run(p1.add_run(val), size_pt=12, color=TEXT_RGB, set_cs=False)

    # Section 2: Give & Take Table
    h2 = doc.add_paragraph()
    h2.paragraph_format.space_before = Pt(12)
    h2.paragraph_format.space_after = Pt(4)
    h2.paragraph_format.keep_with_next = True
    style_run(h2.add_run("2. Partnership Scope"), size_pt=12, bold=True, color=PRIMARY_RGB)

    t2 = doc.add_table(rows=2, cols=2)
    t2.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t2, BORDER_HEX, sz="4")
    set_table_col_widths(t2, [2.82, 4.05])

    for idx, (htext, hfill) in enumerate([("What We Request", PRIMARY_HEX), ("What We Provide", ACCENT_HEX)]):
        hc = t2.cell(0, idx)
        set_cell_shading(hc, hfill)
        set_cell_padding(hc, top=65, bottom=65, left=100, right=100)
        hp = hc.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        hp.paragraph_format.space_after = Pt(0)
        style_run(hp.add_run(htext), size_pt=12, bold=True, color=WHITE_RGB)

    req_cell, del_cell = t2.cell(1, 0), t2.cell(1, 1)
    set_cell_padding(req_cell, top=75, bottom=75, left=100, right=100)
    set_cell_padding(del_cell, top=75, bottom=75, left=100, right=100)

    reqs = [clean_plain_text(x) for x in (data.get("requirements") or []) if clean_plain_text(x)]
    if not reqs:
        reqs = [info["specific_demand"] or "Sponsorship support (financial or in-kind) as agreed"]
    for j, item in enumerate(reqs):
        rp = req_cell.paragraphs[0] if j == 0 else req_cell.add_paragraph()
        rp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        rp.paragraph_format.space_after = Pt(4 if j < len(reqs) - 1 else 0)
        rp.paragraph_format.line_spacing = 1.15
        style_run(rp.add_run(f"- {item}"), size_pt=12, color=TEXT_RGB)

    dels = [clean_plain_text(x) for x in (data.get("deliverables") or []) if clean_plain_text(x)]
    for j, item in enumerate(dels):
        dp = del_cell.paragraphs[0] if j == 0 else del_cell.add_paragraph()
        dp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        dp.paragraph_format.space_after = Pt(4 if j < len(dels) - 1 else 0)
        dp.paragraph_format.line_spacing = 1.15
        style_run(dp.add_run(f"- {item}"), size_pt=12, color=TEXT_RGB)

    # Closing note (Justified, 12 pt)
    p_close = doc.add_paragraph()
    p_close.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_close.paragraph_format.space_before = Pt(12)
    p_close.paragraph_format.space_after = Pt(12)
    p_close.paragraph_format.line_spacing = 1.15
    style_run(
        p_close.add_run(
            "We are open to adjusting the details above to match your team's plans. "
            "Please let us know if a short call or meeting works for you."
        ),
        size_pt=12,
        color=TEXT_RGB,
    )

    # Contact & Optional Confirmation Block
    st_sig = doc.add_table(rows=1, cols=2)
    st_sig.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(st_sig)
    set_table_col_widths(st_sig, [3.97, 2.90])
    sc0, sc1 = st_sig.cell(0, 0), st_sig.cell(0, 1)
    set_cell_padding(sc0, top=0, bottom=0, left=0, right=80)
    set_cell_padding(sc1, top=0, bottom=0, left=80, right=0)

    p_sig_h = sc0.paragraphs[0]
    p_sig_h.paragraph_format.space_after = Pt(3)
    style_run(p_sig_h.add_run("Contact Person"), size_pt=12, bold=True, color=PRIMARY_RGB)

    p_sig = sc0.add_paragraph()
    p_sig.paragraph_format.space_after = Pt(0)
    p_sig.paragraph_format.line_spacing = 1.15
    sig_lines = []
    if info["contact_name"]:
        sig_lines.append((info["contact_name"], True))
    if info["contact_role"]:
        sig_lines.append((info["contact_role"], False))
    sig_lines.append((info["organizer"], False))
    if info["contact_phone"]:
        sig_lines.append((f"Phone: {info['contact_phone']}", False))
    if info["contact_email"]:
        sig_lines.append((f"Email: {info['contact_email']}", False))
    for k, (txt, is_b) in enumerate(sig_lines):
        suffix = "\n" if k < len(sig_lines) - 1 else ""
        style_run(p_sig.add_run(txt + suffix), size_pt=12, bold=is_b, color=TEXT_RGB)

    p_ack = sc1.paragraphs[0]
    p_ack.paragraph_format.space_after = Pt(30)
    style_run(p_ack.add_run("Partner Confirmation (Optional)"), size_pt=12, bold=True, color=MUTED_RGB)
    p_line = sc1.add_paragraph()
    p_line.paragraph_format.space_after = Pt(0)
    p_line.paragraph_format.line_spacing = 1.15
    style_run(
        p_line.add_run("___________________________\nName, Designation and Seal"),
        size_pt=11,
        color=MUTED_RGB,
    )

    out = io.BytesIO()
    doc.save(out)
    out.seek(0)
    return out.getvalue()


def create_outreach_docx(data, info):
    doc = Document()
    configure_normal_style(doc)

    section = doc.sections[0]
    section.page_width = Inches(8.27)
    section.page_height = Inches(11.69)
    section.left_margin = Inches(0.7)
    section.right_margin = Inches(0.7)
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)

    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_after = Pt(4)
    style_run(
        p_title.add_run("Internal Team File: Sponsor List, Emails and Call Script"),
        size_pt=14,
        bold=True,
        color=PRIMARY_RGB,
    )
    add_paragraph_border(p_title, "bottom", PRIMARY_HEX, sz="8", space="4")

    p_warn = doc.add_paragraph()
    p_warn.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_warn.paragraph_format.space_before = Pt(6)
    p_warn.paragraph_format.space_after = Pt(10)
    p_warn.paragraph_format.line_spacing = 1.15
    style_run(
        p_warn.add_run(
            "সতর্কতা: এই ফাইলটি শুধু আয়োজক টিমের জন্য। স্পন্সরকে শুধু আলাদা Proposal ফাইলটি পাঠাবেন। "
            "ইমেইল পাঠানোর আগে নিচের Google ও LinkedIn লিংক দিয়ে প্রতিটি ব্র্যান্ডের মূল কোম্পানি ও সঠিক মার্কেটিং ইমেইল যাচাই করে নিন।"
        ),
        size_pt=12,
        color=WARN_RGB,
        set_cs=False,
    )

    companies = [c for c in (data.get("companies") or []) if isinstance(c, dict)]
    pt_head = doc.add_paragraph()
    pt_head.paragraph_format.space_before = Pt(4)
    pt_head.paragraph_format.space_after = Pt(4)
    pt_head.paragraph_format.keep_with_next = True
    style_run(
        pt_head.add_run(f"1. Target Company List ({clean_plain_text(data.get('sponsorship_title'))})"),
        size_pt=12,
        bold=True,
        color=PRIMARY_RGB,
    )

    tbl = doc.add_table(rows=len(companies) + 1, cols=4)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl, BORDER_HEX, sz="4")
    set_table_col_widths(tbl, [0.95, 1.65, 2.62, 1.65])

    for i, htxt in enumerate(["Priority", "Brand / Company", "Reason", "Search Links"]):
        c = tbl.cell(0, i)
        set_cell_shading(c, PRIMARY_HEX)
        set_cell_padding(c, top=60, bottom=60, left=75, right=75)
        p = c.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        style_run(p.add_run(htxt), size_pt=12, bold=True, color=WHITE_RGB)

    for row_idx, comp in enumerate(companies, start=1):
        c0, c1, c2, c3 = [tbl.cell(row_idx, k) for k in range(4)]
        for cc in (c0, c1, c2, c3):
            set_cell_padding(cc, top=55, bottom=55, left=75, right=75)
            cc.vertical_alignment = WD_ALIGN_VERTICAL.TOP

        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        style_run(p0.add_run(clean_plain_text(comp.get("priority"))), size_pt=12, color=TEXT_RGB)

        brand_label = clean_plain_text(comp.get("brand_name"))
        parent_label = clean_plain_text(comp.get("parent_company"))
        p1 = c1.paragraphs[0]
        p1.paragraph_format.space_after = Pt(0)
        p1.paragraph_format.line_spacing = 1.12
        style_run(p1.add_run(brand_label), size_pt=12, bold=True, color=TEXT_RGB)
        if parent_label:
            style_run(p1.add_run(f"\n({parent_label})"), size_pt=11, color=MUTED_RGB)

        p2 = c2.paragraphs[0]
        p2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p2.paragraph_format.space_after = Pt(0)
        p2.paragraph_format.line_spacing = 1.15
        style_run(
            p2.add_run(clean_plain_text(comp.get("fit_reason_bn"))),
            size_pt=12,
            color=TEXT_RGB,
            set_cs=False,
        )

        g_query = clean_plain_text(comp.get("google_query")) or f"{brand_label} Bangladesh head office marketing email phone"
        l_query = clean_plain_text(comp.get("linkedin_query")) or f"{parent_label or brand_label} Bangladesh Marketing Manager"
        g_url = f"[https://www.google.com/search?q=](https://www.google.com/search?q=){quote_plus(g_query)}"
        l_url = f"[https://www.linkedin.com/search/results/people/?keywords=](https://www.linkedin.com/search/results/people/?keywords=){quote_plus(l_query)}"
        p_links = c3.paragraphs[0]
        p_links.paragraph_format.space_after = Pt(0)
        p_links.paragraph_format.line_spacing = 1.25
        add_hyperlink(p_links, "Google Search", g_url, color_hex=PRIMARY_HEX, size_pt=12)
        style_run(p_links.add_run("\n"), size_pt=12)
        add_hyperlink(p_links, "LinkedIn Team", l_url, color_hex=ACCENT_HEX, size_pt=12)

    # Individual Emails
    sig_text = build_signature_block(
        info["contact_name"], info["contact_role"], info["organizer"], info["contact_phone"], info["contact_email"]
    )
    doc.add_page_break()
    eh = doc.add_paragraph()
    eh.paragraph_format.space_after = Pt(6)
    eh.paragraph_format.keep_with_next = True
    style_run(
        eh.add_run("2. Individual Emails (Copy, Paste and Attach the Proposal)"),
        size_pt=13,
        bold=True,
        color=PRIMARY_RGB,
    )
    add_paragraph_border(eh, "bottom", PRIMARY_HEX, sz="8", space="3")

    for idx, comp in enumerate(companies, start=1):
        ph = doc.add_paragraph()
        ph.paragraph_format.space_before = Pt(12)
        ph.paragraph_format.space_after = Pt(3)
        ph.paragraph_format.keep_with_next = True
        add_paragraph_border(ph, "bottom", BORDER_HEX, sz="6", space="2")
        style_run(
            ph.add_run(f"Email {idx}: {clean_plain_text(comp.get('brand_name'))} ({clean_plain_text(comp.get('priority'))})"),
            size_pt=12,
            bold=True,
            color=PRIMARY_RGB,
        )

        p_meta = doc.add_paragraph()
        p_meta.paragraph_format.space_after = Pt(6)
        p_meta.paragraph_format.line_spacing = 1.15
        p_meta.paragraph_format.keep_with_next = True
        style_run(p_meta.add_run("Subject: "), size_pt=12, bold=True, color=TEXT_RGB)
        style_run(p_meta.add_run(clean_plain_text(comp.get("email_subject"))), size_pt=12, color=TEXT_RGB)
        style_run(p_meta.add_run("\nAttachment: Sponsorship_Proposal.docx"), size_pt=12, italic=True, color=MUTED_RGB)

        body = clean_plain_text(comp.get("email_body"))
        for block in re.split(r"\n\s*\n", body):
            block_text = block.strip()
            if not block_text:
                continue
            pb = doc.add_paragraph()
            pb.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            pb.paragraph_format.space_after = Pt(5)
            pb.paragraph_format.line_spacing = 1.15
            style_run(pb.add_run(block_text), size_pt=12, color=TEXT_RGB)

        ps = doc.add_paragraph()
        ps.alignment = WD_ALIGN_PARAGRAPH.LEFT
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(8)
        ps.paragraph_format.line_spacing = 1.15
        style_run(ps.add_run(sig_text), size_pt=12, color=TEXT_RGB)

    # Call Script
    ch = doc.add_paragraph()
    ch.paragraph_format.space_before = Pt(14)
    ch.paragraph_format.space_after = Pt(4)
    ch.paragraph_format.keep_with_next = True
    add_paragraph_border(ch, "bottom", BORDER_HEX, sz="6", space="2")
    style_run(
        ch.add_run("3. ৩০ সেকেন্ডের ফোন কল স্ক্রিপ্ট"),
        size_pt=12,
        bold=True,
        color=PRIMARY_RGB,
        set_cs=False,
    )

    p_call = doc.add_paragraph()
    p_call.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_call.paragraph_format.space_after = Pt(0)
    p_call.paragraph_format.line_spacing = 1.2
    style_run(
        p_call.add_run(clean_plain_text(data.get("call_script_bn"))),
        size_pt=12,
        color=TEXT_RGB,
        set_cs=False,
    )

    out = io.BytesIO()
    doc.save(out)
    out.seek(0)
    return out.getvalue()


# ---------------- Streamlit UI ----------------

st.set_page_config(page_title="Campus Sponsor AI", page_icon="🎓", layout="wide")
inject_custom_css()
password_enabled = require_password()

render_hero_banner()

secret_api_key = get_secret("GEMINI_API_KEY")

with st.sidebar:
    st.markdown("### সেটআপ ও হেডার টেমপ্লেট")
    if secret_api_key:
        st.success("API Key সেভ করা আছে (Streamlit Secrets)।")
        with st.expander("ভিন্ন Key দিয়ে টেস্ট করতে চাইলে (ঐচ্ছিক)"):
            manual_api_key = st.text_input(
                "অস্থায়ী Gemini API Key:",
                type="password",
                key="override_api_key",
            )
        api_key = manual_api_key.strip() or secret_api_key
    else:
        api_key = st.text_input("আপনার Gemini API Key দিন:", type="password").strip()
        st.caption("বারবার Key না দিতে চাইলে Streamlit Secrets-এ `GEMINI_API_KEY` যোগ করুন।")

    if password_enabled:
        if st.button("লক আউট", use_container_width=True):
            st.session_state["authenticated"] = False
            st.rerun()

    st.divider()
    st.markdown("#### Word প্রপোজাল হেডার")
    header_mode_label = st.selectbox("হেডার টেমপ্লেট বেছে নিন", list(HEADER_MODES.keys()))
    header_mode = HEADER_MODES[header_mode_label]

    banner_file = None
    logo_1 = None
    logo_2 = None
    logo_3 = None
    header_title_input = ""
    header_subtitle_input = ""

    if header_mode == "banner":
        st.markdown(
            '<div class="sidebar-note">পুরো প্যাডের চওড়া ব্যানার ছবি (যেমন: IUBAT ও ডিপার্টমেন্ট লোগো একসাথে) আপলোড করলে বাড়তি সাদা অংশ নিজে থেকে কেটে পুরো পাতা জুড়ে বসবে।</div>',
            unsafe_allow_html=True,
        )
        banner_file = st.file_uploader(
            "Letterhead Banner আপলোড করুন",
            type=["png", "jpg", "jpeg", "webp"],
            key="hdr_banner",
        )
        default_divider = False
    elif header_mode == "classic":
        header_title_input = st.text_input(
            "বিশ্ববিদ্যালয় / প্রতিষ্ঠানের নাম",
            value="",
            placeholder="যেমন: IUBAT—International University of Business Agriculture and Technology",
        )
        header_subtitle_input = st.text_input(
            "ট্যাগলাইন / প্রতিষ্ঠা সন (ঐচ্ছিক)",
            value="",
            placeholder="যেমন: Founded 1991 by Md. Alimullah Miyan",
        )
        logo_1 = st.file_uploader("বাম পাশের লোগো (যেমন: IUBAT)", type=["png", "jpg", "jpeg", "webp"], key="logo_l")
        logo_2 = st.file_uploader("ডান পাশের লোগো (যেমন: Dept./Club)", type=["png", "jpg", "jpeg", "webp"], key="logo_r")
        default_divider = True
    else:
        header_title_input = st.text_input(
            "হেডার শিরোনাম (ফাঁকা থাকলে আয়োজকের নাম)",
            value="",
            placeholder="যেমন: Department of Civil Engineering, IUBAT",
        )
        header_subtitle_input = st.text_input(
            "সাবটাইটেল / ঠিকানা (ঐচ্ছিক)",
            value="",
            placeholder="যেমন: 4 Embankment Drive Road, Uttara, Dhaka-1230",
        )
        logo_1 = st.file_uploader("লোগো ১ (বামে)", type=["png", "jpg", "jpeg", "webp"], key="logo1")
        logo_2 = st.file_uploader("লোগো ২ (মাঝে)", type=["png", "jpg", "jpeg", "webp"], key="logo2")
        logo_3 = st.file_uploader("লোগো ৩ (ডানে)", type=["png", "jpg", "jpeg", "webp"], key="logo3")
        default_divider = True

    with st.expander("হেডার ইমেজ টিউনিং (ঐচ্ছিক)"):
        auto_trim_img = st.checkbox("চারপাশের বাড়তি সাদা অংশ কাটুন (Auto-trim)", value=True)
        boost_img = st.checkbox("হালকা/স্ক্রিনশট হলে রং একটু গাঢ় (Crisp) করুন", value=False)
        show_header_line = st.checkbox("হেডারের নিচে বর্ডার লাইন দেখান", value=default_divider)

with st.form("event_form"):
    render_section_heading("১", "প্রোগ্রাম ও আয়োজকের তথ্য", tone="green")
    col1, col2 = st.columns(2)
    with col1:
        event_name = st.text_input(
            "প্রোগ্রামের নাম *",
            value="",
            placeholder="যেমন: Department of Civil Engineering Picnic 2027 / Tech Fest 2027",
        )
        department_unit = st.text_input(
            "ডিপার্টমেন্ট / ক্লাব / অফিস (ঐচ্ছিক)",
            value="",
            placeholder="যেমন: Department of Civil Engineering / Branding Office / ICES",
        )
        organizer = st.text_input(
            "আয়োজক (Organized By) *",
            value="",
            placeholder="যেমন: Department of Civil Engineering, IUBAT & ICES",
        )
        event_type = st.selectbox("ইভেন্টের ধরন", EVENT_TYPES)
    with col2:
        location_time = st.text_input(
            "লোকেশন ও সময়",
            value="",
            placeholder="যেমন: IUBAT Open Auditorium, February 2027",
        )
        category = st.selectbox(
            "কোন ধরনের স্পন্সর খুঁজছেন?",
            list(CATEGORY_CONFIG.keys()),
        )
        participants = st.number_input(
            "মোট আনুমানিক পার্টিসিপেন্ট (সংখ্যা)",
            min_value=20,
            max_value=20000,
            value=500,
            step=50,
        )
        num_companies = st.slider(
            "কতটি স্পন্সর কোম্পানি সাজেস্ট করবে?",
            min_value=5,
            max_value=10,
            value=8,
        )

    specific_demand = st.text_input(
        "আপনার নির্দিষ্ট ডিমান্ড বা বাজেট (ঐচ্ছিক — ফাঁকা রাখলে AI উপযুক্ত প্রস্তাব দেবে)",
        value="",
        placeholder="যেমন: Title Sponsor (বাজেট উল্লেখ করতে পারেন) অথবা ১২০০ কাপ কফি / ২৫০০ বোতল পানি",
    )

    render_section_heading("২", "পার্টিসিপেন্টদের ধরন ও বিবরণ", tone="teal")
    p_col1, p_col2 = st.columns(2)
    with p_col1:
        audience_types = st.multiselect(
            "কে কে থাকছেন?",
            [
                "Engineering Students",
                "University Students (All Depts)",
                "Alumni (Working Professionals)",
                "Faculty Members",
                "Guests / Industry Experts",
            ],
            default=["University Students (All Depts)"],
        )
    with p_col2:
        audience_breakdown = st.text_input(
            "আনুমানিক ব্রেকডাউন / নোট (ঐচ্ছিক)",
            value="",
            placeholder="যেমন: প্রায় ৪৫০ স্টুডেন্ট এবং ৫০ অ্যালুমনাই/অতিথি (চূড়ান্ত নয়)",
        )

    render_section_heading("৩", "যোগাযোগ ও চিঠির তারিখ (প্রপোজাল ও ইমেইলের জন্য)", tone="gold")
    c_col1, c_col2 = st.columns(2)
    with c_col1:
        contact_name = st.text_input("আপনার নাম", value="", placeholder="যেমন: Full Name")
        contact_role = st.text_input("পদবি", value="", placeholder="যেমন: Advisor / Convenor, Organizing Committee")
    with c_col2:
        contact_phone = st.text_input("ফোন নম্বর", value="", placeholder="যেমন: +880 1XXX-XXXXXX")
        contact_email = st.text_input("ইমেইল ঠিকানা", value="", placeholder="যেমন: example@iubat.edu")
    proposal_date = st.text_input("প্রপোজাল তারিখ (ঐচ্ছিক)", value="", placeholder="যেমন: 30 December 2026")

    submitted = st.form_submit_button("স্পন্সর লিস্ট, আলাদা ইমেইল ও Word ফাইল তৈরি করুন", use_container_width=True)

if submitted:
    if not api_key:
        st.error("বাম পাশের সাইডবারে অথবা Streamlit Secrets-এ (`GEMINI_API_KEY`) আপনার Gemini API Key দিন।")
    elif not event_name.strip() or not organizer.strip():
        st.error("অনুগ্রহ করে প্রোগ্রামের নাম (*) এবং আয়োজকের নাম (*) লিখুন।")
    else:
        category_meta = CATEGORY_CONFIG[category]
        demand_note = (
            specific_demand.strip()
            if specific_demand.strip()
            else f"Suggest a realistic sponsorship ask suitable for {category_meta['role_hint']} and {participants} participants."
        )
        with st.spinner("প্রপোজাল ও স্পন্সর তালিকা তৈরি হচ্ছে..."):
            try:
                client = genai.Client(api_key=api_key.strip())
                audience_str = ", ".join(audience_types) if audience_types else "University Students"

                prompt = f"""
Event Details:
- Event Name: {event_name.strip()}
- Department / Club / Office: {department_unit.strip() or 'Not specified'}
- Organized By: {organizer.strip()}
- Event Type: {event_type}
- Total Estimated Participants: {participants}
- Audience Profile: {audience_str}
- Audience Breakdown / Notes: {audience_breakdown.strip() or 'Not specified'}
- Location & Time: {location_time.strip() or 'To be confirmed'}
- Target Sponsor Category: {category}
- Specific Demand / Budget: {demand_note}

Category Targeting Instructions (FOLLOW STRICTLY):
{category_meta['guidance']}

Field instructions for the JSON schema:
- sponsorship_title: Simple official role title in English (for example: "{category_meta['role_hint']}").
- executive_summary: 2 to 3 short B2 sentences stating what the event is, who is attending, and why we are inviting a partner.
- requirements: 1 to 2 clear concrete requests in plain English aligned with the category and specific demand.
- deliverables: 4 specific benefits in plain English tailored to this category (e.g., naming rights, stage backdrop, stall/sampling, banners, logo use, talent/alumni visibility, post-event mention).
- companies: Exactly {num_companies} real brands operating in Bangladesh following the Category Targeting Instructions above.
  - priority: "1st Priority", "2nd Priority", or "3rd Priority".
  - brand_name: Exact brand name.
  - parent_company: Parent company in Bangladesh or "Verify parent company".
  - fit_reason_bn: ১টি সহজ বাক্যে কেন এই ইভেন্ট ও ক্যাটাগরিতে মানায় (বাংলায়).
  - google_query: "Brand Name Bangladesh head office marketing email phone".
  - linkedin_query: "Company Name Bangladesh Brand Manager Marketing".
  - email_subject: Short plain subject line with role, event name, and year.
  - email_body: Short, natural B2 English email addressed to this brand's team (no closing or signature).
- call_script_bn: ইমেইল পাঠানোর পর ফোনে কথা বলার জন্য ৩০ সেকেন্ডের সহজ ও ভদ্র বাংলা স্ক্রিপ্ট।
"""
                data, used_model = generate_sponsor_data(client, prompt)
                logos = [f.getvalue() for f in [logo_1, logo_2, logo_3] if f is not None]
                header_cfg = {
                    "mode": header_mode,
                    "mode_label": header_mode_label.split(" (")[0],
                    "banner_bytes": banner_file.getvalue() if banner_file is not None else None,
                    "logos": logos,
                    "title": header_title_input.strip(),
                    "subtitle": header_subtitle_input.strip(),
                    "auto_trim": auto_trim_img,
                    "boost_contrast": boost_img,
                    "show_divider": show_header_line,
                }
                info = {
                    "event_name": event_name.strip(),
                    "department_unit": department_unit.strip(),
                    "organizer": organizer.strip(),
                    "event_type": event_type,
                    "participants": participants,
                    "location_time": location_time.strip(),
                    "category": category,
                    "specific_demand": specific_demand.strip(),
                    "audience_str": audience_str,
                    "audience_breakdown": audience_breakdown.strip(),
                    "contact_name": contact_name.strip(),
                    "contact_role": contact_role.strip(),
                    "contact_phone": contact_phone.strip(),
                    "contact_email": contact_email.strip(),
                    "proposal_date": proposal_date.strip(),
                }

                proposal_bytes = create_proposal_docx(data, info, header_cfg)
                outreach_bytes = create_outreach_docx(data, info)
                safe_cat = category_meta["slug"]

                st.session_state["sponsor_result"] = {
                    "data": data,
                    "info": info,
                    "proposal_bytes": proposal_bytes,
                    "outreach_bytes": outreach_bytes,
                    "safe_cat": safe_cat,
                    "used_model": used_model,
                    "header_label": header_cfg["mode_label"],
                }
            except Exception as e:
                err_msg = str(e)
                if any(code in err_msg for code in AUTH_ERROR_CODES):
                    st.error(
                        "API Key-টি সঠিক নয় বা নিষ্ক্রিয়। Google AI Studio থেকে নতুন করে কপি করে "
                        "Streamlit Secrets-এর `GEMINI_API_KEY` আপডেট করুন।"
                    )
                elif any(code in err_msg for code in ("429", "RESOURCE_EXHAUSTED")):
                    st.error(
                        "এই মুহূর্তে ফ্রি টিয়ারের রেট লিমিট শেষ হয়ে গেছে। ১–২ মিনিট পর আবার চেষ্টা করুন "
                        "অথবা প্রয়োজনে AI Studio-তে Paid billing চালু করুন।"
                    )
                else:
                    st.error(f"একটি সমস্যা হয়েছে: {e}")

# ---------------- Output Display ----------------

if "sponsor_result" in st.session_state:
    res = st.session_state["sponsor_result"]
    data = res["data"]
    info = res["info"]
    companies = [c for c in (data.get("companies") or []) if isinstance(c, dict)]

    st.success("ফাইল দুটি তৈরি হয়ে গেছে। নিচে থেকে ডাউনলোড করুন।")

    m1, m2, m3 = st.columns(3)
    with m1:
        st.markdown(
            f'<div class="summary-card"><p class="summary-label">মোট সাজেস্টেড কোম্পানি</p><p class="summary-value">{len(companies)}টি ব্র্যান্ড</p></div>',
            unsafe_allow_html=True,
        )
    with m2:
        st.markdown(
            f'<div class="summary-card teal"><p class="summary-label">ব্যবহৃত হেডার টেমপ্লেট</p><p class="summary-value">{res.get("header_label", "Default")}</p></div>',
            unsafe_allow_html=True,
        )
    with m3:
        st.markdown(
            f'<div class="summary-card gold"><p class="summary-label">AI মডেল</p><p class="summary-value">{res.get("used_model", "-")}</p></div>',
            unsafe_allow_html=True,
        )

    st.warning("পাঠানোর আগে Google লিংক দিয়ে প্রতিটি ব্র্যান্ডের মূল কোম্পানি ও সঠিক মার্কেটিং ইমেইল যাচাই করে নিন।")

    d1, d2 = st.columns(2)
    with d1:
        st.download_button(
            label="১. Proposal ডাউনলোড করুন (স্পন্সরকে পাঠানোর জন্য)",
            data=res["proposal_bytes"],
            file_name=f"Sponsorship_Proposal_{res['safe_cat']}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
            type="primary",
            key="dl_proposal",
        )
    with d2:
        st.download_button(
            label="২. আলাদা ইমেইল ও কল স্ক্রিপ্ট ডাউনলোড করুন (টিমের জন্য)",
            data=res["outreach_bytes"],
            file_name=f"Team_Outreach_Emails_{res['safe_cat']}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
            type="secondary",
            key="dl_outreach",
        )

    st.divider()
    st.subheader(f"সাজেস্টেড টাইটেল: {clean_plain_text(data.get('sponsorship_title'))}")

    sig_preview = build_signature_block(
        info["contact_name"], info["contact_role"], info["organizer"], info["contact_phone"], info["contact_email"]
    )
    for idx, comp in enumerate(companies, start=1):
        brand_lbl = clean_plain_text(comp.get("brand_name"))
        parent_lbl = clean_plain_text(comp.get("parent_company"))
        g_query = clean_plain_text(comp.get("google_query")) or brand_lbl
        l_query = clean_plain_text(comp.get("linkedin_query")) or parent_lbl or brand_lbl
        g_url = f"https://www.google.com/search?q={quote_plus(g_query)}"
        l_url = f"https://www.linkedin.com/search/results/people/?keywords={quote_plus(l_query)}"
        with st.expander(f"{idx}. [{clean_plain_text(comp.get('priority'))}] {brand_lbl} — {parent_lbl}"):
            st.write(f"**কেন মানায়:** {clean_plain_text(comp.get('fit_reason_bn'))}")
            st.markdown(f"[Google Search]({g_url})  |  [LinkedIn Team]({l_url})")
            st.markdown(f"**Subject:** `{clean_plain_text(comp.get('email_subject'))}`")
            st.text_area(
                "ইমেইল (কপি করে Proposal অ্যাটাচ করুন)",
                value=f"{clean_plain_text(comp.get('email_body'))}\n\n{sig_preview}",
                height=210,
                key=f"email_preview_{idx}",
            )

    with st.expander("৩০ সেকেন্ডের ফোন কল স্ক্রিপ্ট (বাংলা)"):
        st.write(clean_plain_text(data.get("call_script_bn")))
