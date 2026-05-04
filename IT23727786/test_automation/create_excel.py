import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Automatically calculates S, M, L based on PDF rules
def get_length_type(text):
    char_count = len(text)
    if char_count <= 30: return "S"
    elif char_count <= 299: return "M"
    else: return "L"

columns = [
    "TC ID", "Length", "Test Input", "Expected Output", 
    "Actual Output", "Status", "Test Category", 
    "Evidence or rationale"
]

raw_data = [
    # 1. Question forms
    ["Pos_0001", "oyata kohomada?", "ඔයාට කොහොමද?", "Question forms", "Standard short question."],
    ["Pos_0002", "oya heta gedara enawada kiyala mata kiyanna.", "ඔයා හෙට ගෙදර එනවද කියලා මට කියන්න.", "Question forms", "Standard location/time question."],
    
    # 2. Command forms
    ["Pos_0003", "methanin yanna.", "මෙතනින් යන්න.", "Command forms", "Standard leave command."],
    ["Pos_0004", "karunakarala me wada tika iwara karanna.", "කරුණාකරලා මේ වැඩ ටික ඉවර කරන්න.", "Command forms", "Standard polite command."],
    
    # 3. Greetings
    ["Pos_0005", "suba dawasak.", "සුබ දවසක්.", "Greetings", "Standard greeting."],
    ["Pos_0006", "oyawa dakkama godak sathutui machan.", "ඔයාව දැක්කම ගොඩක් සතුටුයි මචං.", "Greetings", "Standard casual greeting."],
    
    # 4. Requests
    ["Pos_0007", "mata udaw karanna.", "මට උදව් කරන්න.", "Requests", "Standard request for help."],
    ["Pos_0008", "ane mata me podi wada tikata udaw karanna.", "අනේ මට මේ පොඩි වද ටිකට උදව් කරන්න.", "Requests", "Standard request with pleading tone."],
    
    # 5. Responses
    ["Pos_0009", "ow mama ennam.", "ඔව් මම එන්නම්.", "Responses", "Standard confirmation."],
    ["Pos_0010", "hari mama heta ude weddi eka karala dennam.", "හරි මම හෙට උදේ වෙද්දි ඒක කරලා දෙන්නම්.", "Responses", "Standard promise/response."],
    
    # 6. Repeated Words
    ["Pos_0011", "hemin hemin yanna.", "හෙමින් හෙමින් යන්න.", "Repeated Words", "Standard repetition."],
    ["Pos_0012", "ikmanata ikmanata awith meka aran yanna.", "ඉක්මනට ඉක්මනට අවිත් මේක අරන් යන්න.", "Repeated Words", "Standard repetition for urgency."],
    
    # 7. Inputs with Punctuation Marks
    ["Pos_0013", "mokakda? mama danne naha!", "මොකක්ද? මම දන්නේ නැහැ!", "Inputs with Punctuation Marks", "Question and exclamation marks."],
    ["Pos_0014", "hari, api heta hawasa set wemu.", "හරි, අපි හෙට හවස set වෙමු.", "Inputs with Punctuation Marks", "Standard comma usage."],
    
    # 8. Isolated English Word Insertions
    ["Pos_0015", "mage bus eka miss wuna.", "මගේ bus එක miss වුණා.", "Isolated English Word Insertions in Singlish", "Includes 'bus' and 'miss'."],
    ["Pos_0016", "mage aluth phone eka godak lassanai neda?", "මගේ අලුත් phone එක ගොඩක් ලස්සනයි නේද?", "Isolated English Word Insertions in Singlish", "Includes 'phone'."],
    
    # 9. English Digital Terms
    ["Pos_0017", "wifi eka on karanna.", "wifi එක on කරන්න.", "English Digital Terms in Singlish", "Includes 'wifi' and 'on'."],
    ["Pos_0018", "mage laptop eke battery eka bahala thiyenne.", "මගේ laptop එකේ battery එක බහලා තියෙන්නේ.", "English Digital Terms in Singlish", "Includes 'laptop' and 'battery'."],
    
    # 10. Platform / App Names
    ["Pos_0019", "facebook eke innawa.", "facebook එකේ ඉන්නවා.", "Platform/App Names in Singlish", "Includes 'facebook'."],
    ["Pos_0020", "youtube eke thiyena video eka balanna.", "YouTube එකේ තියෙන video එක බලන්න.", "Platform/App Names in Singlish", "Includes 'youtube'."],
    
    # 11. English Clipped Forms
    ["Pos_0021", "exam eka iwarai.", "exam එක ඉවරයි.", "English Clipped Forms in Singlish", "Includes 'exam'."],
    ["Pos_0022", "heta api lab ekata gihin wada tika karamu.", "හෙට අපි lab එකට ගිහින් වැඩ ටික කරමු.", "English Clipped Forms in Singlish", "Includes 'lab'."],
    
    # 12. Place Names Embedded
    ["Pos_0023", "colombo walata yamu.", "කොළඹ වලට යමු.", "Place Names Embedded in Singlish", "Includes 'colombo'."],
    ["Pos_0024", "ape kattiya kandy walata trip ekak yanawa.", "අපේ කට්ටිය kandy වලට trip එකක් යනවා.", "Place Names Embedded in Singlish", "Includes 'kandy'."],
    
    # 13. Person Names Embedded
    ["Pos_0025", "nimal gedara aawa.", "නිමල් ගෙදර ආවා.", "Person Names Embedded in Singlish", "Includes 'nimal'."],
    ["Pos_0026", "kamal saha sunil heta api ekka yanawa.", "කමල් සහ සුනිල් හෙට අපි එක්ක යනවා.", "Person Names Embedded in Singlish", "Includes 'kamal' and 'sunil'."],
    
    # 14. Numbers and Numeric Suffixes
    ["Pos_0027", "lamai 5 denek hitiya.", "ළමයි 5 දෙනෙක් හිටියා.", "Inputs with Numbers and Numeric Suffixes", "Includes number 5."],
    ["Pos_0028", "ape panthiye lamai 40k withara innawa.", "අපේ පන්තියේ ළමයි 40ක් විතර ඉන්නවා.", "Inputs with Numbers and Numeric Suffixes", "Includes number 40."],
    
    # 15. Currency
    ["Pos_0029", "Rs 5000k denna.", "Rs 5000ක් දෙන්න.", "Inputs with Currency", "Includes Rs 5000."],
    ["Pos_0030", "mata sathi anthaye wiyadamata Rs 2000k ona.", "මට සති අන්තයේ වියදමට Rs 2000ක් ඕන.", "Inputs with Currency", "Includes Rs 2000."],
    
    # 16. Time Formats
    ["Pos_0031", "10:30AM ta enna.", "10:30ට එන්න.", "Inputs with Time Formats", "Includes time format."],
    ["Pos_0032", "api heta hawasa 6:00PM weddi set wemu.", "අපි හෙට හවස 6:00PM වෙද්දි set වෙමු.", "Inputs with Time Formats", "Includes time format."],
    
    # 17. Dates
    ["Pos_0033", "may 05 thiyenne.", "මය් 05 තියෙන්නේ.", "Inputs with Dates", "Includes date format."],
    ["Pos_0034", "mage upandinaya thiyenne january 01 wenida.", "මගේ උපන්දිනය තියෙන්නේ january 01 වෙනිදා.", "Inputs with Dates", "Includes date format."],
    
    # 18. Unit of Measurements
    ["Pos_0035", "5km durai.", "5km දුරයි.", "Inputs with Unit of Measurements", "Includes 5km."],
    ["Pos_0036", "kade gihin seeni 1kg aran enna puluwanda?", "කඩේ ගිහින් සීනි 1kg අරන් එන්න පුළුවන්ද?", "Inputs with Unit of Measurements", "Includes 1kg."],
    
    # 19. Online Identifiers
    ["Pos_0037", "test@gmail.com ewanna.", "test@gmail.කොම් එවන්න.", "Online Indentifiers in Singlish", "Includes email address."],
    
    # 20. LONG PARAGRAPHS (L Lengths - 300+ chars)
   
    ["Pos_0038", "mama heta ude colombo walata gihin ape kattiya ekka kandy trip eka gana katha karanna thama hithan inne. eka nisa ada hawasa wada okkoma iwara karala ikmanata nidaganna one. heta udetama bus eka ganna one nisa parakku wenna ba. ee hawasa mata call ekak denna, ethakota api ithuru tika plan karamu.", "මම හෙට උදේ colombo වලට ගිහින් අපේ කට්ටිය එක්ක kandy trip එක ගැන කතා කරන්න තමා හිතන් ඉන්නේ. ඒක නිසා අද හවස වඩා ඔක්කොම ඉවර කරලා ඉක්මනට නිදාගන්න ඕනේ. හෙට උදේටම bus එක ගන්න ඕනේ නිසා පරක්කු වෙන්න බෑ. ඒ හවස මට call එකක් දෙන්න, එතකොට අපි ඉතුරු ටික ප්ලන් කරමු.", "Responses", "Long Singlish text involving travel plans."],
    
    ["Pos_0039", "ape web application development project eka dan godak iwarai. e-commerce site ekata html, css, saha javascript paawichchi karala lassanata design eka haduwa. database eka php walin connect karanna thama thiyenne. sathi anthe yanna plan karala thiyena nisa ada raa nidi maragena me tika iwara karamu.", "අපේ web application development project එක දැන් ගොඩක් ඉවරයි. e-commerce site එකට html, css, සහ ජාවාස්ක්රපිට් පාවිච්චි කරලා ලස්සනට design එක හැදුවා. database එක php වලින් connect කරන්න තමයි තියෙන්නේ. සති අන්තේ යන්න ප්ලෑන් කරලා තියෙන නිසා අද රෑ නිදි මරාගෙන මේ ටික ඉවර කරමු.", "Place Names Embedded in Singlish", "Long Singlish text discussing university project."],
    
    ["Pos_0040", "amma mata kiwwa me paara exam ekata hodata padam karanna kiyala. kalin dawas wala wada wadi nisa tikak amaru wuna, eeth dan theory notes okkoma kiyawala iwarai. model papers tikath karala balanna one heta udeta kalin. programming wala logic eka thama godakma wadagath wenne kiyala kiyanawa neda ithin.", "අම්මා මට කිව්වා මේ පාර exam එකට හොදට පාඩම් කරන්න කියලා. කලින් දවස් වල වඩා වාඩි නිසා ටිකක් අමාරු වුණා, ඊත් දැන් theory notes ඔක්කොම කියවලා ඉවරයි. model papers ටිකත් කරලා බලන්න ඕනේ හෙට උදේට කලින්. programming වල logic එක තමයි ගොඩක්ම වැදගත් වෙන්නේ කියලා කියනවා නේද ඉතින්.", "Requests", "Long Singlish text discussing exams and mother's advice."],

    # --- 10 NEGATIVE CASES (FAIL) ---
    ["Neg_0001", "apii yanawaa gedraa.", "අපිි යනවා ගෙදර.", "Romanization / Spelling Variants", "Elongated vowels."],
    ["Neg_0002", "mng oyta call krnnm.", "මං ඔයාට කෝල් කරන්නම්.", "Romanization / Spelling Variants", "Extreme vowel omission."],
    ["Neg_0003", "mama ada feeling very tired nisa wada na.", "මම අද ගොඩක් මහන්සි දැනෙනවා නිසා වැඩ නෑ.", "Multi-Word English Phrases in Singlish", "Includes English phrase."],
    ["Neg_0004", "api den on the way inne, will be there.", "අපි එන ගමන් ඉන්න, එතන ඉඳීවි.", "Multi-Word English Phrases in Singlish", "Includes English phrase."],
    ["Neg_0005", "ASAP eka ewanna.", "ASAP එක එවන්න.", "English Abbreviations/Acronyms in Singlish", "Includes ASAP."],
    ["Neg_0006", "VIP pass eka thiyenawa.", "VIP pass එක තියෙනවා.", "English Abbreviations/Acronyms in Singlish", "Includes VIP."],
    ["Neg_0007", "ado patta seen eka machan, eka niyamai.", "අඩෝ පට්ට සීන් එක මචං, ඒක නියමයි.", "Inputs with Slang and Casual Phrasing", "Heavy slang."],
    ["Neg_0008", "eka mooda manussyek.", "එක මෝඩ මනුස්සයෙක්.", "Inputs with Slang and Casual Phrasing", "Casual slang."],
    ["Neg_0009", "api heta set wemuda 😎", "අපි හෙට සෙට් වෙමුද 😎", "Inputs Containing Emojis", "Contains emoji."],
    ["Neg_0010", "mata godaaaak dukai adha 😢", "මට ගොඩාක් දුකයි අද 😢", "Inputs Containing Emojis", "Contains emoji."]
]

processed_data = []
for row in raw_data:
    tc_id, input_text, expected_output, category, rationale = row
    length_type = get_length_type(input_text)
    processed_data.append([tc_id, length_type, input_text, expected_output, "", "", category, rationale])

df = pd.DataFrame(processed_data, columns=columns)
excel_file = "Assignment 1 - Test cases.xlsx"
df.to_excel(excel_file, index=False)

wb = load_workbook(excel_file)
ws = wb.active
header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True)
thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

for col_num, column_cells in enumerate(ws.columns, 1):
    col_letter = get_column_letter(col_num)
    if col_num == 1: ws.column_dimensions[col_letter].width = 12       
    elif col_num == 2: ws.column_dimensions[col_letter].width = 16     
    elif col_num in [3, 4, 5]: ws.column_dimensions[col_letter].width = 30 
    elif col_num == 6: ws.column_dimensions[col_letter].width = 12     
    elif col_num == 7: ws.column_dimensions[col_letter].width = 35     
    elif col_num == 8: ws.column_dimensions[col_letter].width = 40     
    for row_num, cell in enumerate(column_cells, 1):
        cell.border = thin_border 
        if row_num == 1: 
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        else: 
            cell.alignment = Alignment(wrap_text=True, vertical='top')
wb.save(excel_file)
print("Ready for the final run!")