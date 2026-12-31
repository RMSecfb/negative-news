"""離線覆核的關鍵字規則（不呼叫 LLM）。沿用 pipeline/prefilter.py 的事件規則，再加上公司比對與雜訊排除。"""
import re
from pipeline.prefilter import MOVE, PCT, RX, VETO_ANALYST

LEGAL = re.compile(r"\b(inc|corp|corporation|co|company|ltd|plc|group|holdings?|limited|the|class [a-c]|common stock|ordinary shares?|american depositary shares?|sa|nv|ag|lp|llc|and|of)\b|[.,()&'’\-]", re.I)
PRICE_WORD = re.compile(r'stock|shares?|股價|股|etf|\bplunge|\bslips?\b|\bslides?\b|tumbl|sink|sank|crater|sell-?off|worst day', re.I)
NOT_PRICE = re.compile(r'% off\b|\boff\b.{0,12}%|revenue|sales|profit|earnings|income|margin|growth|yield|rate\b|tax|discount|unemployment|inflation|s&p 500|\bsees? \d+% (drop|fall|decline)|forecast|expects?|could|may fall|would', re.I)
RECALL_FEATURE = re.compile(r'(windows|microsoft|ai|copilot) recall|recall (alternative|feature)|recall$|\brecall\b.{0,15}(feature|memory)', re.I)
MIXED_EARNINGS = re.compile(r'\b(beat|beats|tops|topped|top|exceed|exceeds|surpass|raises?)\b', re.I)
PRICE_NOISE = re.compile(r'should you|buy,? sell|sell or hold|price at which|since (june|jan|last|the)|\bupgrade|in a month|year-to-date|\bytd\b|over the past|this year|past (week|month|year)|\d%? in 20\d\d\b|from (its|their|a) .{0,12}(peak|high)', re.I)
BOND = re.compile(r'notes? due|bonds? due|debentures?|preferred|depositary', re.I)
SLIP = re.compile(r'\b(slips?|slides?|slid|sheds?)\b[^%]{0,25}(\d+(\.\d+)?)\s?%', re.I)
MOVE_THRESHOLD = 8.0
# 「目標價／評等調降」的其他寫法；自動產生的「12-Month Price Target Cut … Implies」是共識平均值，不算。
TARGET_CUT = re.compile(r'(price target|target|pt|price objective) (is |gets? )?(cut|lowered|slashed)\b|\b(cuts?|slash(es)?|lowers?)\b.{0,45}\b(price target|target|price objective|stock rating)\b|\b(cut|lowered) to ["“]?(sell|hold|neutral|market perform|equal|underweight|underperform)|rating cut|\bpt cut\b|\bcuts? (rating|pt|target)\b|\bdowngraded\b|price target cut|下調.{0,20}目標價|目標價下調|目標價從.{0,25}調降|評等從.{0,30}調降', re.I)
CONSENSUS = re.compile(r'12.month price target cut|fair value cut', re.I)
RAISED = re.compile(r'\bupgrad|\b(raises?|raised|lifts?|hikes?|boosts?)\b', re.I)
AUDIT = re.compile(r"\b(ousts?|ousted|testif\w*|subpoena\w*|probe[sd]?|sued|sues?|suing|lawsuits?|verdict|fined?|fines|penalt\w*|suspend\w*|resign\w*|steps? down|breach\w*|hack\w*|outages?|investigat\w*|bankrupt\w*|default\w*|fraud\w*|indict\w*|charged|settle[sd]?|settlements?|shut(s|ting)? down|explosion|fire|spill|accus\w*|alleg\w*|scandal|strike|halts?|halted|grounded|crash(es|ed)?|plung\w*|slump\w*|plummet\w*|tumbl\w*|warns?|warned|warning|recall\w*|violat\w*|antitrust|ban(s|ned)?|delay(s|ed)?|smuggl\w*|widen\w*|cyber ?(attack|incident|breach)s?|cybersecurity incident|export[- ]control|credit risks?|slash(es)?|pessimistic|lowest since|growth cut|soft .{0,12}forecast|layoffs?|hiring freeze|cuts? .{0,30}(outlook|guidance|forecast|eps|jobs|staff|workforce|division)|(outlook|guidance|forecast) cut|cut (about )?\d+% .{0,20}(staff|jobs))\b|調查|起訴|訴訟|罰款|和解|辭職|召回|裁員|違約|破產|停產|暴跌|駭|外洩|制裁", re.I)
# 律所徵求公告常被截斷，標題裡沒有 class action／lawsuit 字樣（例：CAT INVESTOR NOTICE: Caterpillar Inc. Investors with）。
LAW_FIRM = re.compile(r'\bROSEN\b.{0,60}\bencourages\b|\binvestor (alert|notice|news)\b.{0,80}\b(investors with|losses)\b|\bdeadline:.{0,60}\b(investors with|encourages)\b|\bdeadline alert\b.{0,60}\b(investors|corporation|inc|company)\b|\b(investor deadline reminder|shareholder (alert|notification|notice))\b', re.I)
# 內部人持股變動彙整頁（Insider Trading Activity），不是內線交易案件。
INSIDER_PAGE = re.compile(r'insider trading activity|mixed insider trading', re.I)
# 其他寫法的失竊、外洩、出口限制、信用保險、目標價調降、法院禁令、主管機關指令、高層離任與股權稀釋：只列入稽核，由人逐筆判斷。
AUDIT_MORE = re.compile(r"\b(theft|thefts|stole|stolen|heist|exploit(s|ed)?|leak(s|ed)?|expos(es|ed)|target cuts|curbs|toxic)\b|\binsure\b.{0,40}\bdebt\b|黑客|被盜|盜取|竊取|漏洞|\b(judge|jury|court)\b.{0,60}\b(block|freez|award|order|reject|restrain)\w*|\b(FAA|FDA|NHTSA|FTC)\b.{0,40}\b(alert|orders?|mandates?|engineering analysis)\b|\btrims? .{0,30}\btargets?\b|\bco-?(ceo|cfo)\b|\bto depart\b|\bdilution\b|\bcorporate cuts\b|\b(million|billion) loss\b|\bCFTC\b|\bcancellations\b|\bindustrial incidents?\b|跌[超近逾]?\s?\d{2,}|下調評級", re.I)
AUDIT_NOISE = re.compile(r'Factset 最新調查|FactSet', re.I)


def mentions(title, company, ticker):
    low = title.lower()
    if ticker and re.search(r'(?<![A-Za-z])' + re.escape(ticker.split('.')[0].lower()) + r'(?![A-Za-z])', low):
        return True
    cjk = len(re.findall(r'[\u4e00-\u9fff]', title))
    if ticker and cjk > len(re.findall(r'[A-Za-z]', title)) and not re.search(r'[\u4e00-\u9fff]', str(company)):
        return True  # 中文標題對不到英文公司名（雅培＝Abbott），交給人判斷
    tokens = [t for t in LEGAL.sub(' ', str(company)).split() if len(t) >= 3]
    return bool(tokens) and tokens[0].lower() in low


def classify(row):
    """回傳 (事件代碼, 理由)；代碼空白代表排除。"""
    title = f"{row['Title']} {row['Title_ZH']}"
    code = ''
    for c, rx in RX:
        if not rx.search(title):
            continue
        if c == 'ANALYST_DOWNGRADE' and VETO_ANALYST.search(title) and not re.search(r'downgrad\w*\b.{0,90}\bfrom\b', title, re.I):
            continue
        if (c == 'DELISTING' and BOND.search(title)) or (c == 'PRODUCT_RECALL' and RECALL_FEATURE.search(title)) \
                or (c == 'EARNINGS_MISS' and MIXED_EARNINGS.search(title)) \
                or (c == 'INSIDER_TRADING' and INSIDER_PAGE.search(title)):
            continue
        code = c
        break
    if not code and TARGET_CUT.search(title) and not CONSENSUS.search(title) and not RAISED.search(title):
        code = 'ANALYST_DOWNGRADE'
    if not code and LAW_FIRM.search(title):
        code = 'MAJOR_LITIGATION'
    if not code:
        move = max([float(x) for x in PCT.findall(title)] or [0]) if MOVE.search(title) else 0
        move = max([move] + [float(m.group(2)) for m in SLIP.finditer(title)])
        if move >= MOVE_THRESHOLD and PRICE_WORD.search(title) and not NOT_PRICE.search(title) and not PRICE_NOISE.search(title):
            code = 'PRICE_MOVEMENT'
    if not code:
        return '', '無風險事件關鍵字'
    if not mentions(title, row['Company'], row['Ticker']):
        return '', '標題未提及該公司'
    return code, '關鍵字:' + code


def guard(row):
    """被排除、但標題仍有風險字詞：列入漏判稽核。"""
    text = f"{row['Title']} {row['Title_ZH']}"
    return bool(AUDIT.search(text) or AUDIT_MORE.search(text)) and not AUDIT_NOISE.search(text)
