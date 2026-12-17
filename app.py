def clean_html_and_entities(raw_text):
    if not raw_text:
        return ""
    unescaped = html.unescape(raw_text)
    soup = BeautifulSoup(unescaped, "html.parser")
    text = soup.get_text(" ", strip=True)
    return re.sub(r'\s+', ' ', text).strip()

def clean_html_preserve_spaces(raw_text):
    """HTML tags-ai mattum remove pannitu original spaces (double/multiple spaces) preserve pannum."""
    if not raw_text:
        return ""
    unescaped = html.unescape(raw_text)
    # Non-breaking space (&nbsp; / \xa0) irunthalum normal space-a mathi check panna
    unescaped = unescaped.replace('\xa0', ' ')
    soup = BeautifulSoup(unescaped, "html.parser")
    text = soup.get_text("")
    # Newlines/tabs mattum single space-a mathama, consecutive horizontal spaces-ai preserve pannum
    return text.replace('\r', ' ').replace('\n', ' ').replace('\t', ' ').strip()

def has_extra_spaces(text):
    """Rendu word ku idaila 1 space-ku mela (double/multiple space) iruntha True return pannum."""
    if not text:
        return False
    return bool(re.search(r' {2,}', text))
