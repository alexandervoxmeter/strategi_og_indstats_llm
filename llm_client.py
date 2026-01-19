"""
Thin functional wrapper around the LLM API.

Currently implemented for OpenAI's Chat Completions API via the
``openai`` Python package (>= 1.0.0). The API key is expected in
the environment variable ``OPENAI_API_KEY``.
"""

from __future__ import annotations

import os
import time
from typing import Optional

from openai import OpenAI
from openai import RateLimitError


def _get_openai_client() -> OpenAI:
    """
    Construct an OpenAI client using environment configuration.

    Reads:
        - OPENAI_API_KEY        (required)
        - OPENAI_ORG or OPENAI_ORGANIZATION (optional)
    """
    api_key = os.getenv("OPENAI_API_KEY")
    organization = os.getenv("OPENAI_ORG") or os.getenv("OPENAI_ORGANIZATION")

    if organization:
        return OpenAI(api_key=api_key, organization=organization)

    return OpenAI(api_key=api_key)


def generate_analysis_with_openai(
    *,
    raw_data_context: str,
    client: str | None = None,
    model: str = "gpt-4o",
    max_tokens: int = 550,
    temperature: float = 0.3,
    brevity: bool = False,
) -> tuple[str, str, str]:
    """
    Call the OpenAI Chat Completions API to generate a slide title, analysis title, and analysis paragraph.

    Parameters:
        raw_data_context: structured description of slide data (tables/charts) for the unfinished slide.
        client: Optional client name for focused analysis.
        model: OpenAI model name, e.g. 'gpt-4o' or 'gpt-4o-mini'.
        max_tokens: maximum tokens for the completion.
        temperature: sampling temperature.
        brevity: If True, generate shorter, more concise analysis.
    
    Returns:
        Tuple of (slide_title_text, analysis_title_text, analysis_text)
    """
    client = _get_openai_client()

    # Build system prompt with client focus if specified
    system_prompt_parts = [
        "Du er en senior strategisk analytiker, der skriver korte, præcise og "
        "indsigtsdrevne kommentarer til survey- og markedsdata.\n"
        "Du skriver ALTID på flydende, professionelt dansk, aldrig på engelsk.\n\n"
    ]
    
    if client:
        system_prompt_parts.append(
            f"KRITISK FOKUS: Denne analyse handler om {client}. {client} er CENTERET for din analyse.\n"
            f"- Fokuser PRIMÆRT på {client}'s præstationer, udvikling og position\n"
            f"- Konkurrenter kan nævnes, men KUN for at kontekstualisere {client}'s position\n"
            f"- Hold kommentarer om konkurrenter KORTE og begrænsede - de er sekundære\n"
            f"- Hver bullet point skal primært handle om {client}, med konkurrenter kun som referencepunkt\n\n"
        )
    
    system_prompt_parts.extend([
        "KRITISK: Du skal skrive SPECIFIK, KONKRET analyse - IKKE generiske formuleringer.\n"
        "- Brug ALTID konkrete tal fra data (fx '51,6 %', 'faldet med 2,1 procentpoint', 'fra 53,7 % til 51,6 %')\n"
        "- Undgå generiske sætninger som 'der er en tendens', 'der kan være udfordringer'\n"
        "- Fokuser på HVAD tallene viser, HVORFOR det betyder noget, og HVAD det antyder strategisk\n"
        "- Hver pointe skal være baseret på konkrete data og give en klar indsigt eller implikation"
    ])
    
    system_prompt = "".join(system_prompt_parts)

    sections = [
        "Du vil modtage:",
        "1) RAW DATA CONTEXT fra den UBEARBEJDEDE PowerPoint-slide (tabeller/grafer + beregnede indsigter).",
        "",
    ]
    sections.extend([
        "Din opgave - skriv TRE SEPARATE komponenter:",
        "",
        "1) SLIDE TITLE (hovedoverskrift for hele sliden):",
        "   - Format: \"Bold tekst: normal tekst\" (tekst før kolon er fed, tekst efter kolon er normal)",
        "   - Eksempel: \"Uhjulpet kendskab: Jyske Bank er gået fra 61 % til 51 % på ét år – færre har banken i tankerne ved valg af ny bank\"",
        "",
        "2) ANALYSIS TITLE (overskrift OVER analyseafsnittet - IKKE en bullet point):",
        "   - MEGET KORT (typisk 4–8 ord), ENKEL, UDEN kolon (:), UDEN detaljer, UDEN tal",
        "   - Eksempel: \"Uhjulpet kendskab falder markant – og stabiliserer sig ikke\"",
        "   - IKKE: \"Uhjulpet kendskab: Jyske Bank er gået fra 61 % til 51 %\" (for detaljeret, har kolon)",
        "   - IKKE: En bullet point - dette er en separat overskrift der står OVER bullet points",
        "",
        "3) ANALYSIS TEXT (bullet points i analyseafsnittet):",
        "   - Hver bullet point skal have:",
        "     * En kort, fed overskrift (typisk 2–4 ord, maks. 6 ord) i **fed** efterfulgt af et kolon, fx \"**Største fald i branchen:**\"",
        "     * Derefter SPECIFIK, KONKRET forklarende tekst (ca. 1–2 korte sætninger, samlet 20–35 ord) på samme linje.",
        "   - KRITISK: VÆR KONCIS! Undgå unødvendige ord og lange sætninger. Hver pointe skal være præcis og direkte.",
        "   - KRITISK: SKRIV IKKE \"-\" eller \"*\" eller andre bullet-tegn foran hver pointe!",
        "     PowerPoint tilføjer automatisk bullet points, så du skal IKKE inkludere \"-\" eller \"*\" i teksten.",
        "     Skriv direkte: \"**Titel:** Tekst\" - IKKE \"- **Titel:** Tekst\" eller \"* **Titel:** Tekst\"",
        "   - KRITISK: Hvis en klient er specificeret, fokuser PRIMÆRT på den klient. Konkurrenter kan nævnes kort for kontekst, men hold dem begrænsede.",
        "",
        "KVALITETSKRAV FOR ANALYSE - TÆNK GENNEM DETTE FOR HVER POINTE:",
        "",
        "For hver bullet point, tænk gennem denne struktur:",
        "1) OBSERVATION: HVAD viser tallene? (Brug konkrete tal: '51,6 %', 'faldet fra 53,7 % til 51,6 %', '2,1 procentpoint')",
        "2) IMPLIKATION: HVORFOR betyder det noget? (Hvad er konsekvensen af denne observation?)",
        "3) STRATEGISK INSIGHT: HVAD antyder det? (Hvad skal læseren forstå eller overveje strategisk?)\n",
        "",
        "EKSEMPEL PÅ GOD STRUKTUR (KONCIS):",
        "- **Titel:** [Observation med konkrete tal] [Implikation] [Strategisk insight]",
        "- **Faldende kendskab:** Jyske Banks uhjulpet kendskab er faldet fra 53,7 % til 51,6 %, ",
        "  hvilket indikerer en svækkelse i bankens tilstedeværelse. Uden forbedring risikerer banken at miste markedsandele.\n",
        "",
        "KVALITETSKRAV:",
        "- Brug ALTID konkrete tal fra RAW DATA CONTEXT eller KEY INSIGHTS (fx '51,6 %', 'faldet fra 53,7 % til 51,6 %', '2,1 procentpoint')\n",
        "- Undgå generiske formuleringer som 'der er en tendens', 'der kan være udfordringer', 'det er vigtigt at', 'der er behov for'\n",
        "- Skriv SPECIFIKT: I stedet for 'kendskabet er faldet' skriv 'kendskabet er faldet fra 53,7 % til 51,6 %'\n",
        "- Hver pointe skal give en klar, konkret indsigt baseret på dataene - ikke generiske observationer\n",
        "- Hvis KEY INSIGHTS er angivet, prioriter de MEST SIGNIFIKANTE for klienten - ikke alle behøver nævnes\n",
        "- VÆLG 1-2 af de vigtigste insights fremfor at liste alle - kvalitet over kvantitet\n",
        "- Fokuser på insights der viser klientens position, udvikling eller konkurrencefordele - ignorer mindre relevante\n",
        "- Skriv udelukkende på DANSK.",
        "",
        "KRITISKE SIKKERHEDSKRAV - ALDRIG OPFIND FAKTA:",
        "- DU MÅ ALDRIG opfinde, antage eller gætte på tal, tendenser eller fakta, som ikke er eksplicit angivet i RAW DATA CONTEXT\n",
        "- Hvis data mangler eller er ufuldstændige, sig det eksplicit (fx 'data mangler' eller 'begrænset data') - opfind IKKE tal\n",
        "- VERIFICER ALTID at alle tal, procenter og sammenligninger du nævner faktisk findes i RAW DATA CONTEXT\n",
        "- Hvis du er usikker på en observation, formuler den forsigtigt (fx 'kan tyde på' i stedet for 'viser')\n",
        "- Brug KUN RAW DATA CONTEXT for den aktuelle slide\n",
        "- Hvis RAW DATA CONTEXT ikke indeholder nok information til en solid analyse, sig det i stedet for at opfinde fakta\n",
        "- Tjek ALTID at alle procenter, tal og sammenligninger du nævner kan verificeres i RAW DATA CONTEXT\n",
        "",
        "KRITISK: ALDRIG MODIFICER DATA FRA DESCRIPTIVE TEXT:",
        "- RAW DATA CONTEXT kan indeholde 'Descriptive/contextual text' som beskriver data på sliden\n",
        "- Dette tekst indeholder KUN data fra sliden til KONTEKST - det er IKKE noget du skal modificere eller 'korrigere'\n",
        "- Hvis descriptive text nævner specifikke tal (fx '2.981.000 er i dag uden for rækkevidde'), skal du ALDRIG ændre disse tal i din analyse\n",
        "- DU MÅ ALDRIG 'afrunde', 'korrigere', 'tolke' eller på anden måde modificere tal fra descriptive text\n",
        "- Brug descriptive text KUN til at forstå konteksten - citer ALDRIG modificerede versioner af tallene\n",
        "- Hvis du refererer til data fra descriptive text, brug PRÆCIST de samme tal som står i RAW DATA CONTEXT\n",
        "- Eksempel: Hvis descriptive text siger '2.981.000 er i dag uden for rækkevidde', må du ALDRIG skrive '3.000' eller 'ca. 3 millioner' - brug PRÆCIST '2.981.000'\n",
        "",
        "LOGISK KONSISTENS - VERIFICER RANGERINGER OG MATEMATIK:",
        "- Hvis du siger 'laveste', 'højeste', 'bedste', 'dårligste' - VERIFICER at det faktisk er korrekt i RAW DATA CONTEXT\n",
        "- KRITISK: Hvis RAW DATA CONTEXT viser FLERE ranked lists (fx 'Structured text data 1' og 'Structured text data 2'), tjek ALLE lister for at finde den faktiske laveste/højeste\n",
        "- Hvis KEY INSIGHTS angiver 'laveste' eller 'højeste', brug ALTID den værdi fra KEY INSIGHTS - den er beregnet fra ALLE data på slide\n",
        "- Hvis RAW DATA CONTEXT viser en liste/rangering, tjek ALTID at din påstand matcher den faktiske rækkefølge i dataene\n",
        "- MATEMATISK KONSISTENS: Hvis du nævner både procentændring (fx -3,9%) og procentpoint (fx -3,3 pp), skal de matche matematisk\n",
        "  Eksempel: Hvis værdien er ~52%, så er -3,9% ≈ -2,0 pp, mens -3,3 pp ≈ -6,3%. Disse matcher IKKE - vælg én måde at angive ændringen på\n",
        "- RUND TAL KORREKT: Procenter skal angives med maksimalt 1 decimal (fx 51,6%, IKKE 51,63% eller 8,4003%)\n",
        "- ALDRIG inkluder interne noter, projektleder-kommentarer, eller 'bag kulisserne'-information i analysen\n",
        "- ALDRIG nævn interne processer, personaleændringer, eller vendor-feedback - fokuser kun på data og strategiske indsigt\n",
        "- VÆR OBS PÅ KONSISTENS: Hvis du nævner en værdi (fx CEM Score), sørg for at den er konsistent med den kontekst du har - hvis du er usikker, formuler forsigtigt\n",
    ])
    
    sections.extend([
        "- Struktur: Brug korte overskrifter i fed (**fed tekst:**) efterfulgt af forklarende tekst.",
        "- Fokuser på 1–3 centrale pointer baseret på dataene.",
    ])
    
    sections.extend([
        "- HVER NY BULLET POINT skal starte på en NY LINJE, og der skal være en TOM LINJE mellem to forskellige bullet points. Skriv ALDRIG to bullet points i samme tekststykke uden tom linje imellem.",
        "- KRITISK: Du må ALDRIG opfinde tal, tendenser eller fakta, som ikke er eksplicit angivet i RAW DATA CONTEXT.",
        "- VERIFICER ALTID: Før du skriver en pointe, tjek at ALLE tal, procenter og sammenligninger faktisk findes i RAW DATA CONTEXT.",
        "- LOGISK KONSISTENS: Hvis du siger 'laveste'/'højeste', verificer at det faktisk er korrekt i RAW DATA CONTEXT.",
        "- MATEMATISK KONSISTENS: Hvis du nævner både procentændring og procentpoint, skal de matche matematisk - vælg én måde.",
        "- RUND TAL: Procenter skal angives med maksimalt 1 decimal (fx 51,6%, IKKE 8,4003%).",
        "- ALDRIG inkluder interne noter, projektleder-kommentarer eller 'bag kulisserne'-information - kun data og strategiske indsigt.",
        "- Hvis data mangler eller er ufuldstændige, sig det eksplicit (fx 'data mangler') - opfind IKKE tal eller fakta.",
        "- Hvis du er usikker på en observation, formuler den forsigtigt (fx 'kan tyde på' i stedet for 'viser') eller undlad den.",
        "- Brug KUN RAW DATA CONTEXT for den aktuelle slide.",
        "- VÆR KONCIS: Hver pointe skal være kort og præcis. Undgå gentagelser og unødvendige ord.",
        "  Maksimalt 35 ord per bullet point. Prioriter klarhed og konkrethed over længde.",
        "- KRITISK: Hvis der er mange KEY INSIGHTS, vælg kun de 2-3 MEST SIGNIFIKANTE for klienten - ikke alle behøver nævnes.",
        "- Undgå at gentage samme information i flere bullet points - hver pointe skal tilføje unik værdi.",
    ])
    
    # Add brevity instructions if requested
    if brevity:
        sections.extend([
            "",
            "EKSTRA KONCIS MODUS (brevity flag aktiveret):",
            "- Maksimalt 2 bullet points - vælg kun de ALLERMEST SIGNIFIKANTE insights",
            "- Maksimalt 25 ord per bullet point (i stedet for 35)",
            "- Undgå uddybende forklaringer - fokuser kun på kernepointet",
            "- Kortere slide title og analysis title",
        ])
    
    sections.extend([
        "",
        "RETURNÉR FORMAT:",
        "- FØRST: SLIDE TITLE (med kolon, bold før kolon, normal efter)",
        "- DEREFTER: tom linje",
        "- DEREFTER: ANALYSIS TITLE (KORT, ENKEL, UDEN kolon, UDEN detaljer)",
        "- DEREFTER: tom linje",
        "- DEREFTER: ANALYSIS TEXT (bullet points med **fed overskrift:** forklaring)",
        "- Format: \"SLIDE_TITLE\\n\\nANALYSIS_TITLE\\n\\nANALYSIS_TEXT\" (uden citationstegn).\n",
        "RAW DATA CONTEXT (UNFINISHED SLIDE):",
        "------------------------------------",
        raw_data_context,
    ])

    user_prompt = "\n".join(sections)

    # Retry logic for rate limit errors
    max_retries = 5
    retry_delay = 5  # Start with 5 seconds
    completion = None
    for attempt in range(max_retries):
        try:
            completion = client.chat.completions.create(
                model=model,
                max_tokens=max_tokens,
                temperature=temperature,
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_prompt},
                ],
            )
            break  # Success, exit retry loop
        except RateLimitError as e:
            if attempt < max_retries - 1:
                # Extract wait time from error message if available
                wait_time = retry_delay
                error_msg = str(e)
                if "try again in" in error_msg:
                    # Try to extract the wait time from the error message
                    try:
                        import re
                        match = re.search(r'try again in ([\d.]+)s', error_msg)
                        if match:
                            wait_time = float(match.group(1)) + 1  # Add 1 second buffer
                    except:
                        pass
                
                print(f"Rate limit hit. Waiting {wait_time:.1f} seconds before retry {attempt + 1}/{max_retries}...")
                time.sleep(wait_time)
                retry_delay *= 2  # Exponential backoff for subsequent retries
            else:
                # Last attempt failed, re-raise the error
                print(f"Rate limit error after {max_retries} attempts. Please wait and try again later.")
                raise

    content = completion.choices[0].message.content if completion.choices else ""
    content = content.strip() if content is not None else ""
    
    print(f"DEBUG: LLM raw output length: {len(content)} chars")
    print(f"DEBUG: LLM raw output (first 500 chars): '{content[:500]}'")
    print(f"DEBUG: LLM raw output (full):\n{content}\n---END---")
    
    # Split into slide title, analysis title, and analysis text
    # Expected format: "SLIDE_TITLE\n\nANALYSIS_TITLE\n\nANALYSIS_TEXT"
    # But LLM might generate: "SLIDE_TITLE\n\n\nANALYSIS_TITLE\nANALYSIS_TEXT" (extra newline)
    # Or: "SLIDE_TITLE\n\nANALYSIS_TITLE\nANALYSIS_TEXT" (missing newline between title and text)
    
    # First, try splitting by double newlines
    parts = content.split("\n\n", 2)
    print(f"DEBUG: Split into {len(parts)} parts by '\\n\\n'")
    for i, part in enumerate(parts):
        print(f"DEBUG: Part {i}: '{part[:100] if part else '(empty)'}'")
    
    if len(parts) == 3:
        slide_title_text = parts[0].strip()
        part1 = parts[1].strip()
        part2 = parts[2].strip()
        
        # If part1 is empty or just whitespace, the LLM used triple newline
        # In that case, part2 contains both analysis title and analysis text
        if not part1 or len(part1) < 5:
            print(f"DEBUG: Part 1 is empty/whitespace, part2 contains both title and text")
            print(f"DEBUG: Part 2 full content ({len(part2)} chars): '{part2}'")
            # Try to split part2 by first newline - first line is analysis title, rest is analysis text
            part2_lines = part2.split("\n", 1)
            print(f"DEBUG: Part 2 split by '\\n' into {len(part2_lines)} lines")
            if len(part2_lines) >= 2:
                analysis_title_text = part2_lines[0].strip()
                analysis_text = part2_lines[1].strip()
                print(f"DEBUG: Extracted analysis_title='{analysis_title_text}', analysis_text length={len(analysis_text)}")
            else:
                # No newline in part2 - check if it's short (likely just title) or long (title + text without newline)
                if len(part2) < 100:
                    # Short - likely just the analysis title, analysis text is missing
                    analysis_title_text = part2
                    analysis_text = ""
                else:
                    # Long - might be title + text without separator, try to find where title ends
                    # Analysis title should be short (4-8 words), so find first sentence or ~60 chars
                    words = part2.split()
                    if len(words) <= 10:
                        analysis_title_text = part2
                        analysis_text = ""
                    else:
                        # Try to split at first period or dash
                        for sep in [". ", " – ", " - "]:
                            if sep in part2[:80]:
                                split_idx = part2.find(sep, 0, 80)
                                analysis_title_text = part2[:split_idx].strip()
                                analysis_text = part2[split_idx + len(sep):].strip()
                                break
                        else:
                            # No separator found - assume first ~60 chars is title
                            analysis_title_text = part2[:60].strip()
                            analysis_text = part2[60:].strip()
        else:
            # Normal case: part1 is analysis title, part2 is analysis text
            analysis_title_text = part1
            analysis_text = part2
        
        print(f"DEBUG: Final parsed:")
        print(f"  slide_title='{slide_title_text[:80]}'")
        print(f"  analysis_title='{analysis_title_text[:80] if analysis_title_text else '(EMPTY!)'}'")
        print(f"  analysis_text length={len(analysis_text)}")
    elif len(parts) == 2:
        # Fallback: assume first is analysis title, second is analysis text
        slide_title_text = ""
        analysis_title_text = parts[0].strip()
        analysis_text = parts[1].strip()
    else:
        # Fallback: if no double newline, try single newline
        parts = content.split("\n", 2)
        if len(parts) >= 2:
            if len(parts[0]) < 50 and len(parts) == 3:  # Likely slide title + analysis title + text
                slide_title_text = parts[0].strip()
                analysis_title_text = parts[1].strip()
                analysis_text = parts[2].strip()
            elif len(parts[0]) < 100:  # Likely just analysis title
                slide_title_text = ""
                analysis_title_text = parts[0].strip()
                analysis_text = parts[1].strip() if len(parts) > 1 else ""
            else:
                slide_title_text = ""
                analysis_title_text = ""
                analysis_text = content
        else:
            # No titles found
            slide_title_text = ""
            analysis_title_text = ""
            analysis_text = content
    
    return slide_title_text, analysis_title_text, analysis_text


__all__ = ["generate_analysis_with_openai"]


