Option Explicit

' =============================================================================
' MODULE: Spelling
' Purpose: The US to UK word list, and the names that keep their US spelling.
'          The same file is in wordUI and deckUI: change both.
'
' To add a word, add "us=uk" to a list in LoadSpellings, in lower case, with every form
' that has to change. Capitals follow the text. Whole words only.
' Left out because the meaning decides: check, license, practice, meter (the instrument),
' curb, ton, inquiry.
' =============================================================================

Private m_us() As String
Private m_uk() As String
Private m_count As Long             ' 0 until the list is loaded; then it is sorted by US word
Private m_longest As Long           ' letters in the longest US word
Private m_phrases() As Long         ' places in the list of the entries with a space
Private m_phraseCount As Long
Private m_names As Variant
Private m_foundIn() As Long         ' the last text each entry was found in
Private m_textNo As Long

' The entries whose US word is in lowerText, as whole words, and how many there are.
' The text is gone through once and each of its words is looked up in the sorted list, so
' the length of the list hardly matters.
Public Function SpellingsIn(ByVal lowerText As String, ByRef us() As String, ByRef uk() As String) As Long

    Dim b() As Byte
    Dim i As Long, first As Long, k As Long
    Dim n As Long

    If m_count = 0 Then LoadSpellings
    m_textNo = m_textNo + 1
    ReDim us(1 To 50)
    ReDim uk(1 To 50)

    b = lowerText & " "                         ' two bytes a character
    first = -1
    For i = 0 To UBound(b) - 1 Step 2
        If b(i) >= 97 And b(i) <= 122 And b(i + 1) = 0 Then
            If first < 0 Then first = i
        ElseIf first >= 0 Then
            If i - first >= 8 And i - first <= 2 * m_longest Then
                k = PlaceOf(Mid$(lowerText, first \ 2 + 1, (i - first) \ 2))
                If k >= 0 Then AddFound k, n, us, uk
            End If
            first = -1
        End If
    Next i

    For i = 1 To m_phraseCount
        If InStr(1, lowerText, m_us(m_phrases(i)), vbBinaryCompare) > 0 Then AddFound m_phrases(i), n, us, uk
    Next i
    SpellingsIn = n

End Function

Private Sub AddFound(ByVal k As Long, ByRef n As Long, ByRef us() As String, ByRef uk() As String)
    If m_foundIn(k) = m_textNo Then Exit Sub
    m_foundIn(k) = m_textNo
    n = n + 1
    If n > UBound(us) Then
        ReDim Preserve us(1 To 2 * n)
        ReDim Preserve uk(1 To 2 * n)
    End If
    us(n) = m_us(k)
    uk(n) = m_uk(k)
End Sub

' Where a word is in the sorted list, -1 when it is not
Private Function PlaceOf(ByVal word As String) As Long
    Dim lo As Long, hi As Long, middle As Long
    PlaceOf = -1
    hi = m_count - 1
    Do While lo <= hi
        middle = (lo + hi) \ 2
        If m_us(middle) = word Then
            PlaceOf = middle
            Exit Function
        ElseIf m_us(middle) < word Then
            lo = middle + 1
        Else
            hi = middle - 1
        End If
    Loop
End Function

Private Sub SortList(ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long
    Dim pivot As String, s As String
    i = lo
    j = hi
    pivot = m_us((lo + hi) \ 2)
    Do While i <= j
        Do While m_us(i) < pivot: i = i + 1: Loop
        Do While m_us(j) > pivot: j = j - 1: Loop
        If i <= j Then
            s = m_us(i): m_us(i) = m_us(j): m_us(j) = s
            s = m_uk(i): m_uk(i) = m_uk(j): m_uk(j) = s
            i = i + 1
            j = j - 1
        End If
    Loop
    If lo < j Then SortList lo, j
    If i < hi Then SortList i, hi
End Sub

Private Sub LoadSpellings()

    Dim s As String
    Dim i As Long

    ReDim m_us(0 To 4999)
    ReDim m_uk(0 To 4999)

    ' ----- -ize: everyday and reporting -----
    s = "apolog author capital categor central character commercial conceptual container contextual critic"
    s = s & " crystall custom digit digital dramat econom emphas energ epitom equal external factor familiar"
    s = s & " fertil final formal general global harmon hospital hybrid hypothes ideal immun individual"
    s = s & " industrial initial institutional internal item jeopard journal legal legitim liberal local"
    s = s & " magnet marginal material maxim mechan memor minim mobil modern monopol moral national neutral"
    s = s & " normal optim organ parameter penal personal pictor polar popular pressur priorit privat public"
    s = s & " random rational real recogn regular revital revolution scrutin sensit serial social special"
    s = s & " stabil standard steril stigmat summar symbol sympath synchron synthes systemat terror theor"
    s = s & " traumat trivial union urban util vandal vapor verbal victim virtual visual vital"
    ' ----- -ize: audit, accounting, governance, risk, IT and sustainability -----
    s = s & " amort anonym carbon collateral compartmental decarbon decentral dematerial demobil demoral"
    s = s & " depersonal depriorit derecogn desensit destabil disincentiv disorgan electr immobil incentiv"
    s = s & " monet operational overcapital oxid preauthor pseudonym reauthor recapital recategor reorgan"
    s = s & " repriorit sanit securit strateg token unamort unauthor uncapital uncategor"
    s = s & " actual agon alphabet antagon automat bureaucrat burglar cannibal canon channel civil collectiv"
    s = s & " colon commodit computer conventional criminal democrat demon departmental deput desalin"
    s = s & " editorial empath evangel federal fossil galvan glamor homogen human immortal"
    s = s & " international ion liquid memorial metabol metric militar miniatur motor natural notar ostrac"
    s = s & " overemphas overgeneral patron pedestrian plagiar politic professional radical reinitial"
    s = s & " romantic routin scandal schemat secular sensational solemn styl subsid tantal unit universal"
    s = s & " western unsubsid unutil unstandard unitem unsummar unfinal unpriorit unmonet"
    s = s & " undercapital underutil unorgan unreal unrecogn"
    AddForms s, "ize ized izes izing izer izers ization izations izable", _
                "ise ised ises ising iser isers isation isations isable"
    AddPairs "organizational=organisational;organizationally=organisationally;reorganizational=reorganisational"
    AddPairs "cognizant=cognisant;cognizance=cognisance"
    AddPairs "recognizably=recognisably;unrecognizably=unrecognisably"

    ' ----- -yze -----
    AddForms "anal reanal paral catal", "yze yzed yzes yzing yzer yzers", "yse ysed yses ysing yser ysers"
    AddPairs "unanalyzed=unanalysed"

    ' ----- -or -----
    AddForms "col discol fav disfav hon dishon hum lab neighb flav harb rum tum endeav sav od arm vap clam", _
             "or ors ored oring", "our ours oured ouring"
    AddForms "val vig rig cand ferv splend ard behavi misbehavi demean misdemean", "or ors", "our ours"
    AddPairs "colorful=colourful;colorless=colourless;colorfully=colourfully;coloration=colouration"
    AddPairs "colorize=colourise;colorized=colourised;colorizing=colourising"
    AddPairs "favorable=favourable;favorably=favourably;unfavorable=unfavourable;unfavorably=unfavourably"
    AddPairs "favorite=favourite;favorites=favourites;favoritism=favouritism"
    AddPairs "honorable=honourable;honorably=honourably;dishonorable=dishonourable"
    AddPairs "laborer=labourer;laborers=labourers;neighborhood=neighbourhood;neighborhoods=neighbourhoods"
    AddPairs "behavioral=behavioural;behaviorally=behaviourally;odorless=odourless;savory=savoury"
    AddPairs "flavorings=flavourings;mold=mould;molds=moulds;molded=moulded;molding=moulding;moldy=mouldy"

    ' ----- -er -----
    AddPairs "center=centre;centers=centres;centered=centred;centering=centring;epicenter=epicentre"
    AddPairs "datacenter=datacentre;datacenters=datacentres;fiber=fibre;fibers=fibres;fiberglass=fibreglass"
    AddPairs "liter=litre;liters=litres;milliliter=millilitre;milliliters=millilitres"
    AddPairs "kiloliter=kilolitre;kiloliters=kilolitres;kilometer=kilometre;kilometers=kilometres"
    AddPairs "centimeter=centimetre;centimeters=centimetres;millimeter=millimetre;millimeters=millimetres"
    AddPairs "square meter=square metre;square meters=square metres;cubic meter=cubic metre;cubic meters=cubic metres"
    AddPairs "theater=theatre;theaters=theatres;caliber=calibre;luster=lustre;meager=meagre;somber=sombre;specter=spectre"
    AddPairs "maneuver=manoeuvre;maneuvers=manoeuvres;maneuvered=manoeuvred;maneuvering=manoeuvring"

    ' ----- -se / -ce, sc -----
    AddPairs "defense=defence;defenses=defences;offense=offence;offenses=offences;pretense=pretence;defenseless=defenceless"
    AddPairs "skeptic=sceptic;skeptics=sceptics;skeptical=sceptical;skeptically=sceptically;skepticism=scepticism"

    AddPairs "practiced=practised;practicing=practising;unpracticed=unpractised"

    ' ----- one l or two -----
    AddForms "cance labe mislabe relabe mode remode trave tota signa channe fue refue counse marsha initia dia" & _
             " tunne funne equa riva unrave quarre pane penci leve tria", "led ling", "lled lling"
    AddPairs "unlabeled=unlabelled;unrivaled=unrivalled;unmodeled=unmodelled"
    AddPairs "modeler=modeller;modelers=modellers;traveler=traveller;travelers=travellers;labeler=labeller"
    AddPairs "counselor=counsellor;counselors=counsellors"
    AddPairs "fulfill=fulfil;fulfills=fulfils;fulfillment=fulfilment;enroll=enrol;enrolls=enrols"
    AddPairs "enrollment=enrolment;enrollments=enrolments;installment=instalment;installments=instalments"
    AddPairs "instill=instil;instills=instils;distill=distil;distills=distils"
    AddPairs "skillful=skilful;skillfully=skilfully;willful=wilful;willfully=wilfully"

    ' ----- -og -----
    AddPairs "catalog=catalogue;catalogs=catalogues;cataloged=catalogued;cataloging=cataloguing"
    AddPairs "dialog=dialogue;dialogs=dialogues;analog=analogue;analogs=analogues"

    ' ----- other words -----
    AddPairs "program=programme;programs=programmes;judgment=judgement;judgments=judgements"
    AddPairs "judgmental=judgemental;judgmentally=judgementally;misjudgment=misjudgement"
    AddPairs "acknowledgment=acknowledgement;acknowledgments=acknowledgements;artifact=artefact;artifacts=artefacts"
    AddPairs "abridgment=abridgement;sizable=sizeable;livable=liveable;councilor=councillor;councilors=councillors"
    AddPairs "checkbook=chequebook;checkbooks=chequebooks;maneuverability=manoeuvrability;sulfide=sulphide"
    AddPairs "anemia=anaemia;anesthesia=anaesthesia;anesthetic=anaesthetic;diarrhea=diarrhoea;estrogen=oestrogen"
    AddPairs "gynecology=gynaecology;hematology=haematology;hemorrhage=haemorrhage;leukemia=leukaemia"
    AddPairs "orthopedic=orthopaedic;orthopedics=orthopaedics;pediatric=paediatric;pediatrics=paediatrics"
    AddPairs "pediatrician=paediatrician;pediatricians=paediatricians"
    AddPairs "aging=ageing;gray=grey;math=maths;aluminum=aluminium;sulfur=sulphur;sulfate=sulphate;sulfates=sulphates"
    AddPairs "airplane=aeroplane;airplanes=aeroplanes;cozy=cosy;jewelry=jewellery;plow=plough;plowed=ploughed"

    ReDim Preserve m_us(0 To m_count - 1)
    ReDim Preserve m_uk(0 To m_count - 1)

    SortList 0, m_count - 1
    ReDim m_foundIn(0 To m_count - 1)
    ReDim m_phrases(1 To m_count)
    For i = 0 To m_count - 1
        If InStr(m_us(i), " ") > 0 Then
            m_phraseCount = m_phraseCount + 1
            m_phrases(m_phraseCount) = i
        ElseIf Len(m_us(i)) > m_longest Then
            m_longest = Len(m_us(i))
        End If
    Next i

End Sub

' Names of organisations, and terms, that are spelled the US way in UK English too
Private Function KeptNames() As Variant
    Dim s As String
    s = "committee of sponsoring organizations;international organization for standardization"
    s = s & ";international organization of supreme audit institutions;international organization of securities commissions"
    s = s & ";international labour organization;world health organization;world trade organization"
    s = s & ";world customs organization;world intellectual property organization;world meteorological organization"
    s = s & ";food and agriculture organization;international maritime organization"
    s = s & ";international civil aviation organization;international organization for migration"
    s = s & ";north atlantic treaty organization;world tourism organization"
    s = s & ";center for internet security;center for audit quality;centers for disease control"
    s = s & ";department of defense;department of labor;bureau of labor statistics"
    s = s & ";computer program;computer programs;software program;software programs;program change;program changes"
    s = s & ";programs and data;program code;dialog box;dialog boxes"
    KeptNames = Split(s, ";")
End Function

' The kept names that are in lowerText
Public Function KeptNamesIn(ByVal lowerText As String) As Collection
    Dim found As New Collection
    Dim item As Variant
    If IsEmpty(m_names) Then m_names = KeptNames()
    For Each item In m_names
        If InStr(1, lowerText, item, vbBinaryCompare) > 0 Then found.Add item
    Next item
    Set KeptNamesIn = found
End Function

' newWord written the way oldWord is: COLOR -> COLOUR, Color -> Colour, color -> colour
Public Function SameCase(ByVal oldWord As String, ByVal newWord As String) As String
    If oldWord = UCase$(oldWord) And oldWord <> LCase$(oldWord) Then
        SameCase = UCase$(newWord)
    ElseIf Left$(oldWord, 1) = UCase$(Left$(oldWord, 1)) Then
        SameCase = UCase$(Left$(newWord, 1)) & Mid$(newWord, 2)
    Else
        SameCase = newWord
    End If
End Function

' Every stem with every ending: "organ" with "ize ized" and "ise ised"
Private Sub AddForms(ByVal stems As String, ByVal usEnds As String, ByVal ukEnds As String)
    Dim stem As Variant
    Dim a() As String, b() As String
    Dim i As Long

    a = Split(usEnds, " ")
    b = Split(ukEnds, " ")
    For Each stem In Split(stems, " ")
        For i = 0 To UBound(a)
            AddWord stem & a(i), stem & b(i)
        Next i
    Next stem
End Sub

Private Sub AddPairs(ByVal list As String)
    Dim pair As Variant
    Dim p As Long
    For Each pair In Split(list, ";")
        p = InStr(pair, "=")
        AddWord Left$(pair, p - 1), Mid$(pair, p + 1)
    Next pair
End Sub

Private Sub AddWord(ByVal usWord As String, ByVal ukWord As String)
    m_us(m_count) = usWord
    m_uk(m_count) = ukWord
    m_count = m_count + 1
End Sub
