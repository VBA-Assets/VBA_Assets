Option Explicit

' 日付として読む、いちばん古い年（明治元年）。これより前の年に読める語（「0466-12-3」のような電話番号の途中など）は、
' 日付でなく、ふつうの語として探す
Private Const DATE_OLDEST_YEAR As Long = 1868

'================================================================================
' クラス:    SearchLogic
' 機能:      汎用的な検索ロジックを提供します。
'            cstSettingsモジュールの定数設定に基づいて、検索の厳密さを制御します。
'================================================================================

'================================================================================
' メソッド:  ApplySearchAndHide
' 機能:      指定された範囲を検索し、ヒットしない行を非表示にします。
'================================================================================
Function ApplySearchAndHide(rngData As Range, strText As String, strMode As String) As Long
    Dim varData As Variant
    Dim r As Long, c As Long
    Dim blnFound As Boolean
    Dim strSearch As String
    Dim lngSearch As Long
    Dim strSearchSeireki As String
    Dim strSearchWareki As String
    Dim blnFullDate As Boolean
    Dim blnDateTerm As Boolean
    Dim strSearchLoose As String
    Dim i As Long
    Dim varArray As Variant
    
    ' ヒット行数のカウンタ
    Dim hitCount As Long
    hitCount = 0
    
    ' データがない場合は終了
    If rngData Is Nothing Then
        ApplySearchAndHide = 0
        Exit Function
    End If
    
    ' 検索キーワードの処理
    strText = Replace(strText, "　", " ")
    strText = Trim(strText)
    varArray = Split(strText)
    
    ' データ全体を配列に読み込む
    If rngData.Cells.CountLarge > 10000000 Then
        ' 安全策: データ量が極端に多い場合の考慮
    End If
    
    varData = rngData.Value
    
    If Not IsArray(varData) Then
        ReDim varData(1 To 1, 1 To 1)
        varData(1, 1) = rngData.Value
    End If
    
    ' 非表示にする行範囲変数
    Dim rngToHide As Range
    Dim startHideRow As Long
    Dim endHideRow As Long
    Dim currentRowObj As Range
    
    startHideRow = 0
    
    ' 行ループ
    For r = 1 To UBound(varData, 1)
        
        ' モードによる初期値設定
        Dim isRowHit As Boolean
        If strMode = "AND" Then
            isRowHit = True
        Else
            isRowHit = False
        End If
        
        ' キーワードごとの判定
        For i = 0 To UBound(varArray)
            blnFound = False
            strSearch = varArray(i)
            If strSearch = "" Then GoTo NextKeyword
            
            ' --- 日付型変換の準備 (cstSettings参照) ---
            lngSearch = 0
            strSearchSeireki = ""
            strSearchWareki = ""
            blnFullDate = False
            blnDateTerm = False

            If cstSettings.ENABLE_SMART_DATE_SEARCH Then
                If IsFullDateTerm(strSearch, lngSearch) Then
                    ' 年月日の語（2024/9/1・2024-09-01・R6.9.1・令和6年9月1日など）。
                    ' セルの文字の中に書いた日付を、書き方を問わず読み取って比べる（下の 2.）
                    blnFullDate = True
                ElseIf IsDate(strSearch) Then
                    ' それ以外で Excel が日付と読む語（9/1・9月1日・2024/9・令和6年9月・24/9/1 など）は、Ver213 と同じ。
                    ' その日の「2024/9/1」「R6.9.1」の書き方を探す（下の 2.）
                    lngSearch = Int(CDbl(CDate(strSearch))) ' シリアル値
                    strSearchSeireki = Format(DateValue(strSearch), "yyyy/m/d")
                    strSearchWareki = Format(DateValue(strSearch), "ge.m.d")
                    ' 「/」「年」「月」を含む語は、入れた語そのものも、前後に数字が続かない所で探す（下の 1.）
                    blnDateTerm = IsDateLikeTerm(strSearch)
                    If blnDateTerm Then strSearchLoose = LooseDateText(strSearch)
                End If
            End If

            ' --- 検索語の正規化 (cstSettings参照) ---
            Dim strSearchNormalized As String
            strSearchNormalized = NormalizeString(strSearch)
            
            ' 列ループ
            For c = 1 To UBound(varData, 2)
                Dim cellVal As Variant
                cellVal = varData(r, c)
                
                If Not IsError(cellVal) Then
                    If cellVal <> "" Then
                        Dim valStr As String
                        valStr = CStr(cellVal)
                        
                        ' 1. 文字列としての検索 (cstSettingsに従って正規化して比較)
                        If blnFullDate Then
                            ' 年月日の語は、文字としては比べない（下の 2. で、書いた日付を読み取って比べる。
                            ' 「-」を除いて比べると、「2024-1-1」が「202411」になり、「2024-11-05」にも当たってしまうため）
                        ElseIf blnDateTerm Then
                            ' 年のない形・年月の形は、前後に数字が続く所には当てない（「9/1」で「9/10」に当てない）
                            If HasDateText(LooseDateText(valStr), strSearchLoose) Then
                                blnFound = True
                                Exit For
                            End If
                        Else
                            If NormalizeString(valStr) Like "*" & strSearchNormalized & "*" Then
                                blnFound = True
                                Exit For
                            End If
                        End If

                        ' 2. 日付としての一致 (cstSettings参照)
                        If cstSettings.ENABLE_SMART_DATE_SEARCH Then
                            If lngSearch <> 0 Then
                                If IsDate(cellVal) Then
                                    If Int(CDbl(CDate(cellVal))) = lngSearch Then
                                        blnFound = True
                                        Exit For
                                    End If
                                End If
                            End If
                            
                            If blnFullDate Then
                                ' 文字の中に書いた日付を、書き方を問わず読み取り、同じ日があるかを調べる
                                ' （「事故発生日：R6.9.1」「令和6年9月1日 申立て」「20240901_訴状」など）
                                If HasDayInText(valStr, lngSearch) Then blnFound = True: Exit For
                            Else
                                ' 文字の中に「2024/9/1」「R6.9.1」の形で書いた日付を探す（前後に数字が続く所は除く）
                                If strSearchSeireki <> "" Then
                                    If HasDateText(valStr, strSearchSeireki) Then blnFound = True: Exit For
                                End If
                                If strSearchWareki <> "" Then
                                    If HasDateText(valStr, strSearchWareki) Then blnFound = True: Exit For
                                End If
                            End If
                        End If
                    End If
                End If
            Next c
            
            ' AND/ORによる最終判定
            If strMode = "AND" Then
                If blnFound = False Then
                    isRowHit = False
                    Exit For
                End If
            Else ' OR
                If blnFound = True Then
                    isRowHit = True
                    Exit For
                End If
            End If
            
NextKeyword:
        Next i
        
        ' --- 非表示範囲の結合ロジック ---
        If isRowHit Then
            hitCount = hitCount + 1
            If startHideRow > 0 Then
                endHideRow = r - 1
                Set currentRowObj = rngData.Rows(startHideRow & ":" & endHideRow)
                If rngToHide Is Nothing Then
                    Set rngToHide = currentRowObj
                Else
                    Set rngToHide = Union(rngToHide, currentRowObj)
                End If
                startHideRow = 0
            End If
        Else
            If startHideRow = 0 Then
                startHideRow = r
            End If
        End If
        
    Next r
    
    ' ループ終了後の処理
    If startHideRow > 0 Then
        endHideRow = UBound(varData, 1)
        Set currentRowObj = rngData.Rows(startHideRow & ":" & endHideRow)
        If rngToHide Is Nothing Then
            Set rngToHide = currentRowObj
        Else
            Set rngToHide = Union(rngToHide, currentRowObj)
        End If
    End If
    
    ' 一括非表示実行
    If hitCount > 0 Then
        If Not rngToHide Is Nothing Then
            rngToHide.EntireRow.Hidden = True
        End If
    End If
    
    ApplySearchAndHide = hitCount
End Function

'================================================================================
' 関数:      IsFullDateTerm
' 機能:      検索語が、年月日の語（2024/9/1・2024-09-01・2024.9.1・2024年9月1日・R6.9.1・令和6年9月1日など）かを調べます。
' 概要:      語の全体が、ReadDateAt で読める日付（後ろに「日」があってもよい）のときだけ、年月日の語とします。
'            数字だけの語（20240901）は、年月日の語としません（番号のことがあるため。ふつうの語として探します）。
'            年が明治（1868年）より前に読める語（「0466-12-3」のような電話番号の途中）も、年月日の語としません。
'            点で区切った語（R7.1.1）も、ここで日付として読みます（Excel の IsDate は読まないため）。
' 引数:      strTerm - 検索語（1語）
'            lngDay  - 年月日の語のとき、その日（シリアル値）が入ります（戻り値として設定されます）
' 戻り値:    年月日の語なら True
'================================================================================
Private Function IsFullDateTerm(ByVal strTerm As String, ByRef lngDay As Long) As Boolean
    Dim t As String
    Dim lngRead As Long
    Dim lngNext As Long

    t = Trim(LooseDateText(strTerm))
    If ReadDateAt(t, 1, False, lngRead, lngNext) Then
        ' 日付の後ろに何もないか、「日」だけのとき
        If Trim(Mid$(t, lngNext)) = "" Or Trim(Mid$(t, lngNext)) = "日" Then
            lngDay = lngRead
            IsFullDateTerm = True
        End If
    End If
End Function

'================================================================================
' 関数:      IsDateLikeTerm
' 機能:      年月日の語でない検索語が、年のない形・年月の形など「日付の形」かどうかを調べます。
' 概要:      日付の形の語は、入れた語そのものを、前後に数字が続かない所で探すために使います。
'            「/」「年」「月」を含み、日付として読めるものを日付の形とします（9/1、9/10、9月1日、2024/9、令和6年9月）。
'            「03-1234」「1-2-3」「1.5」のように、日付としても読めるが番号や数のことが多いものは、
'            これまでどおり、どこにでも当てます（見落とすより、余計に見つかる方を選ぶため）。
' 引数:      strTerm - 検索語（1語）
' 戻り値:    日付の形なら True
'================================================================================
Private Function IsDateLikeTerm(ByVal strTerm As String) As Boolean
    Dim t As String
    ' 全角を半角に、英字を大文字にしてから調べる
    t = LooseDateText(strTerm)
    ' ワイルドカードの記号を含む語は、日付として扱わない（比べるときの Like で、記号の意味が変わるため）
    If InStr(t, "?") > 0 Or InStr(t, "*") > 0 Or InStr(t, "#") > 0 Or InStr(t, "[") > 0 Then Exit Function
    ' 点を含む語（1.5 など）は、日付の形としない（点で区切った年月日は、IsFullDateTerm で読む）
    If InStr(t, ".") > 0 Then Exit Function

    If IsDate(t) Then
        If t Like "*[/年月]*" Then IsDateLikeTerm = True
    End If
End Function

'================================================================================
' 関数:      LooseDateText
' 機能:      日付を読むための形にします。
' 概要:      ハイフンの仲間と長音（全角のマイナス、ダッシュ、ー、ｰ など）を「-」にそろえ、全角を半角に、英字を大文字にします。
'            長音を区別しない設定のように「-」を除くと、「2024-1-1」が「202411」になってしまうので、除きません。
'================================================================================
Private Function LooseDateText(ByVal strText As String) As String
    Dim s As String
    Dim varDash As Variant

    s = strText
    For Each varDash In Array(ChrW(&H2010), ChrW(&H2011), ChrW(&H2012), ChrW(&H2013), ChrW(&H2014), ChrW(&H2015), _
                              ChrW(&H2212), ChrW(&H30FC), ChrW(&HFF70), ChrW(&HFF0D))
        s = Replace(s, varDash, "-")
    Next
    LooseDateText = UCase(StrConv(s, vbNarrow))
End Function

'================================================================================
' 関数:      HasDayInText
' 機能:      文字の中に書いた日付を、書き方を問わずすべて読み取り、その日があるかを調べます。
' 概要:      読み取る書き方は ReadDateAt のとおりです。前後に数字が続く所は読みません
'            （「2024/9/1」の日で、「2024/9/10」「12024/9/1」は読みません）。
' 引数:      strText - 調べる文字（セルの値）
'            lngDay  - 探す日（シリアル値）
' 戻り値:    その日があれば True
'================================================================================
Private Function HasDayInText(ByVal strText As String, ByVal lngDay As Long) As Boolean
    Dim s As String
    Dim bytText() As Byte
    Dim p As Long
    Dim lngCode As Long
    Dim lngPrev As Long
    Dim blnStart As Boolean
    Dim lngRead As Long
    Dim lngNext As Long

    ' 日の数字がない文字には、その日は書かれていない（多くのセルはここで終わるので、速くなる）
    If InStr(strText, CStr(Day(lngDay))) = 0 Then
        If InStr(StrConv(strText, vbNarrow), CStr(Day(lngDay))) = 0 Then Exit Function
    End If

    s = LooseDateText(strText)
    ' 西暦・数字だけの書き方なら年の4桁が、和暦なら元号の文字が、どこかにあるはず
    If InStr(s, CStr(Year(lngDay))) = 0 Then
        If Not (s Like "*[MTSHR明大昭平令]*") Then Exit Function
    End If

    ' 1文字ずつ見て、日付が始まりうる所（すぐ前が数字でない数字、すぐ前が英字でない元号の英字、元号の漢字）だけを読む。
    ' 文字の番号は、文字のバイト列（UTF-16）から取る（Mid$ で1文字ずつ切り出すより速いため）
    bytText = s
    lngPrev = 0
    For p = 1 To Len(s)
        lngCode = bytText(2 * p - 2) + 256& * bytText(2 * p - 1)
        Select Case lngCode
            Case 48 To 57                                   ' 0-9
                blnStart = Not (lngPrev >= 48 And lngPrev <= 57)
            Case 72, 77, 82, 83, 84                         ' H M R S T
                blnStart = Not (lngPrev >= 65 And lngPrev <= 90)
            Case &H660E&, &H5927&, &H662D&, &H5E73&, &H4EE4&     ' 明 大 昭 平 令
                blnStart = True
            Case Else
                blnStart = False
        End Select
        If blnStart Then
            If ReadDateAt(s, p, True, lngRead, lngNext) Then
                If lngRead = lngDay Then
                    HasDayInText = True
                    Exit Function
                End If
            End If
        End If
        lngPrev = lngCode
    Next p
End Function

'================================================================================
' 関数:      ReadDateAt
' 機能:      文字の決めた位置から、日付を1つ読みます。
' 概要:      s は LooseDateText の形の文字とします。次の書き方を読みます（2026-12-15。VA Case と同じ規則）。
'            ・西暦：2024/9/1・2024-09-01・2024.9.1・2024年9月1日（月・日の「0」はあってもなくてもよい）
'            ・和暦：R6.9.1・R6/9/1・令和6年9月1日・令和元年5月1日（M・T・S・H・R と、明治・大正・昭和・平成・令和）
'            ・数字だけ（blnDigitsOnly が True のとき）：8桁（20240901）、12桁（202409011030）、14桁（20240901103015）。
'              12桁・14桁は、後ろが時刻として読めるときだけ
'            区切りの前後の空白はあってもよい。日付のすぐ前・すぐ後ろが数字の所は読まない。
'            和暦の英字は、すぐ前が英字の所では読まない。年が明治（1868年）より前のものは読まない。
' 引数:      s             - 読む文字
'            lngPos        - 読み始める位置
'            blnDigitsOnly - 数字だけの書き方も読むか
'            lngDay        - 読めた日（シリアル値）が入ります（戻り値として設定されます）
'            lngNext       - 日付の次の文字の位置が入ります（戻り値として設定されます）
' 戻り値:    読めれば True
'================================================================================
Private Function ReadDateAt(ByVal s As String, ByVal lngPos As Long, ByVal blnDigitsOnly As Boolean, _
                            ByRef lngDay As Long, ByRef lngNext As Long) As Boolean
    Dim p As Long
    Dim strRun As String
    Dim lngYear As Long
    Dim lngMonth As Long
    Dim lngDate As Long
    Dim lngEraStart As Long
    Dim strTime As String

    ' すぐ前が数字の所からは読まない（「12024/9/1」の途中から読まない）
    If lngPos > 1 Then
        If Mid$(s, lngPos - 1, 1) Like "[0-9]" Then Exit Function
    End If
    p = lngPos

    If Mid$(s, p, 1) Like "[0-9]" Then
        strRun = DigitRun(s, p)
        If Len(strRun) = 4 Then
            ' 西暦（年の4桁の後に区切り）
            lngYear = CLng(strRun)
            p = p + 4
            If Not ReadMonthDay(s, p, lngMonth, lngDate) Then Exit Function
        ElseIf blnDigitsOnly And (Len(strRun) = 8 Or Len(strRun) = 12 Or Len(strRun) = 14) Then
            ' 数字だけ（12桁・14桁は、後ろが時刻として読めるときだけ）
            lngYear = CLng(Left$(strRun, 4))
            lngMonth = CLng(Mid$(strRun, 5, 2))
            lngDate = CLng(Mid$(strRun, 7, 2))
            If Len(strRun) > 8 Then
                strTime = Mid$(strRun, 9) & "00"
                If CLng(Left$(strTime, 2)) > 23 Or CLng(Mid$(strTime, 3, 2)) > 59 Or CLng(Mid$(strTime, 5, 2)) > 59 Then Exit Function
            End If
            p = p + Len(strRun)
        Else
            Exit Function
        End If
    Else
        ' 和暦（すぐ前が英字の所では読まない。「AR6.9.1」の途中から読まない）
        If lngPos > 1 Then
            If Mid$(s, lngPos - 1, 1) Like "[A-Z]" Then Exit Function
        End If
        Select Case Mid$(s, p, 2)
            Case "明治": lngEraStart = 1868
            Case "大正": lngEraStart = 1912
            Case "昭和": lngEraStart = 1926
            Case "平成": lngEraStart = 1989
            Case "令和": lngEraStart = 2019
        End Select
        If lngEraStart <> 0 Then
            p = p + 2
        Else
            Select Case Mid$(s, p, 1)
                Case "M": lngEraStart = 1868
                Case "T": lngEraStart = 1912
                Case "S": lngEraStart = 1926
                Case "H": lngEraStart = 1989
                Case "R": lngEraStart = 2019
                Case Else: Exit Function
            End Select
            p = p + 1
        End If
        p = SkipSpaces(s, p)
        ' 年（1桁か2桁の数字か「元」）
        If Mid$(s, p, 1) = "元" Then
            lngYear = lngEraStart
            p = p + 1
        Else
            strRun = DigitRun(s, p)
            If Len(strRun) < 1 Or Len(strRun) > 2 Then Exit Function
            lngYear = lngEraStart + CLng(strRun) - 1
            p = p + Len(strRun)
        End If
        If Not ReadMonthDay(s, p, lngMonth, lngDate) Then Exit Function
    End If

    ' 日付として正しいか（2024/2/30 などは読まない）。明治より前の年は読まない
    If lngYear < DATE_OLDEST_YEAR Or lngYear > 9999 Then Exit Function
    If lngMonth < 1 Or lngMonth > 12 Or lngDate < 1 Or lngDate > 31 Then Exit Function
    If Day(DateSerial(lngYear, lngMonth, lngDate)) <> lngDate Then Exit Function

    lngDay = CLng(DateSerial(lngYear, lngMonth, lngDate))
    lngNext = p
    ReadDateAt = True
End Function

'================================================================================
' 関数:      ReadMonthDay
' 機能:      年の後ろの「区切り・月・区切り・日」を読みます（ReadDateAt の続き）。
' 概要:      年と月の区切りは「/」「-」「.」「年」、月と日の区切りは「/」「-」「.」「月」とします。
'            月・日は1桁か2桁で、日のすぐ後ろが数字の所は読みません。
' 引数:      s        - 読む文字
'            p        - 年の次の位置。読めたら、日の次の位置になります
'            lngMonth - 月が入ります
'            lngDate  - 日が入ります
' 戻り値:    読めれば True
'================================================================================
Private Function ReadMonthDay(ByVal s As String, ByRef p As Long, ByRef lngMonth As Long, ByRef lngDate As Long) As Boolean
    Dim q As Long
    Dim strRun As String

    q = SkipSpaces(s, p)
    If Not (Mid$(s, q, 1) Like "[/.年-]") Then Exit Function
    q = SkipSpaces(s, q + 1)
    strRun = DigitRun(s, q)
    If Len(strRun) < 1 Or Len(strRun) > 2 Then Exit Function
    lngMonth = CLng(strRun)
    q = SkipSpaces(s, q + Len(strRun))
    If Not (Mid$(s, q, 1) Like "[/.月-]") Then Exit Function
    q = SkipSpaces(s, q + 1)
    strRun = DigitRun(s, q)
    ' 日の後ろに数字が続く所（2024/9/10 を 2024/9/1 と読むなど）は、3桁以上になるので読まない
    If Len(strRun) < 1 Or Len(strRun) > 2 Then Exit Function
    lngDate = CLng(strRun)
    p = q + Len(strRun)
    ReadMonthDay = True
End Function

'================================================================================
' 関数:      DigitRun
' 機能:      決めた位置から続く数字（半角）を返します。数字でなければ "" を返します。
'================================================================================
Private Function DigitRun(ByVal s As String, ByVal p As Long) As String
    Dim q As Long
    q = p
    Do While Mid$(s, q, 1) Like "[0-9]"
        q = q + 1
    Loop
    DigitRun = Mid$(s, p, q - p)
End Function

'================================================================================
' 関数:      SkipSpaces
' 機能:      決めた位置から続く空白を飛ばし、空白でない最初の位置を返します。
'================================================================================
Private Function SkipSpaces(ByVal s As String, ByVal p As Long) As Long
    Do While Mid$(s, p, 1) = " "
        p = p + 1
    Loop
    SkipSpaces = p
End Function

'================================================================================
' 関数:      HasDateText
' 機能:      文字の中に、日付の文字が、前後に数字が続かない形であるかを調べます。
' 概要:      「2024/9/1」で「2024/9/10」や「2024/9/17」に当てないために使います。
'            日付の文字の頭が数字なら、すぐ前が数字でないこと（「09/10」のように、頭に付けた「0」はよい）、
'            お尻が数字なら、すぐ後ろが数字でないことを確かめます。全角の数字も数字とみなします。
' 引数:      strText - 調べる文字（セルの値）
'            strDate - 探す日付の文字（ワイルドカードの記号を含まないこと）
' 戻り値:    見つかれば True
'================================================================================
Private Function HasDateText(ByVal strText As String, ByVal strDate As String) As Boolean
    Dim strHead As String
    Dim strTail As String

    ' 日付の文字が含まれていなければ、前後を調べるまでもない（多くのセルはここで終わるので、速くなる）
    If InStr(strText, strDate) = 0 Then Exit Function

    strHead = "*"
    strTail = "*"
    If strDate Like "[0-9０-９]*" Then strHead = "*[!0-9０-９]"
    If strDate Like "*[0-9０-９]" Then strTail = "[!0-9０-９]*"
    ' 前後に空白を足し、セルの先頭・末尾にある日付も「前後が数字でない」形で比べられるようにする
    strText = " " & strText & " "

    If strText Like strHead & strDate & strTail Then
        HasDateText = True
    ElseIf strHead <> "*" Then
        ' 「9/10」で「2024/09/10」を見つける（頭に付けた「0」のすぐ前が数字でなければよい）
        HasDateText = strText Like strHead & "[0０]" & strDate & strTail
    End If
End Function

'================================================================================
' 関数:      NormalizeString
' 機能:      cstSettingsの設定に従って文字列を正規化します。
' 概要:      比較のために文字列を「最も単純な形」に変換します。
'================================================================================
Private Function NormalizeString(ByVal strInput As String) As String
    Dim s As String
    s = strInput
    
    ' --- 1. 異字体を区別しない設定の場合 (cstSettings参照) ---
    If cstSettings.ENABLE_IGNORE_VARIANT_CHAR Then
        ' (A) IVS (Ideographic Variation Sequence) の除去
        If InStr(s, ChrW(&HDB40)) > 0 Then
            Dim i As Long
            Dim newStr As String
            Dim c1 As String, c2 As String
            newStr = ""
            i = 1
            Do While i <= Len(s)
                c1 = Mid(s, i, 1)
                If i < Len(s) Then
                    c2 = Mid(s, i + 1, 1)
                    If c1 = ChrW(&HDB40) And (c2 >= ChrW(&HDD00) And c2 <= ChrW(&HDDEF)) Then
                        i = i + 2 ' IVSなのでスキップ
                    Else
                        newStr = newStr & c1
                        i = i + 1
                    End If
                Else
                    newStr = newStr & c1
                    i = i + 1
                End If
            Loop
            s = newStr
        End If
        
        ' (B) 従来の異字体の置換
        ' ア行
        s = Replace(s, "亞", "亜")
        s = Replace(s, "醫", "医")
        s = Replace(s, "榮", "栄")
        s = Replace(s, "惠", "恵")
        ' カ行
        s = Replace(s, "會", "会")
        s = Replace(s, "學", "学")
        s = Replace(s, "國", "国")
        s = Replace(s, "劍", "剣")
        s = Replace(s, "廣", "広")
        s = Replace(s, "舊", "旧")
        ' 上が「土」の「吉」（U+20BB7）は、VBEで書けない文字のため、サロゲートペアで指定する
        s = Replace(s, ChrW(&HD842) & ChrW(&HDFB7), "吉")
        ' サ行
        s = Replace(s, "齋", "斉")
        s = Replace(s, "齊", "斉")
        s = Replace(s, "斎", "斉")
        s = Replace(s, "櫻", "桜")
        s = Replace(s, "澤", "沢")
        s = Replace(s, "嶋", "島")
        s = Replace(s, "嶌", "島")
        s = Replace(s, "壽", "寿")
        s = Replace(s, "眞", "真")
        s = Replace(s, "穣", "穣")
        s = Replace(s, "穰", "穣")
        ' タ行
        s = Replace(s, "髙", "高")
        s = Replace(s, "瀧", "滝")
        s = Replace(s, "塚", "塚")
        s = Replace(s, "鐵", "鉄")
        s = Replace(s, "德", "徳")
        s = Replace(s, "冨", "富")
        s = Replace(s, "豐", "豊")
        ' ハ行
        s = Replace(s, "濱", "浜")
        s = Replace(s, "濵", "浜")
        s = Replace(s, "邉", "辺")
        s = Replace(s, "邊", "辺")
        s = Replace(s, "檜", "桧")
        s = Replace(s, "淵", "渕")
        s = Replace(s, "渕", "淵")
        ' マ行
        s = Replace(s, "萬", "万")
        s = Replace(s, "峯", "峰")
        s = Replace(s, "楳", "梅")
        ' ヤ行
        s = Replace(s, "藪", "薮")
        ' ラ行
        s = Replace(s, "龍", "竜")
        s = Replace(s, "隆", "隆")
        s = Replace(s, "禮", "礼")
        ' その他
        s = Replace(s, "﨑", "崎")
        s = Replace(s, "區", "区")
    End If
    
    ' --- 2. カナの統一と半角化（正規化のベース処理） ---
    ' 以下のいずれかの日本語正規化オプションが有効な場合、
    ' 一旦「全角カタカナ」→「半角」に変換することで、
    ' 濁点分離や小書き文字の処理を確実に実行できるようにします。
    If cstSettings.ENABLE_IGNORE_KANA_TYPE Or _
       cstSettings.ENABLE_IGNORE_DAKUTEN Or _
       cstSettings.ENABLE_IGNORE_SMALL_KANA Or _
       cstSettings.ENABLE_IGNORE_CHOON Or _
       cstSettings.ENABLE_IGNORE_WIDTH_CASE Then
       
        ' (1) カナ種統一が有効、または濁点等の処理が必要な場合はカタカナに寄せる
        If cstSettings.ENABLE_IGNORE_KANA_TYPE Or _
           cstSettings.ENABLE_IGNORE_DAKUTEN Or _
           cstSettings.ENABLE_IGNORE_SMALL_KANA Or _
           cstSettings.ENABLE_IGNORE_CHOON Then
            s = StrConv(s, vbKatakana)
        End If
        
        ' (2) 全て半角に変換（濁点分離のため必須）
        s = StrConv(s, vbNarrow)
        
        ' (3) 大文字小文字の区別なし設定なら大文字化
        If cstSettings.ENABLE_IGNORE_WIDTH_CASE Then
            s = UCase(s)
        End If
    End If

    ' --- 3. 濁点・半濁点の除去 ---
    If cstSettings.ENABLE_IGNORE_DAKUTEN Then
        ' 半角カタカナの濁点(ﾞ)・半濁点(ﾟ)を除去
        s = Replace(s, Chr(222), "")
        s = Replace(s, Chr(223), "")
    End If
    
    ' --- 4. 小書き文字を区別しない ---
    If cstSettings.ENABLE_IGNORE_SMALL_KANA Then
        ' 半角カタカナの小書きを大文字に置換
        s = Replace(s, "ｧ", "ｱ")
        s = Replace(s, "ｨ", "ｲ")
        s = Replace(s, "ｩ", "ｳ")
        s = Replace(s, "ｪ", "ｴ")
        s = Replace(s, "ｫ", "ｵ")
        s = Replace(s, "ｯ", "ﾂ")
        s = Replace(s, "ｬ", "ﾔ")
        s = Replace(s, "ｭ", "ﾕ")
        s = Replace(s, "ｮ", "ﾖ")
        ' 念のためワ行
        s = Replace(s, "ヮ", "ﾜ")
    End If

    ' --- 5. 長音（ー）を区別しない ---
    If cstSettings.ENABLE_IGNORE_CHOON Then
        ' 半角化済みなので、半角ハイフンと半角カナの長音を除去
        s = Replace(s, "-", "")       ' 半角マイナス/ハイフン
        s = Replace(s, Chr(176), "")  ' 半角カナの長音 (ｰ)
        s = Replace(s, "ー", "")      ' 全角長音 (念のため)
    End If
    
    NormalizeString = s
End Function
