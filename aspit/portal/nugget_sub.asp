<%
    option explicit
    Response.Buffer = True
%>
<!--#include file="include/db.inc"-->
<!--#include file="include/adovbs.inc"-->
<!--#include file="include/errors.inc"-->

<%
    Dim objCn               ' ADODB ConnectionƒIƒuƒWƒFƒNƒg
    Dim objRs               ' ADODB RecordsetƒIƒuƒWƒFƒNƒg
    Dim strSQL              ' SQL•¶Ý’èƒGƒŠƒA
    Dim strError            ' ƒGƒ‰[•¶Žš—ñ

    ' ˆ—“à—eŽw’è—p
    Dim intFLG
    Dim strTokoNO
    Dim intJob
    Dim intRiyoKBN

    intFLG = Request("flg")
    strTokoNO = Request("no")
    intJob = Request("job")
    intRiyoKBN = Session("ComType")

    ' ˆ—”»’è
    If intFLG = 11 Then
        ' ŒÂlî•ñ
        If intRiyoKBN = 1 Then
            Session("LinkType") = "‰ïˆõî•ñƒƒ“ƒeƒiƒ“ƒX"
            'Rev 9.4.16
            'Response.Redirect "../MNT/MNTIchiranBeforeJoken.asp"
            Response.Redirect "../MNT/default.asp"
        Else
            Session("LinkType") = "‰ïˆõî•ñ"
            'Rev 9.4.16
            'Response.Redirect "../PWD/PWD01Enquete.asp"
            Response.Redirect "../MNT/passkoushin.asp"
        End If
    ElseIf intFLG = 12 Then
        ' ƒAƒhƒŒƒX’ 
        Session("LinkType") = "ƒAƒhƒŒƒXŒŸõ"
        Response.Redirect "../ADR/ADRIchiranBeforeJoken.asp"
    ElseIf intFLG = 13 Then
        ' ‚æ‚­‚ ‚é‚p•‚`
        Session("LinkType") = ""
        Response.Redirect ""
    ElseIf intFLG = 14 Then
        ' ƒAƒhƒŒƒX’ 
        Session("LinkType") = "ƒ_ƒEƒ“ƒ[ƒh"
        Response.Redirect "../PDL/PDLIchiran.asp"
    ElseIf intFLG = 21 Then
        ' ASPIT‚©‚ç‚Ì‚¨’m‚ç‚¹
        Session("LinkType") = "‚`‚r‚o‚h‚s‚©‚ç‚Ì‚¨’m‚ç‚¹"
        If intJob = 1 Then
            Session("sql_download") = "select * from M_‚¨’m‚ç‚¹ order by ŒfÚŠJŽn“ú desc"
        Else
            Session("sql_download") = "select * from M_‚¨’m‚ç‚¹ where ŒfÚŠJŽn“ú <= '" & Date & "' and ŒfÚI—¹“ú >= '" & Date & "' order by ŒfÚŠJŽn“ú desc"
        End If
        Response.Redirect "../OSI/OSIShosai.asp?Code=" & strTokoNO
    ElseIf intFLG = 22 Then
        ' ŒfŽ¦”ÂŠeŽí
        Select Case CStr(intRiyoKBN)
            Case "1"
                ' ASPITŠÇ—ŽÒ
                If intJob = 1 Then
                    Session("LinkType") = "Žæˆøæ—l‚Ö‚Ì–â‚¢‡‚í‚¹"
                    Session("sql_download") = "select * from M_ŒfŽ¦”ÂV‹K where ŒfŽ¦”ÂŽí—Þ = 0 order by “Še“ú desc"
                    Response.Redirect "../KEI/KEIShosai.asp?code=" & strTokoNO
                ElseIf intJob = 2 Then
                    Session("LinkType") = "ŠOHŠé‹Æ—l‚Ö‚Ì‚¨’m‚ç‚¹"
                    Session("sql_download") = "select * from M_ŒfŽ¦”ÂV‹K where ŒfŽ¦”ÂŽí—Þ = 2 order by “Še“ú desc"
                    Response.Redirect "../KEI/KEIShosai.asp?code=" & strTokoNO
                ElseIf intJob = 3 Then
                    Session("LinkType") = "–{•”‚©‚ç‚Ì‚¨’m‚ç‚¹"
                    Session("sql_download") = "select * from M_ŒfŽ¦”ÂV‹K where ŒfŽ¦”ÂŽí—Þ = 1 order by “Še“ú desc"
                    Response.Redirect "../KEI/KEIShosai.asp?code=" & strTokoNO
                End If
            Case "3"
                ' ŠOHŠé‹Æ–{•”
                If intJob = 1 Then
                    Session("LinkType") = "Žæˆøæ—l‚Ö‚Ì–â‚¢‡‚í‚¹"
                    Session("sql_download") = "select * from M_ŒfŽ¦”ÂV‹K where Šé‹ÆCD = " & Session("ComCD") & " and ŒfŽ¦”ÂŽí—Þ = 0 order by “Še“ú desc"
                    Response.Redirect "../KEI/KEIShosai.asp?code=" & strTokoNO
                ElseIf intJob = 2 Then
                    Session("LinkType") = "Žæˆøæ—l‚©‚ç‚Ì‚¨’m‚ç‚¹"
                    Session("sql_download") = "select * from M_ŒfŽ¦”ÂV‹K where ‘ÎÛŠé‹ÆCD = " & Session("ComCD") & " and ŒfŽ¦”ÂŽí—Þ = 2 order by “Še“ú desc"
                    Response.Redirect "../KEI/KEIShosai.asp?code=" & strTokoNO
                ElseIf intJob = 3 Then
                    Session("LinkType") = "–{•”‚©‚ç‚Ì‚¨’m‚ç‚¹"
                    Session("sql_download") = "select * from M_ŒfŽ¦”ÂV‹K where Šé‹ÆCD = " & Session("ComCD") & " and ŒfŽ¦”ÂŽí—Þ = 1 order by “Še“ú desc"
                    Response.Redirect "../KEI/KEIShosai.asp?code=" & strTokoNO
                End If
            Case "4"
                ' ŠOHŠé‹Æ“X•Ü
                If intJob = 1 Then
                    Session("LinkType") = "–{•”‚©‚ç‚Ì‚¨’m‚ç‚¹"
                    Session("sql_download") = "select * from M_ŒfŽ¦”ÂV‹K where Šé‹ÆCD = " & Session("ComCD") & " and ŒfŽ¦”ÂŽí—Þ = 1 order by “Še“ú desc"
                    Response.Redirect "../KEI/KEIShosai.asp?code=" & strTokoNO
                End If
            Case "2"
                ' Žæˆøæ
                If intJob = 1 Then
                    Session("LinkType") = "ŠOHŠé‹Æ—l‚©‚ç‚Ì–â‚¢‡‚í‚¹"
                    Session("sql_download") = "select * from M_ŒfŽ¦”ÂV‹K where ‘ÎÛŠé‹ÆCD = " & Session("ComCD") & " and ŒfŽ¦”ÂŽí—Þ = 0 order by “Še“ú desc"
                    Response.Redirect "../KEI/KEIShosai.asp?code=" & strTokoNO
                ElseIf intJob = 2 Then
                    Session("LinkType") = "ŠOHŠé‹Æ—l‚Ö‚Ì‚¨’m‚ç‚¹"
                    Session("sql_download") = "select * from M_ŒfŽ¦”ÂV‹K where Šé‹ÆCD = " & Session("ComCD") & " and ŒfŽ¦”ÂŽí—Þ = 2 order by “Še“ú desc"
                    Response.Redirect "../KEI/KEIShosai.asp?code=" & strTokoNO
                End If
        End Select
    Else
        Select Case CStr(intRiyoKBN)
            Case "1"
                ' ASPITŠÇ—ŽÒ
                Select Case intFLG
                    Case 1
                        ' ASPIT‚©‚ç‚Ì‚¨’m‚ç‚¹
                        Session("LinkType") = "‚`‚r‚o‚h‚s‚©‚ç‚Ì‚¨’m‚ç‚¹"
                        Response.Redirect "../OSI/OSIIchiranBeforeJoken.asp"
                    Case 2
                        ' Žæˆøæ—l‚Ö‚Ì–â‚¢‡‚í‚¹
                        Session("LinkType") = "Žæˆøæ—l‚Ö‚Ì–â‚¢‡‚í‚¹"
                        Response.Redirect "../KEI/KEIIchiranBeforeJoken.asp"
                    Case 3
                        ' ŠOHŠé‹Æ—l‚Ö‚Ì‚¨’m‚ç‚¹
                        Session("LinkType") = "ŠOHŠé‹Æ—l‚Ö‚Ì‚¨’m‚ç‚¹"
                        Response.Redirect "../KEI/KEIIchiranBeforeJoken.asp"
                    Case 4
                        ' –{•”‚©‚ç‚Ì‚¨’m‚ç‚¹
                        Session("LinkType") = "–{•”‚©‚ç‚Ì‚¨’m‚ç‚¹"
                        Response.Redirect "../KEI/KEIIchiranBeforeJoken.asp"
                    Case 5
                        ' “dŽq‰ï‹cŽº
                        Session("LinkType") = "“dŽq‰ï‹cŽº"
                        Response.Redirect "../DEN/DENIchiranBeforeJoken.asp"
                    Case Else
                        ' ‹Lq‚È‚µ
                End Select
            Case "3"
                ' –{•”
                Select Case intFLG
                    Case 1
                        ' ASPIT‚©‚ç‚Ì‚¨’m‚ç‚¹
                        Session("LinkType") = "‚`‚r‚o‚h‚s‚©‚ç‚Ì‚¨’m‚ç‚¹"
                        Response.Redirect "../OSI/OSIIchiranBeforeJoken.asp"
                    Case 2
                        ' Žæˆøæ—l‚Ö‚Ì–â‚¢‡‚í‚¹
                        Session("LinkType") = "Žæˆøæ—l‚Ö‚Ì–â‚¢‡‚í‚¹"
                        Response.Redirect "../KEI/KEIIchiranBeforeJoken.asp"
                    Case 3
                        ' Žæˆøæ—l‚©‚ç‚Ì‚¨’m‚ç‚¹
                        Session("LinkType") = "Žæˆøæ—l‚©‚ç‚Ì‚¨’m‚ç‚¹"
                        Response.Redirect "../KEI/KEIIchiranBeforeJoken.asp"
                    Case 4
                        ' –{•”‚©‚ç‚Ì‚¨’m‚ç‚¹
                        Session("LinkType") = "–{•”‚©‚ç‚Ì‚¨’m‚ç‚¹"
                        Response.Redirect "../KEI/KEIIchiranBeforeJoken.asp"
                    Case 5
                        ' “dŽq‰ï‹cŽº
                        Session("LinkType") = "“dŽq‰ï‹cŽº"
                        Response.Redirect "../DEN/DENIchiranBeforeJoken.asp"
                    Case Else
                        ' ‹Lq‚È‚µ
                End Select
            Case "4"
                ' “X•Ü
                Select Case intFLG
                    Case 1
                        ' ASPIT‚©‚ç‚Ì‚¨’m‚ç‚¹
                        Session("LinkType") = "‚`‚r‚o‚h‚s‚©‚ç‚Ì‚¨’m‚ç‚¹"
                        Response.Redirect "../OSI/OSIIchiranBeforeJoken.asp"
                    Case 2
                        ' –{•”‚©‚ç‚Ì‚¨’m‚ç‚¹
                        Session("LinkType") = "–{•”‚©‚ç‚Ì‚¨’m‚ç‚¹"
                        Response.Redirect "../KEI/KEIIchiranBeforeJoken.asp"
                    Case 3
                        ' “dŽq‰ï‹cŽº
                        Session("LinkType") = "“dŽq‰ï‹cŽº"
                        Response.Redirect "../DEN/DENIchiranBeforeJoken.asp"
                    Case Else
                        ' ‹Lq‚È‚µ
                End Select
            Case "2"
                ' Žæˆøæ
                Select Case intFLG
                    Case 1
                        ' ASPIT‚©‚ç‚Ì‚¨’m‚ç‚¹
                        Session("LinkType") = "‚`‚r‚o‚h‚s‚©‚ç‚Ì‚¨’m‚ç‚¹"
                        Response.Redirect "../OSI/OSIIchiranBeforeJoken.asp"
                    Case 2
                        ' ŠOHŠé‹Æ—l‚©‚ç‚Ì–â‚¢‡‚í‚¹
                        Session("LinkType") = "ŠOHŠé‹Æ—l‚©‚ç‚Ì–â‚¢‡‚í‚¹"
                        Response.Redirect "../KEI/KEIIchiranBeforeJoken.asp"
                    Case 3
                        ' ŠOHŠé‹Æ—l‚Ö‚Ì‚¨’m‚ç‚¹
                        Session("LinkType") = "ŠOHŠé‹Æ—l‚Ö‚Ì‚¨’m‚ç‚¹"
                        Response.Redirect "../KEI/KEIIchiranBeforeJoken.asp"
                    Case Else
                        ' ‹Lq‚È‚µ
                End Select
            Case Else
                ' ‹Lq‚È‚µ
        End Select
    End If
%>
