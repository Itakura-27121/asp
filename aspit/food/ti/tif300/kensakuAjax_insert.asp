<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.asp‚ÆŒÂ•ÊINCLUDE‚ğ‹LÚ‚·‚é‚±‚Æ)
'************************************************************************
%>
<!--#INCLUDE FILE="../tif300/include_ajax.asp"-->

<%
Response.Clear()
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : kensakuAjax_insert.asp
'*  ‹@”\ŠT—v    : “o˜^ˆ—‚Ìajaxˆ—
'*  ”õl        : 
'*  XV—š—ğ    : Rev 14.12.16 V‹Kì¬ by “¡–{
'************************************************************************
    Dim objBASP
    Dim apintKoshinKensu
	Set objBASP = Server.CreateObject("BASP21")
	
	Call csMonitorLog("kensakuAjax_insert.asp", "START")
	
    '--------------------------------------------------------
    ' ƒZƒbƒVƒ‡ƒ“ƒ`ƒFƒbƒN
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POST‚³‚ê‚½’l‚ğæ“¾
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName         = apRequestDataMap.GetStr("strLogName")
    apintResultCode      = G_CON_RESULT_CODE_NG

    apstrTenpoCdBfr             = apRequestDataMap.GetStr("intTenpo")           'ˆÚsŒ³“X•ÜCD
    apstrTenpoCdAft             = apRequestDataMap.GetStr("intTenpo2")          'ˆÚsæ“X•ÜCD
    apstrAreaCdBfr              = apRequestDataMap.GetStr("hidAreaSelect_Bfr")  'ˆÚsŒ³’nˆæCD
    apstrAreaCdAft              = apRequestDataMap.GetStr("hidAreaSelect_Aft")  'ˆÚsæ’nˆæCD
    apstrWorkCreateDate         = cfSetDatetime()
    
    apintKounyuFlg              = apRequestDataMap.GetInt("chkKounyuFlg",1)
    apintClaimFlg               = apRequestDataMap.GetInt("chkClaimFlg",1)
    apintBikouFlg               = apRequestDataMap.GetInt("chkBikouFlg",1)
    apintBikou2Flg              = apRequestDataMap.GetInt("chkBikou2Flg",1)
    
    
    '--------------------------------------------------
    ' DBÚ‘±
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' ƒƒCƒ“ˆ—
    '--------------------------------------------------
    Call asMain()
    
    '--------------------------------------------------
    ' DBÚ‘±‰ğœ
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' •Ô‹pƒf[ƒ^ì¬
    '--------------------------------------------------------
    Call asCreateJSON_MeisaiUpdate()
    
	Call csMonitorLog("kensakuAjax_insert.asp", "END")
    
Sub asMain()
'************************************************************************
'*  ŠÖ”–¼      : Sub asMain()
'*  ‹@”\ŠT—v    : ƒƒCƒ“ˆ—
'*  ˆø”        : –³‚µ
'*  ”õl        : 
'*  XV—š—ğ    : Rev 14.12.16 V‹Kì¬ by “¡–{
'************************************************************************

    '--------------------------------------------------------
    ' ‘I‘ğ•\¦‡Ë“X•ÜCD‚Ö
    '--------------------------------------------------------
    apstrTenpoCdBfr = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", aplngLogonKigyoCd, apstrTenpoCdBfr, apblnConst_DebugMode)
    apstrTenpoCdAft = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", aplngLogonKigyoCd, apstrTenpoCdAft, apblnConst_DebugMode)
    
    '--------------------------------------------------------
    ' ˆÚsæ“X•Ü‚ÌŒÚ‹qCDÅ‘å’l‚ğæ“¾
    '--------------------------------------------------------
    If Not afGetLastKokyakuCD() Then
    	Exit Sub
    End If
    
    objConn.BeginTrans
    
    '--------------------------------------------------------
    ' Àƒe[ƒuƒ‹‚Ö‚Ì“o˜^
    '--------------------------------------------------------
    If Not afInsertTable() Then
    	objConn.RollbackTrans
        Exit Sub
    End If
    
    objConn.CommitTrans
    
    apintResultCode      = G_CON_RESULT_CODE_SUCCESSFUL
    
End Sub


Function afGetLastKokyakuCD()
'************************************************************************
'*  ŠÖ”–¼      : Function afGetLastKokyakuCD
'*  ‹@”\ŠT—v    : ˆÚsæ“X•Ü‚ÌŒÚ‹qCDÅ‘å’l‚ğæ“¾
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íAFalse:ˆÙí
'*  ”õl        :
'*  XV—š—ğ    : Rev 14.12.16 V‹Kì¬ by “¡–{
'************************************************************************
	Dim xSql
    Dim xParameterList
	
	afGetLastKokyakuCD = False

    Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT MAX(ŒÚ‹qCD)"
	xSql = xSql & " FROM I_ŒÚ‹q"
	xSql = xSql & " WHERE I_ŒÚ‹q.Šé‹ÆCD = ? "
	xSql = xSql & "  AND I_ŒÚ‹q.“X•ÜCD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'Šé‹ÆCD, numeric(8, 0)
    Call xParameterList.AddNumeric(apstrTenpoCdAft, 8, 0)       '“X•ÜCD, numeric(8, 0)
    
    Select Case cfGetSearchData_Param(xSql, xParameterList, apintLastKokyakuNum, "afGetWorkDataList_Bfr(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        apintLastKokyakuNum = 0
    Case Else
        'SQL_SUCCESS
    End Select
    
    If( ISNULL(apintLastKokyakuNum) = True )Then
    	apintLastKokyakuNum = 0
    End If
    
    Set xParameterList = Nothing
	
	afGetLastKokyakuCD = True	
	
End Function


Function afInsertTable()
'************************************************************************
'*  ŠÖ”–¼      : Function afInsertTable
'*  ‹@”\ŠT—v    : Àƒe[ƒuƒ‹‚Ö‚Ì“o˜^
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íAFalse:ˆÙí
'*  ”õl        :
'*  XV—š—ğ    : Rev 14.12.16 V‹Kì¬ by “¡–{
'************************************************************************
    
    afInsertTable = False
    
    '“o˜^‚PFI_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q
    If Not afInsert_IkouRireki_Kokyaku Then
    	Exit Function
    End If
    
    '“o˜^‚QFI_ŒÚ‹q
    If Not afInsert_I_Kokyaku Then
    	Exit Function
    End If
    
    '“o˜^‚RFI_ŒÚ‹q—š—ğ
    If Not afInsert_I_KokyakuRireki Then
    	Exit Function
    End If
    
    '“o˜^‚SFI_ŒÚ‹q»ÌŞ
    If Not afInsert_I_KokyakuSub Then
    	Exit Function
    End If
    
    '“o˜^‚TFI_ŒÚ‹q»ÌŞ2
    If Not afInsert_I_KokyakuSub2 Then
    	Exit Function
    End If
    
    '“o˜^‚UFI_ŒÚ‹qˆÚs—š—ğ_’nˆæ
    If Not afInsert_IkouRireki_Area Then
    	Exit Function
    End If
    
    afInsertTable = True
    
End Function


Function afInsert_IkouRireki_Kokyaku()
'************************************************************************
'*  ŠÖ”–¼      : Function afInsert_IkouRireki_Kokyaku
'*  ‹@”\ŠT—v    : “o˜^‚PFI_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q‚Ö‚Ì“o˜^
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íAFalse:ˆÙí
'*  ”õl        :
'*  XV—š—ğ    : Rev 14.12.16 V‹Kì¬ by “¡–{
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afInsert_IkouRireki_Kokyaku = False
    
	Call csMonitorLog("kensakuAjax_insert.asp", "afInsert_IkouRireki_Kokyaku")
    
    Set xParameterList = New ParameterList
    'SQL•¶
    xSql = ""
    xSql = xSql & "INSERT INTO [I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q] "
	xSql = xSql & "("
	xSql = xSql & "  [ˆÚs“ú]"
	xSql = xSql & " ,[Šé‹ÆCD]"
	xSql = xSql & " ,[ˆÚsŒ³“X•ÜCD]"
	xSql = xSql & " ,[ˆÚsŒ³’nˆæCD]"
	xSql = xSql & " ,[ˆÚsŒ³ŒÚ‹qCD]"
	xSql = xSql & " ,[ˆÚsæ“X•ÜCD]"
	xSql = xSql & " ,[ˆÚsæ’nˆæCD]"
	xSql = xSql & " ,[ˆÚsæŒÚ‹qCD]"
	xSql = xSql & " ,[Õ°»ŞID]"
	xSql = xSql & " ,[XV“ú•t]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [ˆÚs“ú]"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         'ì¬“ú, varchar(19)
    xSql = xSql & ",I_ŒÚ‹q.[Šé‹ÆCD]"
    xSql = xSql & ",I_ŒÚ‹q.[“X•ÜCD]"
    xSql = xSql & ",I_ŒÚ‹q.[’nˆæCD]"
    xSql = xSql & ",I_ŒÚ‹q.[ŒÚ‹qCD]"
    xSql = xSql & ", ? AS [ˆÚsæ“X•ÜCD]"
    xSql = xSql & ", ? AS [ˆÚsæ’nˆæCD]"
    Call xParameterList.AddNumeric(apstrTenpoCdAft, 8, 0)           '“X•ÜCD, numeric(8, 0)
    Call xParameterList.AddNumeric(apstrAreaCdAft , 8, 0)           '’nˆæCD, numeric(8, 0)
    xSql = xSql & ",ROW_NUMBER() over (ORDER BY ŒÚ‹qCD) + ? AS [ˆÚsæŒÚ‹qCD]"
    Call xParameterList.AddNumeric(apintLastKokyakuNum, 8, 0)         'ŒÚ‹qÅI”Ô”, numeric(8, 0)
	xSql = xSql & ",? AS Õ°»ŞID"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)	'Õ°»ŞID
	xSql = xSql & ",? AS XV“ú•t"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         'ì¬“ú, varchar(19)
    xSql = xSql & " FROM I_ŒÚ‹q "
    xSql = xSql & " LEFT JOIN M_“X•ÜZŠ"
    xSql = xSql & " ON I_ŒÚ‹q.Šé‹ÆCD = M_“X•ÜZŠ.Šé‹ÆCD "
    xSql = xSql & " AND I_ŒÚ‹q.“X•ÜCD = M_“X•ÜZŠ.“X•ÜCD "
    xSql = xSql & " AND I_ŒÚ‹q.’nˆæCD = M_“X•ÜZŠ.’nˆæCD "
    xSql = xSql & " WHERE I_ŒÚ‹q.Šé‹ÆCD = ? "
    xSql = xSql & "   AND I_ŒÚ‹q.“X•ÜCD = ? "
    xSql = xSql & "   AND M_“X•ÜZŠ.’nˆæCD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         'Šé‹ÆCD, numeric(8, 0)
    Call xParameterList.AddNumeric(apstrTenpoCdBfr, 8, 0)           '“X•ÜCD, numeric(8, 0)
    Call xParameterList.AddNumeric(apstrAreaCdBfr , 8, 0)           '’nˆæCD, numeric(8, 0)
    
	Call csSQLMonitorLog("kensakuAjax_insert.asp", "afInsert_IkouRireki_Kokyaku", xSql, xParameterList)
    
    'INSERTÀs
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsert_IkouRireki_Kokyaku(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afInsert_IkouRireki_Kokyaku = True
    
End Function




Function afInsert_I_Kokyaku()
'************************************************************************
'*  ŠÖ”–¼      : Function afInsert_I_Kokyaku
'*  ‹@”\ŠT—v    : “o˜^‚QFI_ŒÚ‹q‚Ö‚Ì“o˜^
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íAFalse:ˆÙí
'*  ”õl        :
'*  XV—š—ğ    : Rev 14.12.16 V‹Kì¬ by “¡–{
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afInsert_I_Kokyaku = False
    
	Call csMonitorLog("kensakuAjax_insert.asp", "afInsert_I_Kokyaku")
    
    Set xParameterList = New ParameterList
    'SQL•¶
    xSql = ""
    xSql = xSql & "INSERT INTO [I_ŒÚ‹q] "
	xSql = xSql & "("
	xSql = xSql & " [Šé‹ÆCD]"
	xSql = xSql & ",[“X•ÜCD]"
	xSql = xSql & ",[ŒÚ‹qCD]"
	xSql = xSql & ",[–¼]"
	xSql = xSql & ",[¶Å–¼]"
	xSql = xSql & ",[«•Ê]"
	xSql = xSql & ",[¶”NŒ“ú]"
	xSql = xSql & ",[—X•Ö”Ô†]"
	xSql = xSql & ",[ZŠ]"
	xSql = xSql & ",[’nˆæCD]"
	xSql = xSql & ",[“s“¹•{Œ§]"
	xSql = xSql & ",[s‹æ’¬‘º]"
	xSql = xSql & ",[’¬ˆæ]"
	xSql = xSql & ",[Ïİ¼®İ–¼]"
	xSql = xSql & ",[†”]"
	xSql = xSql & ",[“d˜b”Ô†]"
	xSql = xSql & ",[FAX”Ô†]"
	xSql = xSql & ",[Œg‘Ñ“d˜b]"
	xSql = xSql & ",[Ò°Ù±ÄŞÚ½]"
	xSql = xSql & ",[‹L”OCD]"
	xSql = xSql & ",[‹L”O“ú]"
	xSql = xSql & ",[–@lŒÂl‹æ•ª]"
	xSql = xSql & ",[‰ïĞ–¼]"
	xSql = xSql & ",[¶Å‰ïĞ–¼]"
	xSql = xSql & ",[Œ¨‘]"
	xSql = xSql & ",[•”]"
	xSql = xSql & ",[–ğE]"
	xSql = xSql & ",[“àü]"
	xSql = xSql & ",[ŒÚ‹q‹æ•ª]"
	xSql = xSql & ",[¢‘Ñå‹æ•ª]"
	xSql = xSql & ",[DM‹æ•ª]"
	xSql = xSql & ",[’S“–ÒCD]"
	xSql = xSql & ",[ÒÓ]"
	xSql = xSql & ",[ÒÓ2]"
	xSql = xSql & ",[“o˜^“ú•t]"
	xSql = xSql & ",[–@l’S“–Ò]"
	xSql = xSql & ",[’n}î•ñ]"
	xSql = xSql & ",[Õ°»ŞID]"
	xSql = xSql & ",[XV“ú•t]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
	xSql = xSql & " I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.[Šé‹ÆCD]"
	xSql = xSql & ",I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.[ˆÚsæ“X•ÜCD]"
	xSql = xSql & ",I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.[ˆÚsæŒÚ‹qCD]"
	xSql = xSql & ",I_ŒÚ‹q.[–¼]"
	xSql = xSql & ",I_ŒÚ‹q.[¶Å–¼]"
	xSql = xSql & ",I_ŒÚ‹q.[«•Ê]"
	xSql = xSql & ",I_ŒÚ‹q.[¶”NŒ“ú]"
	xSql = xSql & ",I_ŒÚ‹q.[—X•Ö”Ô†]"
	xSql = xSql & ",I_ŒÚ‹q.[ZŠ]"
	xSql = xSql & ",I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.[ˆÚsæ’nˆæCD]"
	xSql = xSql & ",I_ŒÚ‹q.[“s“¹•{Œ§]"
	xSql = xSql & ",I_ŒÚ‹q.[s‹æ’¬‘º]"
	xSql = xSql & ",I_ŒÚ‹q.[’¬ˆæ]"
	xSql = xSql & ",I_ŒÚ‹q.[Ïİ¼®İ–¼]"
	xSql = xSql & ",I_ŒÚ‹q.[†”]"
	xSql = xSql & ",I_ŒÚ‹q.[“d˜b”Ô†]"
	xSql = xSql & ",I_ŒÚ‹q.[FAX”Ô†]"
	xSql = xSql & ",I_ŒÚ‹q.[Œg‘Ñ“d˜b]"
	xSql = xSql & ",I_ŒÚ‹q.[Ò°Ù±ÄŞÚ½]"
	xSql = xSql & ",I_ŒÚ‹q.[‹L”OCD]"
	xSql = xSql & ",I_ŒÚ‹q.[‹L”O“ú]"
	xSql = xSql & ",I_ŒÚ‹q.[–@lŒÂl‹æ•ª]"
	xSql = xSql & ",I_ŒÚ‹q.[‰ïĞ–¼]"
	xSql = xSql & ",I_ŒÚ‹q.[¶Å‰ïĞ–¼]"
	xSql = xSql & ",I_ŒÚ‹q.[Œ¨‘]"
	xSql = xSql & ",I_ŒÚ‹q.[•”]"
	xSql = xSql & ",I_ŒÚ‹q.[–ğE]"
	xSql = xSql & ",I_ŒÚ‹q.[“àü]"
	xSql = xSql & ",I_ŒÚ‹q.[ŒÚ‹q‹æ•ª]"
	xSql = xSql & ",I_ŒÚ‹q.[¢‘Ñå‹æ•ª]"
	xSql = xSql & ",I_ŒÚ‹q.[DM‹æ•ª]"
	xSql = xSql & ",I_ŒÚ‹q.[’S“–ÒCD]"
	If( apintBikouFlg = 1 )Then
		xSql = xSql & ",I_ŒÚ‹q.[ÒÓ]"
	Else
		xSql = xSql & ",'' AS ÒÓ "
	End If
	If( apintBikou2Flg = 1 )Then
		xSql = xSql & ",I_ŒÚ‹q.[ÒÓ2]"
	Else
		xSql = xSql & ",'' AS ÒÓ2 "
	End If
	xSql = xSql & ",I_ŒÚ‹q.[“o˜^“ú•t]"
	xSql = xSql & ",I_ŒÚ‹q.[–@l’S“–Ò]"
	xSql = xSql & ",I_ŒÚ‹q.[’n}î•ñ]"
	xSql = xSql & ",? AS Õ°»ŞID"
	xSql = xSql & ",? AS XV“ú•t"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)	'Õ°»ŞID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         'ì¬“ú, varchar(19)
    
    xSql = xSql & " FROM I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q "
    xSql = xSql & " INNER JOIN I_ŒÚ‹q "
    xSql = xSql & "   ON I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.Šé‹ÆCD = I_ŒÚ‹q.Šé‹ÆCD "
    xSql = xSql & "  AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsŒ³“X•ÜCD = I_ŒÚ‹q.“X•ÜCD "
    xSql = xSql & "  AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsŒ³ŒÚ‹qCD = I_ŒÚ‹q.ŒÚ‹qCD "

    xSql = xSql & " WHERE I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚs“ú = ? "
    xSql = xSql & "   AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.Šé‹ÆCD = ? "
    xSql = xSql & "   AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsŒ³“X•ÜCD = ? "
    xSql = xSql & "   AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsŒ³’nˆæCD = ? "
    xSql = xSql & "   AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.Õ°»ŞID = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         'ì¬“ú, varchar(19)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         'Šé‹ÆCD, numeric(8, 0)
    Call xParameterList.AddNumeric(apstrTenpoCdBfr, 8, 0)           '“X•ÜCD, numeric(8, 0)
    Call xParameterList.AddNumeric(apstrAreaCdBfr , 8, 0)           '’nˆæCD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)             'Õ°»ŞID
	
	Call csSQLMonitorLog("kensakuAjax_insert.asp", "afInsert_I_Kokyaku", xSql, xParameterList)
    
    'INSERTÀs
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsert_I_Kokyaku(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If
    
    apintKoshinKensu = xRcdCount
    
    Set xParameterList = Nothing
    
    afInsert_I_Kokyaku = True
    
End Function



Function afInsert_I_KokyakuRireki()
'************************************************************************
'*  ŠÖ”–¼      : Function afInsert_I_KokyakuRireki
'*  ‹@”\ŠT—v    : “o˜^‚RFI_ŒÚ‹q—š—ğ‚Ö‚Ì“o˜^
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íAFalse:ˆÙí
'*  ”õl        :
'*  XV—š—ğ    : Rev 14.12.16 V‹Kì¬ by “¡–{
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afInsert_I_KokyakuRireki = False
    
	Call csMonitorLog("kensakuAjax_insert.asp", "afInsert_I_KokyakuRireki")
    
    Set xParameterList = New ParameterList
    'SQL•¶
    xSql = ""
    xSql = xSql & "INSERT INTO [I_ŒÚ‹q—š—ğ] "
	xSql = xSql & "("
	xSql = xSql & " [Šé‹ÆCD]"
	xSql = xSql & ",[“X•ÜCD]"
	xSql = xSql & ",[ŒÚ‹qCD]"
	xSql = xSql & ",[¸Ú°Ñ‰ñ”]"
	xSql = xSql & ",[ÅV¸Ú°Ñ“ú•t]"
	xSql = xSql & ",[’•¶‰ñ”]"
	xSql = xSql & ",[ÅV’•¶“ú•t]"
	xSql = xSql & ",[‰‰ñ’•¶“ú•t]"
	xSql = xSql & ",[—İŒv’•¶‹àŠz]"
	xSql = xSql & ",[Õ°»ŞID]"
	xSql = xSql & ",[XV“ú•t]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
	xSql = xSql & " I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.Šé‹ÆCD"
	xSql = xSql & ",I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsæ“X•ÜCD"
	xSql = xSql & ",I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsæŒÚ‹qCD"
	If( apintClaimFlg = 1 )Then
		xSql = xSql & ",I_ŒÚ‹q—š—ğ.¸Ú°Ñ‰ñ”"
		xSql = xSql & ",I_ŒÚ‹q—š—ğ.ÅV¸Ú°Ñ“ú•t"
	Else
		xSql = xSql & ",0"
		xSql = xSql & ",''"
	End If
	If( apintKounyuFlg = 1 )Then
	    xSql = xSql & ",I_ŒÚ‹q—š—ğ.’•¶‰ñ”"
	    xSql = xSql & ",I_ŒÚ‹q—š—ğ.ÅV’•¶“ú•t"
    Else
		xSql = xSql & ",0"
		xSql = xSql & ",''"
	End If
    xSql = xSql & ",I_ŒÚ‹q—š—ğ.‰‰ñ’•¶“ú•t"  
    xSql = xSql & ",I_ŒÚ‹q—š—ğ.—İŒv’•¶‹àŠz"  
	xSql = xSql & ",? AS Õ°»ŞID"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)	'Õ°»ŞID
	xSql = xSql & ",? AS XV“ú•t"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         'ì¬“ú, varchar(19)
    
    xSql = xSql & " FROM I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q "
    xSql = xSql & " INNER JOIN I_ŒÚ‹q—š—ğ "
    xSql = xSql & "   ON I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.Šé‹ÆCD = I_ŒÚ‹q—š—ğ.Šé‹ÆCD "
    xSql = xSql & "  AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsŒ³“X•ÜCD = I_ŒÚ‹q—š—ğ.“X•ÜCD "
    xSql = xSql & "  AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsŒ³ŒÚ‹qCD = I_ŒÚ‹q—š—ğ.ŒÚ‹qCD "

    xSql = xSql & " WHERE I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚs“ú = ? "
    xSql = xSql & "   AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.Šé‹ÆCD = ? "
    xSql = xSql & "   AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsŒ³“X•ÜCD = ? "
    xSql = xSql & "   AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsŒ³’nˆæCD = ? "
    xSql = xSql & "   AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.Õ°»ŞID = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         'ì¬“ú, varchar(19)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         'Šé‹ÆCD, numeric(8, 0)
    Call xParameterList.AddNumeric(apstrTenpoCdBfr, 8, 0)           '“X•ÜCD, numeric(8, 0)
    Call xParameterList.AddNumeric(apstrAreaCdBfr , 8, 0)           '’nˆæCD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)             'Õ°»ŞID
	
	Call csSQLMonitorLog("kensakuAjax_insert.asp", "afInsert_I_KokyakuRireki", xSql, xParameterList)
    
    'INSERTÀs
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsert_I_KokyakuRireki(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afInsert_I_KokyakuRireki = True
    
End Function



Function afInsert_I_KokyakuSub()
'************************************************************************
'*  ŠÖ”–¼      : Function afInsert_I_KokyakuSub
'*  ‹@”\ŠT—v    : “o˜^‚SFI_ŒÚ‹q»ÌŞ‚Ö‚Ì“o˜^
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íAFalse:ˆÙí
'*  ”õl        :
'*  XV—š—ğ    : Rev 14.12.16 V‹Kì¬ by “¡–{
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afInsert_I_KokyakuSub = False
    
	Call csMonitorLog("kensakuAjax_insert.asp", "afInsert_I_KokyakuSub")
    
    Set xParameterList = New ParameterList
    'SQL•¶
    xSql = ""
    xSql = xSql & "INSERT INTO [I_ŒÚ‹q»ÌŞ] "
	xSql = xSql & "("
	xSql = xSql & " [Šé‹ÆCD]"
	xSql = xSql & ",[“X•ÜCD]"
	xSql = xSql & ",[ŒÚ‹qCD]"
	xSql = xSql & ",[“d˜b”Ô†]"
	xSql = xSql & ",[Õ°»ŞID]"
	xSql = xSql & ",[XV“ú•t]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
	xSql = xSql & " I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.Šé‹ÆCD"
	xSql = xSql & ",I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsæ“X•ÜCD"
	xSql = xSql & ",I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsæŒÚ‹qCD"
	xSql = xSql & ",ISNULL(I_ŒÚ‹q»ÌŞ.“d˜b”Ô†,'')"
	xSql = xSql & ",? AS Õ°»ŞID"
	xSql = xSql & ",? AS XV“ú•t"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)          'Õ°»ŞID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)      'ì¬“ú, varchar(19)
    
    xSql = xSql & " FROM I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q "
    xSql = xSql & " INNER JOIN I_ŒÚ‹q»ÌŞ"
    xSql = xSql & "   ON I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.Šé‹ÆCD = I_ŒÚ‹q»ÌŞ.Šé‹ÆCD "
    xSql = xSql & "  AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsŒ³“X•ÜCD = I_ŒÚ‹q»ÌŞ.“X•ÜCD "
    xSql = xSql & "  AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsŒ³ŒÚ‹qCD = I_ŒÚ‹q»ÌŞ.ŒÚ‹qCD "

    xSql = xSql & " WHERE I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚs“ú = ? "
    xSql = xSql & "   AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.Šé‹ÆCD = ? "
    xSql = xSql & "   AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsŒ³“X•ÜCD = ? "
    xSql = xSql & "   AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsŒ³’nˆæCD = ? "
    xSql = xSql & "   AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.Õ°»ŞID = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         'ì¬“ú, varchar(19)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         'Šé‹ÆCD, numeric(8, 0)
    Call xParameterList.AddNumeric(apstrTenpoCdBfr, 8, 0)           '“X•ÜCD, numeric(8, 0)
    Call xParameterList.AddNumeric(apstrAreaCdBfr , 8, 0)           '’nˆæCD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)             'Õ°»ŞID
	
	Call csSQLMonitorLog("kensakuAjax_insert.asp", "afInsert_I_KokyakuSub", xSql, xParameterList)
    
    'INSERTÀs
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsert_I_KokyakuSub(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afInsert_I_KokyakuSub = True
    
End Function



Function afInsert_I_KokyakuSub2()
'************************************************************************
'*  ŠÖ”–¼      : Function afInsert_I_KokyakuSub2
'*  ‹@”\ŠT—v    : “o˜^‚TFI_ŒÚ‹q»ÌŞ2‚Ö‚Ì“o˜^
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íAFalse:ˆÙí
'*  ”õl        :
'*  XV—š—ğ    : Rev 14.12.16 V‹Kì¬ by “¡–{
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afInsert_I_KokyakuSub2 = False
    
	Call csMonitorLog("kensakuAjax_insert.asp", "afInsert_I_KokyakuSub2")
    
    Set xParameterList = New ParameterList
    'SQL•¶
    xSql = ""
    xSql = xSql & "INSERT INTO [I_ŒÚ‹q»ÌŞ2] "
	xSql = xSql & "("
	xSql = xSql & "  [Šé‹ÆCD]"
	xSql = xSql & ", [“X•ÜCD]"
	xSql = xSql & ", [ŒÚ‹qCD]"
	xSql = xSql & ", [“o˜^”Ô†1]"
	xSql = xSql & ", [“o˜^”Ô†2]"
	xSql = xSql & ", [Õ°»ŞID]"
	xSql = xSql & ", [XV“ú•t]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
	xSql = xSql & " I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.Šé‹ÆCD"
	xSql = xSql & ",I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsæ“X•ÜCD"
	xSql = xSql & ",I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsæŒÚ‹qCD"
	xSql = xSql & ",ISNULL(I_ŒÚ‹q»ÌŞ2.“o˜^”Ô†1,'')"
	xSql = xSql & ",I_ŒÚ‹q»ÌŞ2.“o˜^”Ô†2"
	xSql = xSql & ",? AS Õ°»ŞID"
	xSql = xSql & ",? AS XV“ú•t"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)          'Õ°»ŞID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)      'ì¬“ú, varchar(19)
    
    xSql = xSql & " FROM I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q "
    xSql = xSql & " INNER JOIN I_ŒÚ‹q»ÌŞ2 "
    xSql = xSql & "   ON I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.Šé‹ÆCD = I_ŒÚ‹q»ÌŞ2.Šé‹ÆCD "
    xSql = xSql & "  AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsŒ³“X•ÜCD = I_ŒÚ‹q»ÌŞ2.“X•ÜCD "
    xSql = xSql & "  AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsŒ³ŒÚ‹qCD = I_ŒÚ‹q»ÌŞ2.ŒÚ‹qCD "

    xSql = xSql & " WHERE I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚs“ú = ? "
    xSql = xSql & "   AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.Šé‹ÆCD = ? "
    xSql = xSql & "   AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsŒ³“X•ÜCD = ? "
    xSql = xSql & "   AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsŒ³’nˆæCD = ? "
    xSql = xSql & "   AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.Õ°»ŞID = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         'ì¬“ú, varchar(19)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         'Šé‹ÆCD, numeric(8, 0)
    Call xParameterList.AddNumeric(apstrTenpoCdBfr, 8, 0)           '“X•ÜCD, numeric(8, 0)
    Call xParameterList.AddNumeric(apstrAreaCdBfr , 8, 0)           '’nˆæCD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)             'Õ°»ŞID
	
	Call csSQLMonitorLog("kensakuAjax_insert.asp", "afInsert_I_KokyakuSub2", xSql, xParameterList)
    
    'INSERTÀs
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsert_I_KokyakuSub2(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afInsert_I_KokyakuSub2 = True
    
End Function




Function afInsert_IkouRireki_Area()
'************************************************************************
'*  ŠÖ”–¼      : Function afInsert_IkouRireki_Area
'*  ‹@”\ŠT—v    : “o˜^‚UFI_ŒÚ‹qˆÚs—š—ğ_’nˆæ
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íAFalse:ˆÙí
'*  ”õl        :
'*  XV—š—ğ    : Rev 14.12.16 V‹Kì¬ by “¡–{
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afInsert_IkouRireki_Area = False
    
	Call csMonitorLog("kensakuAjax_insert.asp", "afInsert_IkouRireki_Area")
    
    Set xParameterList = New ParameterList
    'SQL•¶
    xSql = ""
    xSql = xSql & "INSERT INTO [I_ŒÚ‹qˆÚs—š—ğ_’nˆæ] "
	xSql = xSql & "("
	xSql = xSql & "[Šé‹ÆCD]"
	xSql = xSql & ",[ˆÚsŒ³“X•ÜCD]"
	xSql = xSql & ",[ˆÚsŒ³’nˆæCD]"
	xSql = xSql & ",[À{“ú]"
	xSql = xSql & ",[ˆÚsæ“X•ÜCD]"
	xSql = xSql & ",[ˆÚsæ’nˆæCD]"
	xSql = xSql & ",[w“üÌ×¸Ş]"
	xSql = xSql & ",[¸Ú°ÑÌ×¸Ş]"
	xSql = xSql & ",[”õlÌ×¸Ş]"
	xSql = xSql & ",[”õl2Ì×¸Ş]"
	xSql = xSql & ",[Õ°»ŞID]"
	xSql = xSql & ",[XV“ú•t]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT TOP 1 "
	xSql = xSql & " ? AS [Šé‹ÆCD]"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         'Šé‹ÆCD, numeric(8, 0)
	xSql = xSql & ",? AS [ˆÚsŒ³“X•ÜCD]"
    Call xParameterList.AddNumeric(apstrTenpoCdBfr, 8, 0)           '“X•ÜCD, numeric(8, 0)
	xSql = xSql & ",? AS [ˆÚsŒ³’nˆæCD]"
    Call xParameterList.AddNumeric(apstrAreaCdBfr , 8, 0)           '’nˆæCD, numeric(8, 0)
	xSql = xSql & ",? AS [À{“ú]"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         'ì¬“ú, varchar(19)
	xSql = xSql & ",? AS [ˆÚsæ“X•ÜCD]"
    Call xParameterList.AddNumeric(apstrTenpoCdAft, 8, 0)           '“X•ÜCD, numeric(8, 0)
	xSql = xSql & ",? AS [ˆÚsæ’nˆæCD]"
    Call xParameterList.AddNumeric(apstrAreaCdAft , 8, 0)           '’nˆæCD, numeric(8, 0)
	xSql = xSql & ",? AS [w“üÌ×¸Ş]"
    Call xParameterList.AddNumeric(apintKounyuFlg, 1, 0)            'w“üÌ×¸Ş, numeric(1, 0)
	xSql = xSql & ",? AS [¸Ú°ÑÌ×¸Ş]"
    Call xParameterList.AddNumeric(apintClaimFlg, 1, 0)             '¸Ú°ÑÌ×¸Ş, numeric(1, 0)
	xSql = xSql & ",? AS [”õlÌ×¸Ş]"
    Call xParameterList.AddNumeric(apintBikouFlg, 1, 0)             '”õlÌ×¸Ş, numeric(1, 0)
	xSql = xSql & ",? AS [”õl2Ì×¸Ş]"
    Call xParameterList.AddNumeric(apintBikou2Flg, 1, 0)            '”õl2Ì×¸Ş, numeric(1, 0)
	xSql = xSql & ",? AS Õ°»ŞID"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)          'Õ°»ŞID
	xSql = xSql & ",? AS XV“ú•t"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)      'ì¬“ú, varchar(19)

    xSql = xSql & " FROM I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q "

    xSql = xSql & " WHERE I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚs“ú = ? "
    xSql = xSql & "   AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.Šé‹ÆCD = ? "
    xSql = xSql & "   AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsŒ³“X•ÜCD = ? "
    xSql = xSql & "   AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.ˆÚsŒ³’nˆæCD = ? "
    xSql = xSql & "   AND I_ŒÚ‹qˆÚs—š—ğ_ŒÚ‹q.Õ°»ŞID = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         'ì¬“ú, varchar(19)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         'Šé‹ÆCD, numeric(8, 0)
    Call xParameterList.AddNumeric(apstrTenpoCdBfr, 8, 0)           '“X•ÜCD, numeric(8, 0)
    Call xParameterList.AddNumeric(apstrAreaCdBfr , 8, 0)           '’nˆæCD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)             'Õ°»ŞID
	
	Call csSQLMonitorLog("kensakuAjax_insert.asp", "afInsert_IkouRireki_Area", xSql, xParameterList)
    
    'INSERTÀs
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsert_IkouRireki_Area(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afInsert_IkouRireki_Area = True
    
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  ŠÖ”–¼      : Sub asCreateJSON_MeisaiUpdate()
'*  ‹@”\ŠT—v    : Œ‹‰ÊJSON•Ô‹pˆ—
'*  ˆø”        : –³‚µ
'*  ”õl        : 
'*  XV—š—ğ    : Rev 14.12.16 V‹Kì¬ by “¡–{
'************************************************************************
    Dim xMessage
    Dim xMsg_BfrTenpoMei
    Dim xMsg_BfrAreaMei
    Dim xMsg_AftTenpoMei
    Dim xMsg_AftAreaMei
    
    xMsg_BfrTenpoMei = objBASP.Base64(Trim(CStr(Request("hidUpdateTenpoMeiBfr"))), 5)
    xMsg_BfrAreaMei = objBASP.Base64(Trim(CStr(Request("hidUpdateAreaMeiBfr"))), 5)
    xMsg_AftTenpoMei = objBASP.Base64(Trim(CStr(Request("hidUpdateTenpoMeiAft"))), 5)
    xMsg_AftAreaMei = objBASP.Base64(Trim(CStr(Request("hidUpdateAreaMeiAft"))), 5)
    
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"“o˜^‚ªI—¹‚µ‚Ü‚µ‚½B"
        xMessage = "(@" & xMsg_BfrTenpoMei & "@" & xMsg_BfrAreaMei & "@Ë@" & xMsg_AftTenpoMei & "@" & xMsg_AftAreaMei & "@‚Ö@" & apintKoshinKensu & "ŒˆÚs@)"
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        '"‘¼ƒ†[ƒU‚©‚ç‚ÌXV‚ª‚ ‚Á‚½‚½‚ßXV‚Å‚«‚Ü‚¹‚ñ‚Å‚µ‚½B<br />ŒŸõˆ—‚©‚çÄ“xs‚Á‚Ä‚­‚¾‚³‚¢B"
        xMessage = MSG_ERR052
    Case Else
        '"ˆ—‚ªƒ^ƒCƒ€ƒAƒEƒg‚É‚È‚è‚Ü‚µ‚½B<br>ŠÔ‚ğ‚¨‚¢‚ÄÄ“xÀs‚µ‚Ä‚­‚¾‚³‚¢B"
        xMessage = MSG_ERR001
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
"strResultMessage"  : "<% = xMessage %>" 
, "intKounyuFlg"    : "<% = apintKounyuFlg %>"
, "intClaimFlg"     : "<% = apintClaimFlg %>"
, "intBikouFlg"     : "<% = apintBikouFlg %>"
, "intBikou2Flg"    : "<% = apintBikou2Flg %>"
}
<%
End Sub
%>
