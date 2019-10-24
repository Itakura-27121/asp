<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'¡•Ï”éŒ¾
	'ƒZƒŒƒNƒgƒ{ƒbƒNƒX—v‘f—p”z—ñ
	Dim apintSelKensu			        '•\¦Œ”
	
	Dim apstrShimeNengetsu  ''’÷”NŒ

    'U‘Ö“`•[‚Ìƒwƒbƒ_[ƒtƒ@ƒCƒ‹Ši”[
	Dim xFurikaeDenpyouHFCnt
	Dim xFurikaeDenpyouHFTbl()
	Dim xFurikaeMotoTenpoIdx
	Dim xFurikaeSakiTenpoIdx
	
	'ÒÆ­°HŞ
	Dim xTempShokuzaiInfoCnt
	Dim xTempShokuzaiInfoTbl()
	
	'HŞ
    Dim xRecShokuzaiCnt
	
	'U‘Ö“`•[‚Ì–¾×ƒtƒ@ƒCƒ‹Ši”[
	Dim xFurikaeDenpyouMFCnt
	Dim xFurikaeDenpyouMFTbl()
	
    'U‘Ö–Ú“Iƒf[ƒ^
    Dim xFurikaeMokutekiCnt
	Dim xFurikaeMokutekiTbl()

    'U‘Ö–Ú“Iƒf[ƒ^
    Dim xHaisoPtnCnt
	Dim xHaisoPtnTbl()
	
	'“X•Üº°ÄŞŠİŠm”F—p
	Dim xblnTenpoMenuExist
	
	Dim apintTenpoCd                    'æ“¾“X•ÜƒR[ƒh
	Dim apstrFurikaeBi                  'U‘Ö“ú
	
	'İŒÉŠÇ—ŠúŠÔI—¹“ú
	Dim apZaikoKanriEndDate
	'ƒƒO—p
	Dim apintMeisai_KigyoListCnt
	

Sub asInitialize_Meisai()
'************************************************************************
'*  ŠÖ”–¼      : Function asInitialize_Meisai()
'*  ‹@”\ŠT—v    : –¾×ŒŸõE•\¦‰æ–Ê‚Ì‰Šúˆ—
'*  ˆø”        : –³‚µ
'*  ”õl        :
'*  XV—š—ğ	: Rev 13.11.19 V‹Kì¬ by ¬”ö
'*				: Rev 15.9.3  No.15_050 ƒGƒ‰[ŒŸ’mA‘€ìƒƒOæ“¾ V‹KŠÖ”“±“ü by ––‰i
'*				: Rev 16.3.2   No.15_068 ”z‘—•”–å‚ÌU‘Ö“`•[§Œä by ]è
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode	

    apintSelKensu = P_CON_SEL_COUNT_DEFAULT_SHOKUZAI_LAYER
	xFurikaeDenpyouHFCnt = 0
    xFurikaeDenpyouMFCnt = 0
    If Request("TransitFlag") = "1" Then
        Call csCollectOperationLog("‰Šú•\¦(İŒÉÆ‰ï‚©‚ç•\¦)")
    Else
        Call csCollectOperationLog("V‹K“o˜^‰æ–Ê•\¦")
    End If    
	'--------------------------------------------------
	'ytgf430zƒZƒŒƒNƒgƒ{ƒbƒNƒXEŒŸõƒŒƒCƒ„[—p
	'--------------------------------------------------
	'ŒˆZ“ú•Œ“xÌ×¸Ş‚ğæ“¾
	If Not(afGetKessanDayGatsudo(apintKessanDay, apintGatsudoFlg)) Then
		Exit Sub
	End If
	
	'Œ“xŠJn“ú‚ğæ“¾
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'•\¦“X•Üˆê——‚Ìƒ}ƒXƒ^ƒe[ƒuƒ‹‚ğƒ`ƒFƒbƒN
	Select Case cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode)
	Case SQL_NG
	    'uˆ—‚ªƒ^ƒCƒ€ƒAƒEƒg‚É‚È‚è‚Ü‚µ‚½v
		apintDefault_ErrCd = 99
		Exit Sub
	Case SQL_DATA_NONE
	    'u“X•Üƒ}ƒXƒ^‚ª“o˜^‚³‚ê‚Ä‚¢‚Ü‚¹‚ñv
		apintDefault_ErrCd = 2
		Exit Sub
	Case Else
		'SQL_SUCCESS
		If apblnConst_DebugMode Then
			'Call csOutputLogTxt(Err.Number, "cfLockRecipe(vbs_vbscript.asp):" & Err.Description & "ySQLz" & xSql, "Error", SESSION("PROCID"))
			'Call csInsLog_Param(0, xSql, xParameterList, apintMeisai_KigyoListCnt)
		End If
	End Select
	
	'--------------------------------------------------
	' ŠeƒŠƒXƒg‚Ì‘¶İƒ`ƒFƒbƒNÀs
	'--------------------------------------------------
	'‰È–ÚƒŠƒXƒg‚Ì‘¶İƒ`ƒFƒbƒN0-5(2)
	If Not cfIsExistKamokuList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, _
									 G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_ALL, G_CON_KAMOKU_SELECT_COST_KUBUN_ALL, G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL_GYOMU, apblnConst_DebugMode) Then
		'errorˆ—(MSG_INF005)'‰È–Úƒ}ƒXƒ^'
		apintDefault_ErrCd = 6
		Exit Sub
	End If
	
	'İŒÉŠÇ—ŠúŠÔæ“¾
	If Not afGetZaikoKikan(2) Then
        Exit Sub
    End If
	
	'U‘Ö–Ú“Iƒf[ƒ^æ“¾ˆ—
	If Not afGet_FurikaeMokuteki Then
        Exit Sub
    End If

	'”z‘—ÊßÀ°İƒf[ƒ^æ“¾ˆ—
	If Not afGetHaisoPtn Then
	    Exit Sub
    End If
	
	''’÷”NŒæ“¾ˆ—
	If Not afGetShimeNengatsu Then
	    Exit Sub
	End If
	
	'İŒÉºİÄÛ°ÙÏ½À‚Ì’l‚ğæ“¾
	Set xParameterList = New ParameterList
	'SQL•¶
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [’I‰µÀ{‹æ•ª]"
	xSql = xSql & ",[”z‘—•”–åU‘Ö“X•Ü§Œä‹@”\g—pÌ×¸Ş]"
	xSql = xSql & ",[”z‘—•”–åU‘ÖHŞ§Œä‹@”\g—pÌ×¸Ş]"
	xSql = xSql & " FROM [M_İŒÉºİÄÛ°Ù]"
	xSql = xSql & " WHERE [Šé‹ÆCD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'Šé‹ÆCD:Numeric(8, 0)
	'SQLÀs

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "asInitialize_Jouken(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'’I‰µÀ{‹æ•ª‚ğæ“¾
		apintTanaoroshiJisshiKbn = CLng(xTempTbl(0,0))
        '”z‘—•”–å•\¦§Œäƒtƒ‰ƒOæ“¾
        If Not afGetHaisouBumonSeigyoFlg(xParameterList, CLng(xTempTbl(1,0)), CLng(xTempTbl(2,0))) Then
            Exit Sub
        End If
    Case SQL_DATA_NONE
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Sub
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Exit Sub
    End Select

	'“X•ÜƒŠƒXƒg‚Ì‘¶İƒ`ƒFƒbƒN0-5(3)  Ë@ã‹L‚ÌapHaisouFurikaeTenpoFlg‚ğg—p‚·‚é‚½‚ßˆÚ“®
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apHaisouFurikaeTenpoFlg, apLogonTenpoCd, apblnConst_DebugMode) Then
		'errorˆ—(MSG_INF005)'“X•Üƒ}ƒXƒ^'
		apintDefault_ErrCd = 3
		Exit Sub
	End If

	'U‘Ö–Ú“IƒŠƒXƒg‚Ì‘¶İƒ`ƒFƒbƒN0-5(1)  Ë@ã‹L‚ÌapHaisouFurikaeTenpoFlg‚ğg—p‚·‚é‚½‚ßˆÚ“®
	If Not afIsExistFurikaeMokutekiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn,apstrKitenDay, apHaisouFurikaeTenpoFlg, apblnConst_DebugMode) Then
		Exit Sub
	End If

	'--------------------------------------------------
	'ytgf430z‘O‰æ–Ê‚©‚ç‚ÌˆøŒp’l‚ğæ“¾
	'--------------------------------------------------
	if apintMeisai_DenpyouBangou <> "" Then
        'ˆøŒp‚¬“`•[”Ô†‚ª‚ ‚éê‡‚Í‚»‚Ì“`•[‚Ìî•ñ‚ğ•\¦
	    If Not afGet_FurikaeDenpyou Then 
            Exit Sub
        End If
	End If
	
End Sub

Function afGet_FurikaeMokuteki()
'************************************************************************
'*  ŠÖ”–¼      : afGet_FurikaeMokuteki()
'*  ‹@”\ŠT—v    : U‘Ö–Ú“Iƒf[ƒ^æ“¾
'*  ˆø”        : –³‚µ
'*  ”õl        :
'*  XV—š—ğ	: Rev 13.11.19 V‹Kì¬ by •ô‰i
'*              : Rev 15.9.3  No.15_050 ƒGƒ‰[ŒŸ’mA‘€ìƒƒOæ“¾ V‹KŠÖ”“±“ü by ––‰i
'*              : Rev 16.5.11 U‘Ö–Ú“Iƒ}ƒXƒ^‚ª‘¶İ‚µ‚È‚¢ê‡‚ÌƒƒbƒZ[ƒW•\¦•s‹ï‡C³ by ]è
'************************************************************************

    Dim xSql
    Dim xResultCode	
    Dim xParameterList
    
    afGet_FurikaeMokuteki = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "  M_U‘Ö–Ú“I.U‘Ö–Ú“ICD"
    xSql = xSql & " ,M_U‘Ö–Ú“I.U‘Öæ‰È–Ú§Œä"
    xSql = xSql & " ,CASE WHEN M_U‘Ö–Ú“I.U‘Öæ‰È–ÚCD = 0 THEN '00000000' ELSE Convert(Varchar, M_U‘Ö–Ú“I.U‘Öæ‰È–ÚCD) END AS U‘Öæ‰È–ÚCD"
    xSql = xSql & " ,M_U‘Ö–Ú“I.U‘Öæ“X•Ü•”–å§Œä"
    xSql = xSql & " ,M_U‘Ö–Ú“I.U‘Öæ•”–åCD"
    xSql = xSql & " ,MT_“X•Ü‘I‘ğ•\¦.•\¦‡"
    xSql = xSql & " FROM M_U‘Ö–Ú“I "
    
    xSql = xSql & " LEFT JOIN MT_“X•Ü‘I‘ğ•\¦ "
    xSql = xSql & " ON M_U‘Ö–Ú“I.Šé‹ÆCD = MT_“X•Ü‘I‘ğ•\¦.Û¸ŞµİŠé‹ÆCD"
    xSql = xSql & " AND M_U‘Ö–Ú“I.U‘Öæ“X•ÜCD = MT_“X•Ü‘I‘ğ•\¦.•\¦“X•ÜCD"
    
    
    xSql = xSql & " WHERE Šé‹ÆCD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'Šé‹ÆCD:Numeric(8, 0)
	
	'SQLÀs
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xFurikaeMokutekiCnt, xFurikaeMokutekiTbl, "afGet_FurikaeMokuteki(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        'U‘Ö–Ú“Iƒ}ƒXƒ^‚ª“o˜^‚³‚ê‚Ä‚¢‚Ü‚¹‚ñB 
        apintDefault_ErrCd = 7
		Call csOutputSqlLogError_Param("afGet_FurikaeMokuteki(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing

    afGet_FurikaeMokuteki = True

End Function


Function afGetHaisoPtn()
'************************************************************************
'*  ŠÖ”–¼      : afGetHaisoPtn()
'*  ‹@”\ŠT—v    : ”z‘—ÊßÀ°İƒf[ƒ^æ“¾
'*  ˆø”        : –³‚µ
'*  ”õl        :
'*  XV—š—ğ	: Rev 13.11.19 V‹Kì¬ by R‘º
'*              : Rev 15.9.3  No.15_050 ƒGƒ‰[ŒŸ’mA‘€ìƒƒOæ“¾ V‹KŠÖ”“±“ü by ––‰i
'************************************************************************

    Dim xSql
    Dim xResultCode
	Dim xParameterList

    afGetHaisoPtn = False

    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "  0"
    xSql = xSql & " ,'Šî–{”z‘—'"
    xSql = xSql & " UNION SELECT "
    xSql = xSql & "  ”z‘—ÊßÀ°İCD"
    xSql = xSql & " ,”z‘—ÊßÀ°İ–¼Ì"
    xSql = xSql & " FROM M_”z‘—ÊßÀ°İ "
    xSql = xSql & " WHERE Šé‹ÆCD = ?"
	xSql = xSql & " ORDER BY 1 "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'Šé‹ÆCD:Numeric(8, 0)
	
	'SQLÀs
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xHaisoPtnCnt, xHaisoPtnTbl, "afGetHaisoPtn(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing

    afGetHaisoPtn = True

End Function


function afGetShimeNengatsu()
'************************************************************************
'*  ŠÖ”–¼@@: function afGetShimeNengatsu()
'*  ‹@”\ŠT—v@: İŒÉ’÷”NŒ‚Ìæ“¾
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: True:³íI—¹AFalse:ˆÙíI—¹
'*  ”õl@@@:
'*  XV—š—ğ  : Rev 13.11.19 V‹Kì¬ by ¬”ö
'*            : Rev 15.9.3  No.15_050 ƒGƒ‰[ŒŸ’mA‘€ìƒƒOæ“¾ V‹KŠÖ”“±“ü by ––‰i
'************************************************************************
    Dim xSql                    'SQL•¶
    Dim xParameterList
	Dim xTempEndDay
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode
    Set xParameterList = New ParameterList

    afGetShimeNengatsu = false
    
    xSql = "SELECT ’÷”NŒ FROM M_İŒÉºİÄÛ°Ù WHERE Šé‹ÆCD=?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'Šé‹ÆCD:Numeric(8, 0)

    'SQLÀs
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetShimeNengatsu(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Exit Function
    End Select
	
	Set xParameterList = Nothing
	
	apstrShimeNengetsu=xTempTbl(0,0)

    '’÷”NŒ‚Ì—‚Œ‚ÌŠJn“ú‚ğæ“¾
    Call csGetGetudoDate(Left(DateAdd("m","1",CStr(xTempTbl(0,0))),7), apintKessanDay, apintGatsudoFlg, apstrZaikoShimeNextYMD , xTempEndDay)	

    afGetShimeNengatsu = true

end function


Function afGet_FurikaeDenpyou()
'************************************************************************
'*  ŠÖ”–¼      : Function afGet_FurikaeDenpyou()
'*  ‹@”\ŠT—v    : U‘Ö“`•[ƒwƒbƒ_ƒtƒ@ƒCƒ‹æ“¾
'*  ˆø”        : –³‚µ
'*  ”õl        :
'*  XV—š—ğ	: Rev 13.11.19 V‹Kì¬ by ¬”ö
'*              : Rev 15.9.3  No.15_050 ƒGƒ‰[ŒŸ’mA‘€ìƒƒOæ“¾ V‹KŠÖ”“±“ü by ––‰i
'************************************************************************
    Dim xSql
	Dim xParameterList
    Dim xResultCode

    afGet_FurikaeDenpyou = False
    
    Set xParameterList = New ParameterList
	'--------------------------------------------------
	'ytgf430zU‘Ö“`•[ƒwƒbƒ_ƒtƒ@ƒCƒ‹æ“¾
	'--------------------------------------------------
	'SQL•¶
	xSql = ""
	xSql = xSql & "SELECT S_U‘Ö“`•[HF.U‘Ö“`•[”Ô†"
	xSql = xSql & "     , S_U‘Ö“`•[HF.U‘Ö“ú"
	xSql = xSql & "     , S_U‘Ö“`•[HF.”õl"
	xSql = xSql & "     , S_U‘Ö“`•[HF.U‘ÖŒ³‰È–ÚCD"
	xSql = xSql & "     , S_U‘Ö“`•[HF.U‘ÖŒ³“X•ÜCD"
	xSql = xSql & "     , S_U‘Ö“`•[HF.U‘ÖŒ³•”–åCD"
	xSql = xSql & "     , S_U‘Ö“`•[HF.U‘Öæ‰È–ÚCD"
	xSql = xSql & "     , S_U‘Ö“`•[HF.U‘Öæ“X•ÜCD"
	xSql = xSql & "     , S_U‘Ö“`•[HF.U‘Öæ•”–åCD"
	xSql = xSql & "     , S_U‘Ö“`•[HF.“ü—Í•û–@"
	xSql = xSql & "     , CASE WHEN S_U‘Ö“`•[HF.U‘ÖŒ³‰È–ÚCD <> 0 THEN M_U‘ÖŒ³‰È–Ú.‰È–Ú–¼Ì ELSE 'HŞ•R•t‚«' END AS U‘ÖŒ³‰È–Ú–¼Ì"
	xSql = xSql & "     , M_U‘ÖŒ³“X•Ü.“X•Ü–¼Ì AS U‘ÖŒ³“X•Ü–¼Ì"
	xSql = xSql & "     , CASE WHEN S_U‘Ö“`•[HF.U‘ÖŒ³•”–åCD <> 0 THEN M_U‘ÖŒ³•”–å.•”–å–¼Ì ELSE '–¢İ’è' END AS U‘ÖŒ³•”–å–¼Ì"
	xSql = xSql & "     , CASE WHEN S_U‘Ö“`•[HF.U‘Öæ‰È–ÚCD <> 0 THEN M_U‘Öæ‰È–Ú.‰È–Ú–¼Ì ELSE 'HŞ•R•t‚«' END AS U‘Öæ‰È–Ú–¼Ì"
	xSql = xSql & "     , M_U‘Öæ“X•Ü.“X•Ü–¼Ì AS U‘Öæ“X•Ü–¼Ì"
	xSql = xSql & "     , CASE WHEN S_U‘Ö“`•[HF.U‘Öæ•”–åCD <> 0 THEN M_U‘Öæ•”–å.•”–å–¼Ì ELSE '–¢İ’è' END AS U‘Öæ•”–å–¼Ì"
	xSql = xSql & "     , TBL_U‘Ö.”z‘—ÊßÀ°İCD"
	xSql = xSql & "     , M_U‘ÖŒ³“X•Ü.“X•Ü‹æ•ª"
	xSql = xSql & "     , CASE WHEN TBL_U‘Ö.”z‘—ÊßÀ°İCD=0 THEN 'Šî–{”z‘—' ELSE IsNull(M_”z‘—ÊßÀ°İ.”z‘—ÊßÀ°İ–¼Ì,'') END"
	xSql = xSql & "  FROM S_U‘Ö“`•[HF"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_‰È–Ú M_U‘ÖŒ³‰È–Ú"
	xSql = xSql & "    ON S_U‘Ö“`•[HF.Šé‹ÆCD       = M_U‘ÖŒ³‰È–Ú.Šé‹ÆCD"
	xSql = xSql & "   AND S_U‘Ö“`•[HF.U‘ÖŒ³‰È–ÚCD = M_U‘ÖŒ³‰È–Ú.‰È–ÚCD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_“X•Ü M_U‘ÖŒ³“X•Ü"
	xSql = xSql & "    ON S_U‘Ö“`•[HF.Šé‹ÆCD       = M_U‘ÖŒ³“X•Ü.Šé‹ÆCD"
	xSql = xSql & "   AND S_U‘Ö“`•[HF.U‘ÖŒ³“X•ÜCD = M_U‘ÖŒ³“X•Ü.“X•ÜCD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_•”–å M_U‘ÖŒ³•”–å"
	xSql = xSql & "    ON S_U‘Ö“`•[HF.Šé‹ÆCD       = M_U‘ÖŒ³•”–å.Šé‹ÆCD"
	xSql = xSql & "   AND S_U‘Ö“`•[HF.U‘ÖŒ³“X•ÜCD = M_U‘ÖŒ³•”–å.“X•ÜCD"
	xSql = xSql & "   AND S_U‘Ö“`•[HF.U‘ÖŒ³•”–åCD = M_U‘ÖŒ³•”–å.•”–åCD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_‰È–Ú M_U‘Öæ‰È–Ú"
	xSql = xSql & "    ON S_U‘Ö“`•[HF.Šé‹ÆCD       = M_U‘Öæ‰È–Ú.Šé‹ÆCD"
	xSql = xSql & "   AND S_U‘Ö“`•[HF.U‘Öæ‰È–ÚCD = M_U‘Öæ‰È–Ú.‰È–ÚCD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_“X•Ü M_U‘Öæ“X•Ü"
	xSql = xSql & "    ON S_U‘Ö“`•[HF.Šé‹ÆCD       = M_U‘Öæ“X•Ü.Šé‹ÆCD"
	xSql = xSql & "   AND S_U‘Ö“`•[HF.U‘Öæ“X•ÜCD = M_U‘Öæ“X•Ü.“X•ÜCD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_•”–å M_U‘Öæ•”–å"
	xSql = xSql & "    ON S_U‘Ö“`•[HF.Šé‹ÆCD       = M_U‘Öæ•”–å.Šé‹ÆCD"
	xSql = xSql & "   AND S_U‘Ö“`•[HF.U‘Öæ“X•ÜCD = M_U‘Öæ•”–å.“X•ÜCD"
	xSql = xSql & "   AND S_U‘Ö“`•[HF.U‘Öæ•”–åCD = M_U‘Öæ•”–å.•”–åCD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT Šé‹ÆCD,MIN(”z‘—ÊßÀ°İCD) AS ”z‘—ÊßÀ°İCD,U‘Ö“`•[”Ô† FROM G_U‘ÖF GROUP BY Šé‹ÆCD,U‘Ö“`•[”Ô†) TBL_U‘Ö "
	xSql = xSql & "    ON S_U‘Ö“`•[HF.Šé‹ÆCD       = TBL_U‘Ö.Šé‹ÆCD"
	xSql = xSql & "   AND S_U‘Ö“`•[HF.U‘Ö“`•[”Ô† = TBL_U‘Ö.U‘Ö“`•[”Ô†"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_”z‘—ÊßÀ°İ"
	xSql = xSql & "    ON TBL_U‘Ö.Šé‹ÆCD      = M_”z‘—ÊßÀ°İ.Šé‹ÆCD"
	xSql = xSql & "   AND TBL_U‘Ö.”z‘—ÊßÀ°İCD = M_”z‘—ÊßÀ°İ.”z‘—ÊßÀ°İCD"
	xSql = xSql & " WHERE S_U‘Ö“`•[HF.Šé‹ÆCD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'Šé‹ÆCD:Numeric(8, 0)
	xSql = xSql & "   AND S_U‘Ö“`•[HF.U‘Ö“`•[”Ô† = ?"
	Call xParameterList.AddNumeric(apintMeisai_DenpyouBangou, 8, 0)	'U‘Ö“`•[”Ô†:Numeric(8, 0)
	
	'SQLÀs
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xFurikaeDenpyouHFCnt, xFurikaeDenpyouHFTbl, "afGet_FurikaeDenpyou(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
		If apblnConst_DebugMode Then
			'[L_Û¸Ş]‚ÉƒƒOƒf[ƒ^‚ğ“o˜^‚µ‚Ä‚İ‚éiƒpƒ‰ƒ[ƒ^‰»ƒNƒGƒŠ‘Î‰”Åj
			Call csInsLog_Param(0, xSql, xParameterList, apintMeisai_KigyoListCnt)
		End If
    Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Exit Function
    End Select

	xFurikaeMotoTenpoIdx = 0
	xFurikaeSakiTenpoIdx = 0
	xFurikaeMotoTenpoIdx = cfGetSelTenpoIndex(0, aplngLogonKigyoCd, xFurikaeDenpyouHFTbl(4,0), apstrLogonUserId, aplngLogonKigyoCd, False)
	xFurikaeSakiTenpoIdx = cfGetSelTenpoIndex(0, aplngLogonKigyoCd, xFurikaeDenpyouHFTbl(7,0), apstrLogonUserId, aplngLogonKigyoCd, False)
	
	'“X•Üº°ÄŞ‚ğ•Ï”‚É¾¯Ä
	apintTenpoCd = xFurikaeDenpyouHFTbl(4,0)
	
	'U‘Ö“ú‚ğ•Ï”‚É¾¯Ä
	apstrFurikaeBi = ""
	if Trim(Cstr(xFurikaeDenpyouHFTbl(1,0))) <> "" then
	    apstrFurikaeBi = xFurikaeDenpyouHFTbl(1,0)
	End If
	
	' “X•ÜÒÆ­°‚ª‘¶İ‚·‚é‚©ƒ`ƒFƒbƒN
	If Not afChkTenpoMenuExist Then
        Exit Function
    End If
	
	'ƒpƒ‰ƒ[ƒ^‚ÌƒNƒŠƒA
	xParameterList.Clear
	
	'“ü—Í•û–@‚ª"1"‚Ìê‡iH•i/”¼»•ij
	If xFurikaeDenpyouHFTbl(9,0) = "1" Then
	    'ƒ[ƒNƒe[ƒuƒ‹‚Ö“o˜^
	    If Not afCreatSyokuzaiWK Then
            Exit Function
        End If
        'ƒ[ƒNƒe[ƒuƒ‹‚æ‚èƒf[ƒ^æ“¾
        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "       [WTS_U‘Ö“`•[MF_HŞ].[Šé‹ÆHŞCD]"
        xSql = xSql & "      ,[WTS_U‘Ö“`•[MF_HŞ].[Šé‹ÆHŞ–¼Ì]"
        xSql = xSql & "      ,[WTS_U‘Ö“`•[MF_HŞ].[U‘Ö”—Ê]"
        xSql = xSql & "      ,[WTS_U‘Ö“`•[MF_HŞ].[’PˆÊ–¼Ì]"
        xSql = xSql & "      ,[WTS_U‘Ö“`•[MF_HŞ].[’P‰¿]"
        xSql = xSql & "      ,[WTS_U‘Ö“`•[MF_HŞ].[‹àŠz]"
        xSql = xSql & "      ,[WTS_U‘Ö“`•[MF_HŞ].[“E—v]"
        xSql = xSql & "      ,[WTS_U‘Ö“`•[MF_HŞ].[s”Ô†]"
        xSql = xSql & "  FROM [WTS_U‘Ö“`•[MF_HŞ]"
        xSql = xSql & " WHERE [WTS_U‘Ö“`•[MF_HŞ].[SESSIONID] = ?"
	    Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID:Varchar(20)
        xSql = xSql & "   AND [WTS_U‘Ö“`•[MF_HŞ].[ì¬“ú] = ?"
	    Call xParameterList.AddVarchar(apstrStartUpDateTime, 19)       	'ì¬“ú:Varchar(19)
        xSql = xSql & " ORDER BY"
        xSql = xSql & "       [WTS_U‘Ö“`•[MF_HŞ].[s”Ô†] ASC"
	Else
	    'ƒ[ƒNƒe[ƒuƒ‹‚Ö“o˜^
	    If Not afCreateMenuWK Then
            Exit Function
        End If
        'ƒ[ƒNƒe[ƒuƒ‹‚æ‚èƒf[ƒ^æ“¾
        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "       [WTS_U‘Ö“`•[MF_ÒÆ­°].[ÒÆ­°CD]"
        xSql = xSql & "      ,[WTS_U‘Ö“`•[MF_ÒÆ­°].[ÒÆ­°–¼Ì]"
        xSql = xSql & "      ,[WTS_U‘Ö“`•[MF_ÒÆ­°].[U‘Ö”—Ê]"
        xSql = xSql & "      ,[WTS_U‘Ö“`•[MF_ÒÆ­°].[”„‰¿]"
        xSql = xSql & "      ,[WTS_U‘Ö“`•[MF_ÒÆ­°].[”„‰¿‹àŠz]"
        xSql = xSql & "      ,[WTS_U‘Ö“`•[MF_ÒÆ­°].[Œ´‰¿]"
        xSql = xSql & "      ,[WTS_U‘Ö“`•[MF_ÒÆ­°].[Œ´‰¿‹àŠz]"
        xSql = xSql & "      ,[WTS_U‘Ö“`•[MF_ÒÆ­°].[s”Ô†]"
        xSql = xSql & "  FROM [WTS_U‘Ö“`•[MF_ÒÆ­°]"
        xSql = xSql & " WHERE [WTS_U‘Ö“`•[MF_ÒÆ­°].[SESSIONID] = ?"
	    Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID:Varchar(20)
        xSql = xSql & "   AND [WTS_U‘Ö“`•[MF_ÒÆ­°].[ì¬“ú] = ?"
	    Call xParameterList.AddVarchar(apstrStartUpDateTime, 19)       	'ì¬“ú:Varchar(19)
        xSql = xSql & " ORDER BY"
        xSql = xSql & "       [WTS_U‘Ö“`•[MF_ÒÆ­°].[s”Ô†] ASC"
	End If
 
    'SQLÀs
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xFurikaeDenpyouMFCnt, xFurikaeDenpyouMFTbl, "afGet_FurikaeDenpyou(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Exit Function
    End Select

	If apblnConst_DebugMode Then
		'[L_Û¸Ş]‚ÉƒƒOƒf[ƒ^‚ğ“o˜^‚µ‚Ä‚İ‚éiƒpƒ‰ƒ[ƒ^‰»ƒNƒGƒŠ‘Î‰”Åj
		Call csInsLog_Param(0, xSql, xParameterList, apintMeisai_KigyoListCnt)
	End If

    afGet_FurikaeDenpyou = True

End Function

Function afChkTenpoMenuExist()
'************************************************************************
'*  ŠÖ”–¼      : Function afChkTenpoMenuExist()
'*  ‹@”\ŠT—v    : “X•ÜÒÆ­°ŠİŠm”Fˆ—
'*  ˆø”        : –³‚µ
'*  ”õl        :
'*  XV—š—ğ	: Rev 13.11.19 V‹Kì¬ by ¬”ö
'*              : Rev 15.9.3  No.15_050 ƒGƒ‰[ŒŸ’mA‘€ìƒƒOæ“¾ V‹KŠÖ”“±“ü by ––‰i
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode

    afChkTenpoMenuExist = False

    Set xParameterList = New ParameterList
    
	xSql = ""	
	' SELECT
	xSql = xSql & " SELECT "
	xSql = xSql & " [M_“X•ÜÒÆ­°].[“X•ÜCD]"
	' FROM
	xSql = xSql & " FROM [M_“X•ÜÒÆ­°] "
	' WHERE
	xSql = xSql & " WHERE "
	xSql = xSql & " [M_“X•ÜÒÆ­°].[Šé‹ÆCD] =  ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'Šé‹ÆCD:Numeric(8, 0)
	xSql = xSql & " AND [M_“X•ÜÒÆ­°].[“X•ÜCD] =  ?"
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)			    '“X•ÜCD:Numeric(4, 0)
	

	'SQLÀs
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afChkTenpoMenuExist(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    ' Šİ‚ªŠm”F‚Å‚«‚½‚Ì‚Åu“X•ÜÚ¼Ëßv‚ğg—p‚·‚é
		xblnTenpoMenuExist = True        
    Case SQL_DATA_NONE
        xblnTenpoMenuExist = False
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    afChkTenpoMenuExist = True
End Function

Function afCreateMenuWK()
'************************************************************************
'*  ŠÖ”–¼      : Function afCreateMenuWK()
'*  ‹@”\ŠT—v    : ƒ[ƒNƒe[ƒuƒ‹“o˜^ˆ—(ƒƒjƒ…[)
'*  ˆø”        : –³‚µ
'*  ”õl        :
'*  XV—š—ğ	: Rev 13.11.19 V‹Kì¬ by ¬”ö
'*              : Rev 15.9.3  No.15_050 ƒGƒ‰[ŒŸ’mA‘€ìƒƒOæ“¾ V‹KŠÖ”“±“ü by ––‰i
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xRecCnt
	Dim xIdx
	Dim xintEdaBackUp
	Dim xintEdaCounter
	Dim xintGyouCounter
	
	afCreateMenuWK = False
	'---------------------------------------------------------------------------------
	'ytgf430zWTS_U‘Ö“`•[MF_ÒÆ­°HŞiƒ[ƒNj‚Ö“o˜^
	'---------------------------------------------------------------------------------
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆHŞCD]"   '-- 0
	xSql = xSql & "     , [M_Šé‹ÆHŞ].[Šé‹ÆHŞ–¼Ì]"        '-- 1
	xSql = xSql & "     , [S_U‘Ö“`•[MF_HŞ].[U‘Ö”—Ê]"     '-- 2
	xSql = xSql & "     , [M_’PˆÊ].[’PˆÊ–¼Ì]"                '-- 3
	xSql = xSql & "     , [S_U‘Ö“`•[MF_HŞ].[U‘Ö’P‰¿]"     '-- 4
	xSql = xSql & "     , [S_U‘Ö“`•[MF_HŞ].[U‘Ö‹àŠz]"     '-- 5
	xSql = xSql & "     , [S_U‘Ö“`•[MF_HŞ].[“E—v]"         '-- 6
	xSql = xSql & "     , [S_U‘Ö“`•[MF_HŞ].[s”Ô†]"       '-- 7
	xSql = xSql & "     , [S_U‘Ö“`•[MF_HŞ].[}”Ô†]"       '-- 8
	xSql = xSql & "     , [S_U‘Ö“`•[MF_HŞ].[ÒÆ­°CD]"       '-- 9
	xSql = xSql & "     , CASE WHEN [S_U‘Ö“`•[MF_ÒÆ­°].[U‘Ö”—Ê]=0"
	xSql = xSql & "            THEN IsNull([WK_Ú¼Ëß].[HŞ—˜—p—Ê],0)"
	xSql = xSql & "            ELSE [S_U‘Ö“`•[MF_HŞ].[U‘Ö”—Ê]/ [S_U‘Ö“`•[MF_ÒÆ­°].[U‘Ö”—Ê]"
	xSql = xSql & "        END "                              '-- 10
	xSql = xSql & "     , [M_Šé‹ÆHŞ].[’²—”{—¦]"            '-- 11
	xSql = xSql & "  FROM [S_U‘Ö“`•[MF_HŞ]"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT Šé‹ÆCD,“X•ÜCD,Šé‹ÆHŞCD,ÒÆ­°CD,HŞ—˜—p—Ê"
	xSql = xSql & "          FROM TMP_ƒŒƒVƒs“WŠJ_ƒƒjƒ…["
	xSql = xSql & "         WHERE [TMP_ƒŒƒVƒs“WŠJ_ƒƒjƒ…[].[ŠK‘w”Ô†] = 1 "
	xSql = xSql & "           AND [TMP_ƒŒƒVƒs“WŠJ_ƒƒjƒ…[].[ŠJn“ú] <= '" &  apstrFurikaeBi & "'"
	xSql = xSql & "           AND [TMP_ƒŒƒVƒs“WŠJ_ƒƒjƒ…[].[I—¹“ú] >= '" &  apstrFurikaeBi & "'"
	xSql = xSql & "           AND [TMP_ƒŒƒVƒs“WŠJ_ƒƒjƒ…[].[ŠK‘w”Ô†] = 1 "
	xSql = xSql & "           AND [TMP_ƒŒƒVƒs“WŠJ_ƒƒjƒ…[].[Šé‹ÆCD] = ?" 
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'Šé‹ÆCD:Numeric(8, 0)
	xSql = xSql & "           AND [TMP_ƒŒƒVƒs“WŠJ_ƒƒjƒ…[].[“X•ÜCD] = ?" 
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)			'“X•ÜCD:Numeric(4, 0)
	xSql = xSql & "       ) WK_Ú¼Ëß"
	xSql = xSql & "    ON [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆHŞCD] = [WK_Ú¼Ëß].[Šé‹ÆHŞCD]"
	xSql = xSql & "   AND [S_U‘Ö“`•[MF_HŞ].[ÒÆ­°CD] = [WK_Ú¼Ëß].[ÒÆ­°CD]"
	xSql = xSql & "   AND [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆCD] = [WK_Ú¼Ëß].[Šé‹ÆCD]"
	xSql = xSql & "  LEFT JOIN [S_U‘Ö“`•[MF_ÒÆ­°]"
	xSql = xSql & "    ON [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆCD] = [S_U‘Ö“`•[MF_ÒÆ­°].[Šé‹ÆCD]"
	xSql = xSql & "   AND [S_U‘Ö“`•[MF_HŞ].[U‘Ö“`•[”Ô†] = [S_U‘Ö“`•[MF_ÒÆ­°].[U‘Ö“`•[”Ô†]"
	xSql = xSql & "   AND [S_U‘Ö“`•[MF_HŞ].[s”Ô†] = [S_U‘Ö“`•[MF_ÒÆ­°].[s”Ô†]"
	xSql = xSql & "  LEFT JOIN M_Šé‹ÆHŞ"
	xSql = xSql & "    ON [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆCD] = [M_Šé‹ÆHŞ].[Šé‹ÆCD]"
	xSql = xSql & "   AND [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆHŞCD] = [M_Šé‹ÆHŞ].[Šé‹ÆHŞCD]"
	xSql = xSql & "  LEFT JOIN M_’PˆÊ"
	xSql = xSql & "    ON [M_Šé‹ÆHŞ].[’²—’PˆÊCD] = [M_’PˆÊ].[’PˆÊCD]"
	xSql = xSql & " WHERE [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆCD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'Šé‹ÆCD:Numeric(8, 0)
	xSql = xSql & "   AND [S_U‘Ö“`•[MF_HŞ].[U‘Ö“`•[”Ô†] = ?"
	Call xParameterList.AddNumeric(apintMeisai_DenpyouBangou, 8, 0)	'‘I‘ğU‘Ö“`•[”Ô†:Numeric(8, 0)
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       [S_U‘Ö“`•[MF_HŞ].[s”Ô†] ASC, [S_U‘Ö“`•[MF_HŞ].[}”Ô†] ASC"
	'SQLÀs
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempShokuzaiInfoCnt, xTempShokuzaiInfoTbl, "afCreateMenuWK(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Exit Function
    End Select


	Set xParameterList = Nothing
	If xTempShokuzaiInfoCnt > 0 Then
		Set xParameterList = New ParameterList
		xSql = ""
		'ƒ[ƒNƒf[ƒ^“o˜^SQL•¶
		xSql = xSql & "INSERT INTO [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ]"
		xSql = xSql & "     ( [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[SESSIONID]"
		xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[ì¬“ú]"
		xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[Šé‹ÆCD]"
		xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[s”Ô†]"
		xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[}”Ô†]"
		xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[ÒÆ­°CD]"
		xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[Šé‹ÆHŞCD]"
		xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[Šé‹ÆHŞ–¼Ì]"
		xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[U‘Ö”—Ê]"
		xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[’PˆÊ–¼Ì]"
		xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[’P‰¿]"
		xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[‹àŠz]"
		xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[“E—v]"
		xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[HŞ—˜—p—Ê]"
		xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[’²—”{—¦]"
		xSql = xSql & ") VALUES"
		For xIdx = 0 To UBound(xTempShokuzaiInfoTbl, 2)
			'ÒÆ­°CD‚ª•Ï‚í‚Á‚½‚çA}”ÔƒJƒEƒ“ƒ^[‚ğ‰Šú‰»‚µAs”ÔƒJƒEƒ“ƒ^‚ğƒJƒEƒ“ƒgƒAƒbƒv
			If xTempShokuzaiInfoTbl(4,xIdx) <> xintEdaBackUp Then
				xintEdaCounter = 1
				xintGyouCounter = xintGyouCounter + 1
				xintEdaBackUp = xTempShokuzaiInfoTbl(4,xIdx)
			End If
			
			If xIdx = 0 Then
				xSql = xSql & "  ("
			Else
				xSql = xSql & "  ,("
			End If
			xSql = xSql & " '"  & Session.SessionID & "'"               '-- ƒZƒbƒVƒ‡ƒ“ID
			xSql = xSql & " ,'" & apstrStartUpDateTime & "'"            '-- ì¬“ú
			xSql = xSql & " ,"  & aplngLogonKigyoCd                     '-- ƒƒOƒCƒ“Šé‹ÆCD
			xSql = xSql & " ,"  & xTempShokuzaiInfoTbl(7,xIdx)          '-- s”Ô†
			xSql = xSql & " ,"  & xTempShokuzaiInfoTbl(8,xIdx)          '-- }”Ô†
			xSql = xSql & " ,'" & xTempShokuzaiInfoTbl(9,xIdx) & "'"    '-- ÒÆ­°CD
			xSql = xSql & " ,'" & xTempShokuzaiInfoTbl(0,xIdx) & "'"    '-- Šé‹ÆHŞCD
			xSql = xSql & " ,'" & xTempShokuzaiInfoTbl(1,xIdx) & "'"    '-- Šé‹ÆHŞ–¼Ì
			xSql = xSql & " ,"  & xTempShokuzaiInfoTbl(2,xIdx)          '-- U‘Ö”—Ê
			xSql = xSql & " ,'" & xTempShokuzaiInfoTbl(3,xIdx) & "'"    '-- ’PˆÊ–¼Ì
			xSql = xSql & " ,"  & xTempShokuzaiInfoTbl(4,xIdx)          '-- ’P‰¿
			xSql = xSql & " ,"  & xTempShokuzaiInfoTbl(5,xIdx)          '-- ‹àŠz
			xSql = xSql & " ,'" & xTempShokuzaiInfoTbl(6,xIdx) & "'"    '-- “E—v
			xSql = xSql & " ," & xTempShokuzaiInfoTbl(10,xIdx)          '-- HŞ—˜—p—¿
			xSql = xSql & " ," & xTempShokuzaiInfoTbl(11,xIdx)          '-- ’²—”{—¦
			xSql = xSql & ")"
			xintEdaCounter = xintEdaCounter + 1
		Next

		'INSERTÀs
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afCreateMenuWK(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) 
        If xResultCode <> SQL_SUCCESS Then
            If cfSystemRetryPossible(xResultCode) Then
			    apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
			    apintDefault_ErrCd = G_CON_RESULT_CODE_NG
            End If            
    		Set xParameterList = Nothing
            Exit Function
        End If

		Set xParameterList = Nothing
	End If
	
	
	'---------------------------------------------------------------------------------
	'ytgf430zWTS_U‘Ö“`•[MF_ÒÆ­°iƒ[ƒNj‚Ö“o˜^
	'---------------------------------------------------------------------------------
	Set xParameterList = New ParameterList
	xSql = ""	
	xSql = xSql & "INSERT INTO [WTS_U‘Ö“`•[MF_ÒÆ­°] "
	xSql = xSql & "     ( [WTS_U‘Ö“`•[MF_ÒÆ­°].[SESSIONID]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°].[ì¬“ú]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°].[Šé‹ÆCD]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°].[s”Ô†]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°].[ÒÆ­°CD]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°].[ÒÆ­°–¼Ì]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°].[U‘Ö”—Ê]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°].[”„‰¿]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°].[”„‰¿‹àŠz]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°].[Œ´‰¿]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°].[Œ´‰¿‹àŠz]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT DISTINCT"  
	xSql = xSql & "       '"  & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrStartUpDateTime & "'"
	xSql = xSql & "     , [S_U‘Ö“`•[MF_ÒÆ­°].[Šé‹ÆCD]"
	xSql = xSql & "     , [S_U‘Ö“`•[MF_ÒÆ­°].[s”Ô†]"
	xSql = xSql & "     , [S_U‘Ö“`•[MF_ÒÆ­°].[ÒÆ­°CD]"
	xSql = xSql & "     , case when [V—\–ñ“ú] <= '" & apstrFurikaeBi &"' then  [VÒÆ­°–¼Ì] else [ÒÆ­°–¼Ì] end "
	xSql = xSql & "     , [S_U‘Ö“`•[MF_ÒÆ­°].[U‘Ö”—Ê]"
	xSql = xSql & "     , [S_U‘Ö“`•[MF_ÒÆ­°].[”„‰¿]"
	xSql = xSql & "     , [S_U‘Ö“`•[MF_ÒÆ­°].[”„‰¿‹àŠz]"
	xSql = xSql & "     , ROUND(WK_Œ´‰¿.[Œ´‰¿], 2)"
	xSql = xSql & "     , ROUND(WK_Œ´‰¿.[Œ´‰¿] * [S_U‘Ö“`•[MF_ÒÆ­°].[U‘Ö”—Ê], 0)"
	xSql = xSql & "  FROM [S_U‘Ö“`•[MF_ÒÆ­°] "
	If xblnTenpoMenuExist = True Then
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       [M_“X•ÜÒÆ­°]"
		xSql = xSql & "    ON [S_U‘Ö“`•[MF_ÒÆ­°].[Šé‹ÆCD] = [M_“X•ÜÒÆ­°].[Šé‹ÆCD]"
		xSql = xSql & "   AND [S_U‘Ö“`•[MF_ÒÆ­°].[ÒÆ­°CD] = [M_“X•ÜÒÆ­°].[ÒÆ­°CD]"
	Else
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "      (SELECT [M_“X•Ü].[Šé‹ÆCD] "
		xSql = xSql & "            , [M_ÒÆ­°].[ÒÆ­°CD] "
		xSql = xSql & "            , [M_ÒÆ­°].[ÒÆ­°–¼Ì] "
		xSql = xSql & "            , [M_ÒÆ­°].[VÒÆ­°–¼Ì] "
		xSql = xSql & "            , [M_ÒÆ­°].[V—\–ñ“ú] "
		xSql = xSql & "            , [M_“X•Ü].[“X•ÜCD] "
		xSql = xSql & "         FROM [M_“X•Ü] "
		xSql = xSql & "         LEFT JOIN"
		xSql = xSql & "              [M_ÒÆ­°] "
		xSql = xSql & "           ON [M_“X•Ü].[Šé‹ÆCD] = [M_ÒÆ­°].[Šé‹ÆCD] "
		xSql = xSql & "          AND [M_“X•Ü].[‹Æ‘ÔCD] = [M_ÒÆ­°].[‹Æ‘ÔCD]"
		xSql = xSql & "      ) [M_ÒÆ­°]"
		xSql = xSql & "   ON [S_U‘Ö“`•[MF_ÒÆ­°].[Šé‹ÆCD] = [M_ÒÆ­°].[Šé‹ÆCD]"
		xSql = xSql & "  AND [S_U‘Ö“`•[MF_ÒÆ­°].[ÒÆ­°CD] = [M_ÒÆ­°].[ÒÆ­°CD]"
	End If
	xSql = xSql & " LEFT JOIN"
	xSql = xSql & "      (SELECT s”Ô†, SUM(HŞ—˜—p—Ê * ’P‰¿) AS Œ´‰¿"
	xSql = xSql & "         FROM WTS_U‘Ö“`•[MF_ÒÆ­°HŞ"
	xSql = xSql & "        WHERE SESSIONID = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID:Varchar(20)
	xSql = xSql & "          AND ì¬“ú = ?"
	Call xParameterList.AddVarchar(apstrStartUpDateTime, 19)			'ì¬“ú:Varchar(19)
	xSql = xSql & "        GROUP BY s”Ô†"
	xSql = xSql & "      ) AS WK_Œ´‰¿"
	xSql = xSql & "   ON [S_U‘Ö“`•[MF_ÒÆ­°].s”Ô† = WK_Œ´‰¿.s”Ô†"
	xSql = xSql & " WHERE [S_U‘Ö“`•[MF_ÒÆ­°].[U‘Ö“`•[”Ô†] = ?"
	Call xParameterList.AddNumeric(apintMeisai_DenpyouBangou, 8, 0)	'‘I‘ğU‘Ö“`•[”Ô†:Numeric(8, 0)
	xSql = xSql & "   AND [S_U‘Ö“`•[MF_ÒÆ­°].[Šé‹ÆCD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'Šé‹ÆCD:Numeric(8, 0)
	If xblnTenpoMenuExist = True Then
		xSql = xSql & "   AND [M_“X•ÜÒÆ­°].[“X•ÜCD] = ?"
    Else
		xSql = xSql & "   AND [M_ÒÆ­°].[“X•ÜCD] = ?"
	End If
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)			    '“X•ÜCD:Numeric(4, 0)
	xSql = xSql & " ORDER BY [S_U‘Ö“`•[MF_ÒÆ­°].[s”Ô†] ASC"
	
	'INSERTÀs
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afCreateMenuWK(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        If cfSystemRetryPossible(xResultCode) Then
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If            
    	Set xParameterList = Nothing
        Exit Function
    End If

	Set xParameterList = Nothing
	
	afCreateMenuWK = True

End Function

Function afCreatSyokuzaiWK()
'************************************************************************
'*  ŠÖ”–¼      : Function afCreatSyokuzaiWK()
'*  ‹@”\ŠT—v    : ƒ[ƒNƒe[ƒuƒ‹“o˜^ˆ—(HŞ)
'*  ˆø”        : –³‚µ
'*  ”õl        :
'*  XV—š—ğ	: Rev 13.11.19 V‹Kì¬ by ¬”ö
'*              : Rev 15.9.3  No.15_050 ƒGƒ‰[ŒŸ’mA‘€ìƒƒOæ“¾ V‹KŠÖ”“±“ü by ––‰i
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
    
    afCreatSyokuzaiWK = False

	Set xParameterList = New ParameterList

	xSql = ""
	'ƒ[ƒNƒf[ƒ^“o˜^SQL•¶
	xSql = xSql & "  INSERT INTO [WTS_U‘Ö“`•[MF_HŞ]"
	xSql = xSql & "  ("
	xSql = xSql & "  [WTS_U‘Ö“`•[MF_HŞ].[SESSIONID]"
	xSql = xSql & " ,[WTS_U‘Ö“`•[MF_HŞ].[ì¬“ú]"
	xSql = xSql & " ,[WTS_U‘Ö“`•[MF_HŞ].[Šé‹ÆCD]"
	xSql = xSql & " ,[WTS_U‘Ö“`•[MF_HŞ].[s”Ô†]"
	xSql = xSql & " ,[WTS_U‘Ö“`•[MF_HŞ].[Šé‹ÆHŞCD]"
	xSql = xSql & " ,[WTS_U‘Ö“`•[MF_HŞ].[Šé‹ÆHŞ–¼Ì]"
	xSql = xSql & " ,[WTS_U‘Ö“`•[MF_HŞ].[U‘Ö”—Ê]"
	xSql = xSql & " ,[WTS_U‘Ö“`•[MF_HŞ].[’PˆÊ–¼Ì]"
	xSql = xSql & " ,[WTS_U‘Ö“`•[MF_HŞ].[’P‰¿]"
	xSql = xSql & " ,[WTS_U‘Ö“`•[MF_HŞ].[‹àŠz]"
	xSql = xSql & " ,[WTS_U‘Ö“`•[MF_HŞ].[“E—v]"
	xSql = xSql & ")"

	xSql = xSql & " SELECT"
	xSql = xSql & "       '"  & Session.SessionID & "'"               '-- ƒZƒbƒVƒ‡ƒ“ID
	xSql = xSql & "       ,'" & apstrStartUpDateTime & "'"            '-- ì¬“ú
	xSql = xSql & "       ,"  & aplngLogonKigyoCd                     '-- ƒƒOƒCƒ“Šé‹ÆCD
	xSql = xSql & "       ,[S_U‘Ö“`•[MF_HŞ].[s”Ô†]"
	xSql = xSql & "       ,[S_U‘Ö“`•[MF_HŞ].[Šé‹ÆHŞCD]"
	xSql = xSql & "       ,[M_Šé‹ÆHŞ].[Šé‹ÆHŞ–¼Ì]"
	xSql = xSql & "       ,[S_U‘Ö“`•[MF_HŞ].[U‘Ö”—Ê]"
	xSql = xSql & "       ,[M_’PˆÊ].[’PˆÊ–¼Ì]"
	xSql = xSql & "       ,[S_U‘Ö“`•[MF_HŞ].[U‘Ö’P‰¿]"
	xSql = xSql & "       ,[S_U‘Ö“`•[MF_HŞ].[U‘Ö‹àŠz]"
	xSql = xSql & "       ,[S_U‘Ö“`•[MF_HŞ].[“E—v]"
	xSql = xSql & "   FROM [S_U‘Ö“`•[MF_HŞ]"
	xSql = xSql & "   LEFT JOIN [M_Šé‹ÆHŞ]"
	xSql = xSql & "          ON [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆCD] = [M_Šé‹ÆHŞ].[Šé‹ÆCD]"
	xSql = xSql & "         AND [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆHŞCD] = [M_Šé‹ÆHŞ].[Šé‹ÆHŞCD]"
	xSql = xSql & "   LEFT JOIN [VM_Šé‹Æ“X•ÜHŞ]"
	xSql = xSql & "          ON [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆCD] = [VM_Šé‹Æ“X•ÜHŞ].[Šé‹ÆCD]"
	xSql = xSql & "         AND [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆHŞCD] = [VM_Šé‹Æ“X•ÜHŞ].[Šé‹ÆHŞCD]"
	xSql = xSql & "         AND [VM_Šé‹Æ“X•ÜHŞ].[“X•ÜCD] =" & xFurikaeDenpyouHFTbl(4,0)
	xSql = xSql & "   LEFT JOIN [M_’PˆÊ]"
	xSql = xSql & "          ON CASE WHEN [VM_Šé‹Æ“X•ÜHŞ].[”¼»•i‹æ•ª] = 1"
	xSql = xSql & "                  THEN [VM_Šé‹Æ“X•ÜHŞ].[–{•”İŒÉ’PˆÊ]"
	xSql = xSql & "                  ELSE CASE WHEN [VM_Šé‹Æ“X•ÜHŞ].[Vd“üæŠJn“ú] > '" & xFurikaeDenpyouHFTbl(1,0) & "'"
	xSql = xSql & "                            THEN [VM_Šé‹Æ“X•ÜHŞ].[’P‰¿’PˆÊ]"
	xSql = xSql & "                            ELSE [VM_Šé‹Æ“X•ÜHŞ].[V’P‰¿’PˆÊ]"
	xSql = xSql & "                       END"
	xSql = xSql & "             END = [M_’PˆÊ].[’PˆÊCD]"
	xSql = xSql & "  WHERE [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆCD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'Šé‹ÆCD:Numeric(8, 0)
	xSql = xSql & "    AND [S_U‘Ö“`•[MF_HŞ].[U‘Ö“`•[”Ô†] = ?"
	Call xParameterList.AddNumeric(apintMeisai_DenpyouBangou, 8, 0)	'‘I‘ğU‘Ö“`•[”Ô†:Numeric(8, 0)
	
	xRecShokuzaiCnt = 0

	'INSERTÀs
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecShokuzaiCnt, "afCreatSyokuzaiWK(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        If cfSystemRetryPossible(xResultCode) Then
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If            
    	Set xParameterList = Nothing
        Exit Function
    End If

	Set xParameterList = Nothing

    afCreatSyokuzaiWK = True

End Function

Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  ŠÖ”–¼      : Function afGetKessanDayGatsudoFlg
'*  ‹@”\ŠT—v    : ŒˆZ“ú‚ÆŒ“xÌ×¸Ş‚ğæ“¾
'*  ˆø”        : ByRef rintKessanDay  : ŒˆZ“ú(OUT)
'*              : ByRef rintGatsudoFlg : Œ“xÌ×¸Ş(OUT)
'*  –ß‚è’l      : True:³íAFalse:ˆÙí
'*  ”õl        :
'*  XV—š—ğ    : Rev 14.10.22  V‹Kì¬ by ––‰i
'*              : Rev 15.9.3  No.15_050 ƒGƒ‰[ŒŸ’mA‘€ìƒƒOæ“¾ V‹KŠÖ”“±“ü by ––‰i
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	afGetKessanDayGatsudoFlg = False
	
	Set xParameterList = New ParameterList
	'SQL•¶
	xSql = "SELECT"
	xSql = xSql & " [M_Šé‹Æ].[ŒˆZ“ú]"
	xSql = xSql & ",[M_Šé‹Æ].[Œ“xÌ×¸Ş]"
	xSql = xSql & " FROM [M_Šé‹Æ]"
	xSql = xSql & " WHERE [M_Šé‹Æ].[Šé‹ÆCD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'Šé‹ÆCD:Numeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rintKessanDay     = CLng(xTempTbl(0,0))
		rintGatsudoFlg    = CLng(xTempTbl(1,0))
		afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
	End Select

	Set xParameterList = Nothing
	
End Function

Function afGetZaikoKikan(ByVal vMode)
'************************************************************************
'*	ŠÖ”–¼			: Function afGetZaikoKikan
'*	‹@”\ŠT—v		: İŒÉŠÇ—ŠúŠÔæ“¾ˆ—
'*	ˆø”			: ByVal vMode		:æ“¾ƒ‚[ƒh ŠJn“ú:1   I—¹“ú:2
'*	–ß‚è’l			: True:³íAFalse:ˆÙí
'*	”õl			:
'*	XV—š—ğ		: Rev 14.10.22  V‹Kì¬ by ––‰i
'*                  : Rev 15.9.3  No.15_050 ƒGƒ‰[ŒŸ’mA‘€ìƒƒOæ“¾ V‹KŠÖ”“±“ü by ––‰i
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	Dim xstrHaikiDate
	Dim xDateFrom
	Dim xDateTo
	Dim xTemp
	Dim xstrZaikoShimeYM
	Dim xstrNextZaikoShimeDay
	afGetZaikoKikan = False
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		Exit Function
	End If

	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & " LEFT(CONVERT(varchar, DATEADD(month, 1, [’÷”NŒ] + '/01'), 111), 10)"
	xSql = xSql & " FROM [M_İŒÉºİÄÛ°Ù] WITH (NOLOCK)"	
	xSql = xSql & " WHERE M_İŒÉºİÄÛ°Ù.Šé‹ÆCD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'Šé‹ÆCDcNumeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetZaikoKikan(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		xstrZaikoShimeYM	= xTempTbl(0, 0)
		
        'Ÿ‰ñİŒÉ’÷“úæ“¾EİŒÉŠÇ—‘ÎÛŠúŠÔAŠJn“úæ“¾
        Call csGetGetudoDate(xstrZaikoShimeYM, apintKessanDay, apintGatsudoFlg, xDateFrom, xstrNextZaikoShimeDay)

        'İŒÉŠÇ—‘ÎÛŠúŠÔAI—¹“úæ“¾
        Call csGetGetudoDate(Format(dateadd("m", 1, xstrNextZaikoShimeDay),"yyyy/mm/dd"), apintKessanDay, apintGatsudoFlg, xTemp, xDateTo)		
		
		If vMode = 1 Then
			apZaikoKanriEndDate	= xDateFrom
		Else
			apZaikoKanriEndDate	= xDateTo
		End If
		afGetZaikoKikan = True
    Case SQL_DATA_NONE
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
	End Select
    	
	Set xParameterList = Nothing
	
End Function

%>
