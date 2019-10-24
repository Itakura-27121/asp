<!-- FurikaeMokutekiSelect.asp -->

<%
'************************************************************************
'*  ƒ‚ƒWƒ…[ƒ‹–¼    : FurikaeMokutekiSelect.asp
'*  ‹@”\ŠT—v        : U‘Ö–Ú“IƒZƒŒƒNƒgˆ—
'*  ”õl            : 
'*  XV—š—ð        : Rev 13.11.19 V‹Kì¬ by ¬”ö
'*                  : Rev 15.9.3  No.15_050 ƒGƒ‰[ŒŸ’mA‘€ìƒƒOŽæ“¾ V‹KŠÖ”“±“ü by ––‰i
'*                  : Rev 16.3.2   No.15_068 ”z‘—•”–å‚ÌU‘Ö“`•[§Œä by ]è
'************************************************************************
'¡’è”i’l‚ÌŽ‚¿•ûj
Const P_CON_FURIKAEMOKUTEKI_SELECT_VALUE_TYPE_CODE			= 0		'U‘Ö–Ú“ICD
Const P_CON_FURIKAEMOKUTEKI_SELECT_VALUE_TYPE_KIGYO_FURIKAEMOKUTEKI = 1

Function afIsExistFurikaeMokutekiList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vintHaisouFurikaeTenpoFlg, ByVal vblnLogFlg)
'************************************************************************
'*  ŠÖ”–¼      : Function afIsExistFurikaeMokutekiList_Param
'*  ‹@”\ŠT—v    : U‘Ö–Ú“IƒŠƒXƒgƒf[ƒ^‚Ì‘¶Ýƒ`ƒFƒbƒN
'*  ˆø”        : ByVal vintMode                  : 0:’ÊíA1:¼Þ°Šé‹Æ–{•”A2:»Þ°Šé‹Æ–{•”A3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd          : ƒƒOƒIƒ“Šé‹ÆCD(IN)
'*              : ByVal vstrLogonUserId           : ƒƒOƒIƒ“ƒ†[ƒUID(IN)
'*              : ByVal vintTenpoKubun            : 0:“X•ÜA1:“X•Ü+–{•”A2:“X•Ü+”z‘—A3:–{•”+”z‘—A4:”z‘—A9:‘S‚Ä(IN)
'*              : ByVal vstrKitenDay              : Šî“_“ú(IN)
'*              : ByVal vintHaisouFurikaeTenpoFlg : ”z‘—•”–åU‘Ö“X•Ü§Œäƒtƒ‰ƒO(IN)
'*              : ByVal vblnLogFlg                : ƒfƒoƒbƒOƒƒOo—Íƒtƒ‰ƒO(TrueŽž‚Ì‚ÝƒfƒoƒbƒOƒƒOo—Í)(IN)
'*  –ß‚è’l      : True:‘¶Ý‚·‚é False:‘¶Ý‚µ‚È‚¢
'*  ”õl        : 
'*  XV—š—ð    : Rev 13.11.19 V‹Kì¬ by ¬”ö
'*              : Rev 15.9.3  No.15_050 ƒGƒ‰[ŒŸ’mA‘€ìƒƒOŽæ“¾ V‹KŠÖ”“±“ü by ––‰i
'*              : Rev 16.3.2   No.15_068 ”z‘—•”–å‚ÌU‘Ö“`•[§Œä by ]è
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xResultCode

	afIsExistFurikaeMokutekiList_Param = False
	
	Set xParameterList = New ParameterList
	
	'SQL•¶¶¬
	xSql =  "SELECT"
	xSql = xSql & " [M_U‘Ö–Ú“I].[U‘Ö–Ú“ICD]"
	xSql = xSql & ",[M_U‘Ö–Ú“I].[U‘Ö–Ú“I]"
	xSql = xSql & "  FROM [M_U‘Ö–Ú“I]"
	xSql = xSql & " WHERE [M_U‘Ö–Ú“I].[Šé‹ÆCD] = ?"
	Call xParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)			'Šé‹ÆCD:Numeric(8, 0)

    '”z‘—•”–åU‘Ö“X•Ü§Œäƒtƒ‰ƒO‚ª1‚Ìê‡
    'NOT (U‘Öæ“X•Ü•”–å§Œä = 1 AND U‘Öæ“X•ÜCDA•”–åCD‚ª•\Ž¦‘ÎÛŠO)
    If vintHaisouFurikaeTenpoFlg = "1" Then
    	xSql = xSql & " AND ([M_U‘Ö–Ú“I].[U‘Öæ“X•Ü•”–å§Œä] <> 1)"
    	xSql = xSql & " UNION "
	    xSql = xSql & " SELECT"
	    xSql = xSql & " [M_U‘Ö–Ú“I].[U‘Ö–Ú“ICD]"
	    xSql = xSql & ",[M_U‘Ö–Ú“I].[U‘Ö–Ú“I]"
	    xSql = xSql & "  FROM [M_U‘Ö–Ú“I]"
	    xSql = xSql & " WHERE [M_U‘Ö–Ú“I].[Šé‹ÆCD] = ?"
	    Call xParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)			'Šé‹ÆCD:Numeric(8, 0)
    	xSql = xSql & " AND ([M_U‘Ö–Ú“I].[U‘Öæ“X•Ü•”–å§Œä] = 1)"
	    xSql = xSql & " AND EXISTS ("
	    xSql = xSql & "       SELECT *"
	    xSql = xSql & "         FROM [G_ÝŒÉÆ‰ï‘ÎÛ“X•Ü•”–åF]"
	    xSql = xSql & "        WHERE [M_U‘Ö–Ú“I].[Šé‹ÆCD]       = [G_ÝŒÉÆ‰ï‘ÎÛ“X•Ü•”–åF].[Šî€Šé‹ÆCD]"
	    xSql = xSql & "          AND [M_U‘Ö–Ú“I].[U‘Öæ“X•ÜCD] = [G_ÝŒÉÆ‰ï‘ÎÛ“X•Ü•”–åF].[•\Ž¦‘ÎÛ“X•ÜCD]"
	    xSql = xSql & "          AND [M_U‘Ö–Ú“I].[U‘Öæ•”–åCD] = [G_ÝŒÉÆ‰ï‘ÎÛ“X•Ü•”–åF].[•\Ž¦‘ÎÛ•”–åCD]"
	    xSql = xSql & "            )"
    End If

	xSql = xSql & " ORDER BY"
	xSql = xSql & " [M_U‘Ö–Ú“I].[U‘Ö–Ú“ICD]"
	'SQLŽÀs
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afIsExistFurikaeMokutekiList_Param(FurikaeMokutekiSelect.asp)",  "selectbox_param", vblnLogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
        afIsExistFurikaeMokutekiList_Param = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = 7
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function
%>
