<!-- denpyo_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'¡•Ï”éŒ¾
	'ˆ—ƒ‚[ƒh
	Dim apintBeofre_ShoriMode       '‘O‰ñˆ—ƒ‚[ƒhi–ß‚éŽž—pj
	Dim apintDefault_ShoriMode      '¡‰ñˆ—ƒ‚[ƒh
	'@ËŽÀsˆ—A‰æ–Ê•\Ž¦‚Ì§Œä‚É—˜—p
	
	'¡•Ï”éŒ¾iƒwƒbƒ_î•ñj
	Dim apstrDenpyoNumber               '“`•[”Ô†
	Dim apintDenpyoKubun                '“`•[‹æ•ª
	Dim apstrTeiseimotoDenpyoNumber     '’ù³Œ³“`•[”Ô†
	Dim apstrHacchumotoDenpyoNumber     '”­’Œ³“`•[”Ô†
	Dim apdateHacchubi                  '”­’“ú
    Dim apdateNouhinbi                  '”[•i“ú
	Dim aplngKigyoCd				    'Šé‹ÆCD
	Dim apstrKigyoName                  'Šé‹Æ–¼Ì
	Dim apintTenpoCd                    '“X•ÜCD
	Dim apstrTenpoName                  '“X•Ü–¼Ì
	Dim aplngShiiresakiCd	            '”­’æŽd“üæCD
	Dim apstrShiiresakiCd_Jisha         '”­’æŽd“üæŽ©ŽÐŠÇ—CD
	Dim apstrShiiresakiName             '”­’æŽd“üæ–¼Ì
	Dim apintEigyoshoCd                 '”­’æ‰c‹ÆŠCD
	Dim apstrEigyoshoName			    '”­’æ‰c‹ÆŠ–¼Ì
	Dim aplngHacchumotoShiiresakiCd     '”­’Œ³Žd“üæCD(’†’ ‡)
	Dim apintHacchumotoEigyoshoCd       '”­’Œ³‰c‹ÆŠCD(’†’ ‡)
	Dim apstrHacchumotoShiiresakiName   '”­’Œ³Žd“üæ–¼Ì(’†’ ‡)
	Dim apstrNouhinBikou                '”[•i”õl
	Dim apstrJuchuKakuteiBikou_1        'Žó’Šm’è‘”õl(1)
	Dim apstrJuchuKakuteiBikou_2        'Žó’Šm’è‘”õl(2)
	Dim apstrJuchuKakuteiBikou_3        'Žó’Šm’è‘”õl(3)
	Dim apstrHacchuBikou_1              '”­’‘”õl(1)
	Dim apstrHacchuBikou_2              '”­’‘”õl(2)
	Dim apstrHacchuBikou_3              '”­’‘”õl(3)
	Dim apintDenpyoNumberRequireFlg     '”­’Œ³“`•[”Ô†•K{ƒtƒ‰ƒO
	Dim apintHeaderJohoHojiSenniFlg             'uƒwƒbƒ_î•ñ‚ð•ÛŽ‚µV‹K“`•[‚ðì¬vƒ{ƒ^ƒ“‰Ÿ‰ºŒã‚Ì‰æ–Ê‚©‚Ç‚¤‚©‚Ì”»’fÌ×¸Þ
	'¡•Ï”éŒ¾(ajaxˆ——p)
	Dim apintResultCode				    'Œ‹‰ÊƒR[ƒh
	Dim apstrWorkCreateDate			    'ƒ[ƒNì¬“úŽž
	Dim aplngRecordCnt                  'ƒŒƒR[ƒhŒ”
	Dim aparrRecordTbl()			    '•\Ž¦ƒŒƒR[ƒh”z—ñ
	Dim apblnMeisaiDeleteFlg            '“`•[íœÌ×¸Þ
	Dim apstrSourceId				    'ƒCƒxƒ“ƒg‹N“®Œ³ID
	Dim apstrShokuzaiCd                 'HÞCD
	Dim apRequestDataMap
	'¡•Ï”éŒ¾i–ß‚é—pî•ñj
	Dim apstrDefaultDenpyoNumber        'Œ³“`•[”Ô†
	Dim apdateDefaultNouhinbi           '“`•[ì¬Žž”[•i“ú
	Dim apstrWorkCreateDate_PreURL      'ƒ[ƒNì¬“úŽž
	Dim apintDispCount_PreURL           '•\Ž¦Œ”
	Dim apintCurrentPage_PreURL         'Œ»Ýƒy[ƒW
	Dim apintDispOrder_PreURL           '•\Ž¦‡
	
	

Sub asInitialize_Denpyo()
'************************************************************************
'*  ŠÖ”–¼      : Function asInitialize_Denpyo()
'*  ‹@”\ŠT—v    : –¾×ŒŸõE•\Ž¦‰æ–Ê‚Ì‰Šúˆ—
'*  ˆø”        : –³‚µ
'*  ”õl        :
'*  XV—š—ð    : Rev 14.5.29@V‹Kì¬ byXì
'*              : Rev 15.3.19@ƒwƒbƒ_î•ñ‚ª“¯‚¶V‹K“`•[‚Ì˜A‘±ì¬‚É‘Î‰ž by “¡–{
'************************************************************************
	Dim xTemp
	
	'--------------------------------------------------
	'ytnf070z•Ï”‰Šú‰»ˆ—
	'--------------------------------------------------
    apstrDenpyoNumber             = "V‹K"
    apintDenpyoKubun              = P_CON_DENPYOU_KUBUN_NORMAL
    apstrDefaultDenpyoNumber      = ""
    apstrTeiseimotoDenpyoNumber   = ""   
    apstrHacchumotoDenpyoNumber   = ""
    apdateHacchubi                = cfFormatDateYMD(Now)
    apdateNouhinbi                = cfFormatDateYMD(Now)
    aplngKigyoCd				  = 0
    apstrKigyoName                = ""
    apintTenpoCd                  = 0
    apstrTenpoName                = ""
    aplngShiiresakiCd	          = 0
    apstrShiiresakiCd_Jisha       = ""
    apstrShiiresakiName           = ""
    apintEigyoshoCd               = 0
    apstrEigyoshoName			  = ""
    aplngHacchumotoShiiresakiCd   = 0
    apintHacchumotoEigyoshoCd     = 0
    apstrHacchumotoShiiresakiName = ""
    apstrNouhinBikou              = ""
    apstrJuchuKakuteiBikou_1      = ""
    apstrJuchuKakuteiBikou_2      = ""
    apstrJuchuKakuteiBikou_3      = ""
    apstrHacchuBikou_1            = ""
    apstrHacchuBikou_2            = P_CON_MSG_HACCHU_BIKOU_2
    apstrHacchuBikou_3            = ""
    apintDenpyoNumberRequireFlg   = 0
    
    apstrWorkCreateDate           = cfSetDatetime()
    aplngRecordCnt                = 0
	
	
	'--------------------------------------------------
	'ytnf070z‘S‰æ–Ê‚©‚ç‚ÌˆøŒp’l‚ðŽæ“¾
	'--------------------------------------------------
	Select Case apintDefault_ShoriMode
	Case P_CON_SHORI_MODE_SHINKI
	'ŸV‹K“`•[“o˜^
	        apstrWorkCreateDate_PreURL  = ""
            apdateDefaultNouhinbi       = cfIIf(Hour(Now) < 4, cfFormatDateYMD(DateAdd("d", -1, Now)), cfFormatDateYMD(Now))    '4Žž‚æ‚è‘O‚Í‘O“ú‚Æ‚·‚é
            apintDispCount_PreURL       = P_CON_MAX_COUNT_DEFAULT
            apintCurrentPage_PreURL     = 1
            apintDispOrder_PreURL       = 1
            
            apintHeaderJohoHojiSenniFlg         = cfRequestToCInt("hidHeaderJohoHojiSenniFlg",0)
            If( apintHeaderJohoHojiSenniFlg = 1 )Then
	            apstrHacchumotoDenpyoNumber     = cfRequestToCStr("strHacchumotoDenpyoNumber")
	            apdateHacchubi                  = cfRequestToCStr("dateHacchubi")
	            apdateNouhinbi                  = cfRequestToCStr("dateNouhinbi")
	            aplngKigyoCd				    = cfRequestToCLng("lngKigyoCd",0)
	            apstrKigyoName                  = cfRequestToCStr("strKigyoName")
	            apintTenpoCd                    = cfRequestToCInt("intTenpoCd",0)
	            apstrTenpoName                  = cfRequestToCStr("strTenpoName")
	            aplngShiiresakiCd	            = cfRequestToCLng("lngShiiresakiCd",0)
	            apstrShiiresakiCd_Jisha         = cfRequestToCStr("strShiiresakiCd_Jisha")
	            apstrShiiresakiName             = cfRequestToCStr("strShiiresakiName")
	            apintEigyoshoCd                 = cfRequestToCInt("intEigyoshoCd",0)
	            apstrEigyoshoName			    = cfRequestToCStr("strEigyoshoName")
	            apstrNouhinBikou                = cfRequestToCStr("strNouhinBikou")
	            apstrJuchuKakuteiBikou_1        = cfRequestToCStr("strJuchuKakuteiBikou_1")
	            apstrJuchuKakuteiBikou_2        = cfRequestToCStr("strJuchuKakuteiBikou_2")
	            apstrJuchuKakuteiBikou_3        = cfRequestToCStr("strJuchuKakuteiBikou_3")
	            apstrHacchuBikou_1              = cfRequestToCStr("strHacchuBikou_1")
	            apstrHacchuBikou_2              = cfRequestToCStr("strHacchuBikou_2")
	            apstrHacchuBikou_3              = cfRequestToCStr("strHacchuBikou_3")
	        End If
	Case P_CON_SHORI_MODE_HENPIN, P_CON_SHORI_MODE_TEISEI
	'Ÿ•Ô•i“`•[“o˜^, ’ù³“`•[“o˜^
	    apintBeofre_ShoriMode       = cfRequestToCInt("hidBeforeShoriMode",P_CON_SHORI_MODE_SHINKI)
	    apstrWorkCreateDate         = cfRequestToCStr("hidWkCreateDate_tnf070")
	    If apintBeofre_ShoriMode = P_CON_SHORI_MODE_SHINKI Then
	        apstrWorkCreateDate_PreURL  = ""
            apstrDefaultDenpyoNumber    = cfRequestToCStr("hidDenpyoNo")
            apdateDefaultNouhinbi       = cfRequestToCStr("hidCreateNouhinbi")
            apintDispCount_PreURL       = P_CON_MAX_COUNT_DEFAULT
            apintCurrentPage_PreURL     = 1
            apintDispOrder_PreURL       = 1
	    Else
	        apstrWorkCreateDate_PreURL  = cfRequestToCStr("hidWkCreateDate")
            apstrDefaultDenpyoNumber    = cfRequestToCStr("hidDenpyoNo")
            apdateDefaultNouhinbi       = cfRequestToCStr("hidCreateNouhinbi")
            apintDispCount_PreURL       = cfRequestToCInt("hidDispCount",P_CON_MAX_COUNT_DEFAULT)
            apintCurrentPage_PreURL     = cfRequestToCInt("hidCurrentPage",1)
            apintDispOrder_PreURL       = cfRequestToCInt("hidDispOrder",1)
	    End If
	    
	    apstrTeiseimotoDenpyoNumber     = cfRequestToCStr("strDefaultDenpyoNumber")
        apstrHacchumotoDenpyoNumber     = cfRequestToCStr("strHacchumotoDenpyoNumber")
        apdateHacchubi                  = cfRequestToCStr("dateHacchubi")
        apdateNouhinbi                  = cfRequestToCStr("dateNouhinbi")
        aplngKigyoCd				    = cfRequestToCLng("lngKigyoCd",0)
        apstrKigyoName                  = cfRequestToCStr("strKigyoName")
        apintTenpoCd                    = cfRequestToCInt("intTenpoCd",0)
        apstrTenpoName                  = cfRequestToCStr("strTenpoName")
        aplngShiiresakiCd	            = cfRequestToCLng("lngShiiresakiCd",0)
        apstrShiiresakiName             = cfRequestToCStr("strShiiresakiName")
        apintEigyoshoCd                 = cfRequestToCInt("intEigyoshoCd",0)
        apstrEigyoshoName			    = cfRequestToCStr("strEigyoshoName")
        aplngHacchumotoShiiresakiCd     = cfRequestToCLng("lngHacchumotoShiiresakiCd",0)
        apintHacchumotoEigyoshoCd       = cfRequestToCInt("intHacchumotoEigyoshoCd",0)
        apstrHacchumotoShiiresakiName   = cfRequestToCStr("strHacchumotoShiiresakiName")
        apstrNouhinBikou                = cfRequestToCStr("strNouhinBikou")
        apstrJuchuKakuteiBikou_1        = cfRequestToCStr("strJuchuKakuteiBikou_1")
        apstrJuchuKakuteiBikou_2        = cfRequestToCStr("strJuchuKakuteiBikou_2")
        apstrJuchuKakuteiBikou_3        = cfRequestToCStr("strJuchuKakuteiBikou_3")
        apstrHacchuBikou_1              = cfRequestToCStr("strHacchuBikou_1")
        apstrHacchuBikou_2              = cfRequestToCStr("strHacchuBikou_2")
        apstrHacchuBikou_3              = cfRequestToCStr("strHacchuBikou_3")
        apintDenpyoNumberRequireFlg     = cfRequestToCInt("intDenpyoNumberRequireFlg",0)
	    
	    If apintDefault_ShoriMode = P_CON_SHORI_MODE_HENPIN Then
	        apintDenpyoKubun                = P_CON_DENPYOU_KUBUN_HENPIN
	    End If
	    
	Case P_CON_SHORI_MODE_KOUSHIN, P_CON_SHORI_MODE_ETSURAN
	'Ÿ“`•[XV
 	    apstrWorkCreateDate_PreURL  = cfRequestToCStr("hidWkCreateDate")
        apstrDefaultDenpyoNumber    = cfRequestToCStr("hidDenpyoNo")
        apdateDefaultNouhinbi       = cfRequestToCStr("hidCreateNouhinbi")
        apintDispCount_PreURL       = cfRequestToCInt("hidDispCount",P_CON_MAX_COUNT_DEFAULT)
        apintCurrentPage_PreURL     = cfRequestToCInt("hidCurrentPage",1)
        apintDispOrder_PreURL       = cfRequestToCInt("hidDispOrder",1)
        apintBeofre_ShoriMode       = P_CON_SHORI_MODE_ICHIRAN
        apstrDenpyoNumber           = apstrDefaultDenpyoNumber
        apdateNouhinbi              = apdateDefaultNouhinbi
    End Select
	
	
	'--------------------------------------------------
	'ytnf070zƒZƒŒƒNƒgƒ{ƒbƒNƒXEŒŸõƒŒƒCƒ„[—p ƒ}ƒXƒ^‘¶Ýƒ`ƒFƒbƒN
	'--------------------------------------------------
	'‹N“_“ú‚ðŽæ“¾
	If Not(cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime, apstrKitenDay, apblnConst_DebugMode)) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_JUCHUKIHON_NONE
		Exit Sub
	End If
	
	'Šé‹ÆƒŠƒXƒg‚Ì‘¶Ýƒ`ƒFƒbƒN
	If Not cfIsExistShiiresakiHacchuKigyoList_TN(aplngLogonShiiresakiCd, apintLogonEigyoshoCd, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_KIGYO_NONE
		Exit sub
	End If
	
	'Žd“üæŠÖ˜A•t‚¯‚Ì‘¶Ýƒ`ƒFƒbƒN
	If Not afIsExist_ShiiresakiKanren() Then
	    Exit Sub
	End If
	
	'‰c‹ÆŠŠÔŽæˆøÝ’è‚Ì‘¶Ýƒ`ƒFƒbƒN
	If Not afIsExist_EigyoshoKanren() Then
		Exit sub
	End If
	
	'”­’æŽd“üæ‚Ì‘¶Ýƒ`ƒFƒbƒN
	If Not afIsExistHacchusaki() Then
		Exit sub
	End If
	
	'--------------------------------------------------
	'ytnf070z–¾×•\Ž¦ƒf[ƒ^Žæ“¾
	'--------------------------------------------------
	Select Case apintDefault_ShoriMode
	Case P_CON_SHORI_MODE_SHINKI, _
	     P_CON_SHORI_MODE_KOUSHIN, _
	     P_CON_SHORI_MODE_ETSURAN
	    'ƒ[ƒNƒe[ƒuƒ‹‚Ìƒf[ƒ^Ž–‘Oíœ
	    If Not afDeleteWork_MeisaiSearch() Then
	        apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		    Exit Sub
	    End If
	End Select
	
	Select Case apintDefault_ShoriMode
	Case P_CON_SHORI_MODE_HENPIN
	    '--ƒ[ƒNƒe[ƒuƒ‹‚Ìƒf[ƒ^Žæ“¾
	    '---Œ³“`•[”—ÊEŒ³“`•[’PˆÊ‚ÌXV
	    If Not afUpdateWork_MeisaiMotoDenpyoData() Then
	        apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	        Exit Sub
	    End If
	Case P_CON_SHORI_MODE_TEISEI
	
	Case P_CON_SHORI_MODE_KOUSHIN, P_CON_SHORI_MODE_ETSURAN
	    '--Šù‘¶“`•[‚Ìƒf[ƒ^Žæ“¾
	    '---ƒwƒbƒ_[î•ñ‚ÌŽæ“¾
	    If Not afGetDenpyoHeaderData() Then
	        apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	        Exit Sub
	    End If
	    '---–¾×î•ñ‚ÌŽæ“¾
	    If Not afInsertWork_MeisaiDenpyoData() Then
	        apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	        Exit Sub
	    End If
	    '---˜AŒgÏ‚Ýî•ñ‚ÌŽæ“¾
	    If Not afIsExistRenkeiHistory() Then
	        apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	        Exit Sub
	    End If
	    
	    '---”­’Œ³“`•[”Ô†•K{ƒtƒ‰ƒO‚ÌŽæ“¾
	    If Not afGetJishaKanri_TenpoInfomation(apintDenpyoNumberRequireFlg, xTemp) Then
		    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		    Exit Sub
		End If
	    
	    
	    
	End Select
	
	'--------------------------------------------------------
	' –¾×•\Ž¦—pƒf[ƒ^‚ðŽæ“¾
	'--------------------------------------------------------
	If Not afGetWorkDataList() Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Exit Sub
	End If
	
	
End Sub

'******
'*----- ƒ}ƒXƒ^‘¶Ýƒ`ƒFƒbƒNŠÖ”
'******

Function afIsExist_ShiiresakiKanren()
'************************************************************************
'*  ŠÖ”–¼      : Function afIsExist_ShiiresakiKanren
'*  ‹@”\ŠT—v    : M_Žd“üæ”­’_Žd“üæŠÖ˜A‚Ì‘¶Ýƒ`ƒFƒbƒN
'*  ˆø”        : 
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        :
'*  XV—š—ð    : Rev 14.5.29@V‹Kì¬ byXì
'************************************************************************
	Dim xSql
	Dim xParameterList
		
	
	afIsExist_ShiiresakiKanren = False
	
	Set xParameterList = New ParameterList
	'SQL•¶
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_Žd“üæ”­’_Žd“üæŠÖ˜A] WITH(NOLOCK)"
	xSql = xSql & " WHERE [”­’Œ³Žd“üæCD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'Žd“üæCD:Numeric(8, 0)
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afIsExist_ShiiresakiKanren(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	Case SQL_DATA_NONE
		apintDefault_ErrCd = P_CON_ERROR_CODE_SHIIRESAKI_KANREN_NONE
	Case Else
		'SQL_SUCCESS
		afIsExist_ShiiresakiKanren = True
	End Select
	Set xParameterList = Nothing
	
End Function

Function afIsExist_EigyoshoKanren()
'************************************************************************
'*  ŠÖ”–¼      : Function afIsExist_EigyoshoKanren
'*  ‹@”\ŠT—v    : M_Žd“üæ”­’_‰c‹ÆŠŠÔŽæˆøÝ’è‚Ì‘¶Ýƒ`ƒFƒbƒN
'*  ˆø”        : 
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        :
'*  XV—š—ð    : Rev 14.5.29@V‹Kì¬ byXì
'************************************************************************
	Dim xSql
	Dim xParameterList
		
	
	afIsExist_EigyoshoKanren = False
	
	Set xParameterList = New ParameterList
	'SQL•¶
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_Žd“üæ”­’_‰c‹ÆŠŠÖ˜A] WITH(NOLOCK)"
	xSql = xSql & " WHERE [”­’Œ³Žd“üæCD] = ?"
	xSql = xSql & " AND [”­’Œ³‰c‹ÆŠCD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'Žd“üæCD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'‰c‹ÆŠCD:AddNumeric(3,0)
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afIsExist_EigyoshoKanren(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	Case SQL_DATA_NONE
		apintDefault_ErrCd = P_CON_ERROR_CODE_EIGYOSHO_KANREN_NONE
	Case Else
		'SQL_SUCCESS
		afIsExist_EigyoshoKanren = True
	End Select
	Set xParameterList = Nothing
	
End Function

Function afIsExistHacchusaki()
'************************************************************************
'*  ŠÖ”–¼      : Function afIsExistHacchusaki
'*  ‹@”\ŠT—v    : M_Žd“üæ”­’_”­’æ‘I‘ð‚Ì‘¶Ýƒ`ƒFƒbƒN
'*  ˆø”        : 
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        :
'*  XV—š—ð    : Rev 14.5.29@V‹Kì¬ byXì
'************************************************************************
	Dim xSql
	Dim xParameterList
		
	
	afIsExistHacchusaki = False
	
	Set xParameterList = New ParameterList
	'SQL•¶
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_Žd“üæ”­’_”­’æ‘I‘ð] WITH(NOLOCK)"
	xSql = xSql & " WHERE [”­’Œ³Žd“üæCD] = ?"
	xSql = xSql & " AND [”­’Œ³‰c‹ÆŠCD] = ?"
	xSql = xSql & " AND [”­’•s‰Âƒtƒ‰ƒO] = 0"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'Žd“üæCD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'‰c‹ÆŠCD:AddNumeric(3,0)
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afIsExistHacchusaki(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	Case SQL_DATA_NONE
		apintDefault_ErrCd = P_CON_ERROR_CODE_HACCHUSAKI_NONE
	Case Else
		'SQL_SUCCESS
		afIsExistHacchusaki = True
	End Select
	Set xParameterList = Nothing
	
End Function

'******
'*----- ƒf[ƒ^Žæ“¾ŠÖ”
'******
Function afGetDenpyoHeaderData()
'************************************************************************
'*  ŠÖ”–¼      : Function afGetDenpyoHeaderData
'*  ‹@”\ŠT—v    : N_“üo‰×—\’è“`•[HF‚Ìƒf[ƒ^‚ðŽæ“¾
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        : Žæ“¾‚µ‚½’l‚Í•Ï”‚É“ü‚ê‚é
'*  XV—š—ð    : Rev 14.5.29@V‹Kì¬ byXì
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetDenpyoHeaderData = False
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [N_“üo‰×—\’è“`•[HF].[“`•[‹æ•ª]"
	xSql = xSql & ",[N_“üo‰×—\’è“`•[MF].[”­’Œ³ŽóM“`•[”Ô†]"
	xSql = xSql & ",[N_“üo‰×—\’è“`•[HF].[”­’“ú]"
	xSql = xSql & ",[N_“üo‰×—\’è“`•[HF].[”[•i“ú]"
	xSql = xSql & ",[N_“üo‰×—\’è“`•[HF].[’ù³Œ³”ƒŠ|“`•[”Ô†]"
	'--*”[•iæî•ñ*--
	xSql = xSql & ",[N_“üo‰×—\’è“`•[MF].[”[•iæŠé‹ÆCD]"
	xSql = xSql & ",”[•iæŠé‹Æƒ}ƒXƒ^.[Šé‹Æ–¼Ì]"
	xSql = xSql & ",[N_“üo‰×—\’è“`•[MF].[”[•iæ“X•ÜCD]"
	xSql = xSql & ",”[•iæ“X•Üƒ}ƒXƒ^.[“X•Ü–¼Ì]"
	'--*”­’æî•ñ*--
	xSql = xSql & ",[N_“üo‰×—\’è“`•[HF].[”­’æŽd“üæCD]"
	xSql = xSql & ",”­’æŽd“üæƒ}ƒXƒ^.[Žd“üæ–¼Ì]"
	xSql = xSql & ",[N_“üo‰×—\’è“`•[HF].[”­’æ‰c‹ÆŠCD]"
	xSql = xSql & ",”­’æ‰c‹ÆŠƒ}ƒXƒ^.[‰c‹ÆŠ–¼Ì]"
	'--*’†’ ‡î•ñ*--
	xSql = xSql & ",[N_“üo‰×—\’è“`•[MF].[’ ‡æŽd“üæCD]"
	xSql = xSql & ",[N_“üo‰×—\’è“`•[MF].[’ ‡æ‰c‹ÆŠCD]"
	xSql = xSql & ",CASE WHEN IsNull(’†’ ‡Ž©ŽÐŠÇ—î•ñ.[ˆ¶æ•\Ž¦–¼Ì],'') = ''"
	xSql = xSql & " THEN ’†’ ‡Žd“üæƒ}ƒXƒ^.[Žd“üæ–¼Ì] + ' ' + ’†’ ‡‰c‹ÆŠƒ}ƒXƒ^.[‰c‹ÆŠ–¼Ì]"
	xSql = xSql & " ELSE ’†’ ‡Ž©ŽÐŠÇ—î•ñ.[ˆ¶æ•\Ž¦–¼Ì] END AS ’†’ ‡•\Ž¦–¼Ì"
	'--*”õl*--
	xSql = xSql & ",[N_“üo‰×—\’è“`•[HF].[”­’‘”[•i”õl]"
	xSql = xSql & ",[N_“üo‰×—\’è“`•[HF].[Žó’Šm’è‘”õl1]"
	xSql = xSql & ",[N_“üo‰×—\’è“`•[HF].[Žó’Šm’è‘”õl2]"
	xSql = xSql & ",[N_“üo‰×—\’è“`•[HF].[Žó’Šm’è‘”õl3]"
	xSql = xSql & ",[N_“üo‰×—\’è“`•[HF].[”­’‘”õl1]"
	xSql = xSql & ",[N_“üo‰×—\’è“`•[HF].[”­’‘”õl2]"
	xSql = xSql & ",[N_“üo‰×—\’è“`•[HF].[”­’‘”õl3]"
	
	xSql = xSql & " FROM [N_“üo‰×—\’è“`•[HF] WITH(NOLOCK)"
	'====Join====
	'---N_“üo‰×—\’è“`•[MF
	xSql = xSql & " LEFT JOIN [N_“üo‰×—\’è“`•[MF] WITH(NOLOCK)"
	xSql = xSql & " ON [N_“üo‰×—\’è“`•[MF].[”­’Œ³Žd“üæCD] = [N_“üo‰×—\’è“`•[HF].[”­’Œ³Žd“üæCD]"
	xSql = xSql & " AND [N_“üo‰×—\’è“`•[MF].[”­’Œ³Žd“üæ”ƒŠ|“`•[”Ô†] = [N_“üo‰×—\’è“`•[HF].[”­’Œ³Žd“üæ”ƒŠ|“`•[”Ô†]"
	xSql = xSql & " AND [N_“üo‰×—\’è“`•[MF].[“`•[ì¬Žž”[•i“ú] = [N_“üo‰×—\’è“`•[HF].[“`•[ì¬Žž”[•i“ú]"
	
	'--*”[•iæî•ñ*--
	'---M_Šé‹Æy”[•iæŠé‹Æƒ}ƒXƒ^z
	xSql = xSql & " LEFT JOIN [M_Šé‹Æ] AS ”[•iæŠé‹Æƒ}ƒXƒ^ WITH(NOLOCK)"
	xSql = xSql & " ON ”[•iæŠé‹Æƒ}ƒXƒ^.[Šé‹ÆCD] = [N_“üo‰×—\’è“`•[MF].[”[•iæŠé‹ÆCD] "
	'---M_“X•Üy”[•iæ“X•Üƒ}ƒXƒ^z
	xSql = xSql & " LEFT JOIN [M_“X•Ü] AS ”[•iæ“X•Üƒ}ƒXƒ^ WITH(NOLOCK)"
	xSql = xSql & " ON  ”[•iæ“X•Üƒ}ƒXƒ^.[Šé‹ÆCD]       = [N_“üo‰×—\’è“`•[MF].[”[•iæŠé‹ÆCD]"
	xSql = xSql & " AND ”[•iæ“X•Üƒ}ƒXƒ^.[“X•ÜCD]       = [N_“üo‰×—\’è“`•[MF].[”[•iæ“X•ÜCD]"
	
	'--*”­’æî•ñ*--
	'---M_Žd“üæy”­’æŽd“üæƒ}ƒXƒ^z
	xSql = xSql & " LEFT JOIN [M_Žd“üæ] AS ”­’æŽd“üæƒ}ƒXƒ^ WITH(NOLOCK)"
	xSql = xSql & " ON ”­’æŽd“üæƒ}ƒXƒ^.[Žd“üæCD] = [N_“üo‰×—\’è“`•[HF].[”­’æŽd“üæCD] "
	'---M_Žd“üæ‰c‹ÆŠy”­’æ‰c‹ÆŠƒ}ƒXƒ^z
	xSql = xSql & " LEFT JOIN [M_Žd“üæ‰c‹ÆŠ] AS ”­’æ‰c‹ÆŠƒ}ƒXƒ^ WITH(NOLOCK)"
	xSql = xSql & " ON  ”­’æ‰c‹ÆŠƒ}ƒXƒ^.[Žd“üæCD]       = [N_“üo‰×—\’è“`•[HF].[”­’æŽd“üæCD]"
	xSql = xSql & " AND ”­’æ‰c‹ÆŠƒ}ƒXƒ^.[‰c‹ÆŠCD]       = [N_“üo‰×—\’è“`•[HF].[”­’æ‰c‹ÆŠCD]"
	
	'--*’†’ ‡î•ñ*--
	'---M_Ž©ŽÐŠÇ—î•ñ_Žd“üæÕ°»Þ_Žæˆø‰c‹ÆŠy’†’ ‡Ž©ŽÐŠÇ—î•ñz
	xSql = xSql & " LEFT JOIN [M_Ž©ŽÐŠÇ—î•ñ_Žd“üæÕ°»Þ_Žæˆø‰c‹ÆŠ] AS ’†’ ‡Ž©ŽÐŠÇ—î•ñ WITH(NOLOCK)"
	xSql = xSql & " ON  ’†’ ‡Ž©ŽÐŠÇ—î•ñ.[Žd“üæCD]     = [N_“üo‰×—\’è“`•[HF].[”­’Œ³Žd“üæCD]"
	xSql = xSql & " AND ’†’ ‡Ž©ŽÐŠÇ—î•ñ.[ŽæˆøŽd“üæCD] = [N_“üo‰×—\’è“`•[MF].[’ ‡æŽd“üæCD]"
	xSql = xSql & " AND ’†’ ‡Ž©ŽÐŠÇ—î•ñ.[Žæˆø‰c‹ÆŠCD] = [N_“üo‰×—\’è“`•[MF].[’ ‡æ‰c‹ÆŠCD]"
	'---M_Žd“üæy’†’ ‡Žd“üæƒ}ƒXƒ^z
	xSql = xSql & " LEFT JOIN [M_Žd“üæ] AS ’†’ ‡Žd“üæƒ}ƒXƒ^ WITH(NOLOCK)"
	xSql = xSql & " ON  ’†’ ‡Žd“üæƒ}ƒXƒ^.[Žd“üæCD]       = [N_“üo‰×—\’è“`•[MF].[’ ‡æŽd“üæCD]"
	'---M_Žd“üæ‰c‹ÆŠy’†’ ‡‰c‹ÆŠƒ}ƒXƒ^z
	xSql = xSql & " LEFT JOIN [M_Žd“üæ‰c‹ÆŠ] AS ’†’ ‡‰c‹ÆŠƒ}ƒXƒ^ WITH(NOLOCK)"
	xSql = xSql & " ON  ’†’ ‡‰c‹ÆŠƒ}ƒXƒ^.[Žd“üæCD]       = [N_“üo‰×—\’è“`•[MF].[’ ‡æŽd“üæCD]"
	xSql = xSql & " AND ’†’ ‡‰c‹ÆŠƒ}ƒXƒ^.[‰c‹ÆŠCD]       = [N_“üo‰×—\’è“`•[MF].[’ ‡æ‰c‹ÆŠCD]"
	
	'====Where====
	xSql = xSql & " WHERE [N_“üo‰×—\’è“`•[HF].[”­’Œ³Žd“üæCD] = ?"
	xSql = xSql & " AND [N_“üo‰×—\’è“`•[HF].[”­’Œ³Žd“üæ”ƒŠ|“`•[”Ô†] = ?"
	xSql = xSql & " AND [N_“üo‰×—\’è“`•[HF].[“`•[ì¬Žž”[•i“ú] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'Û¸ÞµÝŽd“üæCD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrDefaultDenpyoNumber, 18)	            '“`•[”Ô†, varchar(18)
	Call xParameterList.AddVarchar(apdateDefaultNouhinbi, 10)		            '“`•[ì¬Žž”[•i“ú, varchar(10)
	
	
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetDenpyoHeaderData(denpyo_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		
		Call csOutputSqlLog_Param(err.number, err.Description, "afGetDenpyoHeaderData(denpyo_vbs.asp):DATA_NONE", xSql, xParameterList, "Error", apstrLogName, True)
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
        apintDenpyoKubun                = cfTryCInt(xTempTbl(0,0),P_CON_DENPYOU_KUBUN_NORMAL)
        apstrHacchumotoDenpyoNumber     = cfTryCStr(xTempTbl(1,0))
        apdateHacchubi                  = cfTryCStr(xTempTbl(2,0))
        apdateNouhinbi                  = cfTryCStr(xTempTbl(3,0))
        apstrTeiseimotoDenpyoNumber     = cfTryCStr(xTempTbl(4,0))
        aplngKigyoCd				    = cfTryCLng(xTempTbl(5,0),0)
        apstrKigyoName                  = cfTryCStr(xTempTbl(6,0))
        apintTenpoCd                    = cfTryCInt(xTempTbl(7,0),0)
        apstrTenpoName                  = cfTryCStr(xTempTbl(8,0))
        aplngShiiresakiCd	            = cfTryCLng(xTempTbl(9,0),0)
        apstrShiiresakiName             = cfTryCStr(xTempTbl(10,0))
        apintEigyoshoCd                 = cfTryCInt(xTempTbl(11,0),0)
        apstrEigyoshoName			    = cfTryCStr(xTempTbl(12,0))
        aplngHacchumotoShiiresakiCd     = cfTryCLng(xTempTbl(13,0),0)
        apintHacchumotoEigyoshoCd       = cfTryCInt(xTempTbl(14,0),0)
        apstrHacchumotoShiiresakiName   = cfTryCStr(xTempTbl(15,0))
        apstrNouhinBikou                = cfTryCStr(xTempTbl(16,0))
        apstrJuchuKakuteiBikou_1        = cfTryCStr(xTempTbl(17,0))
        apstrJuchuKakuteiBikou_2        = cfTryCStr(xTempTbl(18,0))
        apstrJuchuKakuteiBikou_3        = cfTryCStr(xTempTbl(19,0))
        apstrHacchuBikou_1              = cfTryCStr(xTempTbl(20,0))
        apstrHacchuBikou_2              = cfTryCStr(xTempTbl(21,0))
        apstrHacchuBikou_3              = cfTryCStr(xTempTbl(22,0))
		
	End Select
	
	Set xParameterList = Nothing
	
	afGetDenpyoHeaderData = True
	
End Function

Function afIsExistRenkeiHistory()
'************************************************************************
'*  ŠÖ”–¼      : Function afIsExistRenkeiHistory
'*  ‹@”\ŠT—v    : [N_“üo‰×—\’è“`•[HF_˜AŒgƒ_ƒEƒ“ƒ[ƒh—š—ð]‚Ì‘¶Ýƒ`ƒFƒbƒN
'*  ˆø”        : 
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        : ƒf[ƒ^‚ª‚ ‚éê‡‚Í˜AŒgÏ‚Ý¨u‰{——ƒ‚[ƒhv
'*  XV—š—ð    : Rev 14.5.29@V‹Kì¬ byXì
'************************************************************************
	Dim xSql
	Dim xParameterList
		
	
	afIsExistRenkeiHistory = False
	
	Set xParameterList = New ParameterList
	'SQL•¶
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [N_“üo‰×—\’è“`•[HF_˜AŒgƒ_ƒEƒ“ƒ[ƒh—š—ð] WITH(NOLOCK)"
	xSql = xSql & " WHERE [”­’Œ³Žd“üæCD] = ?"
	xSql = xSql & " AND [”­’Œ³Žd“üæ”ƒŠ|“`•[”Ô†] = ?"
	xSql = xSql & " AND [“`•[ì¬Žž”[•i“ú] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'Žd“üæCD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrDefaultDenpyoNumber, 18)	'“`•[”Ô†, varchar(18)
	Call xParameterList.AddVarchar(apdateDefaultNouhinbi, 10)		'“`•[ì¬Žž”[•i“ú, varchar(10)
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afIsExistRenkeiHistory(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		
	Case SQL_DATA_NONE
		afIsExistRenkeiHistory = True
	Case Else
		'SQL_SUCCESS
		apintDefault_ShoriMode = P_CON_SHORI_MODE_ETSURAN
		afIsExistRenkeiHistory = True
	End Select
	Set xParameterList = Nothing
	
End Function

Function afGetJishaKanri_TenpoInfomation(ByRef rintDenpyoNumberRequireFlg, ByRef rstrNouhinBikou)
'************************************************************************
'*  ŠÖ”–¼      : Function afGetJishaKanri_TenpoInfomation
'*  ‹@”\ŠT—v    : M_Ž©ŽÐŠÇ—î•ñ_Žd“üæÕ°»Þ_“X•Ü‚Ìƒf[ƒ^‚ðŽæ“¾
'*  ˆø”        : ByRef rintDenpyoNumberRequireFlg : ”­’Œ³ŽóM“`•[”Ô†•K{ƒtƒ‰ƒO (OUT)
'*              : ByRef rstrNouhinBikou : ”[•i”õl(OUT)
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        : Žæ“¾‚µ‚½’l‚Í•Ï”‚É“ü‚ê‚é
'*  XV—š—ð    : Rev 14.5.29@V‹Kì¬ byXì
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetJishaKanri_TenpoInfomation = False
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [M_Ž©ŽÐŠÇ—î•ñ_Žd“üæÕ°»Þ_“X•Ü].[”­’Œ³“`•[”Ô†•K{ƒtƒ‰ƒO]"
	xSql = xSql & ",[M_Ž©ŽÐŠÇ—î•ñ_Žd“üæÕ°»Þ_“X•Ü].[”[•i”õl]"
	xSql = xSql & " FROM [M_Ž©ŽÐŠÇ—î•ñ_Žd“üæÕ°»Þ_“X•Ü] WITH (NOLOCK)"
	xSql = xSql & " WHERE [Žd“üæCD] = ?"
	xSql = xSql & " AND [Šé‹ÆCD] = ?"
	xSql = xSql & " AND [“X•ÜCD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'Žd“üæCD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	            'Šé‹ÆCD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)	            '“X•ÜCD:Numeric(4, 0)
	
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetJishaKanri_TenpoInfomation(denpyo_ajax_header.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case  SQL_DATA_NONE
	    rintDenpyoNumberRequireFlg = 0
	    rstrNouhinBikou = ""
	Case Else
		'SQL_SUCCESS
		rintDenpyoNumberRequireFlg = cfTryCInt(xTempTbl(0,0),0)
		rstrNouhinBikou            = cfTryCstr(xTempTbl(1,0))
    End Select
    
    Set xParameterList = Nothing
    
    afGetJishaKanri_TenpoInfomation = True
	
End Function

'******
'*----- ƒ[ƒNƒe[ƒuƒ‹‘€ìŠÖ”
'******

Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  ŠÖ”–¼      : Function afDeleteWork_MeisaiSearch
'*  ‹@”\ŠT—v    : ƒ[ƒNƒe[ƒuƒ‹“à‚Ìƒf[ƒ^Ž–‘Oíœ
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        :
'*  XV—š—ð    : Rev 14.5.29@V‹Kì¬ byXì
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	'SQL•¶
	xSql = ""
	xSql = xSql & "DELETE FROM [WTN_”­’“`•[“ü—Í] "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [ì¬“úŽž] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'ì¬“úŽž, varchar(19)
	
	'DELETEŽÀs
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(denpyo_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteWork_MeisaiSearch = True
	
End Function

Function afInsertWork_MeisaiDenpyoData()
'************************************************************************
'*  ŠÖ”–¼      : Function afInsertWork_MeisaiDenpyoData
'*  ‹@”\ŠT—v    : N_“üo‰×—\’è“`•[MF/MF_ƒR[ƒh–³‚µ‚Ìƒf[ƒ^‚ðƒ[ƒN‚É“o˜^
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        :
'*  XV—š—ð    : Rev 14.5.29@V‹Kì¬ byXì
'*              : Rev 15.3.19@ƒwƒbƒ_î•ñ‚ª“¯‚¶V‹K“`•[‚Ì˜A‘±ì¬‚É‘Î‰ž by “¡–{
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	
	afInsertWork_MeisaiDenpyoData = False
	
	Set xParameterList = New ParameterList
	'SQL•¶
	xSql = ""
	xSql = xSql & "INSERT INTO [WTN_”­’“`•[“ü—Í] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[ì¬“úŽž]"
	xSql = xSql & ",[INDEX]"
	xSql = xSql & ",[s”Ô†]"
	xSql = xSql & ",[Žd“üæHÞCD]"
	xSql = xSql & ",[”—Ê]"
	xSql = xSql & ",[’PˆÊ‹æ•ª]"
	xSql = xSql & ",[Šé‹ÆHÞCD]"
	xSql = xSql & ",[HÞ–¼]"
	xSql = xSql & ",[‹KŠi]"
	xSql = xSql & ",[“ü”]"
	xSql = xSql & ",[ƒP[ƒX’PˆÊ–¼]"
	xSql = xSql & ",[ƒoƒ‰’PˆÊ–¼]"
	xSql = xSql & ",[Šù‘¶–¾×ƒtƒ‰ƒO]"
	xSql = xSql & ",[Œ³“`•[”—Ê]"
	xSql = xSql & ",[Œ³“`•[’PˆÊ‹æ•ª]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [ì¬“úŽž]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'ì¬“úŽž, varchar(19)
	xSql = xSql & ",[N_“üo‰×—\’è“`•[MF].[s”Ô†] AS [INDEX]"
	xSql = xSql & ",[N_“üo‰×—\’è“`•[MF].[s”Ô†]"
	xSql = xSql & ",[N_“üo‰×—\’è“`•[MF].[”­’Œ³Žd“üæHÞCD] AS Žd“üæHÞCD"
	xSql = xSql & ",[N_“üo‰×—\’è“`•[MF].[”—Ê]"
	xSql = xSql & ",[N_“üo‰×—\’è“`•[MF].[’PˆÊ‹æ•ª]"
	xSql = xSql & ",CASE WHEN IsNull([N_“üo‰×—\’è“`•[MF].[”­’Œ³Žd“üæHÞCD],'') = ''"
	xSql = xSql & " THEN [N_“üo‰×—\’è“`•[MF_ƒR[ƒh–³‚µ].[Šé‹ÆHÞCD]"
	xSql = xSql & " ELSE [M_Žd“üæ”­’_ƒI[ƒ_[ƒuƒbƒN].[Šé‹ÆHÞCD]"
	xSql = xSql & " END AS [Šé‹ÆHÞCD]"
	xSql = xSql & ",CASE WHEN IsNull([N_“üo‰×—\’è“`•[MF].[”­’Œ³Žd“üæHÞCD],'') = ''"
	xSql = xSql & " THEN [N_“üo‰×—\’è“`•[MF_ƒR[ƒh–³‚µ].[HÞ–¼Ì]"
	xSql = xSql & " ELSE [M_‹ÆŽÒHÞ].[HÞ–¼]"
	xSql = xSql & " END AS [HÞ–¼]"
	xSql = xSql & ",CASE WHEN IsNull([N_“üo‰×—\’è“`•[MF].[”­’Œ³Žd“üæHÞCD],'') = ''"
	xSql = xSql & " THEN [N_“üo‰×—\’è“`•[MF_ƒR[ƒh–³‚µ].[‹KŠi]"
	xSql = xSql & " ELSE [M_‹ÆŽÒHÞ].[‹KŠi]"
	xSql = xSql & " END AS [‹KŠi]"
	xSql = xSql & ",CASE WHEN IsNull([N_“üo‰×—\’è“`•[MF].[”­’Œ³Žd“üæHÞCD],'') = ''"
	xSql = xSql & " THEN [N_“üo‰×—\’è“`•[MF_ƒR[ƒh–³‚µ].[“ü”]"
	xSql = xSql & " ELSE [M_‹ÆŽÒHÞ].[“ü”]"
	xSql = xSql & " END AS [“ü”]"
	xSql = xSql & ",CASE WHEN IsNull([N_“üo‰×—\’è“`•[MF].[”­’Œ³Žd“üæHÞCD],'') = ''"
	xSql = xSql & " THEN 'ƒP[ƒX'"
	xSql = xSql & " ELSE TEMP_ƒP[ƒX’PˆÊ.[’PˆÊ–¼Ì]"
	xSql = xSql & " END AS [ƒP[ƒX’PˆÊ–¼]"
	xSql = xSql & ",CASE WHEN IsNull([N_“üo‰×—\’è“`•[MF].[”­’Œ³Žd“üæHÞCD],'') = ''"
	xSql = xSql & " THEN 'ƒoƒ‰'"
	xSql = xSql & " ELSE TEMP_ƒoƒ‰’PˆÊ.[’PˆÊ–¼Ì]"
	xSql = xSql & " END AS [ƒoƒ‰’PˆÊ–¼]"
	xSql = xSql & ",1 AS [Šù‘¶–¾×ƒtƒ‰ƒO]"
	xSql = xSql & ",[Œ³“`•[MF].[”—Ê]"
	xSql = xSql & ",[Œ³“`•[MF].[’PˆÊ‹æ•ª]"
	xSql = xSql & " FROM [N_“üo‰×—\’è“`•[HF] WITH(NOLOCK) "
	'===JOIN===
	xSql = xSql & "  LEFT JOIN [N_“üo‰×—\’è“`•[MF] "
	xSql = xSql & "    ON [N_“üo‰×—\’è“`•[HF].”­’Œ³Žd“üæCD           = [N_“üo‰×—\’è“`•[MF].”­’Œ³Žd“üæCD"
	xSql = xSql & "	  AND [N_“üo‰×—\’è“`•[HF].”­’Œ³Žd“üæ”ƒŠ|“`•[”Ô† = [N_“üo‰×—\’è“`•[MF].[”­’Œ³Žd“üæ”ƒŠ|“`•[”Ô†]"
	xSql = xSql & "	  AND [N_“üo‰×—\’è“`•[HF].“`•[ì¬Žž”[•i“ú         = [N_“üo‰×—\’è“`•[MF].[“`•[ì¬Žž”[•i“ú]"
	'--*HÞƒR[ƒh–³‚µ–¾×Žž
	'---N_“üo‰×—\’è“`•[MF_ƒR[ƒh–³‚µ
	xSql = xSql & " LEFT JOIN [N_“üo‰×—\’è“`•[MF_ƒR[ƒh–³‚µ] WITH(NOLOCK)"
	xSql = xSql & " ON [N_“üo‰×—\’è“`•[MF_ƒR[ƒh–³‚µ].[”­’Œ³Žd“üæCD] = [N_“üo‰×—\’è“`•[MF].[”­’Œ³Žd“üæCD]"
	xSql = xSql & " AND [N_“üo‰×—\’è“`•[MF_ƒR[ƒh–³‚µ].[”­’Œ³Žd“üæ”ƒŠ|“`•[”Ô†] = [N_“üo‰×—\’è“`•[MF].[”­’Œ³Žd“üæ”ƒŠ|“`•[”Ô†]"
	xSql = xSql & " AND [N_“üo‰×—\’è“`•[MF_ƒR[ƒh–³‚µ].[“`•[ì¬Žž”[•i“ú] = [N_“üo‰×—\’è“`•[MF].[“`•[ì¬Žž”[•i“ú]"
	xSql = xSql & " AND [N_“üo‰×—\’è“`•[MF_ƒR[ƒh–³‚µ].[s”Ô†] = [N_“üo‰×—\’è“`•[MF].[s”Ô†]"
	'--*HÞƒR[ƒh—L‚è–¾×Žž
	'---M_Žd“üæ”­’_ƒI[ƒ_[ƒuƒbƒN
	xSql = xSql & " LEFT JOIN [M_Žd“üæ”­’_ƒI[ƒ_[ƒuƒbƒN] WITH(NOLOCK)"
	xSql = xSql & " ON [M_Žd“üæ”­’_ƒI[ƒ_[ƒuƒbƒN].[Žd“üæCD] = [N_“üo‰×—\’è“`•[MF].[”­’Œ³Žd“üæCD]"
	xSql = xSql & " AND [M_Žd“üæ”­’_ƒI[ƒ_[ƒuƒbƒN].[Šé‹ÆCD] = [N_“üo‰×—\’è“`•[MF].[”[•iæŠé‹ÆCD]"
	xSql = xSql & " AND [M_Žd“üæ”­’_ƒI[ƒ_[ƒuƒbƒN].[Žd“üæHÞCD] = [N_“üo‰×—\’è“`•[MF].[”­’Œ³Žd“üæHÞCD]"
	'---M_‹ÆŽÒHÞ
	xSql = xSql & " LEFT JOIN [M_‹ÆŽÒHÞ] WITH(NOLOCK)"
	xSql = xSql & " ON [M_‹ÆŽÒHÞ].[Žd“üæCD] = [N_“üo‰×—\’è“`•[MF].[”­’Œ³Žd“üæCD]"
	xSql = xSql & " AND [M_‹ÆŽÒHÞ].[Žd“üæHÞCD] = [N_“üo‰×—\’è“`•[MF].[”­’Œ³Žd“üæHÞCD]"
	'---M_’PˆÊyTEMP_ƒP[ƒX’PˆÊz
	xSql = xSql & " LEFT JOIN [M_’PˆÊ] AS TEMP_ƒP[ƒX’PˆÊ WITH(NOLOCK)"
	xSql = xSql & " ON TEMP_ƒP[ƒX’PˆÊ.[’PˆÊCD] = [M_‹ÆŽÒHÞ].[ƒP[ƒX”­’’PˆÊCD]"
	'---M_’PˆÊyTEMP_ƒoƒ‰’PˆÊz
	xSql = xSql & " LEFT JOIN [M_’PˆÊ] AS TEMP_ƒoƒ‰’PˆÊ WITH(NOLOCK)"
	xSql = xSql & " ON TEMP_ƒoƒ‰’PˆÊ.[’PˆÊCD] = [M_‹ÆŽÒHÞ].[ƒoƒ‰”­’’PˆÊCD]"

	'---Œ³“`•[î•ñ
	xSql = xSql & "  LEFT JOIN [N_“üo‰×—\’è“`•[HF] AS Œ³“`•[HF"
	xSql = xSql & "    ON Œ³“`•[HF.”­’Œ³Žd“üæCD           = [N_“üo‰×—\’è“`•[HF].”­’Œ³Žd“üæCD"
	xSql = xSql & "	  AND Œ³“`•[HF.”­’Œ³Žd“üæ”ƒŠ|“`•[”Ô† = [N_“üo‰×—\’è“`•[HF].’ù³Œ³”ƒŠ|“`•[”Ô† "
	xSql = xSql & "	  AND Œ³“`•[HF.“`•[ì¬Žž”[•i“ú         = [N_“üo‰×—\’è“`•[HF].“`•[ì¬Žž”[•i“ú "
	xSql = xSql & "  LEFT JOIN [N_“üo‰×—\’è“`•[MF] AS Œ³“`•[MF"
	xSql = xSql & "    ON Œ³“`•[MF.”­’Œ³Žd“üæCD           = Œ³“`•[HF.”­’Œ³Žd“üæCD"
	xSql = xSql & "	  AND Œ³“`•[MF.”­’Œ³Žd“üæ”ƒŠ|“`•[”Ô† = Œ³“`•[HF.”­’Œ³Žd“üæ”ƒŠ|“`•[”Ô†"
	xSql = xSql & "	  AND Œ³“`•[MF.“`•[ì¬Žž”[•i“ú         = Œ³“`•[HF.“`•[ì¬Žž”[•i“ú"
	xSql = xSql & "	  AND Œ³“`•[MF.s”Ô†                   = N_“üo‰×—\’è“`•[MF.s”Ô†"

	
	'===WHERE===
	xSql = xSql & " WHERE [N_“üo‰×—\’è“`•[MF].[”­’Œ³Žd“üæCD] = ?"
	xSql = xSql & " AND [N_“üo‰×—\’è“`•[MF].[”­’Œ³Žd“üæ”ƒŠ|“`•[”Ô†] = ?"
	xSql = xSql & " AND [N_“üo‰×—\’è“`•[MF].[“`•[ì¬Žž”[•i“ú] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'Û¸ÞµÝŽd“üæCD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrDefaultDenpyoNumber, 18)	            '“`•[”Ô†, varchar(18)
	Call xParameterList.AddVarchar(apdateDefaultNouhinbi, 10)		            '“`•[ì¬Žž”[•i“ú, varchar(10)
	
	
	'INSERTŽÀs
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiDenpyoData(denpyo_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	If xRcdCount = 0 Then
	    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	    Call csOutputSqlLog_Param(err.number, err.Description, "afInsertWork_MeisaiDenpyoData(denpyo_vbs.asp):DATA_NONE", xSql, xParameterList, "Error", apstrLogName, True)
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertWork_MeisaiDenpyoData = True
	
End Function



Function afUpdateWork_MeisaiMotoDenpyoData()
'************************************************************************
'*  ŠÖ”–¼      : Function afUpdateWork_MeisaiMotoDenpyoData
'*  ‹@”\ŠT—v    : ƒ[ƒN‚ÌŒ³“`•[”—ÊAŒ³“`•[’PˆÊA”—Ê‚ðXV
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        :
'*  XV—š—ð    : Rev 15.3.19 V‹Kì¬ by “¡–{
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_MeisaiMotoDenpyoData = False
	
	Set xParameterList = New ParameterList
	'SQL•¶
	xSql = ""
	xSql = xSql & "UPDATE [WTN_”­’“`•[“ü—Í] SET "
	xSql = xSql & " [Œ³“`•[”—Ê] = [N_“üo‰×—\’è“`•[MF].[”—Ê] "
	xSql = xSql & ",[Œ³“`•[’PˆÊ‹æ•ª] = [N_“üo‰×—\’è“`•[MF].[’PˆÊ‹æ•ª] "
	xSql = xSql & ",[”—Ê] = 0 "
	
	xSql = xSql & "  FROM [WTN_”­’“`•[“ü—Í] WITH(NOLOCK) "
	
	xSql = xSql & "  LEFT JOIN [N_“üo‰×—\’è“`•[HF] WITH(NOLOCK) "
	xSql = xSql & "    ON [N_“üo‰×—\’è“`•[HF].[”­’Œ³Žd“üæCD] = ?"
	xSql = xSql & "   AND [N_“üo‰×—\’è“`•[HF].[”­’Œ³Žd“üæ”ƒŠ|“`•[”Ô†] = ?"
	xSql = xSql & "   AND [N_“üo‰×—\’è“`•[HF].[“`•[ì¬Žž”[•i“ú] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'Û¸ÞµÝŽd“üæCD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrDefaultDenpyoNumber, 18)	            '“`•[”Ô†, varchar(18)
	Call xParameterList.AddVarchar(apdateDefaultNouhinbi, 10)		            '“`•[ì¬Žž”[•i“ú, varchar(10)

	xSql = xSql & "  LEFT JOIN [N_“üo‰×—\’è“`•[MF] WITH(NOLOCK) "
	xSql = xSql & "    ON [N_“üo‰×—\’è“`•[HF].”­’Œ³Žd“üæCD           = [N_“üo‰×—\’è“`•[MF].”­’Œ³Žd“üæCD"
	xSql = xSql & "	  AND [N_“üo‰×—\’è“`•[HF].”­’Œ³Žd“üæ”ƒŠ|“`•[”Ô† = [N_“üo‰×—\’è“`•[MF].[”­’Œ³Žd“üæ”ƒŠ|“`•[”Ô†]"
	xSql = xSql & "	  AND [N_“üo‰×—\’è“`•[HF].“`•[ì¬Žž”[•i“ú         = [N_“üo‰×—\’è“`•[MF].[“`•[ì¬Žž”[•i“ú]"
	xSql = xSql & "	  AND [WTN_”­’“`•[“ü—Í].s”Ô†                     = [N_“üo‰×—\’è“`•[MF].[s”Ô†]"
	
	'===WHERE===
	xSql = xSql & " WHERE [WTN_”­’“`•[“ü—Í].[SESSIONID] = ?"
	xSql = xSql & " AND   [WTN_”­’“`•[“ü—Í].[ì¬“úŽž] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'ì¬“úŽž, varchar(19)
	
	'UPDATEŽÀs
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_MeisaiMotoDenpyoData(denpyo_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_MeisaiMotoDenpyoData = True
	
End Function




Function afGetWorkDataList()
'************************************************************************
'*  ŠÖ”–¼      : Function afGetWorkDataList
'*  ‹@”\ŠT—v    : –¾×•\Ž¦—pƒf[ƒ^‚ðŽæ“¾
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        :
'*  XV—š—ð    : Rev 14.5.29@V‹Kì¬ byXì
'*              : Rev 15.3.19@ƒwƒbƒ_î•ñ‚ª“¯‚¶V‹K“`•[‚Ì˜A‘±ì¬‚É‘Î‰ž by “¡–{
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afGetWorkDataList = False
	
	
	Set xParameterList = New ParameterList
	
	'SQL•¶(•\Ž¦—pƒŠƒXƒgŽæ“¾)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [INDEX]"			                    '0
	xSql = xSql & ",[s”Ô†]"			                    '1
	xSql = xSql & ",[Žd“üæHÞCD]"			                '2
	xSql = xSql & ",[Šé‹ÆHÞCD]"			                '3
	xSql = xSql & ",[HÞ–¼]"			                    '4
	xSql = xSql & ",[‹KŠi]"			                        '5
	xSql = xSql & ",[“ü”]"	                                '6
	xSql = xSql & ",[”—Ê]"					                '7
	xSql = xSql & ",[’PˆÊ‹æ•ª]"				                '8
	xSql = xSql & ",[ƒP[ƒX’PˆÊ–¼]"				            '9
	xSql = xSql & ",[ƒoƒ‰’PˆÊ–¼]"				            '10
	xSql = xSql & ",[Šù‘¶–¾×ƒtƒ‰ƒO]"				        '11
	xSql = xSql & ",CASE WHEN IsNull([Žd“üæHÞCD],'') = ''"
	xSql = xSql & " THEN 0"
	xSql = xSql & " ELSE 1 END AS HÞƒR[ƒh‘¶Ýƒtƒ‰ƒO"     '12
	xSql = xSql & ",[Œ³“`•[”—Ê]"					        '13
	xSql = xSql & ",[Œ³“`•[’PˆÊ‹æ•ª]"				        '14
	xSql = xSql & " FROM [WTN_”­’“`•[“ü—Í] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [ì¬“úŽž] = ?"
	xSql = xSql & " ORDER BY"					
	xSql = xSql & " [s”Ô†]"					
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'ì¬“úŽž, varchar(19)
	
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetWorkDataList = True
	
End Function

%>
