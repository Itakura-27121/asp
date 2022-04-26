<%

Dim afstrLogonUserId
Dim afstrStartUpDateTime
Dim afintMeisai_DenpyouBangou
Dim afstrLogName
Dim afblnConst_DebugMode
Dim aflngLogonKigyoCd        '-- ƒƒOƒCƒ“Šé‹ÆCD
Dim afintKessanDay
Dim afintGatsudoFlg
'

'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼	: ajax_execute_Furikae.asp
'*  ‹@”\ŠT—v	: U‘Ö“`•[“o˜^ˆ—
'*  ˆø”		: ByVal mKamoku		    : U‘ÖŒ³‰È–ÚCD(IN)
'*              : ByVal mTenpo		    : U‘ÖŒ³“X•ÜCD(IN)
'*              : ByVal mBumon		    : U‘ÖŒ³•”–åCD(IN)
'*              : ByVal sKamoku		    : U‘Öæ‰È–ÚCD(IN)
'*              : ByVal sTenpo		    : U‘Öæ“X•ÜCD(IN)
'*              : ByVal sBumon		    : U‘Öæ•”–åCD(IN)
'*              : ByVal fNowTime		: ƒAƒvƒŠƒP[ƒVƒ‡ƒ“‹N“®“ú(IN)
'*              : Byval fFurikaeDay	    : U‘Ö“ú(IN)
'*              : ByVal fValue		    : “ü—Í‹æ•ª[1FHŞ 2FÒÆ­°](IN)
'*              : ByVal fBiko			: ”õl(IN)
'*              : ByVal fDenpyoNumber	: “`•[”Ô†(IN)
'*              : ByVal fTableKubun	    : Àsˆ—‹æ•ª[1FU‘Ö“`•[ 2FU‘ÖˆêŠ‡“ü—Í](IN)
'*              :
'*              : ByRef rStat			: ÀsŒ‹‰ÊƒXƒe[ƒ^ƒX(OUT)
'*              : ByRef rDenpyouNo	    : ˆ—‚µ‚½“`•[”Ô†(OUT)
'*  ”õl        :
'*  XV—š—ğ	: Rev 13.10.08 V‹Kì¬ by ¬”ö
'*              : Rev 13.11.05 ‹¤’ÊŠÖ”‰» by minenaga
'*              : Rev 13.11.06 ˆø”’Ç‰Á By ¬”ö
'*              : Rev 15.8.3   U‘Ö“`•[”Ô†‚ÌCint‚ÅƒI[ƒo[ƒtƒ[‚·‚éƒoƒOC³ By —é–Ø
'*              : Rev 15.8.6   V‹K“o˜^AU‘Ö”—Ê‚ª‘S‚Ä‚O‚Ìê‡‚ÌU‘Öƒf[ƒ^‚Ì•s®‡‘Î‰ by ‚–Ø
'*				: Rev 22.4.26   No.224 İŒÉ’I‰µŠÇ—ƒVƒXƒeƒ€‚É‚¨‚¯‚é–{•”’P‰¿ŠÖ˜A€–Ú‚Ì•\¦‰üCis-1098jby ‰¡”ö
'************************************************************************
Function asExecute_Furikae(ByVal mKamoku,ByVal mTenpo,ByVal mBumon,ByVal sKamoku,ByVal sTenpo,ByVal sBumon, ByVal fNowTime, Byval fFurikaeDay , ByVal fValue, ByVal fBiko, ByVal fDenpyoNumber, ByVal fTableKubun, ByRef rStat, ByRef rDenpyouNo)

	Dim xIdx
	Dim xSql
	Dim xSecond
	Dim xParameterList
	Dim xintResult
    Dim xRecCnt
    Dim xFurikaeInsertBool  'U‘Ö“`•[‚ğINSERT‰Â”\‚©‚Ç‚¤‚©
   
    Dim xZaikoCntrollCnt
    Dim xZaikoCntrollTbl()
    
    Dim xFurikaeKingakuGoukeiCnt
    Dim xFurikaeKingakuGoukeiTbl()
    
    Dim xTempCnt
    Dim xTempTbl()
    
    Dim xStartDay
    Dim xEndDay
	
	' yƒpƒ‰ƒ[ƒ^Ši”[•Ï”z
	
	Dim xintNyuryokuHouhou      '-- ˆ—‹æ•ª@1.HŞ/”¼»•i@2.ÒÆ­°
	Dim xintTableKubun          '-- ƒe[ƒuƒ‹‹æ•ª 1.WTS_U‘Ö“`•[MF_HŞ 2.WG_HŞU‘ÖˆêŠ‡“ü—Í
	Dim xstrFurikaebi           '-- U‘Ö“ú
    Dim xstrBikou               '-- ”õl
    
    Dim xstrTableName           '-- WTS_U‘Ö“`•[MF_HŞ / WG_HŞU‘ÖˆêŠ‡“ü—Í
    
    
    Dim xintFurikaeMotoKamokuCd '-- U‘ÖŒ³‰È–ÚCD
    Dim xintFurikaeMotoTenpoCd  '-- U‘ÖŒ³“X•ÜCD
    Dim xintFurikaeMotoBumonCd  '-- U‘ÖŒ³•”–åCD
    
    Dim xintFurikaeSakiKamokuCd '-- U‘Öæ‰È–ÚCD
    Dim xintFurikaeSakiTenpoCd  '-- U‘Öæ“X•ÜCD
    Dim xintFurikaeSakiBumonCd  '-- U‘Öæ•”–åCD
    
    Dim xintFurikaeKingaku      '-- U‘Ö‹àŠz
	
    Set xParameterList = New ParameterList
    xintFurikaeKingaku = 0
    
    afstrLogName = SESSION("PROCID")    '-- ƒƒO–¼
    afblnConst_DebugMode = False

	'--------------------------------------------------
	' POST‚³‚ê‚½’l‚ğæ“¾
	'@¦JavaScript‚ÌAjaxŒÄo‚ÉuafAjaxSearch_EscapeSJISv‚Å•ÏŠ·‚µ‚½€–Ú‚ÍobjBASP‚ğg—p‚·‚é•K—v‚ª‚ ‚è‚Ü‚·
	'--------------------------------------------------
	
	' SESSION
	aflngLogonKigyoCd            = cfTryCLng(Trim(Session("wk_ComCd")), 0)
	afstrLogonUserId	        = Trim(Session("LogonId"))
    
    afstrStartUpDateTime        = fNowTime
    afintMeisai_DenpyouBangou   = Clng(fDenpyoNumber)
    xintNyuryokuHouhou          = fValue
    xstrFurikaebi               = fFurikaeDay
    xstrBikou                   = fBiko
    
    xintFurikaeMotoKamokuCd     = mKamoku
    xintFurikaeMotoTenpoCd      = mTenpo
    xintFurikaeMotoBumonCd      = mBumon
    
    xintFurikaeSakiKamokuCd     = sKamoku
    xintFurikaeSakiTenpoCd      = sTenpo
    xintFurikaeSakiBumonCd      = sBumon
    
    xintTableKubun = fTableKubun
    
    if xintTableKubun = 1 then
        xstrTableName = "WTS_U‘Ö“`•[MF_HŞ"
    elseif xintTableKubun = 2 then
        xstrTableName = "WG_HŞU‘ÖˆêŠ‡“ü—Í"
    elseif xintTableKubun = 3 then
        xstrTableName = "WG_–{•”U‘Ö–¢Šm’èˆê——"
    else
        Exit Function
    end if
    
    afblnConst_DebugMode = False    '‰Šú’l‚ÅFalse
    
    asExecute_Furikae = False
    
	'--------------------------------------------------------
	' ƒZƒbƒVƒ‡ƒ“ƒ`ƒFƒbƒN
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Exit Function
	End If

	
	'--------------------
	' --‘Oˆ—--
	'--------------------
	' ¡¡(1):“ü—Í‰Â”\Áª¯¸¡¡
    xSql = ""
    xSql = xSql & "SELECT" 
    xSql = xSql & " [M_İŒÉºİÄÛ°Ù].[’÷”NŒ]"
   
    xSql = xSql & "FROM [M_İŒÉºİÄÛ°Ù]"
    xSql = xSql & "WHERE"
    xSql = xSql & " [M_İŒÉºİÄÛ°Ù].[Šé‹ÆCD] = ?"
    Call xParameterList.AddNumeric(aflngLogonKigyoCd, 8, 0)		'Šé‹ÆCD:Numeric(8, 0)
	
	'SQLÀs
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asExecute_Furikae(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
	Case SQL_NG
	    rStat = "SQL_NG"
		Exit Function
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("asExecute_Furikae(ajax_execute_Furikae.asp):SQL_DATA_NONE", xSql, xParameterList)
		rStat = "SQL_DATA_NONE"
		Exit Function
	Case Else
		'SQL_SUCCESS
		agstrShimeNengetsu = xTempTbl(0,0)
		'ŒˆZ“ú•Œ“xÌ×¸Ş‚ğæ“¾
	    If Not(afGetKessanDayGatsudoFlg(afintKessanDay, afintGatsudoFlg)) Then
		    apintDefault_ErrCd = 1
		    Exit Function
	    End If
		Call csGetGetudoDate(xTempTbl(0,0),afintKessanDay, afintGatsudoFlg,xStartDay,xEndDay)
		If xEndDay < xstrFurikaebi Then
		    ' U‘Ö“ú‚ªŒ“xI—¹“úˆÈ~‚¾‚Á‚½ê‡ƒGƒ‰[‚ğ•Ô‚·B
		    rStat = "SHIMEBI_ERROR"
		    'Exit Function
		End If
    End Select

    Call xParameterList.Clear()
	' ¡¡M_İŒÉºİÄÛ°Ù@ÃŞ°Àæ“¾¡¡
    xSql = ""
    xSql = xSql & "SELECT" 
    xSql = xSql & " [M_İŒÉºİÄÛ°Ù].[Œo”ï‰È–ÚİŒÉŒvã‹æ•ª]"
    xSql = xSql & ",[M_İŒÉºİÄÛ°Ù].[’P‰¿ŒvZ‹æ•ª2]"
    xSql = xSql & "FROM [M_İŒÉºİÄÛ°Ù]"
    xSql = xSql & "WHERE"
    xSql = xSql & " [M_İŒÉºİÄÛ°Ù].[Šé‹ÆCD] = ?"
    Call xParameterList.AddNumeric(aflngLogonKigyoCd, 8, 0)		'Šé‹ÆCD:Numeric(8, 0)
	
	'SQLÀs
    Select Case cfMkSearchTbl_Param(xSql,xParameterList,0, 5,0, xZaikoCntrollCnt, xZaikoCntrollTbl,"asExecute_Furikae(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
		Case SQL_NG
		    rStat = "SQL_NG"
			Exit Function
		Case SQL_DATA_NONE
            Call csOutputSqlLogError_Param("asExecute_Furikae(ajax_execute_Furikae.asp):SQL_DATA_NONE", xSql, xParameterList)
		    rStat = "SQL_DATA_NONE"
		    Exit Function
    	Case Else
		    
	End Select
	Call xParameterList.Clear()
	
	'¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡
	' ƒwƒbƒ_ƒtƒ@ƒCƒ‹
	'¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡
	
	' U‘Ö‹àŠz‚Ì‡Œvæ“¾
    xSql = ""
    If xintNyuryokuHouhou = 1 Then
        if xintTableKubun = 1 then
            xSql = " SELECT SUM([‹àŠz])"
            xSql = xSql & " FROM " & xstrTableName
	        xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'" 
	        xSql = xSql & " AND Šé‹ÆCD = " &  aflngLogonKigyoCd
	        xSql = xSql & " AND ì¬“ú =  '" & afstrStartUpDateTime & "'"
        elseif xintTableKubun = 2 then
            xSql = " SELECT U‘Ö‹àŠz"
            xSql = xSql & " FROM " & xstrTableName
	        xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'" 
	        xSql = xSql & " AND Šé‹ÆCD = " &  aflngLogonKigyoCd
	        xSql = xSql & " AND ì¬“ú =  '" & afstrStartUpDateTime & "'"
	        xSql = xSql & " AND U‘ÖŒ³“X•ÜCD = " & xintFurikaeMotoTenpoCd
	        xSql = xSql & " AND U‘ÖŒ³•”–åCD = " & xintFurikaeMotoBumonCd
	        xSql = xSql & " AND U‘Öæ“X•ÜCD = " & xintFurikaeSakiTenpoCd
	        xSql = xSql & " AND U‘Öæ•”–åCD = " & xintFurikaeSakiBumonCd
	        if afintMeisai_DenpyouBangou = 0 Then
	            xSql = xSql & " AND U‘Ö“`•[”Ô† = -1 "
	        else
	            xSql = xSql & " AND U‘Ö“`•[”Ô† = " & afintMeisai_DenpyouBangou
	        end if
	        
        elseif xintTableKubun = 3 then
            xSql = " SELECT SUM([”­’‹àŠz])"
            xSql = xSql & " FROM " & xstrTableName
	        xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'" 
	        xSql = xSql & " AND Šé‹ÆCD = " &  aflngLogonKigyoCd
	        xSql = xSql & " AND ì¬“ú =  '" & afstrStartUpDateTime & "'"
	        xSql = xSql & " AND U‘ÖŒ³“X•ÜCD = " & xintFurikaeMotoTenpoCd
	        xSql = xSql & " AND U‘Öæ“X•ÜCD = " & xintFurikaeSakiTenpoCd
	        xSql = xSql & " AND U‘Öæ•”–åCD = " & xintFurikaeSakiBumonCd
	        xSql = xSql & " AND U‘Ö“ú = '" & xstrFurikaebi & "'"
	        xSql = xSql & " AND U‘Ö“`•[”Ô† = " & afintMeisai_DenpyouBangou
        end if
    	'xSql = xSql & " FROM " & xstrTableName
	    'xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'" 
	    'xSql = xSql & " AND Šé‹ÆCD = " &  aflngLogonKigyoCd
	    'xSql = xSql & " AND ì¬“ú =  '" & afstrStartUpDateTime & "'"
	    
	    'if xintTableKubun = 3 Then
	    '    xSql = xSql & " AND U‘ÖŒ³“X•ÜCD = " & xintFurikaeMotoTenpoCd
	    '    xSql = xSql & " AND U‘Öæ“X•ÜCD = " & xintFurikaeSakiTenpoCd
	    '    xSql = xSql & " AND U‘Öæ•”–åCD = " & xintFurikaeSakiBumonCd
	    '    xSql = xSql & " AND U‘Ö“ú = " & xintFurikaeSakiBumonCd
	    '    xSql = xSql & " AND U‘Ö“`•[”Ô† = " & afintMeisai_DenpyouBangou
	    '    xSql = xSql & " GROUP BY Šé‹ÆCD,U‘ÖŒ³“X•ÜCD,U‘Öæ“X•ÜCD,U‘Ö“ú,U‘Ö“`•[”Ô† "
	    'End if
	    
    Else
        xSql = xSql & " SELECT SUM([‹àŠz])"
    	xSql = xSql & " FROM [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ]"
	    xSql = xSql & " WHERE [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[SESSIONID] = '" & Session.SessionID & "'" 
	    xSql = xSql & " AND [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[Šé‹ÆCD] = " &  aflngLogonKigyoCd
	    xSql = xSql & " AND [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[ì¬“ú] =  '" & afstrStartUpDateTime & "'"
    End If
	
	'SQLÀs
    Select Case cfMkSearchTbl_Param(xSql,xParameterList,0, 5,0, xFurikaeKingakuGoukeiCnt, xFurikaeKingakuGoukeiTbl,"asExecute_Furikae(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
		Case SQL_NG
		    rStat = "SQL_NG"
			Exit Function
		Case SQL_DATA_NONE
            Call csOutputSqlLogError_Param("asExecute_Furikae(ajax_execute_Furikae.asp):SQL_DATA_NONE", xSql, xParameterList)
		    rStat = "SQL_DATA_NONE"
		    Exit Function
    	Case Else

	End Select
	Call xParameterList.Clear()
	
	' U‘Ö‹àŠz‡Œv‚ÌÅ‘å’lƒ`ƒFƒbƒN
	If ISNULL(xFurikaeKingakuGoukeiTbl(0,0)) Then
	    ''
	else
	    If CLng(xFurikaeKingakuGoukeiTbl(0,0)) > 99999999 Then
	        rStat = "FURIKAE_OVER"
	        Exit Function
	    End If
	End If
	
	
	
	'------------------------------
	' ƒwƒbƒ_ƒtƒ@ƒCƒ‹-V‹K“`•[“o˜^
	'------------------------------
	'###ˆêŠ‡“ü—Í‚Å‚Íí‚ÉINSETˆ—‚É•ÏX
	if xintTableKubun = 2 then
	    afintMeisai_DenpyouBangou = 0
	end if
	
	if afintMeisai_DenpyouBangou = 0 Then
	
	    'ƒƒOƒCƒ“Šé‹Æ“à‚Å‚ÌÅ‘å”Ô†+1‚ğV‹K‚ÅŠ„‚è“–‚Ä‚é
	    afintMeisai_DenpyouBangou = afGet_FurikaeDenpyouBangou(aflngLogonKigyoCd)
	    'Å‘å”Ô†‚ª“o˜^‰Â”\‚©‚Ç‚¤‚©(True/False)
	    xFurikaeInsertBool = afGet_FurikaeInsertBool(aflngLogonKigyoCd, afintMeisai_DenpyouBangou)
	    
	    If xFurikaeInsertBool = False Then
	        rStat = "NUMBER_OVER_NG"
	        Exit Function
	    End If
	    
	    ' V‹K‚Ìê‡‚Ìˆ—
	    xSql = ""
	    xSql = xSql & "INSERT INTO [S_U‘Ö“`•[HF]"
	    xSql = xSql & "  ("

        xSql = xSql & "  [S_U‘Ö“`•[HF].[Šé‹ÆCD]"
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[U‘Ö“`•[”Ô†]"
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[U‘Ö“ú]"
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[”õl]"
        
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[U‘ÖŒ³‰È–ÚCD]"
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[U‘ÖŒ³“X•ÜCD]"
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[U‘ÖŒ³•”–åCD]"
                
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[U‘Öæ‰È–ÚCD]"
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[U‘Öæ“X•ÜCD]"
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[U‘Öæ•”–åCD]"
        
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[“ü—Í•û–@]"
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[U‘Ö‹àŠz]"
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[Õ°»ŞID]"
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[XV“ú•t]"
        xSql = xSql & ")"
	    
	    xSql = xSql & "  VALUES"
        xSql = xSql & "  ("
        xSql = xSql & " " & aflngLogonKigyoCd                   '-- ƒƒOƒCƒ“Šé‹ÆCD
        xSql = xSql & " ," & afintMeisai_DenpyouBangou          '-- “`•[”Ô†
        xSql = xSql & " ,'" & xstrFurikaebi & "'"               '-- U‘Ö“ú
        xSql = xSql & " ,'" & xstrBikou & "'"                   '-- ”õl
        
        xSql = xSql & " ," & xintFurikaeMotoKamokuCd            '-- U‘ÖŒ³‰È–ÚCD
        xSql = xSql & " ," & xintFurikaeMotoTenpoCd             '-- U‘ÖŒ³“X•ÜCD
        xSql = xSql & " ," & xintFurikaeMotoBumonCd             '-- U‘ÖŒ³•”–åCD
        
        xSql = xSql & " ," & xintFurikaeSakiKamokuCd            '-- U‘Öæ‰È–ÚCD
        xSql = xSql & " ," & xintFurikaeSakiTenpoCd             '-- U‘Öæ“X•ÜCD
        xSql = xSql & " ," & xintFurikaeSakiBumonCd             '-- U‘Öæ•”–åCD
        
        xSql = xSql & " ," & xintNyuryokuHouhou                 '-- “ü—Í•û–@
        If IsNull(xFurikaeKingakuGoukeiTbl(0,0)) Then
            xSql = xSql & " ," & xintFurikaeKingaku             '-- U‘Ö‹àŠz
        'ElseIF xintNyuryokuHouhou = 2 Then
        '    xSql = xSql & " ," & xintFurikaeKingaku
        Else
            xSql = xSql & " ," & xFurikaeKingakuGoukeiTbl(0,0)  '-- U‘Ö‹àŠz
        End If
        
        xSql = xSql & " ,'" & afstrLogonUserId & "'"            '-- ƒ†[ƒU[ID
        xSql = xSql & " ,'" & afstrStartUpDateTime & "'"        '-- XV“ú•t
        
        xSql = xSql & ")"
	Else
	    '----------------------
	    ' ƒwƒbƒ_ƒtƒ@ƒCƒ‹-XV
	    '----------------------
	    xSql = ""
	    xSql = xSql & "UPDATE [S_U‘Ö“`•[HF]"
	    xSql = xSql & "  SET " 
	    
	    xSql = xSql & "  [S_U‘Ö“`•[HF].[U‘Ö“ú] = '" & xstrFurikaebi & "'" 
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[”õl] = '" & xstrBikou & "'" 
        
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[U‘ÖŒ³‰È–ÚCD] = " & xintFurikaeMotoKamokuCd
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[U‘ÖŒ³“X•ÜCD] = " & xintFurikaeMotoTenpoCd
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[U‘ÖŒ³•”–åCD] = " & xintFurikaeMotoBumonCd
                
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[U‘Öæ‰È–ÚCD] = " & xintFurikaeSakiKamokuCd
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[U‘Öæ“X•ÜCD] = " & xintFurikaeSakiTenpoCd 
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[U‘Öæ•”–åCD] = " & xintFurikaeSakiBumonCd
        
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[“ü—Í•û–@] = " & xintNyuryokuHouhou
        If IsNull(xFurikaeKingakuGoukeiTbl(0,0)) Then
            xSql = xSql & " ,[S_U‘Ö“`•[HF].[U‘Ö‹àŠz] = " & xintFurikaeKingaku
        'ElseIF xintNyuryokuHouhou = 2 Then
        '    xSql = xSql & " ,[S_U‘Ö“`•[HF].[U‘Ö‹àŠz] = " & xintFurikaeKingaku
        Else
            xSql = xSql & " ,[S_U‘Ö“`•[HF].[U‘Ö‹àŠz] = " & xFurikaeKingakuGoukeiTbl(0,0)
        End If
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[Õ°»ŞID] = '" & afstrLogonUserId & "'"
        xSql = xSql & " ,[S_U‘Ö“`•[HF].[XV“ú•t] = '" & afstrStartUpDateTime & "'"

		xSql = xSql & " WHERE "
		xSql = xSql & " [S_U‘Ö“`•[HF].[Šé‹ÆCD] = " & aflngLogonKigyoCd 
		xSql = xSql & " AND [S_U‘Ö“`•[HF].[U‘Ö“`•[”Ô†] = " & afintMeisai_DenpyouBangou
		
	End If
	
	'SQLÀs
	    If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "asExecute_Furikae(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode) Then
		    Set xParameterList = Nothing
		    rStat = "ERROR"
		    Exit Function
	    Else

	    End If
	Call xParameterList.Clear()
	
	
	'¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡
	' –¾×ƒtƒ@ƒCƒ‹(DEL/INS)
	'¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡
	'----------------------------------------------------
	' S_U‘Ö“`•[MF_HŞ‚ğDEL/INS
	'----------------------------------------------------
	xSql = ""	
	' DELETE
	xSql = xSql & " DELETE FROM "
	xSql = xSql & " [S_U‘Ö“`•[MF_HŞ]" 

	' WHERE
	xSql = xSql & " WHERE "
	xSql = xSql & "     [S_U‘Ö“`•[MF_HŞ].[U‘Ö“`•[”Ô†] =  " & afintMeisai_DenpyouBangou
	xSql = xSql & " AND [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆCD] =  " & aflngLogonKigyoCd

	'SQLÀs
    If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "asExecute_Furikae(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode) Then
	    Set xParameterList = Nothing
	    rStat = "ERROR"
        Exit Function
    End If
    
    Call xParameterList.Clear()
	
	' INSERT
	If xintNyuryokuHouhou = 1 Then
        ' y@H@Ş@z‚ğ‘I‘ğ‚µ‚Ä‚¢‚éê‡	    
	    xSql = ""
	    xSql = xSql & "INSERT INTO [S_U‘Ö“`•[MF_HŞ] "
	    xSql = xSql & "  ("

        xSql = xSql & "  [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆCD]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_HŞ].[U‘Ö“`•[”Ô†]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_HŞ].[s”Ô†]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_HŞ].[Šé‹ÆHŞCD]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_HŞ].[U‘Ö”—Ê]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_HŞ].[U‘Ö’P‰¿]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_HŞ].[U‘Ö‹àŠz]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_HŞ].[“E—v]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_HŞ].[Õ°»ŞID]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_HŞ].[XV“ú•t]"

        xSql = xSql & ")"
    	
    	if xintTableKubun = 1 then
            xSql = xSql & "  SELECT "
            xSql = xSql & " " & aflngLogonKigyoCd                  '-- ƒƒOƒCƒ“Šé‹ÆCD
            xSql = xSql & " ," & afintMeisai_DenpyouBangou          '-- “`•[”Ô†
            if Clng(fDenpyoNumber) = 0 then							'-- s”Ô†
		        '-- V‹K“o˜^AU‘Ö”—Ê‚ª0‚Ìƒf[ƒ^‚Í“o˜^‚µ‚È‚¢‚½‚ßs”Ô†‚ÌÄ•t”Ô
	            xSql = xSql & " ,ROW_NUMBER() OVER(ORDER BY s”Ô†) AS s”Ô†"        
			else
	            xSql = xSql & " ,s”Ô†"
			end if
            xSql = xSql & " ,Šé‹ÆHŞCD"    '-- Šé‹ÆHŞCD
            xSql = xSql & " ,U‘Ö”—Ê"      '-- U‘Ö”—Ê
            xSql = xSql & " ,’P‰¿"          '-- U‘Ö’P‰¿
            xSql = xSql & " ,‹àŠz"          '-- U‘Ö‹àŠz
            xSql = xSql & " ,“E—v"          '-- “E—v
            xSql = xSql & " ,'" & afstrLogonUserId & "'"            '-- Õ°»ŞID
            xSql = xSql & " ,'" & afstrStartUpDateTime & "'"        '-- XV“ú•t
            xSql = xSql & " FROM " & xstrTableName
	        xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'" 
	        xSql = xSql & " AND Šé‹ÆCD = " &  aflngLogonKigyoCd
	        xSql = xSql & " AND ì¬“ú =  '" & afstrStartUpDateTime & "'"
            if Clng(fDenpyoNumber) = 0 then
		        '-- V‹K“o˜^AU‘Ö”—Ê‚ª0‚Ìƒf[ƒ^‚Í“o˜^‚µ‚È‚¢
		        xSql = xSql & " AND U‘Ö”—Ê > 0 "
		    end if
        elseif xintTableKubun = 2 then
            xSql = xSql & "  SELECT "
            xSql = xSql & " " & aflngLogonKigyoCd                  '-- ƒƒOƒCƒ“Šé‹ÆCD
            xSql = xSql & " ,S_U‘Ö“`•[HF.U‘Ö“`•[”Ô†"               '-- “`•[”Ô†
            'xSql = xSql & " ,1"        '-- s”Ô†
            xSql = xSql & " ,ROW_NUMBER() OVER(ORDER BY S_U‘Ö“`•[HF.Šé‹ÆCD) AS s”Ô†"        '-- s”Ô†
            xSql = xSql & " ,WG_HŞU‘ÖˆêŠ‡“ü—Í.Šé‹ÆHŞCD"    '-- Šé‹ÆHŞCD
            xSql = xSql & " ,WG_HŞU‘ÖˆêŠ‡“ü—Í.U‘Ö”—Ê"     '-- U‘Ö”—Ê
            xSql = xSql & " ,WG_HŞU‘ÖˆêŠ‡“ü—Í.U‘Ö’P‰¿"          '-- U‘Ö’P‰¿
            xSql = xSql & " ,WG_HŞU‘ÖˆêŠ‡“ü—Í.U‘Ö‹àŠz"          '-- U‘Ö‹àŠz
            xSql = xSql & " ,''"          '-- “E—v
            xSql = xSql & " ,'" & afstrLogonUserId & "'"            '-- Õ°»ŞID
            xSql = xSql & " ,'" & afstrStartUpDateTime & "'"        '-- XV“ú•t
            xSql = xSql & " FROM S_U‘Ö“`•[HF"
            xSql = xSql & " INNER JOIN WG_HŞU‘ÖˆêŠ‡“ü—Í "
            xSql = xSql & " ON S_U‘Ö“`•[HF.Šé‹ÆCD = WG_HŞU‘ÖˆêŠ‡“ü—Í.Šé‹ÆCD "
            xSql = xSql & " AND S_U‘Ö“`•[HF.U‘Ö“ú = WG_HŞU‘ÖˆêŠ‡“ü—Í.U‘Ö“ú "
            xSql = xSql & " AND S_U‘Ö“`•[HF.U‘ÖŒ³“X•ÜCD = WG_HŞU‘ÖˆêŠ‡“ü—Í.U‘ÖŒ³“X•ÜCD "
            xSql = xSql & " AND S_U‘Ö“`•[HF.U‘ÖŒ³•”–åCD = WG_HŞU‘ÖˆêŠ‡“ü—Í.U‘ÖŒ³•”–åCD "
            xSql = xSql & " AND S_U‘Ö“`•[HF.U‘Öæ“X•ÜCD = WG_HŞU‘ÖˆêŠ‡“ü—Í.U‘Öæ“X•ÜCD "
            xSql = xSql & " AND S_U‘Ö“`•[HF.U‘Öæ•”–åCD = WG_HŞU‘ÖˆêŠ‡“ü—Í.U‘Öæ•”–åCD "
            xSql = xSql & " AND S_U‘Ö“`•[HF.XV“ú•t = WG_HŞU‘ÖˆêŠ‡“ü—Í.ì¬“ú "
	        xSql = xSql & " WHERE WG_HŞU‘ÖˆêŠ‡“ü—Í.SESSIONID = '" & Session.SessionID & "'" 
	        xSql = xSql & " AND S_U‘Ö“`•[HF.Šé‹ÆCD = " &  aflngLogonKigyoCd
	        xSql = xSql & " AND S_U‘Ö“`•[HF.XV“ú•t =  '" & afstrStartUpDateTime & "'"
	        xSql = xSql & " AND S_U‘Ö“`•[HF.U‘Ö“`•[”Ô† = " & afintMeisai_DenpyouBangou
	        ''’Ç‹L(U‘Ö”—Ê0‚Ì‚Æ‚«ƒf[ƒ^XV‚µ‚È‚¢‚½‚ß)
	        xSql = xSql & " AND WG_HŞU‘ÖˆêŠ‡“ü—Í.U‘Ö”—Ê > 0 "
	        xSql = xSql & " AND WG_HŞU‘ÖˆêŠ‡“ü—Í.U‘Ö“`•[”Ô† = -1 "
	    elseif xintTableKubun = 3 then
	        xSql = xSql & "  SELECT "
            xSql = xSql & " " & aflngLogonKigyoCd                  '-- ƒƒOƒCƒ“Šé‹ÆCD
            xSql = xSql & " ,S_U‘Ö“`•[HF.U‘Ö“`•[”Ô†"
            xSql = xSql & " ,ROW_NUMBER() OVER(ORDER BY S_U‘Ö“`•[HF.Šé‹ÆCD) AS s”Ô†"        '-- s”Ô†
            xSql = xSql & " ,G_“ü‰×—\’èF.Šé‹ÆHŞCD"
            xSql = xSql & " ,G_“ü‰×—\’èF.”­’”—Ê"
            xSql = xSql & " ,G_“ü‰×—\’èF.”­’’P‰¿"
            xSql = xSql & " ,G_“ü‰×—\’èF.”­’‹àŠz"
            xSql = xSql & " ,''"          '-- “E—v
            xSql = xSql & " ,'" & afstrLogonUserId & "'"            '-- Õ°»ŞID
            xSql = xSql & " ,'" & afstrStartUpDateTime & "'"        '-- XV“ú•t
            xSql = xSql & " FROM S_U‘Ö“`•[HF"
            xSql = xSql & " INNER JOIN G_“ü‰×—\’èF"
            xSql = xSql & " ON G_“ü‰×—\’èF.Šé‹ÆCD = S_U‘Ö“`•[HF.Šé‹ÆCD AND "
            xSql = xSql & " G_“ü‰×—\’èF.“X•ÜCD = S_U‘Ö“`•[HF.U‘Öæ“X•ÜCD AND "
            xSql = xSql & " G_“ü‰×—\’èF.•”–åCD = S_U‘Ö“`•[HF.U‘Öæ•”–åCD AND "
            xSql = xSql & " G_“ü‰×—\’èF.”z‘—•”–åCD = S_U‘Ö“`•[HF.U‘ÖŒ³“X•ÜCD "
            xSql = xSql & "  AND G_“ü‰×—\’èF.”[•i“ú = S_U‘Ö“`•[HF.U‘Ö“ú "
         
            xSql = xSql & "  INNER JOIN WG_–{•”U‘Ö–¢Šm’èˆê—— ON"
            xSql = xSql & "  WG_–{•”U‘Ö–¢Šm’èˆê——.Šé‹ÆCD = G_“ü‰×—\’èF.Šé‹ÆCD AND"
            xSql = xSql & "  WG_–{•”U‘Ö–¢Šm’èˆê——.U‘Öæ“X•ÜCD = G_“ü‰×—\’èF.“X•ÜCD AND"
            xSql = xSql & "  WG_–{•”U‘Ö–¢Šm’èˆê——.U‘Öæ•”–åCD = G_“ü‰×—\’èF.•”–åCD AND"
            xSql = xSql & "  WG_–{•”U‘Ö–¢Šm’èˆê——.U‘ÖŒ³“X•ÜCD = G_“ü‰×—\’èF.”z‘—•”–åCD AND"
            xSql = xSql & "  WG_–{•”U‘Ö–¢Šm’èˆê——.‰È–ÚCD = G_“ü‰×—\’èF.‰È–ÚCD AND"
            xSql = xSql & "  WG_–{•”U‘Ö–¢Šm’èˆê——.”[•i“ú = G_“ü‰×—\’èF.”[•i“ú"
            xSql = xSql & "  LEFT JOIN VM_Šé‹Æ“X•ÜHŞ ON"
            xSql = xSql & "      G_“ü‰×—\’èF.Šé‹ÆCD = VM_Šé‹Æ“X•ÜHŞ.Šé‹ÆCD AND"
            xSql = xSql & "       G_“ü‰×—\’èF.“X•ÜCD = VM_Šé‹Æ“X•ÜHŞ.“X•ÜCD AND"
            xSql = xSql & "       G_“ü‰×—\’èF.Šé‹ÆHŞCD = VM_Šé‹Æ“X•ÜHŞ.Šé‹ÆHŞCD"
            
            '2013/10/10 Ver 005 G_U‘ÖF‚©‚çU‘Ö“`•[”Ô†‚ğæ“¾‚·‚é
            xSql = xSql & "  LEFT JOIN G_U‘ÖF ON "
            xSql = xSql & "      G_“ü‰×—\’èF.Šé‹ÆCD = G_U‘ÖF.Šé‹ÆCD AND "
            xSql = xSql & "       G_“ü‰×—\’èF.“X•ÜCD = G_U‘ÖF.U‘Öæ“X•ÜCD AND "
            xSql = xSql & "       G_“ü‰×—\’èF.•”–åCD = G_U‘ÖF.U‘Öæ•”–åCD AND "
            xSql = xSql & "       G_“ü‰×—\’èF.”z‘—•”–åCD = G_U‘ÖF.U‘ÖŒ³“X•ÜCD AND "
            xSql = xSql & "       G_“ü‰×—\’èF.Šé‹ÆHŞCD = G_U‘ÖF.Šé‹ÆHŞCD AND "
            xSql = xSql & "       G_“ü‰×—\’èF.”[•i“ú = G_U‘ÖF.U‘Ö“ú"
            'xSql = xSql & "       G_“ü‰×—\’èF.‰È–ÚCD = G_U‘ÖF.‰È–ÚCD "
            
            xSql = xSql & " WHERE WG_–{•”U‘Ö–¢Šm’èˆê——.SESSIONID = '" & Session.SessionID & "'" 
	        xSql = xSql & " AND S_U‘Ö“`•[HF.Šé‹ÆCD = " &  aflngLogonKigyoCd
	        xSql = xSql & " AND S_U‘Ö“`•[HF.XV“ú•t =  '" & afstrStartUpDateTime & "'"
	        xSql = xSql & " AND S_U‘Ö“`•[HF.U‘Ö“`•[”Ô† = " & afintMeisai_DenpyouBangou
	        xSql = xSql & " AND WG_–{•”U‘Ö–¢Šm’èˆê——.Šm’èw’è = 1 "
            
            xSql = xSql & " AND  WG_–{•”U‘Ö–¢Šm’èˆê——.Šé‹ÆCD = " & aglngKigyoCd & " AND"
            xSql = xSql & "      WG_–{•”U‘Ö–¢Šm’èˆê——.ì¬“ú = '" & agstrWKDate & "'"
            xSql = xSql & " AND  G_“ü‰×—\’èF.U‘ÖŠm’èÌ×¸Ş=0 "
            ''’Ç‹L(U‘Ö”—Ê0‚Ì‚Æ‚«ƒf[ƒ^íœ‚Ì‚½‚ß)
	        'xSql = xSql & " AND G_“ü‰×—\’èF.”­’”—Ê > 0 "
        else
            Exit Function
        end if
	    
	Else
	    ' y@ÒÆ­°@z‚ğ‘I‘ğ‚µ‚Ä‚¢‚éê‡
	    xSql = ""
	    xSql = xSql & "INSERT INTO [S_U‘Ö“`•[MF_HŞ]"
	    xSql = xSql & "  ("

        xSql = xSql & "  [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆCD]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_HŞ].[U‘Ö“`•[”Ô†]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_HŞ].[s”Ô†]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_HŞ].[}”Ô†]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_HŞ].[ÒÆ­°CD]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_HŞ].[Šé‹ÆHŞCD]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_HŞ].[U‘Ö”—Ê]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_HŞ].[U‘Ö’P‰¿]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_HŞ].[U‘Ö‹àŠz]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_HŞ].[“E—v]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_HŞ].[Õ°»ŞID]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_HŞ].[XV“ú•t]"

        xSql = xSql & ")"
    	    
	    xSql = xSql & "  SELECT "
        xSql = xSql & " " & aflngLogonKigyoCd                   '-- ƒƒOƒCƒ“Šé‹ÆCD
        xSql = xSql & " ," & afintMeisai_DenpyouBangou          '-- “`•[”Ô†
        if Clng(fDenpyoNumber) = 0 then							'-- s”Ô†
		    '-- V‹K“o˜^AU‘Ö”—Ê‚ª0‚Ìƒf[ƒ^‚Í“o˜^‚µ‚È‚¢‚½‚ßs”Ô†‚ÌÄ•t”Ô
	        xSql = xSql & " ,(SELECT Vs”Ô† FROM ("
	        xSql = xSql & "     SELECT ROW_NUMBER() OVER(ORDER BY s”Ô†) Vs”Ô†,* FROM ("
	        xSql = xSql & "         SELECT DISTINCT SESSIONID,ì¬“ú,Šé‹ÆCD,s”Ô†,ÒÆ­°CD FROM [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ]"
	        xSql = xSql & "         WHERE [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[SESSIONID] = '" & Session.SessionID & "'" 
	        xSql = xSql & "           AND [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[Šé‹ÆCD] = " &  aflngLogonKigyoCd
	        xSql = xSql & "           AND [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[ì¬“ú] =  '" & afstrStartUpDateTime & "'"
	        xSql = xSql & "           AND [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[U‘Ö”—Ê] > 0 "
	        xSql = xSql & "         ) TMP_s”Ô†Ä•t”Ô_sub"
	        xSql = xSql & "     ) TMP_s”Ô†Ä•t”Ô"
	        xSql = xSql & "     WHERE [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].SESSIONID = TMP_s”Ô†Ä•t”Ô.SESSIONID"
	        xSql = xSql & "       AND [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].ì¬“ú = TMP_s”Ô†Ä•t”Ô.ì¬“ú"
	        xSql = xSql & "       AND [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].Šé‹ÆCD = TMP_s”Ô†Ä•t”Ô.Šé‹ÆCD"
	        xSql = xSql & "       AND [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].ÒÆ­°CD = TMP_s”Ô†Ä•t”Ô.ÒÆ­°CD"
	        xSql = xSql & " ) AS s”Ô†"
		else
            xSql = xSql & " ,[WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[s”Ô†]"
		end if
        xSql = xSql & " ,[WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[}”Ô†]"        '-- }”Ô†
        xSql = xSql & " ,[WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[ÒÆ­°CD]"        '-- ÒÆ­°CD
        xSql = xSql & " ,[WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[Šé‹ÆHŞCD]"    '-- Šé‹ÆHŞCD
        xSql = xSql & " ,[WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[U‘Ö”—Ê]"      '-- U‘Ö”—Ê
        xSql = xSql & " ,[WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[’P‰¿]"          '-- U‘Ö’P‰¿
        xSql = xSql & " ,[WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[‹àŠz]"          '-- U‘Ö‹àŠz
        xSql = xSql & " ,[WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[“E—v]"          '-- “E—v
        xSql = xSql & " ,'" & afstrLogonUserId & "'"            '-- Õ°»ŞID
        xSql = xSql & " ,'" & afstrStartUpDateTime & "'"        '-- XV“ú•t
    	
	    xSql = xSql & " FROM [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ]"
	    xSql = xSql & " WHERE [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[SESSIONID] = '" & Session.SessionID & "'" 
	    xSql = xSql & " AND [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[Šé‹ÆCD] = " &  aflngLogonKigyoCd
	    xSql = xSql & " AND [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[ì¬“ú] =  '" & afstrStartUpDateTime & "'"
        if Clng(fDenpyoNumber) = 0 then
		    '-- V‹K“o˜^AU‘Ö”—Ê‚ª0‚Ìƒf[ƒ^‚Í“o˜^‚µ‚È‚¢
		    xSql = xSql & " AND [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[U‘Ö”—Ê] > 0 "
		end if
	    xSql = xSql & " ORDER BY [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[s”Ô†] ASC"
	    xSql = xSql & "         ,[WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[}”Ô†] ASC"
	End If
	'SQLÀs
    If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "asExecute_Furikae(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode) Then
	    Set xParameterList = Nothing
	    rStat = "ERROR"
        Exit Function
    End If
    Call xParameterList.Clear()
    
    If xintNyuryokuHouhou = 2 Then
        '--------------------------------------------------
        ' S_U‘Ö“`•[MF_ÒÆ­°‚ÌDEL/INS
        '--------------------------------------------------
	    xSql = ""	
	    ' DELETE
	    xSql = xSql & " DELETE FROM "
	    xSql = xSql & " [S_U‘Ö“`•[MF_ÒÆ­°]" 

	    ' WHERE
	    xSql = xSql & " WHERE "
	    xSql = xSql & "     [S_U‘Ö“`•[MF_ÒÆ­°].[U‘Ö“`•[”Ô†] =  " & afintMeisai_DenpyouBangou
	    xSql = xSql & " AND [S_U‘Ö“`•[MF_ÒÆ­°].[Šé‹ÆCD] =  " & aflngLogonKigyoCd
	    
	    'SQLÀs
        If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "asExecute_Furikae(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode) Then
	        Set xParameterList = Nothing
	        rStat = "ERROR"
            Exit Function
        End If
        Call xParameterList.Clear()
	    
	    ' INSERT
	    xSql = ""
	    xSql = xSql & "INSERT INTO [S_U‘Ö“`•[MF_ÒÆ­°]"
	    xSql = xSql & "  ("

        xSql = xSql & "  [S_U‘Ö“`•[MF_ÒÆ­°].[Šé‹ÆCD]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_ÒÆ­°].[U‘Ö“`•[”Ô†]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_ÒÆ­°].[s”Ô†]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_ÒÆ­°].[ÒÆ­°CD]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_ÒÆ­°].[U‘Ö”—Ê]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_ÒÆ­°].[”„‰¿]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_ÒÆ­°].[”„‰¿‹àŠz]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_ÒÆ­°].[Œ´‰¿]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_ÒÆ­°].[Œ´‰¿‹àŠz]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_ÒÆ­°].[Õ°»ŞID]"
        xSql = xSql & " ,[S_U‘Ö“`•[MF_ÒÆ­°].[XV“ú•t]"

        xSql = xSql & ")"
    	    
	    xSql = xSql & "  SELECT "
        xSql = xSql & " " & aflngLogonKigyoCd                   '-- ƒƒOƒCƒ“Šé‹ÆCD
        xSql = xSql & " ," & afintMeisai_DenpyouBangou          '-- U‘Ö“`•[”Ô†
        if Clng(fDenpyoNumber) = 0 then							'-- s”Ô†
		    '-- V‹K“o˜^AU‘Ö”—Ê‚ª0‚Ìƒf[ƒ^‚Í“o˜^‚µ‚È‚¢‚½‚ßs”Ô†‚ÌÄ•t”Ô
	        xSql = xSql & " ,ROW_NUMBER() OVER(ORDER BY [WTS_U‘Ö“`•[MF_ÒÆ­°].[s”Ô†]) AS s”Ô†"        
		else
            xSql = xSql & " ,[WTS_U‘Ö“`•[MF_ÒÆ­°].[s”Ô†]"
		end if
        xSql = xSql & " ,[WTS_U‘Ö“`•[MF_ÒÆ­°].[ÒÆ­°CD]"        '-- ÒÆ­°CD
        xSql = xSql & " ,[WTS_U‘Ö“`•[MF_ÒÆ­°].[U‘Ö”—Ê]"      '-- U‘Ö”—Ê
        xSql = xSql & " ,[WTS_U‘Ö“`•[MF_ÒÆ­°].[”„‰¿]"          '-- ”„‰¿
        xSql = xSql & " ,[WTS_U‘Ö“`•[MF_ÒÆ­°].[”„‰¿‹àŠz]"      '-- ”„‰¿‹àŠz
        xSql = xSql & " ,[WTS_U‘Ö“`•[MF_ÒÆ­°].[Œ´‰¿]"          '-- Œ´‰¿
        xSql = xSql & " ,[WTS_U‘Ö“`•[MF_ÒÆ­°].[Œ´‰¿‹àŠz]"      '-- Œ´‰¿‹àŠz
        xSql = xSql & " ,'" & afstrLogonUserId & "'"            '-- Õ°»ŞID
        xSql = xSql & " ,'" & afstrStartUpDateTime & "'"        '-- XV“ú•t
    	
	    xSql = xSql & " FROM [WTS_U‘Ö“`•[MF_ÒÆ­°]"
	    xSql = xSql & " WHERE [WTS_U‘Ö“`•[MF_ÒÆ­°].[SESSIONID] = '" & Session.SessionID & "'" 
	    xSql = xSql & " AND [WTS_U‘Ö“`•[MF_ÒÆ­°].[Šé‹ÆCD] = " &  aflngLogonKigyoCd
	    xSql = xSql & " AND [WTS_U‘Ö“`•[MF_ÒÆ­°].[ì¬“ú] =  '" & afstrStartUpDateTime & "'"
        if Clng(fDenpyoNumber) = 0 then
		    '-- V‹K“o˜^AU‘Ö”—Ê‚ª0‚Ìƒf[ƒ^‚Í“o˜^‚µ‚È‚¢
	        xSql = xSql & " AND [WTS_U‘Ö“`•[MF_ÒÆ­°].[U‘Ö”—Ê] > 0 "
		end if
	    xSql = xSql & " ORDER BY [WTS_U‘Ö“`•[MF_ÒÆ­°].[s”Ô†] ASC"
	    
	    'SQLÀs
        If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "asExecute_Furikae(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode) Then
	        Set xParameterList = Nothing
	        rStat = "ERROR"
	        Exit Function
        End If
        Call xParameterList.Clear()
	    
	End If
    '--------------------------------------------------
	' DBØ’f
	'--------------------------------------------------
	'cfCloseDatabase
	
	rStat = "SUCCESS"
	rDenpyouNo = afintMeisai_DenpyouBangou
	asExecute_Furikae = True

End function

function afGet_FurikaeDenpyouBangou(vlngLogonKigyoCd)
'************************************************************************
'*  ŠÖ”–¼	    : afGet_FurikaeDenpyouBangou
'*  ‹@”\ŠT—v	: Å‘åU‘Ö“`•[”Ô†‚Ìæ“¾ˆ—
'*  ”õl		:
'*  XV—š—ğ	: Rev 13.10.08 V‹Kì¬ by ¬”ö
'************************************************************************
    
    Dim xSql
    Dim xMaxDenpyouBangouCnt
    Dim xMaxDenpyouBangouTbl()
    Dim xintResult
    Dim xintMaxDenpyouBangou
    
    Dim xParameterList
    Set xParameterList = New ParameterList
    
    
    afGet_FurikaeDenpyouBangou = 0
    '--------------------------------------------------
	' DBÚ‘±
	'--------------------------------------------------
	'If cfConnectDatabase = False Then
	'	Exit Function
	'End If

    ' ¡¡“`•[”Ô†iMAX’ljæ“¾¡¡
    xSql = ""	
	' SELECT
	xSql = xSql & " SELECT "
	xSql = xSql & " MAX([U‘Ö“`•[”Ô†])"
	' FROM
	xSql = xSql & " FROM "
	xSql = xSql & " [S_U‘Ö“`•[HF]"
	' WHERE
	xSql = xSql & " WHERE "
	xSql = xSql & " [S_U‘Ö“`•[HF].[Šé‹ÆCD] =  " & vlngLogonKigyoCd
	
	'SQLÀs
    Select Case cfMkSearchTbl_Param(xSql,xParameterList,0, 5,0, xMaxDenpyouBangouCnt, xMaxDenpyouBangouTbl,"afGet_FurikaeDenpyouBangou(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
		Case SQL_NG
			afGet_FurikaeDenpyouBangou = 0
			Exit Function
		Case SQL_DATA_NONE
           Call csOutputSqlLogError_Param("afGet_FurikaeDenpyouBangou(ajax_execute_Furikae.asp):SQL_DATA_NONE", xSql, xParameterList)
		    afGet_FurikaeDenpyouBangou = 0
		    Exit Function
    	Case Else
    End Select
    Call xParameterList.Clear()
    
    ' Å‘ås”Ô†‚ğæ“¾
	If IsNull(xMaxDenpyouBangouTbl(0,0)) Then
	    afGet_FurikaeDenpyouBangou = 1
    Else
	    xintMaxDenpyouBangou = CLng(xMaxDenpyouBangouTbl(0,0))
	    afGet_FurikaeDenpyouBangou = xintMaxDenpyouBangou + 1
	End If
	
End function



function afGet_FurikaeInsertBool(vlngLogonKigyoCd, vlngMaxDenpyouBangou)

    Dim xSql
    Dim xDenpyouBangouCnt
    Dim xDenpyouBangouTbl()
    Dim xintResult
    Dim xDataExistBool   ''M_“`•[ŠÇ—‚É“o˜^‚³‚ê‚Ä‚¢‚é‚©‚Ç‚¤‚©
    Dim xNowTime
    
    Dim xParameterList
    Set xParameterList = New ParameterList
    
    xNowTime = CStr(Now())
    
    
    afGet_FurikaeInsertBool = False
    xDataExistBool = False
    '--------------------------------------------------
	' DBÚ‘±
	'--------------------------------------------------
	'If cfConnectDatabase = False Then
	'	Exit Function
	'End If
	
	'#M_“`•[ŠÇ— ƒf[ƒ^‘¶İƒ`ƒFƒbƒN
	xSql = ""	
	xSql = xSql & " SELECT * "
	xSql = xSql & " FROM "
	xSql = xSql & " [M_“`•[ŠÇ—]"
	xSql = xSql & " WHERE "
	xSql = xSql & " [M_“`•[ŠÇ—].[Šé‹ÆCD] =  " & vlngLogonKigyoCd
	
	Select Case cfMkArraySearchData_Param(xSql,xParameterList,xDenpyouBangouCnt,xDenpyouBangouTbl,"afGet_FurikaeInsertBool(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
	Case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ
	    xDataExistBool = True    ''M_“`•[ŠÇ—‚É“o˜^‚³‚ê‚Ä‚¢‚È‚¢
	    ''ˆ—‘±s
	Case SQL_NG
	'ƒGƒ‰[
		Call csOutputSqlLogError_Param("afGet_FurikaeInsertBool(ajax_execute_Furikae.asp):SQL_DATA_NONE", xSql, xParameterList)
		Exit function
	Case SQL_SUCCESS
	End Select
	Call xParameterList.Clear()
	
	If xDataExistBool Then
	    'M_“`•[ŠÇ—‚É“o˜^‚³‚ê‚Ä‚¢‚È‚¢‚Æ‚«‚É‚Í“o˜^‚ğs‚¤
	    xSql = ""
	    xSql = xSql & " INSERT INTO [M_“`•[ŠÇ—] ( "
	    xSql = xSql & " Šé‹ÆCD "
	    'xSql = xSql & " ,U‘Ö“`•[”Ô†Å¬’l "
	    'xSql = xSql & " ,U‘Ö“`•[”Ô†Å‘å’l "
	    xSql = xSql & " ,ƒ†[ƒUID "
	    xSql = xSql & " ,XV“ú•t "
	    xSql = xSql & " ) VALUES ( "
	    xSql = xSql & vlngLogonKigyoCd
	    'xSql = xSql & ",0"
	    'xSql = xSql & ",99999999"
	    xSql = xSql & ",'" & afstrLogonUserId & "'"
	    xSql = xSql & ",'" & xNowTime & "'"
	    xSql = xSql & " )"
	    
	    'SQLÀs
        If Not cfExecSql_Param(xSql, xParameterList, xDenpyouBangouCnt, "afGet_FurikaeInsertBool(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode) Then
	        Set xParameterList = Nothing
	        Exit Function
        End If
        Call xParameterList.Clear()
	    
	End If

    '#M_“`•[ŠÇ— ‹æŠÔ“K‡ƒ`ƒFƒbƒN
    xSql = ""	
	xSql = xSql & " SELECT * "
	xSql = xSql & " FROM "
	xSql = xSql & " [M_“`•[ŠÇ—]"
	xSql = xSql & " WHERE [M_“`•[ŠÇ—].[Šé‹ÆCD] =  " & vlngLogonKigyoCd
	xSql = xSql & " AND [M_“`•[ŠÇ—].[U‘Ö“`•[”Ô†Å¬’l] <= " & vlngMaxDenpyouBangou
	xSql = xSql & " AND [M_“`•[ŠÇ—].[U‘Ö“`•[”Ô†Å‘å’l] >= " & vlngMaxDenpyouBangou
	
	Select Case cfMkArraySearchData_Param(xSql,xParameterList,xDenpyouBangouCnt,xDenpyouBangouTbl,"afGet_FurikaeInsertBool(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
	Case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ
		Exit function
	Case SQL_NG
	'ƒGƒ‰[
		Call csOutputSqlLogError_Param("afGet_FurikaeInsertBool(ajax_execute_Furikae.asp):SQL_DATA_NONE", xSql, xParameterList)
		Exit function
	Case SQL_SUCCESS
	End Select
	Call xParameterList.Clear()
	
    '--------------------------------------------------
	' DBØ’f
	'--------------------------------------------------
	'cfCloseDatabase
	
	afGet_FurikaeInsertBool = True
    
End Function
%>

<%
function afUpdate(ByVal xSql, ByRef rStat, Byval xFurikaeSeigyoFlag)
'************************************************************************
'*  ŠÖ”–¼@@: function afUpdate()
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: XV
'*  ˆø”@@@: xSql  :“o˜^—pSQL
'*      @@@: rStat :ƒXƒe[ƒ^ƒX
'*      @@@: xFurikaeSeigyoFlag 0:M_İŒÉºİÄÛ°Ù.U‘Ö‹@”\–{•”’P‰¿•\¦§ŒäÌ×¸Ş = 0(§Œä–³‚µ)
'*      @@@:                    1:M_İŒÉºİÄÛ°Ù.U‘Ö‹@”\–{•”’P‰¿•\¦§ŒäÌ×¸Ş = 1(§Œä—L‚è)
'*  –ß‚è’l@@: True:³íI—¹,False:ˆÙíI—¹
'*  ”õl@@@:
'*  XV—š—ğ@: 2006/02/27 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  toho‘åX
'*            : 2010/06/04 Rev 10.6.4 ’P‰¿İ’è‹@”\’Ç‰Á‘Î‰:U‘Ö‚e‚ÉU‘Ö’P‰¿XVˆ—’Ç‰Á by‹{–{
'*            : Rev 13.11.01 ”z‘—ÊßÀ°İ’Ç‰ÁEİŒÉƒtƒ@ƒCƒ‹XV”»’è’Ç‰Á 
'*            :              ŠÖ”‰» by minenaga
'*            : Rev 15.7.21  U‘ÖŒ³İŒÉFíXVíœ(ƒoƒOC³) by tamura
'************************************************************************
    Dim apobjCommand            'ºÏİÄŞ
    Dim apstrSQL                'SQL•¶
    Dim apstrErrDescription     'ƒGƒ‰[î•ñ

    afUpdate=false

	Dim xIdx
    Dim apintDataCnt				'ƒf[ƒ^Œ”
    Dim apstrDataTbl()				'ƒf[ƒ^
    Dim apintTempDataCnt			'ƒf[ƒ^Œ”
    Dim apstrTempDataTbl()			'ƒf[ƒ^

	Dim strDefaultNengetsu			'Šù’è”NŒ
	Dim MnyMaeFurikaeSuu            '•ÏX‘OU‘Ö”—Ê
	Dim MnyMaeFurikaeKingaku        '•ÏX‘OU‘Ö‹àŠz
    Dim MnyFurikaeSuu_Sa			'U‘Ö”—Ê
    Dim MnyFurikaeKingaku_Sa		'U‘Ö‹àŠz

	Dim lngWork                     'ƒ[ƒN
	Dim strNengetsu                 '”NŒ
	Dim strSaishinTanaoroshibi      'ÅV’I‰µ“ú
	Dim strTaisyouTsuki_Saishin     'ˆ—‘ÎÛŒÅV’I‰µ“ú
	Dim strFurikaeGetsudo           'U‘ÖŒ“x
	Dim intTsukiKbn                 'Œ‹æ•ª (0:“–Œ,1:—‚Œ)
	Dim strGetsudoHanni_From        'Œ“x”ÍˆÍ(From)
	Dim strGetsudoHanni_To          'Œ“x”ÍˆÍ(To)
	
	'Rev 13.11.01
	Dim xintSakiKeihiKubun              'U‘ÖæŒo”ï‹æ•ª
	Dim xintMotoKeihiKubun              'U‘ÖŒ³Œo”ï‹æ•ª
	Dim xlngforCount                    'ƒ‹[ƒvƒJƒEƒ“ƒg
	Dim xTouSyoniti					'“–Œ‰“ú
	Dim xTemp						'Temp

    Dim xTankaCnt                   '’P‰¿æ“¾ƒJƒEƒ“ƒg
    Dim xstrTankaDataTbl()          '’P‰¿ƒf[ƒ^ƒe[ƒuƒ‹
    Dim xTouSyoniti_Tanka           '“–Œ‰“ú‚ğğŒ‚Æ‚µ‚½‚Æ‚«‚Ì’P‰¿
    Dim xFurikaebi_Tanka            'U‘Ö“ú‚ğğŒ‚Æ‚µ‚½‚Æ‚«‚Ì’P‰¿
    
    Dim xIdx_Keihi                  'Œo”ï‹æ•ªæ“¾—pƒCƒ“ƒfƒbƒNƒX(0FU‘ÖŒ³/1FU‘Öæ)
    Dim xKeihi_KamokuCd             'Œo”ï‹æ•ªæ“¾—p‰È–Úƒ[ƒN


	IF ISNULL(agstrShimeNengetsu) OR agstrShimeNengetsu = "" then
	    'İŒÉ’÷”NŒ‚ª‘¶İ‚µ‚È‚¢ê‡‚ÍƒVƒXƒeƒ€“ú•t-1ƒ–Œ“x‚ğg—p‚·‚é
		call csGetGetudo(DateAdd("m",-1,date()),agstrKessanbi,agintGetsudoFlg,strDefaultNengetsu)
	ELSE
	    'İŒÉ’÷”NŒ‚ª‘¶İ‚·‚éê‡‚ÍİŒÉ’÷”NŒ+1ƒ–Œ‚ğg—p‚·‚é
		call csGetGetudo(DateAdd("m",1,agstrShimeNengetsu & "/01"),agstrKessanbi,agintGetsudoFlg,strDefaultNengetsu)
	end if

	call csGetGetudoDate(strDefaultNengetsu,agstrKessanbi,agintGetsudoFlg,xTouSyoniti,xTemp)

    'Ÿƒ[ƒN’Šo
    
    ' Rev 13.11.01
    apstrSQL = xSql     ''ˆø”SQL‚ğŠi”[
	
    select case cfMkArraySearchData(apstrSQL,apintDataCnt,apstrDataTbl,false)
    case SQL_DATA_NONE
    'XV‘ÎÛƒf[ƒ^–³‚µ
        rStat = "SQL_DATA_NONE"
        exit function
    case SQL_NG
    'ƒGƒ‰[
		Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "ySQLz" & apstrSQL, "Error", afstrLogName)
        rStat = "SQL_NG"
        exit function
    end select

	'Œ”•ªŒJ‚è•Ô‚·
	for xIdx=0 to ubound(apstrDataTbl,2)
		
		'--------------------------------------------
		' ¡Œo”ï‹æ•ª‚ğæ“¾
		'--------------------------------------------
		apstrSQL = ""
		apstrSQL = apstrSQL & " SELECT "
		apstrSQL = apstrSQL & "    M_U‘ÖŒ³.Œo”ï‹æ•ª "
		apstrSQL = apstrSQL & "   ,M_U‘Öæ.Œo”ï‹æ•ª "
		apstrSQL = apstrSQL & "   FROM "
		For xIdx_Keihi = 0 To 1
		    If xIdx_Keihi = 0 Then
		        xKeihi_KamokuCd = apstrDataTbl(20,xIdx)
		    Else
		        xKeihi_KamokuCd = apstrDataTbl(11,xIdx)
		    End If
		    apstrSQL = apstrSQL & "( SELECT M_‰È–Ú.Œo”ï‹æ•ª "
		    If CInt(xKeihi_KamokuCd) <> 0 Then
			    '‰È–Úw’è—L‚è‚Ìê‡
			    apstrSQL = apstrSQL & "  FROM M_‰È–Ú "
			    apstrSQL = apstrSQL & " WHERE Šé‹ÆCD = " & aglngKigyoCd
			    apstrSQL = apstrSQL & "   AND ‰È–ÚCD = " & xKeihi_KamokuCd
		    Else
			    'HŞ‚Ì‰È–Ú‚ğæ“¾
			    apstrSQL = apstrSQL & "  FROM M_Šé‹ÆHŞ "
			    apstrSQL = apstrSQL & "  LEFT JOIN"
			    apstrSQL = apstrSQL & "       M_‘å•ª—Ş"
			    apstrSQL = apstrSQL & "    ON M_Šé‹ÆHŞ.Šé‹ÆCD   = M_‘å•ª—Ş.Šé‹ÆCD "
			    apstrSQL = apstrSQL & "   AND M_Šé‹ÆHŞ.‘å•ª—ŞCD = M_‘å•ª—Ş.‘å•ª—ŞCD "
			    apstrSQL = apstrSQL & "  LEFT JOIN"
			    apstrSQL = apstrSQL & "       M_‰È–Ú"
			    apstrSQL = apstrSQL & "    ON M_‘å•ª—Ş.Šé‹ÆCD = M_‰È–Ú.Šé‹ÆCD "
			    apstrSQL = apstrSQL & "   AND M_‘å•ª—Ş.‰È–ÚCD = M_‰È–Ú.‰È–ÚCD "
			    apstrSQL = apstrSQL & " WHERE M_Šé‹ÆHŞ.Šé‹ÆCD = " & aglngKigyoCd
			    apstrSQL = apstrSQL & "   AND M_Šé‹ÆHŞ.Šé‹ÆHŞCD = " & apstrDataTbl(0,xIdx)
		    End If
		    If xIdx_Keihi = 0 Then
		        apstrSQL = apstrSQL & " ) AS M_U‘ÖŒ³, "
		    Else
		        apstrSQL = apstrSQL & " ) AS M_U‘Öæ "
		    End If
		Next
		'SQLÀs
        select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
		case SQL_NG
			'ƒGƒ‰[
			Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "ySQLz" & apstrSQL, "Error", afstrLogName)
			rStat = "SQL_NG"
			exit function
		case SQL_DATA_NONE
			'ƒf[ƒ^‚È‚µ
			Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):SQL_DATA_NONE" & err.Description & "ySQLz" & apstrSQL, "Error", afstrLogName)
			rStat = "SQL_NG"
			exit function				
		end select
		'U‘ÖŒ³Œo”ï‹æ•ª
		xintMotoKeihiKubun = apstrTempDataTbl(0,0)
		'U‘ÖæŒo”ï‹æ•ª
		xintSakiKeihiKubun = apstrTempDataTbl(1,0)
		
		'U‘ÖŒ“x‚Ìİ’è
		call csGetGetudo(agstrFurikaebi,agstrKessanbi,agintGetsudoFlg,strFurikaeGetsudo)
		
		
		'****************************************************************
		' ŸŸŸ G_U‘ÖF “o˜^EXV ŸŸŸ
		'****************************************************************
		'U‘ÖID‚ª0‚Ìê‡AV‹Kƒf[ƒ^‚Æ‚È‚é
		lngWork = 0					'ƒŒƒR[ƒhŒ”
		MnyMaeFurikaeSuu = 0		'U‘Ö”—Ê
		MnyMaeFurikaeKingaku = 0	'U‘Ö‹àŠz
		If CLng(apstrDataTbl(8,xIdx)) <> 0 then
			'ŸU‘Öƒtƒ@ƒCƒ‹‘¶İƒ`ƒFƒbƒN
			apstrSQL = ""
			apstrSQL = apstrSQL & "SELECT COUNT(*),ISNULL(SUM(U‘Ö”—Ê),0),ISNULL(SUM(U‘Ö‹àŠz),0) "
			apstrSQL = apstrSQL & "  FROM G_U‘ÖF "
			apstrSQL = apstrSQL & " WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
			apstrSQL = apstrSQL & " AND Šé‹ÆHŞCD = '" & apstrDataTbl(0,xIdx) & "' "
			apstrSQL = apstrSQL & " AND U‘ÖŒ³“X•ÜCD = " & aglngMotoTenpoCd & " "
			apstrSQL = apstrSQL & " AND U‘ÖŒ³•”–åCD = " & aglngMotoBumonCd & " "
			apstrSQL = apstrSQL & " AND U‘Öæ“X•ÜCD = " & apstrDataTbl(1,xIdx) & " "
			apstrSQL = apstrSQL & " AND U‘Öæ•”–åCD = " & apstrDataTbl(2,xIdx) & " "
			apstrSQL = apstrSQL & " AND U‘Ö“ú = '" & agstrFurikaebi & "' "
			apstrSQL = apstrSQL & " AND ‰È–ÚCD = " & apstrDataTbl(11,xIdx) & " "
			apstrSQL = apstrSQL & " AND ID = " & apstrDataTbl(8,xIdx)
			apstrSQL = apstrSQL & " AND U‘Ö“`•[”Ô† = " & Clng(apstrDataTbl(21,xIdx))
			apstrSQL = apstrSQL & " AND s”Ô† = " & Clng(apstrDataTbl(22,xIdx))
			apstrSQL = apstrSQL & " AND }”Ô† = " & Clng(apstrDataTbl(23,xIdx))
			'SQLÀs
			select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
			case SQL_NG
				'ƒGƒ‰[
				Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "ySQLz" & apstrSQL, "Error", afstrLogName)
				rStat = "SQL_NG"
				exit function
			end select
			
			lngWork = apstrTempDataTbl(0,0)					'ƒŒƒR[ƒhŒ”
			MnyMaeFurikaeSuu = apstrTempDataTbl(1,0)		'U‘Ö”—Ê
			MnyMaeFurikaeKingaku = apstrTempDataTbl(2,0)	'U‘Ö‹àŠz
			
		end if

        Dim xParameterList

		'ŸU‘Öƒtƒ@ƒCƒ‹XV
		IF lngWork = 0 then		'U‘Öƒtƒ@ƒCƒ‹–¢‘¶İ
		    Set xParameterList = New ParameterList
			apstrSQL = ""

			'U‘Ö”—Ê‚ª0ˆÈŠO‚Ì
		    IF ccur(apstrDataTbl(3,xIdx)) <> 0 then
				apstrSQL = "INSERT INTO G_U‘ÖF(Šé‹ÆCD,U‘ÖŒ³“X•ÜCD,U‘ÖŒ³•”–åCD,U‘Öæ“X•ÜCD, "
				apstrSQL = apstrSQL & "U‘Öæ•”–åCD,U‘Ö“ú,”[•i“ú,U‘Ö‹æ•ª,Šé‹ÆHŞCD, "
				apstrSQL = apstrSQL & "Šm’è“ú,“`•[”­s‹æ•ª,”­’“ú,”­’”—Ê,U‘Ö”—Ê, "
				apstrSQL = apstrSQL & "U‘Ö‹àŠz,U‘Ö’P‰¿,Õ°»ŞID,XV“ú•t, "
				apstrSQL = apstrSQL & "‰È–ÚCD,ŠÇ—”Ô†,Ëß¯·İ¸Ş“ú "
				apstrSQL = apstrSQL & ",”z‘—ƒpƒ^[ƒ“CD, U‘Ö“`•[”Ô† "
				apstrSQL = apstrSQL & ", s”Ô†, }”Ô† "
				apstrSQL = apstrSQL & ")VALUES( "
				apstrSQL = apstrSQL & aglngKigyoCd & "," & aglngMotoTenpoCd & ", "
				apstrSQL = apstrSQL & aglngMotoBumonCd & "," & apstrDataTbl(1,xIdx) & ", "
				apstrSQL = apstrSQL & apstrDataTbl(2,xIdx) & ",'" & agstrFurikaebi & "', "
				apstrSQL = apstrSQL & "'" & apstrDataTbl(10,xIdx) & "'," & apstrDataTbl(12,xIdx) & ", "
				apstrSQL = apstrSQL & "'" & apstrDataTbl(0,xIdx) & "','" & agstrSysDate & "', "
				apstrSQL = apstrSQL & apstrDataTbl(13,xIdx) & ",'" & apstrDataTbl(6,xIdx) & "', "
				apstrSQL = apstrSQL & apstrDataTbl(14,xIdx) & "," & apstrDataTbl(3,xIdx) & ", "
				apstrSQL = apstrSQL & apstrDataTbl(5,xIdx) & "," & apstrDataTbl(4,xIdx) & ", "
				apstrSQL = apstrSQL & "'" & Session("LogonID") & "','" & agstrSysDate & "', "
				apstrSQL = apstrSQL & apstrDataTbl(11,xIdx) & ","
				if isnull(apstrDataTbl(9,xIdx)) OR apstrDataTbl(9,xIdx)="" then
					apstrSQL = apstrSQL & "0"
				else
					apstrSQL = apstrSQL & apstrDataTbl(9,xIdx)
				end if
				apstrSQL = apstrSQL & ",'" & apstrDataTbl(16,xIdx) & "'"
				apstrSQL = apstrSQL & "," & apstrDataTbl(18,xIdx)   '”z‘—ƒpƒ^[ƒ“CD
				apstrSQL = apstrSQL & "," & apstrDataTbl(21,xIdx)   'U‘Ö“`•[”Ô†
				apstrSQL = apstrSQL & "," & apstrDataTbl(22,xIdx)   's”Ô†
				apstrSQL = apstrSQL & "," & apstrDataTbl(23,xIdx)   '}”Ô†
				apstrSQL = apstrSQL & ") "
			END if
		ELSE					'U‘Öƒtƒ@ƒCƒ‹‘¶İ
		    Set xParameterList = New ParameterList
			apstrSQL = ""
			apstrSQL = "UPDATE G_U‘ÖF "
		    apstrSQL = apstrSQL & "SET U‘Ö”—Ê =" & apstrDataTbl(3,xIdx) & ", "
		    apstrSQL = apstrSQL & "U‘Ö‹àŠz =" & apstrDataTbl(5,xIdx) & ", "
		    apstrSQL = apstrSQL & "U‘Ö’P‰¿ =" & apstrDataTbl(4,xIdx) & ", "
			apstrSQL = apstrSQL & "”z‘—ƒpƒ^[ƒ“CD = " & apstrDataTbl(18,xIdx) & ", "
		    apstrSQL = apstrSQL & "Õ°»ŞID ='" & Session("LogonID") & "', "
		    apstrSQL = apstrSQL & "XV“ú•t ='" & agstrSysDate & "' "
		    apstrSQL = apstrSQL & " WHERE Šé‹ÆCD =" & aglngKigyoCd & " "
		    apstrSQL = apstrSQL & "AND Šé‹ÆHŞCD ='" & apstrDataTbl(0,xIdx) & "' "
		    apstrSQL = apstrSQL & "AND U‘ÖŒ³“X•ÜCD =" & aglngMotoTenpoCd & " "
		    apstrSQL = apstrSQL & "AND U‘ÖŒ³•”–åCD =" & aglngMotoBumonCd & " "
		    apstrSQL = apstrSQL & "AND U‘Öæ“X•ÜCD =" & apstrDataTbl(1,xIdx) & " "
		    apstrSQL = apstrSQL & "AND U‘Öæ•”–åCD =" & apstrDataTbl(2,xIdx) & " "
		    apstrSQL = apstrSQL & "AND ‰È–ÚCD =" & apstrDataTbl(11,xIdx) & " "
			if isnull(apstrDataTbl(9,xIdx)) OR apstrDataTbl(9,xIdx)="" then
				apstrSQL = apstrSQL & "AND ŠÇ—”Ô† = 0 "
			else
				apstrSQL = apstrSQL & " AND ŠÇ—”Ô† = " & apstrDataTbl(9,xIdx) & " "
			end if
			apstrSQL = apstrSQL & " AND ID = " & apstrDataTbl(8,xIdx)
		    apstrSQL = apstrSQL & " AND U‘Ö“`•[”Ô† = " & apstrDataTbl(21,xIdx)
			apstrSQL = apstrSQL & " AND s”Ô† = " & apstrDataTbl(22,xIdx)
			apstrSQL = apstrSQL & " AND }”Ô† = " & apstrDataTbl(23,xIdx)
			
		END if
		
		Dim xRecCnt
		
		
		'SQLÀs
        If apstrSQL <> "" Then
            If Not cfExecSql_Param(apstrSQL, xParameterList, xRecCnt, "UPDATE_G_FURIKAE(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode) Then
                Call csOutputSqlLogError_Param("Delete_ShokuzaiWork(ajax_execute_Furikae.asp):SQL_ERROR", apstrSQL, xParameterList)
	            rStat = "SQL_NG"
	            Set xParameterList = Nothing
	            Exit function
	        End If
        End If
        
        Set xParameterList = Nothing
		
		'Ÿ·•ªŒvZ
		MnyFurikaeSuu_Sa = cdbl(apstrDataTbl(3,xIdx)) - cdbl(MnyMaeFurikaeSuu)
		MnyFurikaeKingaku_Sa = cdbl(apstrDataTbl(5,xIdx)) - cdbl(MnyMaeFurikaeKingaku)
		
		'****************************************************************
		' ŸŸŸ G_İŒÉF “o˜^EXV iU‘Öæ“X•Üj ŸŸŸ
		'****************************************************************
		'ÅV’I‰µ“ú‚Ìæ“¾
		apstrSQL = "SELECT MAX(”NŒ“ú) FROM G_’I‰µF "
		apstrSQL = apstrSQL & "WHERE Šé‹ÆCD =" & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND “X•ÜCD =" & apstrDataTbl(1,xIdx) & " "
		apstrSQL = apstrSQL & "AND •”–åCD =" & apstrDataTbl(2,xIdx) & " "
		apstrSQL = apstrSQL & "AND Šé‹ÆHŞCD ='" & apstrDataTbl(0,xIdx) & "' "

		strSaishinTanaoroshibi = ""		'ˆê’U‰Šú‰»
		select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
		case SQL_DATA_NONE
		'ŒŸõƒf[ƒ^–³‚µ
			strSaishinTanaoroshibi = "1900/01/01"	'Šù’è’lƒZƒbƒg
		case SQL_NG
		'ƒGƒ‰[
            Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "ySQLz" & apstrSQL, "Error", afstrLogName)
            rStat = "SQL_NG"
            exit function
		end select

		'strSaishinTanaoroshibi‚ª‹ó”’‚Ìê‡Aƒf[ƒ^‚ª‘¶İ‚·‚é‚Ì‚Å’Šo’lƒZƒbƒg © MAX‚È‚Ì‚ÅNULL‚ª‚ ‚è‚¦‚é
		IF ISNULL(strSaishinTanaoroshibi) or strSaishinTanaoroshibi = "" then
			if isnull(apstrTempDataTbl(0,0)) OR apstrTempDataTbl(0,0)="" then	'NULL‘Îô
				strSaishinTanaoroshibi = "1900/01/01"	'Šù’è’lƒZƒbƒg
			else
				strSaishinTanaoroshibi = apstrTempDataTbl(0,0)
			end if
		end if

		'Ÿˆ—‘ÎÛŒÅV’I‰µ“ú‚Ìæ“¾
		call csGetGetudoDate(strFurikaeGetsudo,agstrKessanbi,agintGetsudoFlg, _ 
								strGetsudoHanni_From,strGetsudoHanni_To)

		apstrSQL = "SELECT MAX(”NŒ“ú) FROM G_’I‰µF "
		apstrSQL = apstrSQL & "WHERE Šé‹ÆCD =" & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND “X•ÜCD =" & apstrDataTbl(1,xIdx) & " "
		apstrSQL = apstrSQL & "AND •”–åCD =" & apstrDataTbl(2,xIdx) & " "
		apstrSQL = apstrSQL & "AND Šé‹ÆHŞCD ='" & apstrDataTbl(0,xIdx) & "' "
		apstrSQL = apstrSQL & "AND ”NŒ“ú BETWEEN '" & strGetsudoHanni_From & "' "
		apstrSQL = apstrSQL & "           AND '" & strGetsudoHanni_To & "' "

		strTaisyouTsuki_Saishin = ""	'ˆê’U‰Šú‰»
		select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
		case SQL_DATA_NONE
		'ŒŸõƒf[ƒ^–³‚µ
			strTaisyouTsuki_Saishin =  "1900/01/01"	'Šù’è’lƒZƒbƒg
		case SQL_NG
		'ƒGƒ‰[
            Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "ySQLz" & apstrSQL, "Error", afstrLogName)
            rStat = "SQL_NG"
            exit function
		end select

		'strTaisyouTsuki_Saishin‚ª‹ó”’‚Ìê‡Aƒf[ƒ^‚ª‘¶İ‚·‚é‚Ì‚Å’Šo’lƒZƒbƒg © MAX‚È‚Ì‚ÅNULL‚ª‚ ‚è‚¦‚é
		IF ISNULL(strTaisyouTsuki_Saishin) or strTaisyouTsuki_Saishin = "" then
			if isnull(apstrTempDataTbl(0,0)) OR apstrTempDataTbl(0,0)="" then	'NULL‘Îô
				strTaisyouTsuki_Saishin =  "1900/01/01"	'Šù’è’lƒZƒbƒg
			else
				strTaisyouTsuki_Saishin = apstrTempDataTbl(0,0)
			end if
		end if

		'ŸİŒÉƒtƒ@ƒCƒ‹‘¶İƒ`ƒFƒbƒN
		apstrSQL = "SELECT Šé‹ÆCD,”NŒ FROM G_İŒÉF "
		apstrSQL = apstrSQL & "WHERE Šé‹ÆCD =" & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND “X•ÜCD =" & apstrDataTbl(1,xIdx) & " "
		apstrSQL = apstrSQL & "AND •”–åCD =" & apstrDataTbl(2,xIdx) & " "
		apstrSQL = apstrSQL & "AND Šé‹ÆHŞCD ='" & apstrDataTbl(0,xIdx) & "' "

		lngWork = "Z"
		strNengetsu = "Z"
		select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
		case SQL_DATA_NONE
		'ŒŸõƒf[ƒ^–³‚µ
			'‰Šú‰»
			lngWork = ""
			strNengetsu = ""
		case SQL_NG
		'ƒGƒ‰[
            Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "ySQLz" & apstrSQL, "Error", afstrLogName)
            rStat = "SQL_NG"
            exit function
		end select

		'lngWork‚ªƒ_ƒ~[’l‚Ìê‡Aƒf[ƒ^‚ª‘¶İ‚·‚é‚Ì‚Å’Šo’lƒZƒbƒg
		IF lngWork = "Z" then
			lngWork = apstrTempDataTbl(0,0)
			strNengetsu = apstrTempDataTbl(1,0)	
		end if

		'ŸŒ‹æ•ª‚Ìİ’è
		IF ISNULL(strNengetsu) or strNengetsu = "" then
		    strNengetsu = strDefaultNengetsu
		end if

		'XV‰Â”\”NŒ‚©
		IF (strFurikaeGetsudo <> strNengetsu) AND _ 
		     (strFurikaeGetsudo <> left(DATEADD("m",1,strNengetsu & "/01"),7)) then
		    apstrErrDescription = strNengetsu
            agstrErrMsg = Left(apstrErrDescription,4) & "”N"
            agstrErrMsg = agstrErrMsg & Right(apstrErrDescription,2) & "Œ“x"
			if strFurikaeGetsudo<strNengetsu then
	            rStat = "SHIMEBI_ERROR"
			else
	            rStat = "UPDATE_DATE_NG"
			end if
		    exit function
		END if

		IF strFurikaeGetsudo <= strNengetsu then
		    intTsukiKbn = 0   '“–Œ
		ELSE
		    intTsukiKbn = 1   '—‚Œ
		end if
		
		IF ISNULL(lngWork) or lngWork = "" then
			'šššš G_İŒÉF XV šššš

            '---------------------------------------
            '@İŒÉXV—p‚Ì’P‰¿‚ğæ“¾
            '---------------------------------------
            Dim xObjArgument
            '‹¤’ÊSQLŠÖ”—pƒIƒuƒWƒFƒNƒg¶¬
            Set xObjArgument = New Argument_TenpoShiyoShokuzai

            xObjArgument.Select_KigyoItem = True
            xObjArgument.Select_ShiiresakiItem = True

            apstrSQL = " SELECT "
	        apstrSQL = apstrSQL & cfGetSqlJissekiTanka(xTouSyoniti,1,1) & " AS “–Œ‰“ú,"          ''“–Œ––ÅId“ü’P‰¿
			apstrSQL = apstrSQL & cfGetSqlJissekiTanka(agstrFurikaebi,1,1) & " AS U‘Ö“ú "
            
            'M_İŒÉºİÄÛ°Ù.U‘Ö‹@”\–{•”’P‰¿•\¦§ŒäÌ×¸Ş = 0(§Œä–³‚µ)‚Ìê‡
            if xFurikaeSeigyoFlag = 0 then
			    apstrSQL = apstrSQL & "  FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument)
			else
                xObjArgument.Select_BaikaItem = True
			    apstrSQL = apstrSQL & "  FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(aglngKigyoCd,aglngMotoTenpoCd,xObjArgument)
            end if
            
            apstrSQL = apstrSQL & " ) AS SYOKUZAI "
			apstrSQL = apstrSQL & "  LEFT JOIN"
			apstrSQL = apstrSQL & "       (SELECT TOP 1 CASE WHEN ”NŒ='" & strFurikaeGetsudo & "' THEN “–Œ–––{•”ÅId“ü’P‰¿ ELSE —‚Œ–––{•”ÅId“ü’P‰¿ END as –{•”’P‰¿"
			apstrSQL = apstrSQL & "             , CASE WHEN ”NŒ='" & strFurikaeGetsudo & "' THEN “–Œ––ÅId“ü’P‰¿ ELSE —‚Œ––ÅId“ü’P‰¿ END as “X•Ü’P‰¿"
			apstrSQL = apstrSQL & "             , Šé‹ÆCD,“X•ÜCD,•”–åCD,Šé‹ÆHŞCD"
			apstrSQL = apstrSQL & "          FROM G_İŒÉF "
			apstrSQL = apstrSQL & "         WHERE Šé‹ÆCD = " & aglngKigyoCd
			apstrSQL = apstrSQL & "           AND “X•ÜCD = " & apstrDataTbl(1,xIdx)
			apstrSQL = apstrSQL & "           AND •”–åCD <> " & apstrDataTbl(2,xIdx) 
			apstrSQL = apstrSQL & "           AND Šé‹ÆHŞCD = '" & apstrDataTbl(0,xIdx) & "'"
			apstrSQL = apstrSQL & "  ) WK "
			apstrSQL = apstrSQL & "    ON SYOKUZAI.Šé‹ÆCD =  WK.Šé‹ÆCD "
			apstrSQL = apstrSQL & "   AND SYOKUZAI.“X•ÜCD =  WK.“X•ÜCD "
			apstrSQL = apstrSQL & "   AND SYOKUZAI.Šé‹ÆHŞCD =  WK.Šé‹ÆHŞCD "
			apstrSQL = apstrSQL & "  WHERE SYOKUZAI.Šé‹ÆCD = " &  aglngKigyoCd
			apstrSQL = apstrSQL &    " AND SYOKUZAI.“X•ÜCD = " & aglngMotoTenpoCd
			apstrSQL = apstrSQL &    " AND SYOKUZAI.Šé‹ÆHŞCD = '" & apstrDataTbl(0,xIdx) & "'"
			apstrSQL = apstrSQL &  "   AND SYOKUZAI.ŠJn“ú <= '" & agstrFurikaebi & "'"
			apstrSQL = apstrSQL &  "   AND SYOKUZAI.I—¹“ú > '" & agstrFurikaebi & "'"

		    select case cfMkArraySearchData(apstrSQL,xTankaCnt,xstrTankaDataTbl,false)
		    case SQL_SUCCESS
			    xTouSyoniti_Tanka = xstrTankaDataTbl(0,0)
			    xFurikaebi_Tanka = xstrTankaDataTbl(1,0)
		    case SQL_DATA_NONE
		    'ŒŸõƒf[ƒ^–³‚µ
			    '‰Šú‰»
			    xTouSyoniti_Tanka = "0"
			    xFurikaebi_Tanka = "0"
		    case SQL_NG
		    'ƒGƒ‰[
                Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "ySQLz" & apstrSQL, "Error", afstrLogName)
                rStat = "SQL_NG"
                exit function
		    end select
			
		    Set xParameterList = New ParameterList
			apstrSQL = ""
			'U‘Ö”—Ê‚ª0ˆÈŠO‚Ì
		    IF ccur(apstrDataTbl(3,xIdx)) <> 0 then
				apstrSQL = "INSERT INTO G_İŒÉF(Šé‹ÆCD,“X•ÜCD,•”–åCD,Šé‹ÆHŞCD,”NŒ, "
				apstrSQL = apstrSQL & "Œ»İŒÉ”,Œ»İŒÉ‹àŠz,Œ»ˆÚ“®•½‹Ï’P‰¿,“–Œ–{•”ˆÚ“®“üŒÉ”, "
				apstrSQL = apstrSQL & "“–Œ–{•”ˆÚ“®“üŒÉ‹àŠz,“–ŒˆÚ“®“üŒÉ”,“–ŒˆÚ“®“üŒÉ‹àŠz, "
				apstrSQL = apstrSQL & "“–ŒˆÚ“®oŒÉ”,“–ŒˆÚ“®oŒÉ‹àŠz, "
				apstrSQL = apstrSQL & "—‚Œ–{•”ˆÚ“®“üŒÉ”, "
				apstrSQL = apstrSQL & "—‚Œ–{•”ˆÚ“®“üŒÉ‹àŠz,—‚ŒˆÚ“®“üŒÉ”,—‚ŒˆÚ“®“üŒÉ‹àŠz, "
				apstrSQL = apstrSQL & "—‚ŒˆÚ“®oŒÉ”,—‚ŒˆÚ“®oŒÉ‹àŠz, "
				if agstrKonSimeYMD < apstrDataTbl(19,xIdx) then     ''¡‰ñ’÷“ú < U‘Ö“ú
			        apstrSQL = apstrSQL & "    “–Œ––ÅId“ü’P‰¿,"
			        apstrSQL = apstrSQL & "    “–Œ–––{•”ÅId“ü’P‰¿,"
			        apstrSQL = apstrSQL & "    —‚Œ––ÅId“ü“ú,"
			        apstrSQL = apstrSQL & "    —‚Œ––ÅId“ü’P‰¿,"
			        apstrSQL = apstrSQL & "    —‚Œ–––{•”ÅId“ü’P‰¿,"
			    else
			        apstrSQL = apstrSQL & "    “–Œ––ÅId“ü“ú,"
			        apstrSQL = apstrSQL & "    “–Œ––ÅId“ü’P‰¿,"
			        apstrSQL = apstrSQL & "    “–Œ–––{•”ÅId“ü’P‰¿,"
			        apstrSQL = apstrSQL & "    —‚Œ––ÅId“ü“ú,"
			        apstrSQL = apstrSQL & "    —‚Œ––ÅId“ü’P‰¿,"
			        apstrSQL = apstrSQL & "    —‚Œ–––{•”ÅId“ü’P‰¿,"
			    end if
				apstrSQL = apstrSQL & "Õ°»ŞID,XV“ú•t "
				apstrSQL = apstrSQL & ") SELECT  "
				apstrSQL = apstrSQL & aglngKigyoCd & "," & apstrDataTbl(1,xIdx) & ","
				apstrSQL = apstrSQL & apstrDataTbl(2,xIdx) & ",'" & apstrDataTbl(0,xIdx) & "',"
				apstrSQL = apstrSQL & "'" & strNengetsu & "',"
				
				if cint(agintKKZKKubun) = 0 then                ''Œo”ï‰È–ÚŒvã‹æ•ª
                    if cint(xintSakiKeihiKubun) <> 1 then       ''U‘ÖæŒo”ï‹æ•ª
                        apstrSQL = apstrSQL & apstrDataTbl(3,xIdx) & ","          'Œ»İŒÉ”
			            apstrSQL = apstrSQL & apstrDataTbl(5,xIdx) & ","          'Œ»İŒÉ‹àŠz
			            apstrSQL = apstrSQL & apstrDataTbl(4,xIdx) & ","          'Œ»ˆÚ“®•½‹Ï’P‰¿
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 0 "  ''“–Œ–{•”ˆÚ“®“üŒÉ”
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 0 "  ''“–Œ–{•”ˆÚ“®“üŒÉ‹àŠz
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 0 "  ''“–ŒˆÚ“®“üŒÉ”
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 0 "  ''“–ŒˆÚ“®“üŒÉ‹àŠz
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "  ''“–ŒˆÚ“®oŒÉ”
				        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(3,xIdx) & ") "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "  ''“–ŒˆÚ“®oŒÉ‹àŠz
				        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(5,xIdx) & ") "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn& "= 1 "   ''—‚Œ–{•”ˆÚ“®“üŒÉ”
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn& "= 1 "   ''—‚Œ–{•”ˆÚ“®“üŒÉ‹àŠz
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn& "= 1 "   ''—‚ŒˆÚ“®“üŒÉ”
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn& "= 1 "   ''—‚ŒˆÚ“®“üŒÉ‹àŠz
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn& "= 1 "   ''—‚ŒˆÚ“®oŒÉ”
				        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(3,xIdx) & ") "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn& "= 1 "   ''—‚ŒˆÚ“®oŒÉ‹àŠz
				        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(5,xIdx) & ") "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        
		            else
		                apstrSQL = apstrSQL & "0,"          'Œ»İŒÉ”
			            apstrSQL = apstrSQL & "0,"          'Œ»İŒÉ‹àŠz
			            apstrSQL = apstrSQL & "0,"          '
				        apstrSQL = apstrSQL & "0,"          '
				        apstrSQL = apstrSQL & "0,"          '
				        apstrSQL = apstrSQL & "0,"          '
				        apstrSQL = apstrSQL & "0,"          '
				        apstrSQL = apstrSQL & "0,"          '
				        apstrSQL = apstrSQL & "0,"          '
				        apstrSQL = apstrSQL & "0,"          '(10)
				        apstrSQL = apstrSQL & "0,"          '(11)
				        apstrSQL = apstrSQL & "0,"          '
				        apstrSQL = apstrSQL & "0,"          '
				        apstrSQL = apstrSQL & "0,"          '
				        apstrSQL = apstrSQL & "0,"          '
                    end if
                else
                    apstrSQL = apstrSQL & apstrDataTbl(3,xIdx) & ","          'Œ»İŒÉ”
			        apstrSQL = apstrSQL & apstrDataTbl(5,xIdx) & ","          'Œ»İŒÉ‹àŠz
			        apstrSQL = apstrSQL & apstrDataTbl(4,xIdx) & ","
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 0 "
			        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 0 "
			        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 0 "
			        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 0 "
			        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "
			        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(3,xIdx) & ") "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "
			        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(5,xIdx) & ") "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "

			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn& "= 1 "
			        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn& "= 1 "
			        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn& "= 1 "
			        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn& "= 1 "
			        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn& "= 1 "
			        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(3,xIdx) & ") "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn& "= 1 "
			        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(5,xIdx) & ") "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "

                end if

				
				' Rev 13.11.01 “–Œ––E—‚Œ––ÅId“ü“ú‚ğ’Ç‰Á by minenaga ---START
				if agstrKonSimeYMD < apstrDataTbl(19,xIdx) then     ''¡‰ñ’÷“ú < U‘Ö“ú
			        apstrSQL = apstrSQL & xTouSyoniti_Tanka & ","          ''“–Œ––ÅId“ü’P‰¿
			        apstrSQL = apstrSQL & xTouSyoniti_Tanka & ","          ''“–Œ–––{•”ÅId“ü’P‰¿
			        apstrSQL = apstrSQL & "'" & apstrDataTbl(19,xIdx) & "',"  ''—‚Œ––ÅId“ü“ú
			        apstrSQL = apstrSQL & apstrDataTbl(4,xIdx) & ","          ''—‚Œ––ÅId“ü’P‰¿
			        apstrSQL = apstrSQL & apstrDataTbl(7,xIdx) & ","          ''—‚Œ–––{•”ÅId“ü’P‰¿
			    else
			        apstrSQL = apstrSQL & "'" & apstrDataTbl(19,xIdx) & "',"  ''“–Œ––ÅId“ü“ú
			        apstrSQL = apstrSQL & apstrDataTbl(4,xIdx) & ","          ''“–Œ––ÅId“ü’P‰¿
			        apstrSQL = apstrSQL & apstrDataTbl(7,xIdx) & ","          ''“–Œ–––{•”ÅId“ü’P‰¿
			        apstrSQL = apstrSQL & "'" & apstrDataTbl(19,xIdx) & "',"  ''—‚Œ––ÅId“ü“ú
			        apstrSQL = apstrSQL & apstrDataTbl(4,xIdx) & ","          ''—‚Œ––ÅId“ü’P‰¿
			        apstrSQL = apstrSQL & apstrDataTbl(7,xIdx) & ","          ''—‚Œ–––{•”ÅId“ü’P‰¿
			    end if
				' Rev 13.11.01 “–Œ––E—‚Œ––ÅId“ü“ú‚ğ’Ç‰Á by minenaga ---END
				apstrSQL = apstrSQL & "'" & Session("LogonID") & "','" & agstrSysDate & "' "

				'SQLÀs
                If Not cfExecSql_Param(apstrSQL, xParameterList, xRecCnt, "Delete_ShokuzaiWork(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode) Then
                    Call csOutputSqlLogError_Param("Delete_ShokuzaiWork(ajax_execute_Furikae.asp):SQL_ERROR", apstrSQL, xParameterList)
	                rStat = "SQL_NG"
	                Set xParameterList = Nothing
	                Exit function
                End If
                
                Set xParameterList = Nothing
				
				
		    END if
		ELSE
			'šššš G_İŒÉF XV šššš
			
			'-------------------------------------------------------
			' œ›œ ÅId“ü“úA’P‰¿XV œ›œ
			'-------------------------------------------------------
			Set xParameterList = New ParameterList
			apstrSQL = ""
			apstrSQL = apstrSQL & "UPDATE G_İŒÉF "
			apstrSQL = apstrSQL & "   SET —‚Œ––ÅId“ü“ú       = case when (—‚Œ––ÅId“ü“ú <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(—‚Œ––ÅId“ü“ú,'0') = '0') then '" & apstrDataTbl(19,xIdx) & "' else —‚Œ––ÅId“ü“ú end"
			apstrSQL = apstrSQL & "     , —‚Œ–––{•”ÅId“ü’P‰¿ = case when (—‚Œ––ÅId“ü“ú <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(—‚Œ––ÅId“ü“ú,'0') = '0') then '" & apstrDataTbl(4,xIdx)  & "' else —‚Œ–––{•”ÅId“ü’P‰¿ end"
			apstrSQL = apstrSQL & "     , —‚Œ––ÅId“ü’P‰¿     = case when (—‚Œ––ÅId“ü“ú <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(—‚Œ––ÅId“ü“ú,'0') = '0') then '" & apstrDataTbl(4,xIdx)  & "' else —‚Œ––ÅId“ü’P‰¿ end"
            If agstrKonSimeYMD >= apstrDataTbl(19,xIdx) then     ''¡‰ñ’÷“ú >= U‘Ö“ú
                apstrSQL = apstrSQL & "     , “–Œ––ÅId“ü“ú       = case when (“–Œ––ÅId“ü“ú <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(“–Œ––ÅId“ü“ú,'0') = '0') then '" & apstrDataTbl(19,xIdx) & "' else “–Œ––ÅId“ü“ú end"
                apstrSQL = apstrSQL & "     , “–Œ–––{•”ÅId“ü’P‰¿ = case when (“–Œ––ÅId“ü“ú <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(“–Œ––ÅId“ü“ú,'0') = '0') then  " & apstrDataTbl(4,xIdx)  & "  else “–Œ–––{•”ÅId“ü’P‰¿ end"
                apstrSQL = apstrSQL & "     , “–Œ––ÅId“ü’P‰¿     = case when (“–Œ––ÅId“ü“ú <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(“–Œ––ÅId“ü“ú,'0') = '0') then '" & apstrDataTbl(4,xIdx)  & "' else “–Œ––ÅId“ü’P‰¿ end"
            End If
		    apstrSQL = apstrSQL & "     , Õ°»ŞID   = '" & Session("LogonID") & "'"
		    apstrSQL = apstrSQL & "     , XV“ú•t = '" & agstrSysDate & "'"
		    apstrSQL = apstrSQL & " WHERE Šé‹ÆCD = " & aglngKigyoCd
		    apstrSQL = apstrSQL & "   AND “X•ÜCD = " & apstrDataTbl(1,xIdx)
            if cint(agintTKKubun2) = 0 then
                apstrSQL = apstrSQL & "   AND •”–åCD = " & apstrDataTbl(2,xIdx)
            end if
		    apstrSQL = apstrSQL & "   AND Šé‹ÆHŞCD = '" & apstrDataTbl(0,xIdx) & "'"
		    'œ›œ SQLÀs œ›œ
			If Not cfExecSql_Param(apstrSQL, xParameterList, xRecCnt, "Delete_ShokuzaiWork(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode) Then
				Call csOutputSqlLogError_Param("Delete_ShokuzaiWork(ajax_execute_Furikae.asp):SQL_ERROR", apstrSQL, xParameterList)
				rStat = "SQL_NG"
				Set xParameterList = Nothing
				Exit function
			End If
			
		    '-------------------------------------------------------
			' œ›œ İŒÉ”E‹àŠzXV œ›œ
			'-------------------------------------------------------
			'‰È–ÚŒvã‹æ•ª=0 AND Œo”ï‹æ•ª=1ˆÈŠO‚Ì‚Æ‚«XV‚·‚é
			If (CInt(agintKKZKKubun) <> 0) Or (CInt(xintSakiKeihiKubun) <> 1) Then
				Set xParameterList = New ParameterList
				apstrSQL = ""
				apstrSQL = apstrSQL & "UPDATE G_İŒÉF"
				apstrSQL = apstrSQL & "   SET Œ»İŒÉ”   = CASE WHEN '" & agstrFurikaebi & "'>'" & strSaishinTanaoroshibi & "' THEN Œ»İŒÉ”   + " & MnyFurikaeSuu_Sa     & " ELSE Œ»İŒÉ” END"
				apstrSQL = apstrSQL & "     , Œ»İŒÉ‹àŠz = CASE WHEN '" & agstrFurikaebi & "'>'" & strSaishinTanaoroshibi & "' THEN Œ»İŒÉ‹àŠz + " & MnyFurikaeKingaku_Sa & " ELSE Œ»İŒÉ‹àŠz END"
				apstrSQL = apstrSQL & "     , “–Œ’I‰µoŒÉ”   = CASE WHEN '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "' AND " & intTsukiKbn & "= 0 THEN “–Œ’I‰µoŒÉ”   + " & MnyFurikaeSuu_Sa     & " ELSE “–Œ’I‰µoŒÉ” END"
				apstrSQL = apstrSQL & "     , “–Œ’I‰µoŒÉ‹àŠz = CASE WHEN '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "' AND " & intTsukiKbn & "= 0  THEN “–Œ’I‰µoŒÉ‹àŠz + " & MnyFurikaeKingaku_Sa & " ELSE “–Œ’I‰µoŒÉ‹àŠz END"
				apstrSQL = apstrSQL & "     , —‚Œ’I‰µoŒÉ”   = CASE WHEN (" & intTsukiKbn & "= 0 AND '" & strTaisyouTsuki_Saishin & "'<'" & agstrFurikaebi & "' AND '" & agstrFurikaebi & "'<='" & strSaishinTanaoroshibi & "') OR (" & intTsukiKbn & "= 1 AND '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "') THEN —‚Œ’I‰µoŒÉ”   + " & MnyFurikaeSuu_Sa     & " ELSE —‚Œ’I‰µoŒÉ” END"
				apstrSQL = apstrSQL & "     , —‚Œ’I‰µoŒÉ‹àŠz = CASE WHEN (" & intTsukiKbn & "= 0 AND '" & strTaisyouTsuki_Saishin & "'<'" & agstrFurikaebi & "' AND '" & agstrFurikaebi & "'<='" & strSaishinTanaoroshibi & "') OR (" & intTsukiKbn & "= 1 AND '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "') THEN —‚Œ’I‰µoŒÉ‹àŠz + " & MnyFurikaeKingaku_Sa & " ELSE —‚Œ’I‰µoŒÉ‹àŠz END"
				apstrSQL = apstrSQL & "     , “–Œ–{•”ˆÚ“®“üŒÉ”   = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 0 THEN “–Œ–{•”ˆÚ“®“üŒÉ”   +  " & MnyFurikaeSuu_Sa     & "  ELSE “–Œ–{•”ˆÚ“®“üŒÉ” END"
				apstrSQL = apstrSQL & "     , “–Œ–{•”ˆÚ“®“üŒÉ‹àŠz = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 0 THEN “–Œ–{•”ˆÚ“®“üŒÉ‹àŠz +  " & MnyFurikaeKingaku_Sa & "  ELSE “–Œ–{•”ˆÚ“®“üŒÉ‹àŠz END"
				apstrSQL = apstrSQL & "     , —‚Œ–{•”ˆÚ“®“üŒÉ”   = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 1 THEN —‚Œ–{•”ˆÚ“®“üŒÉ”   +  " & MnyFurikaeSuu_Sa     & "  ELSE —‚Œ–{•”ˆÚ“®“üŒÉ” END"
				apstrSQL = apstrSQL & "     , —‚Œ–{•”ˆÚ“®“üŒÉ‹àŠz = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 1 THEN —‚Œ–{•”ˆÚ“®“üŒÉ‹àŠz +  " & MnyFurikaeKingaku_Sa & "  ELSE —‚Œ–{•”ˆÚ“®“üŒÉ‹àŠz END"
				apstrSQL = apstrSQL & "     , “–ŒˆÚ“®“üŒÉ”       = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 0 THEN “–ŒˆÚ“®“üŒÉ”       +  " & MnyFurikaeSuu_Sa     & "  ELSE “–ŒˆÚ“®“üŒÉ” END"
				apstrSQL = apstrSQL & "     , “–ŒˆÚ“®“üŒÉ‹àŠz     = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 0 THEN “–ŒˆÚ“®“üŒÉ‹àŠz     +  " & MnyFurikaeKingaku_Sa & "  ELSE “–ŒˆÚ“®“üŒÉ‹àŠz END"
				apstrSQL = apstrSQL & "     , “–ŒˆÚ“®oŒÉ”       = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 THEN “–ŒˆÚ“®oŒÉ”       - (" & MnyFurikaeSuu_Sa     & ") ELSE “–ŒˆÚ“®oŒÉ” END"
				apstrSQL = apstrSQL & "     , “–ŒˆÚ“®oŒÉ‹àŠz     = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 THEN “–ŒˆÚ“®oŒÉ‹àŠz     - (" & MnyFurikaeKingaku_Sa & ") ELSE “–ŒˆÚ“®oŒÉ‹àŠz END"
				apstrSQL = apstrSQL & "     , —‚ŒˆÚ“®“üŒÉ”       = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 1 THEN —‚ŒˆÚ“®“üŒÉ”       +  " & MnyFurikaeSuu_Sa     & "  ELSE —‚ŒˆÚ“®“üŒÉ” END"
				apstrSQL = apstrSQL & "     , —‚ŒˆÚ“®“üŒÉ‹àŠz     = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 1 THEN —‚ŒˆÚ“®“üŒÉ‹àŠz     +  " & MnyFurikaeKingaku_Sa & "  ELSE —‚ŒˆÚ“®“üŒÉ‹àŠz END"
				apstrSQL = apstrSQL & "     , —‚ŒˆÚ“®oŒÉ”       = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 1 THEN —‚ŒˆÚ“®oŒÉ”       - (" & MnyFurikaeSuu_Sa     & ") ELSE —‚ŒˆÚ“®oŒÉ” END"
				apstrSQL = apstrSQL & "     , —‚ŒˆÚ“®oŒÉ‹àŠz     = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 1 THEN —‚ŒˆÚ“®oŒÉ‹àŠz     - (" & MnyFurikaeKingaku_Sa & ") ELSE —‚ŒˆÚ“®oŒÉ‹àŠz END"
				apstrSQL = apstrSQL & " WHERE Šé‹ÆCD = " & aglngKigyoCd
				apstrSQL = apstrSQL & "   AND “X•ÜCD = " & apstrDataTbl(1,xIdx)
				apstrSQL = apstrSQL & "   AND •”–åCD = " & apstrDataTbl(2,xIdx)
				apstrSQL = apstrSQL & "   AND Šé‹ÆHŞCD = '" & apstrDataTbl(0,xIdx) & "'"
				'œ›œ SQLÀs œ›œ
				If Not cfExecSql_Param(apstrSQL, xParameterList, xRecCnt, "Delete_ShokuzaiWork(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode) Then
					Call csOutputSqlLogError_Param("Delete_ShokuzaiWork(ajax_execute_Furikae.asp):SQL_ERROR", apstrSQL, xParameterList)
					rStat = "SQL_NG"
					Set xParameterList = Nothing
					Exit function
				End If
				
				Set xParameterList = Nothing
			End If
		END If
		
		
		if cint(agintTKKubun2) <> 0 then        '’P‰¿ŒvZ‹æ•ª2 <> 0‚Ì‚Æ‚«
		
		    For xlngforCount = 0 To 1 step 1    '“–Œ/—‚Œ
		        Set xParameterList = New ParameterList
		        apstrSQL = "UPDATE G_İŒÉF SET "
		        if xlngforCount = 0 then
		            apstrSQL = apstrSQL & " —‚Œ––ÅId“ü“ú = case when (—‚Œ––ÅId“ü“ú <= TMP_Šù‘¶_İŒÉ.d“ü“ú OR ISNULL(—‚Œ––ÅId“ü“ú,'0') = '0') then TMP_Šù‘¶_İŒÉ.d“ü“ú else —‚Œ––ÅId“ü“ú end"
                    apstrSQL = apstrSQL & " ,—‚Œ–––{•”ÅId“ü’P‰¿ = case when (—‚Œ––ÅId“ü“ú <= TMP_Šù‘¶_İŒÉ.d“ü“ú OR ISNULL(—‚Œ––ÅId“ü“ú,'0') = '0') then TMP_Šù‘¶_İŒÉ.’P‰¿ else —‚Œ–––{•”ÅId“ü’P‰¿ end"
                    apstrSQL = apstrSQL & " ,—‚Œ––ÅId“ü’P‰¿ = case when (—‚Œ––ÅId“ü“ú <= TMP_Šù‘¶_İŒÉ.d“ü“ú OR ISNULL(—‚Œ––ÅId“ü“ú,'0') = '0') then TMP_Šù‘¶_İŒÉ.’P‰¿ else —‚Œ––ÅId“ü’P‰¿ end"
		        else
		            apstrSQL = apstrSQL & " “–Œ––ÅId“ü“ú = TMP_Šù‘¶_İŒÉ.d“ü“ú"
                    apstrSQL = apstrSQL & " ,“–Œ–––{•”ÅId“ü’P‰¿ = TMP_Šù‘¶_İŒÉ.’P‰¿"
                    apstrSQL = apstrSQL & " ,“–Œ––ÅId“ü’P‰¿ = TMP_Šù‘¶_İŒÉ.’P‰¿"
                end if
                
                apstrSQL = apstrSQL & " FROM G_İŒÉF "
                apstrSQL = apstrSQL & " INNER JOIN ("
                
                apstrSQL = apstrSQL & " SELECT G_İŒÉF.Šé‹ÆCD,"
                apstrSQL = apstrSQL & "      G_İŒÉF.“X•ÜCD,"
                apstrSQL = apstrSQL & "      G_İŒÉF.Šé‹ÆHŞCD, "
                apstrSQL = apstrSQL & "      TMP_İŒÉ.d“ü“ú,"
                if xlngforCount = 0 then
                    apstrSQL = apstrSQL & "      MAX(G_İŒÉF.—‚Œ––ÅId“ü’P‰¿) ’P‰¿"
                else
                    apstrSQL = apstrSQL & "      MAX(G_İŒÉF.“–Œ––ÅId“ü’P‰¿) ’P‰¿"
                end if
                apstrSQL = apstrSQL & "      FROM G_İŒÉF"
                apstrSQL = apstrSQL & " INNER JOIN "
                apstrSQL = apstrSQL & " (SELECT Šé‹ÆCD,"
                apstrSQL = apstrSQL & "      “X•ÜCD,"
                apstrSQL = apstrSQL & "      Šé‹ÆHŞCD, "
                if xlngforCount = 0 then
                    apstrSQL = apstrSQL & "      MAX(—‚Œ––ÅId“ü“ú) AS d“ü“ú"
                else
                    apstrSQL = apstrSQL & "      MAX(“–Œ––ÅId“ü“ú) AS d“ü“ú"
                end if
                apstrSQL = apstrSQL & "      FROM G_İŒÉF"
                apstrSQL = apstrSQL & " WHERE Šé‹ÆCD = " & aglngKigyoCd
                apstrSQL = apstrSQL & " AND “X•ÜCD = " & apstrDataTbl(1,xIdx)
                apstrSQL = apstrSQL & " AND Šé‹ÆHŞCD = '" & apstrDataTbl(0,xIdx) & "'"
                if xlngforCount = 0 then
                    apstrSQL = apstrSQL & " AND —‚Œ––ÅId“ü“ú BETWEEN '" & agstrJikaiYM & "/01' AND '" & agstrJikaiSimeYMD & "'"
                else
                    apstrSQL = apstrSQL & " AND “–Œ––ÅId“ü“ú BETWEEN '" & agstrKonYM & "/01' AND '" & agstrKonSimeYMD & "'"
                end if
                apstrSQL = apstrSQL & " GROUP BY Šé‹ÆCD,Šé‹ÆHŞCD,“X•ÜCD) TMP_İŒÉ"
                apstrSQL = apstrSQL & " ON TMP_İŒÉ.Šé‹ÆCD = G_İŒÉF.Šé‹ÆCD"
                apstrSQL = apstrSQL & " AND TMP_İŒÉ.“X•ÜCD = G_İŒÉF.“X•ÜCD"
                apstrSQL = apstrSQL & " AND TMP_İŒÉ.Šé‹ÆHŞCD = G_İŒÉF.Šé‹ÆHŞCD"
                if xlngforCount = 0 then
                    apstrSQL = apstrSQL & " AND TMP_İŒÉ.d“ü“ú = G_İŒÉF.—‚Œ––ÅId“ü“ú"
                else
                    apstrSQL = apstrSQL & " AND TMP_İŒÉ.d“ü“ú = G_İŒÉF.“–Œ––ÅId“ü“ú"
                end if
                apstrSQL = apstrSQL & " GROUP BY G_İŒÉF.Šé‹ÆCD,G_İŒÉF.“X•ÜCD,G_İŒÉF.Šé‹ÆHŞCD,TMP_İŒÉ.d“ü“ú"
                apstrSQL = apstrSQL & " ) TMP_Šù‘¶_İŒÉ"
                apstrSQL = apstrSQL & " ON G_İŒÉF.Šé‹ÆCD = TMP_Šù‘¶_İŒÉ.Šé‹ÆCD "
                apstrSQL = apstrSQL & " AND G_İŒÉF.“X•ÜCD = TMP_Šù‘¶_İŒÉ.“X•ÜCD "
                apstrSQL = apstrSQL & " AND G_İŒÉF.Šé‹ÆHŞCD = TMP_Šù‘¶_İŒÉ.Šé‹ÆHŞCD "
                'apstrSQL = apstrSQL & " AND G_İŒÉF.•”–åCD = " & objRS(4)
             
                'SQLÀs
                If Not cfExecSql_Param(apstrSQL, xParameterList, xRecCnt, "afUpdate(meisai.asp)", afstrLogName, afblnConst_DebugMode) Then
                    Call csOutputSqlLogError_Param("afUpdate(meisai.asp)):SQL_ERROR", apstrSQL, xParameterList)
	                rStat = "SQL_NG"
	                Set xParameterList = Nothing
	                Exit function
                End If
        
                Set xParameterList = Nothing
	            
	        Next
	        
	    end if
		
		
'íœƒR[ƒh•œ‹A‚±‚±‚©‚ç

    	'****************************************************************
		' ŸŸŸ G_İŒÉF “o˜^EXV iU‘ÖŒ³“X•Üj ŸŸŸ
		'****************************************************************
		'ÅV’I‰µ“ú‚Ìæ“¾
		apstrSQL = "SELECT MAX(”NŒ“ú) FROM G_’I‰µF "
		apstrSQL = apstrSQL & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND “X•ÜCD = " & aglngMotoTenpoCd & " "
		apstrSQL = apstrSQL & "AND •”–åCD = " & aglngMotoBumonCd & " "
		apstrSQL = apstrSQL & "AND Šé‹ÆHŞCD = '" & apstrDataTbl(0,xIdx) & "' "

		strSaishinTanaoroshibi = ""
		select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
		case SQL_DATA_NONE
		'ŒŸõƒf[ƒ^–³‚µ
			strSaishinTanaoroshibi = "1900/01/01"	'Šù’è’lƒZƒbƒg
		case SQL_NG
		'ƒGƒ‰[
            Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "ySQLz" & apstrSQL, "Error", afstrLogName)
            rStat = "SQL_NG"
            exit function
		end select

		'strSaishinTanaoroshibi‚ª‹ó”’‚Ìê‡Aƒf[ƒ^‚ª‘¶İ‚·‚é‚Ì‚Å’Šo’lƒZƒbƒg © MAX‚È‚Ì‚ÅNULL‚ª‚ ‚è‚¦‚é
		IF ISNULL(strSaishinTanaoroshibi) or strSaishinTanaoroshibi = "" then
			if isnull(apstrTempDataTbl(0,0)) OR apstrTempDataTbl(0,0)="" then	'NULL‘Îô
				strSaishinTanaoroshibi = "1900/01/01"	'Šù’è’lƒZƒbƒg
			else
				strSaishinTanaoroshibi = apstrTempDataTbl(0,0)
			end if
		end if

		'Ÿˆ—‘ÎÛŒÅV’I‰µ“ú‚Ìæ“¾
		call csGetGetudoDate(strFurikaeGetsudo,agstrKessanbi,agintGetsudoFlg, _ 
								strGetsudoHanni_From,strGetsudoHanni_To)

		apstrSQL = "SELECT MAX(”NŒ“ú) FROM G_’I‰µF "
		apstrSQL = apstrSQL & "WHERE Šé‹ÆCD =" & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND “X•ÜCD =" & aglngMotoTenpoCd & " "
		apstrSQL = apstrSQL & "AND •”–åCD =" & aglngMotoBumonCd & " "
		apstrSQL = apstrSQL & "AND Šé‹ÆHŞCD ='" & apstrDataTbl(0,xIdx) & "' "
		apstrSQL = apstrSQL & "AND ”NŒ“ú BETWEEN '" & strGetsudoHanni_From & "' "
		apstrSQL = apstrSQL & "           AND '" & strGetsudoHanni_To & "' "

		strTaisyouTsuki_Saishin = ""	'ˆê’U‰Šú‰»
		select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
		case SQL_DATA_NONE
		'ŒŸõƒf[ƒ^–³‚µ
			strTaisyouTsuki_Saishin =  "1900/01/01"	'Šù’è’lƒZƒbƒg
		case SQL_NG
		'ƒGƒ‰[
            Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "ySQLz" & apstrSQL, "Error", afstrLogName)
            rStat = "SQL_NG"
            exit function
		end select

		'strTaisyouTsuki_Saishin‚ª‹ó”’‚Ìê‡Aƒf[ƒ^‚ª‘¶İ‚·‚é‚Ì‚Å’Šo’lƒZƒbƒg © MAX‚È‚Ì‚ÅNULL‚ª‚ ‚è‚¦‚é
		IF ISNULL(strTaisyouTsuki_Saishin) or strTaisyouTsuki_Saishin = "" then
			if isnull(apstrTempDataTbl(0,0)) OR apstrTempDataTbl(0,0)="" then	'NULL‘Îô
				strTaisyouTsuki_Saishin =  "1900/01/01"	'Šù’è’lƒZƒbƒg
			else
				strTaisyouTsuki_Saishin = apstrTempDataTbl(0,0)	
			end if
		end if

		'ŸİŒÉƒtƒ@ƒCƒ‹‘¶İƒ`ƒFƒbƒN
		apstrSQL = "SELECT Šé‹ÆCD,”NŒ FROM G_İŒÉF "
		apstrSQL = apstrSQL & "WHERE Šé‹ÆCD =" & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND “X•ÜCD =" & aglngMotoTenpoCd & " "
		apstrSQL = apstrSQL & "AND •”–åCD =" & aglngMotoBumonCd & " "
		apstrSQL = apstrSQL & "AND Šé‹ÆHŞCD ='" & apstrDataTbl(0,xIdx) & "' "

		lngWork = "Z"
		strNengetsu = "Z"
		select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
		case SQL_DATA_NONE
		'ŒŸõƒf[ƒ^–³‚µ
			'‰Šú‰»
			lngWork = ""
			strNengetsu = ""
		case SQL_NG
		'ƒGƒ‰[
			'objConn.RollbackTrans		'Û°ÙÊŞ¯¸
            Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "ySQLz" & apstrSQL, "Error", afstrLogName)
            'call asErrorHTML(99)
            rStat = "SQL_NG"
            exit function
		end select

		'lngWork‚ªƒ_ƒ~[’l‚Ìê‡Aƒf[ƒ^‚ª‘¶İ‚·‚é‚Ì‚Å’Šo’lƒZƒbƒg
		IF lngWork = "Z" then
			lngWork = apstrTempDataTbl(0,0)
			strNengetsu = apstrTempDataTbl(1,0)	
		end if

 		'ŸŒ‹æ•ª‚Ìİ’è
		IF ISNULL(strNengetsu) or strNengetsu = "" then
		    strNengetsu = strDefaultNengetsu
		end if

		'XV‰Â”\”NŒ‚©
		IF (strFurikaeGetsudo <> strNengetsu) AND _ 
		     (strFurikaeGetsudo <> left(DATEADD("m",1,strNengetsu & "/01"),7)) then
		    apstrErrDescription = strNengetsu
            agstrErrMsg = Left(apstrErrDescription,4) & "”N"
            agstrErrMsg = agstrErrMsg & Right(apstrErrDescription,2) & "Œ“x"
			if strFurikaeGetsudo<strNengetsu then
	            rStat = "SHIMEBI_ERROR"
			else
	            rStat = "UPDATE_DATE_NG"
			end if
		    exit function
		END if

		IF strFurikaeGetsudo <= strNengetsu then
		    intTsukiKbn = 0   '“–Œ
		ELSE
		    intTsukiKbn = 1   '—‚Œ
		end if
		
		
		IF ISNULL(lngWork) or lngWork = "" then
			'šššš G_İŒÉF “o˜^ šššš
            '---------------------------------------
            '@İŒÉXV—p‚Ì’P‰¿‚ğæ“¾
            '---------------------------------------
            Dim xObjArgument2
            '‹¤’ÊSQLŠÖ”—pƒIƒuƒWƒFƒNƒg¶¬
            Set xObjArgument2 = New Argument_TenpoShiyoShokuzai

            xObjArgument2.Select_KigyoItem = True
            xObjArgument2.Select_ShiiresakiItem = True
            xObjArgument2.Select_BaikaItem = True
            
            apstrSQL = " SELECT "
	        apstrSQL = apstrSQL & cfGetSqlJissekiTanka(xTouSyoniti,1,1) & " AS “–Œ‰“ú,"          ''“–Œ––ÅId“ü’P‰¿
			apstrSQL = apstrSQL & cfGetSqlJissekiTanka(agstrFurikaebi,1,1) & " AS U‘Ö“ú "

            'M_İŒÉºİÄÛ°Ù.U‘Ö‹@”\–{•”’P‰¿•\¦§ŒäÌ×¸Ş = 0(§Œä–³‚µ)‚Ìê‡
            if xFurikaeSeigyoFlag = 0 then
			    apstrSQL = apstrSQL & "  FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument2)
			else
                xObjArgument2.Select_BaikaItem = True
			    apstrSQL = apstrSQL & "  FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(aglngKigyoCd,aglngMotoTenpoCd,xObjArgument2)
            end if

			apstrSQL = apstrSQL & " ) AS SYOKUZAI "
			apstrSQL = apstrSQL & "  LEFT JOIN"
			apstrSQL = apstrSQL & "       (SELECT TOP 1 CASE WHEN ”NŒ='" & strFurikaeGetsudo & "' THEN “–Œ–––{•”ÅId“ü’P‰¿ ELSE —‚Œ–––{•”ÅId“ü’P‰¿ END as –{•”’P‰¿"
			apstrSQL = apstrSQL & "             , CASE WHEN ”NŒ='" & strFurikaeGetsudo & "' THEN “–Œ––ÅId“ü’P‰¿ ELSE —‚Œ––ÅId“ü’P‰¿ END as “X•Ü’P‰¿"
			apstrSQL = apstrSQL & "             , Šé‹ÆCD,“X•ÜCD,•”–åCD,Šé‹ÆHŞCD"
			apstrSQL = apstrSQL & "          FROM G_İŒÉF "
			apstrSQL = apstrSQL & "         WHERE Šé‹ÆCD = " & aglngKigyoCd
			apstrSQL = apstrSQL & "           AND “X•ÜCD = " & aglngMotoTenpoCd
			apstrSQL = apstrSQL & "           AND •”–åCD <> " & aglngMotoBumonCd 
			apstrSQL = apstrSQL & "           AND Šé‹ÆHŞCD = '" & apstrDataTbl(0,xIdx) & "'"
			apstrSQL = apstrSQL & "  ) WK "
			apstrSQL = apstrSQL & "    ON SYOKUZAI.Šé‹ÆCD =  WK.Šé‹ÆCD "
			apstrSQL = apstrSQL & "   AND SYOKUZAI.“X•ÜCD =  WK.“X•ÜCD "
			apstrSQL = apstrSQL & "   AND SYOKUZAI.Šé‹ÆHŞCD =  WK.Šé‹ÆHŞCD "
			apstrSQL = apstrSQL & "  WHERE SYOKUZAI.Šé‹ÆCD = " &  aglngKigyoCd
			apstrSQL = apstrSQL &    " AND SYOKUZAI.“X•ÜCD = " & aglngMotoTenpoCd
			apstrSQL = apstrSQL &    " AND SYOKUZAI.Šé‹ÆHŞCD = '" & apstrDataTbl(0,xIdx) & "'"
			apstrSQL = apstrSQL &  "   AND SYOKUZAI.ŠJn“ú <= '" & agstrFurikaebi & "'"
			apstrSQL = apstrSQL &  "   AND SYOKUZAI.I—¹“ú > '" & agstrFurikaebi & "'"

		    select case cfMkArraySearchData(apstrSQL,xTankaCnt,xstrTankaDataTbl,false)
		    case SQL_SUCCESS
			    xTouSyoniti_Tanka = xstrTankaDataTbl(0,0)
			    xFurikaebi_Tanka = xstrTankaDataTbl(1,0)
		    case SQL_DATA_NONE
		    'ŒŸõƒf[ƒ^–³‚µ
			    '‰Šú‰»
			    xTouSyoniti_Tanka = "0"
			    xFurikaebi_Tanka = "0"
		    case SQL_NG
		    'ƒGƒ‰[
                Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "ySQLz" & apstrSQL, "Error", afstrLogName)
                rStat = "SQL_NG"
                exit function
		    end select
			
		    Set xParameterList = New ParameterList
			apstrSQL = ""
			'U‘Ö”—Ê‚ª0ˆÈŠO‚Ì
		    IF ccur(apstrDataTbl(3,xIdx)) <> 0  then
				apstrSQL = "INSERT INTO G_İŒÉF(Šé‹ÆCD,“X•ÜCD,•”–åCD,Šé‹ÆHŞCD,”NŒ, "
				apstrSQL = apstrSQL & "Œ»İŒÉ”,Œ»İŒÉ‹àŠz,Œ»ˆÚ“®•½‹Ï’P‰¿,“–Œ–{•”ˆÚ“®“üŒÉ”, "
				apstrSQL = apstrSQL & "“–Œ–{•”ˆÚ“®“üŒÉ‹àŠz,“–ŒˆÚ“®oŒÉ”,“–ŒˆÚ“®oŒÉ‹àŠz, "
				apstrSQL = apstrSQL & "—‚Œ–{•”ˆÚ“®“üŒÉ”,—‚Œ–{•”ˆÚ“®“üŒÉ‹àŠz, "
				apstrSQL = apstrSQL & "—‚ŒˆÚ“®oŒÉ”,—‚ŒˆÚ“®oŒÉ‹àŠz,"
				apstrSQL = apstrSQL & "“–Œ––ÅId“ü’P‰¿,“–Œ–––{•”ÅId“ü’P‰¿,—‚Œ––ÅId“ü’P‰¿,—‚Œ–––{•”ÅId“ü’P‰¿,"
				
				
				apstrSQL = apstrSQL & "Õ°»ŞID,XV“ú•t "
				apstrSQL = apstrSQL & ") SELECT "
				apstrSQL = apstrSQL & aglngKigyoCd & "," & aglngMotoTenpoCd & ","
				apstrSQL = apstrSQL & aglngMotoBumonCd & ",'" & apstrDataTbl(0,xIdx) & "',"
				apstrSQL = apstrSQL & "'" & strNengetsu & "',"
				
				if cint(agintKKZKKubun) = 0 then                ''Œo”ï‰È–ÚŒvã‹æ•ª
                    if cint(xintMotoKeihiKubun) <> 1 then       ''U‘ÖŒ³Œo”ï‹æ•ª
                        apstrSQL = apstrSQL & "-(" & apstrDataTbl(3,xIdx) & "),"          'Œ»İŒÉ”
				        apstrSQL = apstrSQL & "-(" & apstrDataTbl(5,xIdx) & "),"          'Œ»İŒÉ‹àŠz
				        apstrSQL = apstrSQL & apstrDataTbl(4,xIdx) & ","
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "
				        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(3,xIdx) & ") "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "
				        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(5,xIdx) & ") "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 0 "
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 0 "
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 1 "
				        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(3,xIdx) & ") "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 1 "
				        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(5,xIdx) & ") "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 1 "
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 1 "
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
		            else
		                apstrSQL = apstrSQL & "0,"          'Œ»İŒÉ”
			            apstrSQL = apstrSQL & "0,"          'Œ»İŒÉ‹àŠz
			            apstrSQL = apstrSQL & "0,"
				        apstrSQL = apstrSQL & "0,"
				        apstrSQL = apstrSQL & "0,"
				        apstrSQL = apstrSQL & "0,"
				        apstrSQL = apstrSQL & "0,"
				        apstrSQL = apstrSQL & "0,"
				        apstrSQL = apstrSQL & "0,"
				        apstrSQL = apstrSQL & "0,"
				        apstrSQL = apstrSQL & "0,"
                    end if
                else
                    apstrSQL = apstrSQL & "-(" & apstrDataTbl(3,xIdx) & "),"          'Œ»İŒÉ”
				    apstrSQL = apstrSQL & "-(" & apstrDataTbl(5,xIdx) & "),"          'Œ»İŒÉ‹àŠz
				    apstrSQL = apstrSQL & apstrDataTbl(4,xIdx) & ","
				    apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "
				    apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(3,xIdx) & ") "
				    apstrSQL = apstrSQL & "     ELSE 0 END, "
				    apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "
				    apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(5,xIdx) & ") "
				    apstrSQL = apstrSQL & "     ELSE 0 END, "
				    apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 0 "
				    apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				    apstrSQL = apstrSQL & "     ELSE 0 END, "
				    apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 0 "
				    apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				    apstrSQL = apstrSQL & "     ELSE 0 END, "
				    apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 1 "
				    apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(3,xIdx) & ") "
				    apstrSQL = apstrSQL & "     ELSE 0 END, "
				    apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 1 "
				    apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(5,xIdx) & ") "
				    apstrSQL = apstrSQL & "     ELSE 0 END, "
				    apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 1 "
				    apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				    apstrSQL = apstrSQL & "     ELSE 0 END, "
				    apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 1 "
				    apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				    apstrSQL = apstrSQL & "     ELSE 0 END, "
                end if

				
				'apstrSQL = apstrSQL & apstrDataTbl(7,xIdx) & ","
				if agstrKonSimeYMD < apstrDataTbl(19,xIdx) then     ''¡‰ñ’÷“ú < U‘Ö“ú
					apstrSQL = apstrSQL & xTouSyoniti_Tanka & ","
					apstrSQL = apstrSQL & xTouSyoniti_Tanka & ","
					apstrSQL = apstrSQL & xFurikaebi_Tanka & ","
					apstrSQL = apstrSQL & xFurikaebi_Tanka & ","
				else
					apstrSQL = apstrSQL & xTouSyoniti_Tanka & ","
					apstrSQL = apstrSQL & xTouSyoniti_Tanka & ","
					apstrSQL = apstrSQL & xTouSyoniti_Tanka & ","
					apstrSQL = apstrSQL & xTouSyoniti_Tanka & ","
				end if
				apstrSQL = apstrSQL & "'" & Session("LogonID") & "','" & agstrSysDate & "' "
				
				'Às
		        if apstrSQL <> "" then objConn.EXECUTE apstrSQL
		        'ƒGƒ‰[
		        if err<>0 then
                    Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "ySQLz" & apstrSQL, "Error", afstrLogName)
                    rStat = "SQL_NG"
                    exit function
		        end if
				
		    END if
		ELSE
			'šššš G_İŒÉF XV šššš
			'-------------------------------------------------------
			' œ›œ ÅId“ü“úA’P‰¿XV œ›œ
			'-------------------------------------------------------
			apstrSQL = ""
			apstrSQL = apstrSQL & "UPDATE G_İŒÉF "
			apstrSQL = apstrSQL & "   SET —‚Œ––ÅId“ü“ú       = case when (—‚Œ––ÅId“ü“ú <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(—‚Œ––ÅId“ü“ú,'0') = '0') then '" & apstrDataTbl(19,xIdx) & "' else —‚Œ––ÅId“ü“ú end"
			apstrSQL = apstrSQL & "     , —‚Œ–––{•”ÅId“ü’P‰¿ = case when (—‚Œ––ÅId“ü“ú <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(—‚Œ––ÅId“ü“ú,'0') = '0') then '" & apstrDataTbl(4,xIdx)  & "' else —‚Œ–––{•”ÅId“ü’P‰¿ end"
			apstrSQL = apstrSQL & "     , —‚Œ––ÅId“ü’P‰¿     = case when (—‚Œ––ÅId“ü“ú <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(—‚Œ––ÅId“ü“ú,'0') = '0') then '" & apstrDataTbl(4,xIdx)  & "' else —‚Œ––ÅId“ü’P‰¿ end"
			if agstrKonSimeYMD >= apstrDataTbl(19,xIdx) then     ''¡‰ñ’÷“ú >= U‘Ö“ú
				apstrSQL = apstrSQL & "     , “–Œ––ÅId“ü“ú       = case when (“–Œ––ÅId“ü“ú <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(“–Œ––ÅId“ü“ú,'0') = '0') then '" & apstrDataTbl(19,xIdx) & "' else “–Œ––ÅId“ü“ú end"
				apstrSQL = apstrSQL & "     , “–Œ–––{•”ÅId“ü’P‰¿ = case when (“–Œ––ÅId“ü“ú <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(“–Œ––ÅId“ü“ú,'0') = '0') then  " & apstrDataTbl(4,xIdx)  & "  else “–Œ–––{•”ÅId“ü’P‰¿ end"
				apstrSQL = apstrSQL & "     , “–Œ––ÅId“ü’P‰¿     = case when (“–Œ––ÅId“ü“ú <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(“–Œ––ÅId“ü“ú,'0') = '0') then '" & apstrDataTbl(4,xIdx)  & "' else “–Œ––ÅId“ü’P‰¿ end"
			end if
			apstrSQL = apstrSQL & "     , Õ°»ŞID = '" & Session("LogonID") & "'"
			apstrSQL = apstrSQL & "     , XV“ú•t = '" & agstrSysDate & "'"
			apstrSQL = apstrSQL & " WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
			apstrSQL = apstrSQL & "   AND “X•ÜCD = " & aglngMotoTenpoCd & " "
		    '’P‰¿ŒvZ‹æ•ª2=0‚Ì‚Æ‚«•”–åCD‚àğŒ‚ÉŠÜ‚ß‚é
            if cint(agintTKKubun2) = 0 then
                apstrSQL = apstrSQL & "AND •”–åCD = " & aglngMotoBumonCd & " "
            end if
		    apstrSQL = apstrSQL & "AND Šé‹ÆHŞCD = '" & apstrDataTbl(0,xIdx) & "' "
		    'œ›œ SQLÀs œ›œ
	        if apstrSQL <> "" then objConn.EXECUTE apstrSQL
	        'ƒGƒ‰[
	        if err<>0 then
                Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "ySQLz" & apstrSQL, "Error", afstrLogName)
                rStat = "SQL_NG"
                exit function
	        end if
            
            '-------------------------------------------------------
			' œ›œ İŒÉ”E‹àŠzXV œ›œ
			'-------------------------------------------------------
			'‰È–ÚŒvã‹æ•ª=0 AND U‘ÖŒ³Œo”ï‹æ•ª=1ˆÈŠO‚Ì‚Æ‚«XV‚·‚é
			If (CInt(agintKKZKKubun) <> 0) Or (CInt(xintMotoKeihiKubun) <> 1) Then
				apstrSQL = ""
				apstrSQL = apstrSQL & "UPDATE G_İŒÉF "
				apstrSQL = apstrSQL & "   SET Œ»İŒÉ”   = CASE WHEN '" & agstrFurikaebi & "'>'" & strSaishinTanaoroshibi & "' THEN Œ»İŒÉ”   - (" & MnyFurikaeSuu_Sa     & ") ELSE Œ»İŒÉ” END"
				apstrSQL = apstrSQL & "     , Œ»İŒÉ‹àŠz = CASE WHEN '" & agstrFurikaebi & "'>'" & strSaishinTanaoroshibi & "' THEN Œ»İŒÉ‹àŠz - (" & MnyFurikaeKingaku_Sa & ") ELSE Œ»İŒÉ‹àŠz END"
				apstrSQL = apstrSQL & "     , “–Œ–{•”ˆÚ“®“üŒÉ”   = CASE WHEN " & apstrDataTbl(15,xIdx) & "=  2 AND " & intTsukiKbn & "= 0 THEN “–Œ–{•”ˆÚ“®“üŒÉ”   - (" & MnyFurikaeSuu_Sa     & ") ELSE “–Œ–{•”ˆÚ“®“üŒÉ” END"
				apstrSQL = apstrSQL & "     , “–Œ–{•”ˆÚ“®“üŒÉ‹àŠz = CASE WHEN " & apstrDataTbl(15,xIdx) & "=  2 AND " & intTsukiKbn & "= 0 THEN “–Œ–{•”ˆÚ“®“üŒÉ‹àŠz - (" & MnyFurikaeKingaku_Sa & ") ELSE “–Œ–{•”ˆÚ“®“üŒÉ‹àŠz END"
				apstrSQL = apstrSQL & "     , —‚Œ–{•”ˆÚ“®“üŒÉ”   = CASE WHEN " & apstrDataTbl(15,xIdx) & "=  2 AND " & intTsukiKbn & "= 1 THEN —‚Œ–{•”ˆÚ“®“üŒÉ”   - (" & MnyFurikaeSuu_Sa     & ") ELSE —‚Œ–{•”ˆÚ“®“üŒÉ” END"
				apstrSQL = apstrSQL & "     , —‚Œ–{•”ˆÚ“®“üŒÉ‹àŠz = CASE WHEN " & apstrDataTbl(15,xIdx) & "=  2 AND " & intTsukiKbn & "= 1 THEN —‚Œ–{•”ˆÚ“®“üŒÉ‹àŠz - (" & MnyFurikaeKingaku_Sa & ") ELSE —‚Œ–{•”ˆÚ“®“üŒÉ‹àŠz END"
				apstrSQL = apstrSQL & "     , “–ŒˆÚ“®oŒÉ”       = CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 0 THEN “–ŒˆÚ“®oŒÉ”       +  " & MnyFurikaeSuu_Sa     & "  ELSE “–ŒˆÚ“®oŒÉ” END"
				apstrSQL = apstrSQL & "     , “–ŒˆÚ“®oŒÉ‹àŠz     = CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 0 THEN “–ŒˆÚ“®oŒÉ‹àŠz     +  " & MnyFurikaeKingaku_Sa & "  ELSE “–ŒˆÚ“®oŒÉ‹àŠz END"
				apstrSQL = apstrSQL & "     , —‚ŒˆÚ“®oŒÉ”       = CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 1 THEN —‚ŒˆÚ“®oŒÉ”       +  " & MnyFurikaeSuu_Sa     & "  ELSE —‚ŒˆÚ“®oŒÉ” END"
				apstrSQL = apstrSQL & "     , —‚ŒˆÚ“®oŒÉ‹àŠz     = CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 1 THEN —‚ŒˆÚ“®oŒÉ‹àŠz     +  " & MnyFurikaeKingaku_Sa & "  ELSE —‚ŒˆÚ“®oŒÉ‹àŠz END"
				apstrSQL = apstrSQL & "     , “–Œ’I‰µoŒÉ”   = CASE WHEN '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "' AND " & intTsukiKbn & "= 0 THEN “–Œ’I‰µoŒÉ”   - (" & MnyFurikaeSuu_Sa     & ") ELSE “–Œ’I‰µoŒÉ” END"
				apstrSQL = apstrSQL & "     , “–Œ’I‰µoŒÉ‹àŠz = CASE WHEN '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "' AND " & intTsukiKbn & "= 0 THEN “–Œ’I‰µoŒÉ‹àŠz - (" & MnyFurikaeKingaku_Sa & ") ELSE “–Œ’I‰µoŒÉ‹àŠz END"
				apstrSQL = apstrSQL & "     , —‚Œ’I‰µoŒÉ”   = CASE WHEN (" & intTsukiKbn & "= 0 AND '" & strTaisyouTsuki_Saishin & "'<'" & agstrFurikaebi & "' AND '" & agstrFurikaebi & "'<='" & strSaishinTanaoroshibi & "') OR (" & intTsukiKbn & "= 1 AND '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "') THEN —‚Œ’I‰µoŒÉ”   - (" & MnyFurikaeSuu_Sa     & ") ELSE —‚Œ’I‰µoŒÉ” END"
				apstrSQL = apstrSQL & "     , —‚Œ’I‰µoŒÉ‹àŠz = CASE WHEN (" & intTsukiKbn & "= 0 AND '" & strTaisyouTsuki_Saishin & "'<'" & agstrFurikaebi & "' AND '" & agstrFurikaebi & "'<='" & strSaishinTanaoroshibi & "') OR (" & intTsukiKbn & "= 1 AND '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "') THEN —‚Œ’I‰µoŒÉ‹àŠz - (" & MnyFurikaeKingaku_Sa & ") ELSE —‚Œ’I‰µoŒÉ‹àŠz END"
				apstrSQL = apstrSQL & " WHERE Šé‹ÆCD = " & aglngKigyoCd
				apstrSQL = apstrSQL & "   AND “X•ÜCD = " & aglngMotoTenpoCd
				apstrSQL = apstrSQL & "   AND •”–åCD = " & aglngMotoBumonCd
				apstrSQL = apstrSQL & "   AND Šé‹ÆHŞCD = '" & apstrDataTbl(0,xIdx) & "'"
				'œ›œ SQLÀs œ›œ
				objConn.EXECUTE apstrSQL
				'ƒGƒ‰[
				if err<>0 then
					Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "ySQLz" & apstrSQL, "Error", afstrLogName)
					rStat = "SQL_NG"
					exit function
				end if
				
			End If
		END if

'íœƒR[ƒh•œ‹A‚±‚±‚Ü‚Å		
		
		
		'-------------------------------------------------------
		' ŸŸ G_“ü‰×—\’èF XV ŸŸ
		'-------------------------------------------------------
		apstrSQL = "UPDATE G_“ü‰×—\’èF "
		apstrSQL = apstrSQL & "SET U‘ÖID = G_U‘ÖF.ID, "
		apstrSQL = apstrSQL & "U‘ÖŠm’èÌ×¸Ş = 1, "
		apstrSQL = apstrSQL & "U‘ÖŠm’è“ú = G_U‘ÖF.Šm’è“ú, "
		apstrSQL = apstrSQL & "o‰×”—Ê =" & apstrDataTbl(3,xIdx) & ", "
		apstrSQL = apstrSQL & "o‰×‹àŠz =" & apstrDataTbl(5,xIdx) & ", "
		apstrSQL = apstrSQL & "Õ°»ŞID = '" & Session("LogonID") & "', "
		apstrSQL = apstrSQL & "XV“ú•t = '" & agstrSysDate & "' "
		apstrSQL = apstrSQL & "FROM G_“ü‰×—\’èF INNER JOIN G_U‘ÖF "
		apstrSQL = apstrSQL & "ON G_“ü‰×—\’èF.Šé‹ÆCD = G_U‘ÖF.Šé‹ÆCD "
		apstrSQL = apstrSQL & "AND G_“ü‰×—\’èF.“X•ÜCD = G_U‘ÖF.U‘Öæ“X•ÜCD "
		apstrSQL = apstrSQL & "AND G_“ü‰×—\’èF.•”–åCD = G_U‘ÖF.U‘Öæ•”–åCD "
		apstrSQL = apstrSQL & "AND G_“ü‰×—\’èF.‰È–ÚCD = G_U‘ÖF.‰È–ÚCD "
		apstrSQL = apstrSQL & "AND G_“ü‰×—\’èF.”[•i“ú = G_U‘ÖF.”[•i“ú "
		apstrSQL = apstrSQL & "AND G_“ü‰×—\’èF.Šé‹ÆHŞCD = G_U‘ÖF.Šé‹ÆHŞCD "
		apstrSQL = apstrSQL & "WHERE G_“ü‰×—\’èF.Šé‹ÆCD = " & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND G_“ü‰×—\’èF.“X•ÜCD = " & apstrDataTbl(1,xIdx) & " "
		apstrSQL = apstrSQL & "AND G_“ü‰×—\’èF.•”–åCD = " & apstrDataTbl(2,xIdx) & " "
		apstrSQL = apstrSQL & "AND G_“ü‰×—\’èF.‰È–ÚCD = " & apstrDataTbl(11,xIdx) & " "
		apstrSQL = apstrSQL & "AND G_“ü‰×—\’èF.”[•i“ú = '" & apstrDataTbl(10,xIdx) & "' "
		apstrSQL = apstrSQL & "AND G_“ü‰×—\’èF.”­’“ú = '" & apstrDataTbl(6,xIdx) & "' "
		apstrSQL = apstrSQL & "AND G_“ü‰×—\’èF.Šé‹ÆHŞCD = '" & apstrDataTbl(0,xIdx) & "' "
		apstrSQL = apstrSQL & "AND G_“ü‰×—\’èF.ID = '" & apstrDataTbl(17,xIdx) & "' "
		apstrSQL = apstrSQL & "AND G_“ü‰×—\’èF.”z‘—ƒpƒ^[ƒ“CD = " & apstrDataTbl(18,xIdx) & " "
		'Às
		objConn.EXECUTE apstrSQL
		'ƒGƒ‰[
		if err<>0 then
            Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "ySQLz" & apstrSQL, "Error", afstrLogName)
            rStat = "SQL_NG"
            exit function
		end if
		
		
		IF cfJidouSeisanFurikae(aglngKigyoCd,aglngMotoTenpoCd,aglngMotoBumonCd,     _
						        apstrDataTbl(1,xIdx),apstrDataTbl(2,xIdx),apstrDataTbl(19,xIdx),	    _
						        apstrDataTbl(11,xIdx),apstrDataTbl(9,xIdx),apstrDataTbl(0,xIdx),	_
						        apstrDataTbl(3,xIdx),afintKessanDay,afintGatsudoFlg,      _
						        strNengetsu,apstrDataTbl(21,xIdx),apstrDataTbl(22,xIdx),apstrDataTbl(23,xIdx),afblnConst_DebugMode	) = False Then
						        
		    rStat = "ERROR"
            Exit Function
		End IF
		
	Next

    afUpdate = True

end function

Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  ŠÖ”–¼      : Function afGetKessanDayGatsudoFlg
'*  ‹@”\ŠT—v    : ŒˆZ“ú‚ÆŒ“xÌ×¸Ş‚ğæ“¾
'*  ˆø”        : ByRef rintKessanDay  : ŒˆZ“ú(OUT)
'*              : ByRef rintGatsudoFlg : Œ“xÌ×¸Ş(OUT)
'*  –ß‚è’l      : True:³íAFalse:ˆÙí
'*  ”õl        :
'*  XV—š—ğ    : Rev 13.10.4 V‹Kì¬ by ¬”ö
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	

	
	afGetKessanDayGatsudoFlg = False
	
	Set xParameterList = New ParameterList
	'SQL•¶
	xSql = "SELECT"
	xSql = xSql & " [M_Šé‹Æ].[ŒˆZ“ú]"
	xSql = xSql & ",[M_Šé‹Æ].[Œ“xÌ×¸Ş]"
	xSql = xSql & " FROM [M_Šé‹Æ]"
	xSql = xSql & " WHERE [M_Šé‹Æ].[Šé‹ÆCD] = ?"
	Call xParameterList.AddNumeric(aflngLogonKigyoCd, 8, 0)			'Šé‹ÆCD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(ajax_execute_Furikae.asp):SQL_DATA_NONE", xSql, xParameterList)
	Case Else
	'SQL_SUCCESS
		rintKessanDay     = CInt(xTempTbl(0,0))
		rintGatsudoFlg    = CInt(xTempTbl(1,0))
		afGetKessanDayGatsudoFlg = True
	End Select
	Set xParameterList = Nothing
	
End Function

%>