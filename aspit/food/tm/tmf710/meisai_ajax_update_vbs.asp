<!-- meisai_ajax_update_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : meisai_ajax_update_vbs.asp
'*  機能概要    : 画面内共通関数
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************

function afUpdWkData()
'************************************************************************
'*	ファイル名	: Sub afUpdWkData
'*	版数		: 001
'*	機能概要	: ワーク更新
'*	備考		:
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xIdx
Dim xMeisaiCnt
Dim xBackShiiresaki

	afUpdWkData = False

	on error resume next
	
	xMeisaiCnt = ubound(aparrShiiresakiCD)
	xBackShiiresaki = ""
		
	if xMeisaiCnt = -1 then
		if request("lngShiiresakiCDCsv") <> "" then
		
			Set xParameterList = New ParameterList
			
			if cint(request("intShiiresakiKaijoCsv")) = 1 then
				xSql = ""
				xSql = xSql & "UPDATE WTM_発注先営業所選択 "
				xSql = xSql & "SET "
				xSql = xSql & " 変更フラグ = 1"
				xSql = xSql & ",選択フラグ = 0"
				xSql = xSql & " "
				xSql = xSql & " WHERE SESSIONID = ?"
				Call xParameterList.AddVarchar(apstrSessionId, 20)				'ｾｯｼｮﾝID
				xSql = xSql & "   AND 作成日時 = ?"
				Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)		'作成日時
				xSql = xSql & "   AND 発注先仕入先CD = ?"
				Call xParameterList.AddNumeric(aparrShiiresakiCD(xIdx), 8, 0)	'発注先仕入先
				
				'SQL実行
				If xSql <> "" Then
					If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdWkData(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
						Set xParameterList = Nothing
			        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
						Exit Function
					End If
				End If
				
				Set xParameterList = Nothing
			end if
			
			if cint(request("intHachusakiSentakuCsv")) = 1 then
			
				Set xParameterList = New ParameterList
				
				xSql = ""
				xSql = xSql & "UPDATE WTM_発注先営業所選択 "
				xSql = xSql & "SET "
				xSql = xSql & " 変更フラグ = 1"
				xSql = xSql & ",選択フラグ = 1"
				xSql = xSql & " "
				xSql = xSql & " WHERE SESSIONID = ?"
				Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
				xSql = xSql & "   AND 作成日時 = ?"
				Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
				xSql = xSql & "   AND 発注先仕入先CD = ?"
				Call xParameterList.AddNumeric(request("lngShiiresakiCDCsv"), 8, 0)		'発注先仕入先
				xSql = xSql & "   AND 発注先営業所CD = ?"
				Call xParameterList.AddNumeric(request("intEigyosyoCDCsv"), 3, 0)		'発注先営業所
				
				'SQL実行
				If xSql <> "" Then
					If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdWkData(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
						Set xParameterList = Nothing
			        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
						Exit Function
					End If
				End If
					
				Set xParameterList = Nothing
			end if
		end if
	else
		for xIdx = 0 to xMeisaiCnt
			
			if xBackShiiresaki <> aparrShiiresakiCD(xIdx)  then
			'仕入先ブレイク時
				if cint(aparrShiiresakiKaijo(xIdx)) = 1 then
				'選択クリア
					Set xParameterList = New ParameterList
					
					xSql = ""
					xSql = xSql & "UPDATE WTM_発注先営業所選択 "
					xSql = xSql & "SET "
					xSql = xSql & " 変更フラグ = 1"
					xSql = xSql & ",選択フラグ = 0"
					xSql = xSql & " "
					xSql = xSql & " WHERE SESSIONID = ?"
					Call xParameterList.AddVarchar(apstrSessionId, 20)				'ｾｯｼｮﾝID
					xSql = xSql & "   AND 作成日時 = ?"
					Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)		'作成日時
					xSql = xSql & "   AND 発注先仕入先CD = ?"
					Call xParameterList.AddNumeric(aparrShiiresakiCD(xIdx), 8, 0)	'発注先仕入先
					
					'SQL実行
					If xSql <> "" Then
						If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdWkData(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
							Set xParameterList = Nothing
				        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
							Exit Function
						End If
					End If
					
					Set xParameterList = Nothing
				end if
			end if
			
			Set xParameterList = New ParameterList
			
			if aparrHachusakiSentaku(xIdx) = 1 then
			'選択されたもののみ登録
				xSql = ""
				xSql = xSql & "UPDATE WTM_発注先営業所選択 "
				xSql = xSql & "SET "
				xSql = xSql & " 変更フラグ = 1"
				xSql = xSql & ",選択フラグ = 1"
				xSql = xSql & " "
				xSql = xSql & " WHERE SESSIONID = ?"
				Call xParameterList.AddVarchar(apstrSessionId, 20)				'ｾｯｼｮﾝID
				xSql = xSql & "   AND 作成日時 = ?"
				Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)		'作成日時
				xSql = xSql & "   AND 発注先仕入先CD = ?"
				Call xParameterList.AddNumeric(aparrShiiresakiCD(xIdx), 8, 0)	'発注先仕入先
				xSql = xSql & "   AND 発注先営業所CD = ?"
				Call xParameterList.AddNumeric(aparrEigyosyoCD(xIdx), 3, 0)		'発注先営業所
					
				'SQL実行
				If xSql <> "" Then
					If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdWkData(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
						Set xParameterList = Nothing
			        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
						Exit Function
					End If
				End If
				
				Set xParameterList = Nothing
			end if
				
			xBackShiiresaki = aparrShiiresakiCD(xIdx)
			
		next
	end if

	
	afUpdWkData = true
end function

'************************************************************************
'*  関数名      : afDelHachuSakiSentaku
'*  機能概要    : M_仕入先発注_発注先選択データ削除
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
Function afDelHachuSakiSentaku()
    Dim xSql
	Dim xParameterList
	Dim xCnt

    afDelHachuSakiSentaku = False
    
    on error resume next

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " DELETE FROM M_仕入先発注_発注先選択 "
	xSql = xSql & " WHERE "
	xSql = xSql & " ( M_仕入先発注_発注先選択.発注元仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)   '発注元仕入先CD
	xSql = xSql & "   AND M_仕入先発注_発注先選択.発注元営業所CD = ? "
    Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)  	'発注元営業所CD
	xSql = xSql & "   AND M_仕入先発注_発注先選択.納品先企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelKigyoCode, 8, 0)  	'納品先企業CD
	xSql = xSql & "   AND M_仕入先発注_発注先選択.納品先店舗CD = ? "
    Call xParameterList.AddNumeric(aplngSelTenpoCode, 4, 0)  	'納品先店舗CD   
	xSql = xSql & "   AND EXISTS  "
	xSql = xSql & "   (SELECT * FROM WTM_発注先営業所選択 "
	xSql = xSql & "    WHERE SESSIONID = ? "
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & "      AND 作成日時 = ?"
	Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "      AND 変更フラグ = 1 "
	xSql = xSql & "      AND WTM_発注先営業所選択.発注先仕入先CD = M_仕入先発注_発注先選択.発注先仕入先CD "
	xSql = xSql & "   ) "
	xSql = xSql & " ) "
	if cint(apintRdoHachuMotoKbn) = 0 or apintHachuMotoChangeFlag = 1 then
		xSql = xSql & " OR ( "
		xSql = xSql & "   M_仕入先発注_発注先選択.発注先仕入先CD = ? "
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)   '発注先仕入先CD
		xSql = xSql & "   AND M_仕入先発注_発注先選択.納品先企業CD = ? "
	    Call xParameterList.AddNumeric(aplngSelKigyoCode, 8, 0)  	'納品先企業CD
		xSql = xSql & "   AND M_仕入先発注_発注先選択.納品先店舗CD = ? "
	    Call xParameterList.AddNumeric(aplngSelTenpoCode, 4, 0)  	'納品先店舗CD   
		xSql = xSql & " ) "
	end if

	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afDelHachuSakiSentaku(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing	

    afDelHachuSakiSentaku = True
    
End Function

'************************************************************************
'*  関数名      : afDelShiiresakiEigyosyoSettei
'*  機能概要    : M_仕入先営業所設定データ削除
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
Function afDelShiiresakiEigyosyoSettei()
    Dim xSql
	Dim xParameterList
	Dim xCnt

    afDelShiiresakiEigyosyoSettei = False
    
    on error resume next

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " DELETE FROM M_仕入先営業所設定 "
	xSql = xSql & " WHERE EXISTS ( "
	xSql = xSql & " SELECT * FROM M_仕入先発注_発注先選択 "
	xSql = xSql & " WHERE M_仕入先発注_発注先選択.納品先企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelKigyoCode, 8, 0)  	'納品先企業CD
	xSql = xSql & " AND M_仕入先発注_発注先選択.納品先店舗CD = ? "
    Call xParameterList.AddNumeric(aplngSelTenpoCode, 4, 0)  	'納品先店舗CD   
	xSql = xSql & " AND M_仕入先発注_発注先選択.発注先仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)   'ログイン仕入先CD
	xSql = xSql & " AND M_仕入先営業所設定.企業CD = M_仕入先発注_発注先選択.納品先企業CD "
	xSql = xSql & " AND M_仕入先営業所設定.店舗CD = M_仕入先発注_発注先選択.納品先店舗CD "
	xSql = xSql & " AND M_仕入先営業所設定.仕入先CD = M_仕入先発注_発注先選択.発注元仕入先CD "
	xSql = xSql & " ) "

	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afDelShiiresakiEigyosyoSettei(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing	

    afDelShiiresakiEigyosyoSettei = True
    
End Function

'************************************************************************
'*  関数名      : afInsertHachuSakiSentakuHachuFuka
'*  機能概要    : M_仕入先発注_発注先選択登録
'*  引数        : 
'*  戻り値      : 
'*  備考        : 発注不可のデータを登録する
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
Function afInsertHachuSakiSentakuHachuFuka()
    Dim xSql
	Dim xParameterList
	Dim xCnt

    afInsertHachuSakiSentakuHachuFuka = False
    
    on error resume next

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " INSERT  "
	xSql = xSql & " INTO [M_仕入先発注_発注先選択] (  "
	xSql = xSql & "   発注元仕入先CD "
	xSql = xSql & "   , [発注元営業所CD] "
	xSql = xSql & "   , [納品先企業CD] "
	xSql = xSql & "   , [納品先店舗CD] "
	xSql = xSql & "   , [発注先仕入先CD] "
	xSql = xSql & "   , [発注先営業所CD] "
	xSql = xSql & "   , [発注不可ﾌﾗｸﾞ] "
	xSql = xSql & "   , [ﾕｰｻﾞID] "
	xSql = xSql & "   , [更新日付] "
	xSql = xSql & " )  "
	xSql = xSql & " SELECT  "
	xSql = xSql & "  ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)   '発注元仕入先CD
	xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)  	'発注元営業所CD
	xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngSelKigyoCode, 8, 0)  	'選択企業CD
	xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngSelTenpoCode, 4, 0)  	'選択店舗CD   
	xSql = xSql & " ,ワーク発注先営業所選択.発注先仕入先CD "
	xSql = xSql & " ,0 "
	xSql = xSql & " ,1 "
	xSql = xSql & " ,? "
	Call xParameterList.AddVarchar(Session("LogonID"), 8)		'ﾕｰｻﾞID
	xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & " FROM  "
	xSql = xSql & " (SELECT 発注先仕入先CD,SUM(選択フラグ) AS 選択営業所 FROM WTM_発注先営業所選択 "
	xSql = xSql & "  WHERE SESSIONID = ? "
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & "    AND 作成日時  = ? "
	Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "    AND 変更フラグ = 1 "
	xSql = xSql & "  GROUP BY 発注先仕入先CD "
	xSql = xSql & " ) AS ワーク発注先営業所選択 "
	xSql = xSql & " WHERE 選択営業所 = 0 "
	xSql = xSql & "   AND EXISTS "
	xSql = xSql & "   (SELECT * FROM M_仕入先発注_発注先選択 "
	xSql = xSql & "   WHERE M_仕入先発注_発注先選択.発注元仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '発注元仕入先CD
	xSql = xSql & "   AND M_仕入先発注_発注先選択.発注元営業所CD = ? "
    Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)  	'発注元営業所CD
	xSql = xSql & "   AND M_仕入先発注_発注先選択.納品先企業CD = 0 "
	xSql = xSql & "   AND M_仕入先発注_発注先選択.納品先店舗CD = 0 "
	xSql = xSql & "   AND M_仕入先発注_発注先選択.発注先仕入先CD=ワーク発注先営業所選択.発注先仕入先CD "
	xSql = xSql & "   ) "

	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsertHachuSakiSentakuHachuFuka(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing	

    afInsertHachuSakiSentakuHachuFuka = True
    
End Function

'************************************************************************
'*  関数名      : afInsertHachuSakiSentaku
'*  機能概要    : M_仕入先発注_発注先選択登録
'*  引数        : 
'*  戻り値      : 
'*  備考        : 関連付け設定
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
Function afInsertHachuSakiSentaku()
    Dim xSql
	Dim xParameterList
	Dim xCnt

    afInsertHachuSakiSentaku = False
    
    on error resume next

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " INSERT  "
	xSql = xSql & " INTO [M_仕入先発注_発注先選択] (  "
	xSql = xSql & "   発注元仕入先CD "
	xSql = xSql & "   , [発注元営業所CD] "
	xSql = xSql & "   , [納品先企業CD] "
	xSql = xSql & "   , [納品先店舗CD] "
	xSql = xSql & "   , [発注先仕入先CD] "
	xSql = xSql & "   , [発注先営業所CD] "
	xSql = xSql & "   , [発注不可ﾌﾗｸﾞ] "
	xSql = xSql & "   , [ﾕｰｻﾞID] "
	xSql = xSql & "   , [更新日付] "
	xSql = xSql & " )  "
	xSql = xSql & " SELECT  "
	xSql = xSql & "  ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)   '発注元仕入先CD
	xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)  	'発注元営業所CD
	xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngSelKigyoCode, 8, 0)  	'選択企業CD
	xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngSelTenpoCode, 4, 0)  	'選択店舗CD   
	xSql = xSql & " ,WTM_発注先営業所選択.発注先仕入先CD "
	xSql = xSql & " ,WTM_発注先営業所選択.発注先営業所CD "
	xSql = xSql & " ,0 "	'発注不可フラグ
	xSql = xSql & " ,? "
	Call xParameterList.AddVarchar(Session("LogonID"), 8)		'ﾕｰｻﾞID
	xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & " FROM WTM_発注先営業所選択 "
	xSql = xSql & "  WHERE SESSIONID = ? "
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & "    AND 作成日時  = ? "
	Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "    AND 変更フラグ = 1 "
	xSql = xSql & "    AND 基本発注先フラグ = 0 "
	xSql = xSql & "    AND 選択フラグ = 1 "

	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsertHachuSakiSentaku(meisai_ajax_update_vbs.asp)1", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing	

	if cint(apintRdoHachuMotoKbn) = 1 and cint(apintHachuMotoChangeFlag) = 1 then
	'中帳合有りの場合（発注元区分が納品先と異なる 場合） かつ 中帳合のリスト内容が変更された場合
		Set xParameterList = New ParameterList

		xSql = ""
		xSql = xSql & " INSERT  "
		xSql = xSql & " INTO [M_仕入先発注_発注先選択] (  "
		xSql = xSql & "   発注元仕入先CD "
		xSql = xSql & "   , [発注元営業所CD] "
		xSql = xSql & "   , [納品先企業CD] "
		xSql = xSql & "   , [納品先店舗CD] "
		xSql = xSql & "   , [発注先仕入先CD] "
		xSql = xSql & "   , [発注先営業所CD] "
		xSql = xSql & "   , [発注不可ﾌﾗｸﾞ] "
		xSql = xSql & "   , [ﾕｰｻﾞID] "
		xSql = xSql & "   , [更新日付] "
		xSql = xSql & " )  "
		xSql = xSql & " VALUES ( "
		xSql = xSql & "  ? "
	    Call xParameterList.AddNumeric(aplngSelNakaCyoaiCode, 8, 0)   			'発注元仕入先CD(中帳合CD)
		xSql = xSql & " ,? "
	    Call xParameterList.AddNumeric(apintSelNakaCyoaiEigyosyoCode, 3, 0)  	'発注元営業所CD(選択営業所CD)
		xSql = xSql & " ,? "
	    Call xParameterList.AddNumeric(aplngSelKigyoCode, 8, 0)  	'選択企業CD
		xSql = xSql & " ,? "
	    Call xParameterList.AddNumeric(aplngSelTenpoCode, 4, 0)  	'選択店舗CD   
		xSql = xSql & " ,? "
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)   '発注先仕入先CD
		xSql = xSql & " ,? "
	    Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)  	'発注先営業所CD
		xSql = xSql & " ,0 "	'発注不可フラグ
		xSql = xSql & " ,? "
		Call xParameterList.AddVarchar(Session("LogonID"), 8)		'ﾕｰｻﾞID
		xSql = xSql & " ,? "
	    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
		xSql = xSql & " ) "
		
		If xSql <> "" Then
			If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsertHachuSakiSentaku(meisai_ajax_update_vbs.asp)2", apstrLogName, apblnConst_DebugMode)) Then
				Set xParameterList = Nothing
	        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
				Exit Function
			End If
		End If

		
		call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
		
		Set xParameterList = Nothing	
	end if

    afInsertHachuSakiSentaku = True
    
End Function

'************************************************************************
'*  関数名      : afDelInsEigyosyoSettei
'*  機能概要    : M_仕入先営業所設定の登録
'*  引数        : 
'*  戻り値      : 
'*  備考        : delete - insert 処理
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
Function afDelInsEigyosyoSettei()
    Dim xSql
	Dim xParameterList
	Dim xCnt

    afDelInsEigyosyoSettei = False
    
    on error resume next

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " DELETE FROM M_仕入先営業所設定 "
	xSql = xSql & " WHERE 企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelKigyoCode, 8, 0)  			'企業CD
	xSql = xSql & "   AND 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngSelNakaCyoaiCode, 8, 0) 		'中帳合仕入先CD
	xSql = xSql & "   AND 店舗CD = ? "
    Call xParameterList.AddNumeric(aplngSelTenpoCode, 4, 0)  			'店舗CD  

	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afDelEigyosyoKanren(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing	

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " INSERT  "
	xSql = xSql & " INTO [M_仕入先営業所設定] (  "
	xSql = xSql & "   企業CD "
	xSql = xSql & "   , [仕入先CD] "
	xSql = xSql & "   , [店舗CD] "
	xSql = xSql & "   , [営業所CD] "
	xSql = xSql & "   , [ﾕｰｻﾞID] "
	xSql = xSql & "   , [更新日付] "
	xSql = xSql & " )  "
	xSql = xSql & " VALUES ( "
	xSql = xSql & "  ? "
    Call xParameterList.AddNumeric(aplngSelKigyoCode, 8, 0)  			'企業CD
	xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngSelNakaCyoaiCode, 8, 0) 		'中帳合仕入先CD
	xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngSelTenpoCode, 4, 0)  			'店舗CD  
	xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintSelNakaCyoaiEigyosyoCode, 3, 0) '中帳合営業所CD
	xSql = xSql & " ,? "
	Call xParameterList.AddVarchar(Session("LogonID"), 8)		'ﾕｰｻﾞID
	xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & " ) "

	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afDelInsEigyosyoSettei(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing	

    afDelInsEigyosyoSettei = True
    
End Function

function afInsertHistoryHachusakiSentaku
'************************************************************************
'*	ファイル名	: Sub afInsertHistoryHachusakiSentaku
'*	版数		: 001
'*	機能概要	: 履歴_仕入先発注_発注先選択マスタ登録
'*	備考		:
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afInsertHistoryHachusakiSentaku = False

	on error resume next

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "INSERT INTO M_履歴_仕入先発注_発注先選択 "
	xSql = xSql & "(発注元仕入先CD"
	xSql = xSql & ",発注元営業所CD"
	xSql = xSql & ",納品先企業CD"
	xSql = xSql & ",納品先店舗CD"
	xSql = xSql & ",発注先仕入先CD"
	xSql = xSql & ",発注不可フラグ"
	xSql = xSql & ",発注先営業所CD"
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付)"
	xSql = xSql & " "
	
	xSql = xSql & " SELECT "
	xSql = xSql & " M_仕入先発注_発注先選択.発注元仕入先CD"
	xSql = xSql & ",M_仕入先発注_発注先選択.発注元営業所CD"
	xSql = xSql & ",M_仕入先発注_発注先選択.納品先企業CD"
	xSql = xSql & ",M_仕入先発注_発注先選択.納品先店舗CD"
	xSql = xSql & ",M_仕入先発注_発注先選択.発注先仕入先CD"
	xSql = xSql & ",M_仕入先発注_発注先選択.発注不可フラグ"
	xSql = xSql & ",M_仕入先発注_発注先選択.発注先営業所CD"
	xSql = xSql & ",M_仕入先発注_発注先選択.ﾕｰｻﾞID"
	xSql = xSql & ",M_仕入先発注_発注先選択.更新日付"
	
	xSql = xSql & " FROM M_仕入先発注_発注先選択 "
	xSql = xSql & " WHERE "
	xSql = xSql & " ( M_仕入先発注_発注先選択.発注元仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)   '発注元仕入先CD
	xSql = xSql & "   AND M_仕入先発注_発注先選択.発注元営業所CD = ? "
    Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)  	'発注元営業所CD
	xSql = xSql & "   AND M_仕入先発注_発注先選択.納品先企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelKigyoCode, 8, 0)  	'納品先企業CD
	xSql = xSql & "   AND M_仕入先発注_発注先選択.納品先店舗CD = ? "
    Call xParameterList.AddNumeric(aplngSelTenpoCode, 4, 0)  	'納品先店舗CD   
	xSql = xSql & "   AND EXISTS  "
	xSql = xSql & "   (SELECT * FROM WTM_発注先営業所選択 "
	xSql = xSql & "    WHERE SESSIONID = ? "
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & "      AND 作成日時 = ?"
	Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "      AND 変更フラグ = 1 "
	xSql = xSql & "      AND WTM_発注先営業所選択.発注先仕入先CD = M_仕入先発注_発注先選択.発注先仕入先CD "
	xSql = xSql & "   ) "
	xSql = xSql & " ) "
	if cint(apintRdoHachuMotoKbn) = 0 or apintHachuMotoChangeFlag = 1 then
		xSql = xSql & " OR ( "
		xSql = xSql & "   M_仕入先発注_発注先選択.発注先仕入先CD = ? "
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)   '発注先仕入先CD
		xSql = xSql & "   AND M_仕入先発注_発注先選択.納品先企業CD = ? "
	    Call xParameterList.AddNumeric(aplngSelKigyoCode, 8, 0)  	'納品先企業CD
		xSql = xSql & "   AND M_仕入先発注_発注先選択.納品先店舗CD = ? "
	    Call xParameterList.AddNumeric(aplngSelTenpoCode, 4, 0)  	'納品先店舗CD   
		xSql = xSql & " ) "
	end if
	    
	
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsertHistoryHachusakiSentaku(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing
		
	afInsertHistoryHachusakiSentaku = true
end function	

'************************************************************************
'*  関数名      : afGetSentakuKaijoAndMishimeDataShiiresaki
'*  機能概要    : 選択営業所全て解除かつ発注F未締データ存在する仕入先取得
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14.6.24 新規作成 by tamura
'************************************************************************
Function afGetSentakuKaijoAndMishimeDataShiiresaki()
    Dim xSql
	Dim xParameterList
    Dim xPageHoukou         
    Dim xRcdNumber
	Dim xIdx
	Dim xDataCount

    afGetSentakuKaijoAndMishimeDataShiiresaki = False
    
    on error resume next

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT 表示仕入先CD,仕入先名 FROM WTM_発注先営業所選択 "
	xSql = xSql & " WHERE "
	xSql = xSql & "   SESSIONID = ?"
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & "   AND 作成日時 = ?"
	Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "   AND 変更フラグ = 1  "
	xSql = xSql & "   AND EXISTS  "
	xSql = xSql & "   (SELECT * FROM N_発注F  "
	xSql = xSql & "     WHERE N_発注F.発注元仕入先CD = ? "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
	xSql = xSql & "       AND N_発注F.発注元営業所CD = ? "
    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD
	xSql = xSql & "       AND N_発注F.発注先仕入先CD = WTM_発注先営業所選択.発注先仕入先CD "
	xSql = xSql & "       AND N_発注F.納品先企業CD= ? "
    Call xParameterList.AddNumeric(aplngSelKigyoCode, 8, 0)     '選択企業CD
	xSql = xSql & "       AND N_発注F.納品先店舗CD = ? "
    Call xParameterList.AddNumeric(aplngSelTenpoCode, 4, 0)     '選択店舗CD
	xSql = xSql & "       AND N_発注F.締フラグ = 0 "
	xSql = xSql & "       AND N_発注F.発注数量 > 0 "
	xSql = xSql & "       AND N_発注F.直倉区分 = 1 "
	xSql = xSql & "   ) "
	xSql = xSql & "   AND NOT EXISTS  "
	xSql = xSql & "   (SELECT * FROM WTM_発注先営業所選択 AS 選択営業所  "
	xSql = xSql & "     WHERE 選択営業所.SESSIONID = WTM_発注先営業所選択.SESSIONID "
	xSql = xSql & "       AND 選択営業所.作成日時 = WTM_発注先営業所選択.作成日時 "
	xSql = xSql & "       AND 選択営業所.表示仕入先CD = WTM_発注先営業所選択.表示仕入先CD "
	xSql = xSql & "       AND 選択営業所.変更フラグ = 1 "
	xSql = xSql & "       AND 選択営業所.選択フラグ = 1 "
	xSql = xSql & "   ) "
	xSql = xSql & "   GROUP BY 表示仕入先CD,仕入先名 "
	xSql = xSql & "   ORDER BY 表示仕入先CD,仕入先名 "

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintMishimeShiiresakiDataCount, aparrMishimeShiiresakiData, "afGetSentakuKaijoAndMishimeDataShiiresaki(meisai_ajax_update_vbs.asp)", Request("strLogName"), apblnConst_DebugMode)
	Case SQL_NG
		xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		Set xParameterList = Nothing
        Exit Function
	End Select
		
	Set xParameterList = Nothing	

    afGetSentakuKaijoAndMishimeDataShiiresaki = True
    
End Function
%>
