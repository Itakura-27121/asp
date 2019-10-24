<!-- kensaku_vbs.asp -->

<%
Response.Charset = "Shift_JIS"

    Dim apstrGyomu_Or           '在庫・発注で使用
	Dim apstrGyomu_Hacchu       '発注でのみ使用
	Dim apstrGyomu_Zaiko        '在庫でのみ使用
	
Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    
    '--------------------------------------------------
	'【TMFA20】前画面からの引継値を取得
	'--------------------------------------------------
	
    '--遷移元企業CD
    apstrKigyoCd    = cfRequestToCStr("hidOB_KigyoCd")     
    '--遷移元食材CD
    apstrShokuzaiCd = cfRequestToCStr("hidOB_KsyokuzaiCd")
    '--起動ﾌﾗｸﾞ
    apstrStartMode  = cfRequestToCStr("hidStartMode")
    
	'###########################################
	'　テスト用べた書き(リリース時削除）
	'    apstrKigyoCd    = "7087"
	'    apstrShokuzaiCd = "007"
	'###########################################		
		
	'企業CDと食材CDから名称を取得
	If apstrKigyoCd <> "" Then
    	Call afGetName()
    End If
	
	apstrGyomu_Or       = csLoadCookie("chkGyomu_" & P_CON_GYOMU_OR     ,"true")
	apstrGyomu_Hacchu   = csLoadCookie("chkGyomu_" & P_CON_GYOMU_HACCHU ,"true")
	apstrGyomu_Zaiko    = csLoadCookie("chkGyomu_" & P_CON_GYOMU_ZAIKO  ,"false")
	
	If apstrGyomu_Or = "true" Then apstrGyomu_Or = "checked = chcked"
	If apstrGyomu_Hacchu = "true" Then apstrGyomu_Hacchu = "checked = chcked"
	If apstrGyomu_Zaiko = "true" Then apstrGyomu_Zaiko = "checked = chcked"    		
	
	'--------------------------------------------------
	'　セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'■ログインユーザが「仕入先」以外の場合
	If Not apstrComType = CON_SIIRE Then
	    '当年当月度を取得
	    If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		    apintDefault_ErrCd = 1
		    Exit Sub
	    End If
        
	    Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
    	
	    '基点日を取得
	    Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
    	
	'■ログインユーザが「仕入先」の場合
	Else
	    '基点日を取得
	    Call cfGetKitenDay_Shiiresaki(aplngLogonKigyoCd, cfSetDatetime, apstrKitenDay, apblnConst_DebugMode)
    End If
	
	'●マスタテーブルの登録
	If Not(cfCheckSelectBoxMaster_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode)) Then
	    apintDefault_ErrCd = 4
		Exit Sub
	End If
	
	'■ログインユーザが「仕入先」以外の場合
	If Not apstrComType = CON_SIIRE Then
	    '業態リストの存在チェック
        If Not cfIsExistGyotaiList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
	        apintDefault_ErrCd = 3
	        Exit Sub
        End If
    	
        '店舗リストの存在チェック
        If Not cfIsExistTenpoList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
	        apintDefault_ErrCd = 4
	        Exit Sub
        End If
	
	'■ログインユーザが「仕入先」の場合
	Else
	    '企業リストの存在チェック
	    If Not cfIsExistKigyoList_Shiiresaki(G_CON_MASTER_REFER_TYPE_MASTER, True, aplngLogonKigyoCd, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		    apintDefault_ErrCd = 9
		    Exit Sub
	    End If
	    
	    '業態リストの存在チェック
	    If Not cfIsExistGyotaiList_Shiiresaki(G_CON_MASTER_REFER_TYPE_MASTER, True, aplngLogonKigyoCd, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		    apintDefault_ErrCd = 3
		    Exit Sub
	    End If
	    
	    '店舗リストの存在チェック
	    If Not cfIsExistTenpoList_Shiiresaki(G_CON_MASTER_REFER_TYPE_MASTER, True, aplngLogonKigyoCd, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		    apintDefault_ErrCd = 4
		    Exit Sub
	    End If
	End If
	
	
	'最終更新日取得
	If Not(afGetLastUpdateDate(apUpdateYear, apUpdateMonth, apUpdateDay)) Then
	    apintDefault_ErrCd = 99
	    Exit Sub
	End If
	
	If Not apstrComType = CON_SIIRE Then
	    '--------------------------------------------------
        ' M_在庫ｺﾝﾄﾛｰﾙの取得（使用業務区分の表示判断）
        '--------------------------------------------------	
        Set xParameterList = New ParameterList
        'SQL文
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " *"	
        xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ]"
        xSql = xSql & " WHERE [企業CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'ログイン企業CD:Numeric(8, 0)
        'SQL実行
        Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Case SQL_NG
            apintDefault_ErrCd = 99
            Set xParameterList = Nothing
            Exit Sub
        Case SQL_DATA_NONE
            apblnGyomuShowFlg = False
        Case Else
            'SQL_SUCCESS	        
            apblnGyomuShowFlg = True	        
        End Select
        Set xParameterList = Nothing
    Else
        apblnGyomuShowFlg = False
    End If
End Sub
%>

<%
Sub afGetName()
'************************************************************************
'*  関数名      : Sub afGetName()
'*  機能概要    : 食材名取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.02.07 新規作成 by 原田
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xTable()
	
	Set xParameterList = New ParameterList
	
    xSql = xSql & " SELECT 企業食材名称 "
	xSql = xSql & " FROM M_業者企業食材 "
	xSql = xSql & " WHERE 企業CD = " & apstrKigyoCd	
	xSql = xSql & " AND 企業食材CD = '" & apstrShokuzaiCd & "'"
	
	'SQL実行
     Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCnt, xTable, "afGetName(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR 
	Case SQL_DATA_NONE
	    apstrFoodName = ""
	Case Else
		apstrFoodName = xTable(0,0)
	End Select
	Set xParameterList = Nothing
    
     
End Sub
%>