<!-- koumoku_DL_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%	
Sub asInitialize_Koumoku_DL()
'************************************************************************
'*  関数名      : Function asInitialize_Koumoku_DL()
'*  機能概要    : 項目設定画面の初期処理（ダウンロード）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
    
    '■食材特殊フォーマット使用フラグ（M_発注ｺﾝﾄﾛｰﾙ）による項目の表示制御
	If Not afGetFormatDL() Then Exit Sub
	
	'■N価利用区分による項目の表示制御
	If Not afGetFormatDL2() Then Exit Sub
	
	'■FDB(食の安心情報ｻｰﾋﾞｽ)使用区分による項目の表示制御
	If Not afGetSafetyFoodKubun(apintUseSafetyFoodKubun) Then Exit Sub
	
    '■表示項目一覧のデータ取得（画面左）
	If Not afGetLeftDefaultDL() Then Exit Sub     'デフォルトデータ
	If Not afGetLeftSettingDL() Then Exit Sub     '設定済データ
	
	'■設定表示項目一覧のデータ取得（画面右）
	If Not afGetRightDefaultDL(0) Then Exit Sub    'デフォルトデータ
	If Not afGetRightSettingDL() Then Exit Sub    '設定済データ
		
End Sub
%>

<!-- 特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ取得 -->
<%
Function afGetFormatDL()
'************************************************************************
'*  関数名      : Function afGetFormatDL()
'*  機能概要    : 食材特殊フォーマット使用フラグ（M_発注ｺﾝﾄﾛｰﾙ）による項目の表示制御
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()

    afGetFormatDL = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " 0 "
    xSql = xSql & " FROM [M_発注ｺﾝﾄﾛｰﾙ] "
    xSql = xSql & " LEFT JOIN [M_企業選択] "
    xSql = xSql & "        ON [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] = [M_企業選択].[企業CD] "
    xSql = xSql & " WHERE [M_企業選択].[仕入先CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormatDL(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintDefault_ErrCd = 99
	Case SQL_DATA_NONE
	    apTokusyuFlg = "0"
		afGetFormatDL = True
	Case Else
	    apTokusyuFlg = "1"
		afGetFormatDL = True
	End Select
    
    Set xParameterList = Nothing
	
End Function
%>

<!-- N価フラグ取得 -->
<%
Function afGetFormatDL2()
'************************************************************************
'*  関数名      : Function afGetFormatDL2
'*  機能概要    : N価利用区分による項目の表示制御
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()

    afGetFormatDL2 = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [M_取引設定].[N価使用区分] "
    xSql = xSql & " FROM [M_取引設定] " 
    xSql = xSql & " WHERE [M_取引設定].[仕入先CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'業者CD…Numeric(8,0)
    xSql = xSql & " AND N価使用区分 = 1"
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormatDL2(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintDefault_ErrCd = 99
	Case SQL_DATA_NONE
	    apTokusyuFlg2 = "0"
		afGetFormatDL2 = True
	Case Else
	    apTokusyuFlg2 = "1"
		afGetFormatDL2 = True
	End Select
    
    Set xParameterList = Nothing
	
End Function
%>

<!-- 画面左(ﾃﾞﾌｫﾙﾄ) -->
<%
Function afGetLeftDefaultDL()
'************************************************************************
'*  関数名      : Function afGetLeftDefaultDL()
'*  機能概要    : 表示項目一覧のデフォルトデータ取得（画面左）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetLeftDefaultDL = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & "  [MNT_業者食材一覧表示項目].[項目ID] "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[表示項目名] "
    xSql = xSql & " ,IsNull([MNT_業者食材一覧表示項目].[DL表示順],0) "
    xSql = xSql & " , NULL "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[項目説明ID] "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[選択必須項目区分] "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[出力ﾌｫｰﾏｯﾄ] "
    xSql = xSql & " FROM  [MNT_業者食材一覧表示項目] "
    xSql = xSql & " WHERE [MNT_業者食材一覧表示項目].[表示区分] IN (1,3) "
    xSql = xSql & "   AND [MNT_業者食材一覧表示項目].[項目ID] > 0 "
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If CLng(apTokusyuFlg) = 0 Then
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '小数発注' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者小数発注' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If CLng(apTokusyuFlg2) = 0 Then
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "        
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注入数2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注入数3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用しない場合
    If apintUseSafetyFoodKubun = 0 Then
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '商品情報管理区分' "
    End If
    
    xSql = xSql & " ORDER BY [MNT_業者食材一覧表示項目].[項目ID] "  
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apLeft_Default_Cnt, apLeft_Default_Tbl, "afGetLeftDefaultDL(koumoku_DL_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Case SQL_NG         apintDefault_ErrCd = 99      
	    Case SQL_DATA_NONE  apintDefault_ErrCd = 5
	    Case Else           afGetLeftDefaultDL = True
	End Select
    
    Set xParameterList = Nothing
	
End Function
%>

<!-- 画面左(設定済) -->
<%
Function afGetLeftSettingDL()
'************************************************************************
'*  関数名      : Function afGetLeftSettingDL()
'*  機能概要    : 表示項目一覧の設定済データ取得（画面左）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetLeftSettingDL = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & "  [MNT_業者食材一覧表示項目].[項目ID] "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[表示項目名] "
    xSql = xSql & " ,IsNull([M_業者食材一覧表示項目設定].[項目ID],0) "
    xSql = xSql & " , NULL "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[項目説明ID] "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[選択必須項目区分] "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[出力ﾌｫｰﾏｯﾄ] "
    xSql = xSql & " FROM [MNT_業者食材一覧表示項目] "
    xSql = xSql & "     LEFT JOIN [M_業者食材一覧表示項目設定] "
    xSql = xSql & "     ON  [MNT_業者食材一覧表示項目].[項目ID] = [M_業者食材一覧表示項目設定].[項目ID] "
    xSql = xSql & "     AND [M_業者食材一覧表示項目設定].[業者CD] = ? "
    xSql = xSql & "     AND [M_業者食材一覧表示項目設定].[表示対象区分] = 2 "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'業者CD…Numeric(8,0)
    xSql = xSql & " WHERE [MNT_業者食材一覧表示項目].[表示区分] IN (1,3) "
    xSql = xSql & "   AND [MNT_業者食材一覧表示項目].[項目ID] > 0 "    
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If CLng(apTokusyuFlg) = 0 Then
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '小数発注' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者小数発注' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If CLng(apTokusyuFlg2) = 0 Then
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "        
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注入数2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注入数3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用しない場合
    If apintUseSafetyFoodKubun = 0 Then
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '商品情報管理区分' "
    End If
    
    xSql = xSql & " ORDER BY [MNT_業者食材一覧表示項目].[項目ID] "  
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apLeft_Setting_Cnt, apLeft_Setting_Tbl, "afGetLeftSettingDL(koumoku_DL_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Case SQL_NG         
            apintDefault_ErrCd = 99
        Case SQL_DATA_NONE
            afGetLeftSettingDL = True
        Case Else
            afGetLeftSettingDL = True
	End Select
    
    Set xParameterList = Nothing
	
End Function
%>

<!-- 画面右(ﾃﾞﾌｫﾙﾄ) -->
<%
Function afGetRightDefaultDL(vMode)
'************************************************************************
'*  関数名      : Function afGetRightDefaultDL()
'*  機能概要    : 設定表示項目一覧のデフォルトデータ取得（画面右）
'*  引数        : vMode  0:ﾃﾞﾌｫﾙﾄﾘｽﾄ作成    1:設定済ﾘｽﾄ作成
'*  備考        : 
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetRightDefaultDL = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [MNT_業者食材一覧表示項目].[項目ID] "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[表示項目名] "
    xSql = xSql & " ,NULL "
    xSql = xSql & " ,0"
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[出力ﾌｫｰﾏｯﾄ] "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[選択必須項目区分]"

    xSql = xSql & " FROM    [MNT_業者食材一覧表示項目] "
    xSql = xSql & " WHERE   [MNT_業者食材一覧表示項目].[表示区分] IN (1,3) "
    xSql = xSql & "  AND    [MNT_業者食材一覧表示項目].[DL表示順] > 0 "
    xSql = xSql & "  AND    [MNT_業者食材一覧表示項目].[表示対象区分] IN (0,2) "
	
	'特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If CLng(apTokusyuFlg) = 0 Then
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '小数発注' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者小数発注' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If CLng(apTokusyuFlg2) = 0 Then
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "        
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注入数2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注入数3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用しない場合
    If apintUseSafetyFoodKubun = 0 Then
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '商品情報管理区分' "
    End If
    
    xSql = xSql & " ORDER BY [MNT_業者食材一覧表示項目].[DL表示順] "
    
    If vMode = 0 Then
        Select Case cfMkArraySearchData_Param(xSql, xParameterList, apRight_Default_Cnt, apRight_Default_Tbl, "afGetRightDefaultDL(koumoku_DL_vbs.asp)", apstrLogName, apblnConst_DebugMode)
            Case SQL_NG         apintDefault_ErrCd = 99
	        Case SQL_DATA_NONE  apintDefault_ErrCd = 5
	        Case Else   		afGetRightDefaultDL = True
	    End Select
    Else
        Select Case cfMkArraySearchData_Param(xSql, xParameterList, apRight_Setting_Cnt, apRight_Setting_Tbl, "afGetRightDefaultDL(koumoku_DL_vbs.asp)", apstrLogName, apblnConst_DebugMode)
            Case SQL_NG         apintDefault_ErrCd = 99
	        Case SQL_DATA_NONE  apintDefault_ErrCd = 5
	        Case Else   		afGetRightDefaultDL = True
	    End Select
	End If
    
    Set xParameterList = Nothing
	
End Function
%>

<%
Function afGetRightSettingDL()
'************************************************************************
'*  関数名      : Function afGetRightSettingDL()
'*  機能概要    : 設定表示項目一覧のデータ取得（画面右）
'*  引数        : 無し
'*  備考        : ﾃﾞﾌｫﾙﾄ表示ﾌﾗｸﾞもここで立てる
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetRightSettingDL = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "    
    xSql = xSql & " [MNT_業者食材一覧表示項目].[項目ID] "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[表示項目名] "
    xSql = xSql & " ,NULL "
    xSql = xSql & " ,ISNULL([M_業者食材一覧表示項目設定].[表示順], 0) "
    xSql = xSql & " ,[M_業者食材一覧表示項目設定].[出力ﾌｫｰﾏｯﾄ] "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[選択必須項目区分] "
    xSql = xSql & " FROM [M_業者食材一覧表示項目設定] "
    xSql = xSql & "     INNER JOIN [MNT_業者食材一覧表示項目] "
    xSql = xSql & "     ON  [MNT_業者食材一覧表示項目].[項目ID] = [M_業者食材一覧表示項目設定].[項目ID] "
    xSql = xSql & "     AND [M_業者食材一覧表示項目設定].[業者CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'業者CD…Numeric(8,0)
    xSql = xSql & " WHERE [MNT_業者食材一覧表示項目].[表示区分] IN (1,3) "
    xSql = xSql & "  AND  [M_業者食材一覧表示項目設定].[表示対象区分] = 2 "
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If CLng(apTokusyuFlg) = 0 Then
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '小数発注' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者小数発注' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If CLng(apTokusyuFlg2) = 0 Then
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "        
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注入数2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注入数3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用しない場合
    If apintUseSafetyFoodKubun = 0 Then
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '商品情報管理区分' "
    End If
        
    xSql = xSql & " ORDER BY [M_業者食材一覧表示項目設定].[表示順] " 
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apRight_Setting_Cnt, apRight_Setting_Tbl, "afGetRightSettingDL(koumoku_DL_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintDefault_ErrCd = 99
	Case SQL_DATA_NONE
	    '■設定表示項目一覧のデフォルトデータ取得（画面右）
	    If Not afGetRightDefaultDL(1) Then Exit Function
	    apDefaultFlg = true
	    afGetRightSettingDL = True
	Case Else
	    '■設定表示項目一覧のUNIONデータ取得（画面右）
	    If Not afGetRightSettingDL_Union() Then Exit Function
	    apDefaultFlg = false
		afGetRightSettingDL = True
	End Select
    
    Set xParameterList = Nothing
	
End Function
%>

<%
Function afGetRightSettingDL_Union()
'************************************************************************
'*  関数名      : Function afGetRightSettingDL_Union()
'*  機能概要    : 設定表示項目一覧のデータ取得(UNION)（画面右）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetRightSettingDL_Union = false
    
    Set xParameterList = New ParameterList    
    
    xSql = " SELECT inview.* FROM ( SELECT "    
    xSql = xSql & " [MNT_業者食材一覧表示項目].[項目ID] "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[表示項目名] "
    xSql = xSql & " ,NULL a "
    xSql = xSql & " ,ISNULL([M_業者食材一覧表示項目設定].[表示順], 0) b "
    xSql = xSql & " ,[M_業者食材一覧表示項目設定].[出力ﾌｫｰﾏｯﾄ] "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[選択必須項目区分] "
    xSql = xSql & " FROM [M_業者食材一覧表示項目設定] "
    xSql = xSql & "     INNER JOIN [MNT_業者食材一覧表示項目] "
    xSql = xSql & "     ON  [MNT_業者食材一覧表示項目].[項目ID] = [M_業者食材一覧表示項目設定].[項目ID] "
    xSql = xSql & "     AND [M_業者食材一覧表示項目設定].[業者CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'業者CD…Numeric(8,0)
    xSql = xSql & " WHERE [MNT_業者食材一覧表示項目].[表示区分] IN (1,3) "
    xSql = xSql & "  AND  [M_業者食材一覧表示項目設定].[表示対象区分] = 2 "
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If CLng(apTokusyuFlg) = 0 Then
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '小数発注' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者小数発注' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If CLng(apTokusyuFlg2) = 0 Then
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "        
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注入数2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注入数3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用しない場合
    If apintUseSafetyFoodKubun = 0 Then
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '商品情報管理区分' "
    End If
    
    xSql = xSql & " UNION SELECT a.項目ID,a.表示項目名,Null,ISNULL(a.DL表示順, 0),a.出力ﾌｫｰﾏｯﾄ,a.選択必須項目区分 "
    xSql = xSql & "     FROM  [MNT_業者食材一覧表示項目] AS a "
    xSql = xSql & "     LEFT JOIN [M_業者食材一覧表示項目設定] as b "
    xSql = xSql & "         ON a.[項目ID] = b.[項目ID] "
    xSql = xSql & "         AND b.業者CD = ? "
    xSql = xSql & "         AND a.表示区分 IN (1,3) "
    xSql = xSql & "         AND b.表示対象区分 = 2 "  
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'業者CD…Numeric(8,0)
    xSql = xSql & "     WHERE a.選択必須項目区分 = 1 "
    xSql = xSql & "         AND b.業者CD IS NULL "
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If CLng(apTokusyuFlg) = 0 Then
        xSql = xSql & "     AND a.TBL項目名 <> '小数発注' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者小数発注' "
        xSql = xSql & "     AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & "     AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & "     AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & "     AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & "     AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & "     AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & "     AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & "     AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & "     AND a.TBL項目名 <> '備考' "
        xSql = xSql & "     AND a.TBL項目名 <> '備考2' "
        xSql = xSql & "     AND a.TBL項目名 <> '備考3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者備考' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者備考2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If CLng(apTokusyuFlg2) = 0 Then
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者新単価開始日2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部新売価2' "        
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '新単価開始日2' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注入数2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位名称2' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注入数2' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位2' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位名称2' "
        xSql = xSql & "     AND a.TBL項目名 <> '備考2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者備考2' "
        
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者新単価開始日3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '新単価開始日3' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注入数3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位名称3' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注入数3' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位3' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位名称3' "
        xSql = xSql & "     AND a.TBL項目名 <> '備考3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者備考3' "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用しない場合
    If apintUseSafetyFoodKubun = 0 Then
        xSql = xSql & " AND a.TBL項目名 <> '商品情報管理区分' "
    End If
    
    xSql = xSql & " ) inview "
    xSql = xSql & " ORDER BY b " 
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apRight_Setting_Cnt, apRight_Setting_Tbl, "afGetRightSettingDL(koumoku_DL_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintDefault_ErrCd = 99
	Case SQL_DATA_NONE
	    apintDefault_ErrCd = 99
	Case Else
	    apDefaultFlg = false
		afGetRightSettingDL_Union = True
	End Select
    
    Set xParameterList = Nothing
	
End Function
%>