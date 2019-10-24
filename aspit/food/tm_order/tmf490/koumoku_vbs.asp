<!-- koumoku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%	
Sub asInitialize_Koumoku()
'************************************************************************
'*  関数名      : Function asInitialize_Koumoku()
'*  機能概要    : 項目設定画面の初期処理（画面）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*              : Rev 14.7.9   「商品情報管理更新権限区分」追加対応 by 森川
'************************************************************************
    
    '■食材特殊フォーマット使用フラグ（M_発注ｺﾝﾄﾛｰﾙ）による項目の表示制御
	If Not afGetFormat() Then Exit Sub
	
	'■N価利用区分による項目の表示制御
	If Not afGetFormat2() Then Exit Sub
	
	'■FDB(食の安心情報ｻｰﾋﾞｽ)使用区分による項目の表示制御
	If Not afGetSafetyFoodKubun(apintUseSafetyFoodKubun) Then Exit Sub
	
    '■表示項目一覧のデータ取得（画面左）
	If Not afGetLeftDefault() Then Exit Sub     'デフォルトデータ
	If Not afGetLeftSetting() Then Exit Sub     '設定済データ
	
	'■設定表示項目一覧のデータ取得（画面右）
	If Not afGetRightDefault(0) Then Exit Sub    'デフォルトデータ
	If Not afGetRightSetting() Then Exit Sub    '設定済データ
		
End Sub
%>

<!-- 特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ取得 -->
<%
Function afGetFormat()
'************************************************************************
'*  関数名      : Function afGetFormat()
'*  機能概要    : 食材特殊フォーマット使用フラグ（M_発注ｺﾝﾄﾛｰﾙ）による項目の表示制御
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()

    afGetFormat = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " 0 "
    xSql = xSql & " FROM [M_発注ｺﾝﾄﾛｰﾙ] "
    xSql = xSql & " LEFT JOIN [M_企業選択] "
    xSql = xSql & "        ON [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] = [M_企業選択].[企業CD] "
    xSql = xSql & " WHERE [M_企業選択].[仕入先CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)
      
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormat(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintDefault_ErrCd = 99
	Case SQL_DATA_NONE
	    apTokusyuFlg = "0"
		afGetFormat = True
	Case Else
	    apTokusyuFlg = "1"
		afGetFormat = True
	End Select
    
    Set xParameterList = Nothing
	
End Function
%>

<!-- N価フラグ取得 -->
<%
Function afGetFormat2()
'************************************************************************
'*  関数名      : Function afGetFormat2
'*  機能概要    : N価利用区分による項目の表示制御
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()

    afGetFormat2 = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [M_取引設定].[N価使用区分] "
    xSql = xSql & " FROM [M_取引設定] " 
    xSql = xSql & " WHERE [M_取引設定].[仕入先CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'業者CD…Numeric(8,0)
    xSql = xSql & " AND N価使用区分 = 1"
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormat2(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintDefault_ErrCd = 99
	Case SQL_DATA_NONE
	    apTokusyuFlg2 = "0"
		afGetFormat2 = True
	Case Else
	    apTokusyuFlg2 = "1"
		afGetFormat2 = True
	End Select
    
    Set xParameterList = Nothing
	
End Function
%>

<!-- 画面左(ﾃﾞﾌｫﾙﾄ) -->
<%
Function afGetLeftDefault()
'************************************************************************
'*  関数名      : Function afGetLeftDefault()
'*  機能概要    : 表示項目一覧のデフォルトデータ取得（画面左）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetLeftDefault = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & "  [MNT_業者食材一覧表示項目].[項目ID] "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[表示項目名] "
    xSql = xSql & " ,IsNull([MNT_業者食材一覧表示項目].[表示順],0) "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[表示固定区分] "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[項目説明ID] "
    xSql = xSql & " FROM  [MNT_業者食材一覧表示項目] "
    xSql = xSql & " WHERE [MNT_業者食材一覧表示項目].[表示区分] IN (1,2) "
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
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apLeft_Default_Cnt, apLeft_Default_Tbl, "afGetLeftDefault(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Case SQL_NG         apintDefault_ErrCd = 99      
	    Case SQL_DATA_NONE  apintDefault_ErrCd = 5
	    Case Else           afGetLeftDefault = True
	End Select
    
    Set xParameterList = Nothing
	
End Function
%>

<!-- 画面左(設定済) -->
<%
Function afGetLeftSetting()
'************************************************************************
'*  関数名      : Function afGetLeftSetting()
'*  機能概要    : 表示項目一覧の設定済データ取得（画面左）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetLeftSetting = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & "  [MNT_業者食材一覧表示項目].[項目ID] "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[表示項目名] "
    xSql = xSql & " ,IsNull([M_業者食材一覧表示項目設定].[項目ID],0) "
    xSql = xSql & " ,[M_業者食材一覧表示項目設定].[表示固定区分] "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[項目説明ID] "
    xSql = xSql & " FROM [MNT_業者食材一覧表示項目] "
    xSql = xSql & "     LEFT JOIN [M_業者食材一覧表示項目設定] "
    xSql = xSql & "     ON  [MNT_業者食材一覧表示項目].[項目ID] = [M_業者食材一覧表示項目設定].[項目ID] "
    xSql = xSql & "     AND [M_業者食材一覧表示項目設定].[業者CD] = ? "
    xSql = xSql & "     AND [M_業者食材一覧表示項目設定].[表示対象区分] = 1 "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'業者CD…Numeric(8,0)
    xSql = xSql & " WHERE [MNT_業者食材一覧表示項目].[表示区分] IN (1,2) "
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
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apLeft_Setting_Cnt, apLeft_Setting_Tbl, "afGetLeftSetting(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Case SQL_NG         
            apintDefault_ErrCd = 99
        Case SQL_DATA_NONE
            afGetLeftSetting = True
        Case Else
            afGetLeftSetting = True
	End Select
    
    Set xParameterList = Nothing
	
End Function
%>

<!-- 画面右(ﾃﾞﾌｫﾙﾄ) -->
<%
Function afGetRightDefault(vMode)
'************************************************************************
'*  関数名      : Function afGetRightDefault()
'*  機能概要    : 設定表示項目一覧のデフォルトデータ取得（画面右）
'*  引数        : vMode  0:ﾃﾞﾌｫﾙﾄﾘｽﾄ作成    1:設定済ﾘｽﾄ作成
'*  備考        : 
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetRightDefault = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [MNT_業者食材一覧表示項目].[項目ID] "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[表示項目名] "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[表示固定区分] "
    xSql = xSql & " ,0"
    xSql = xSql & " FROM    [MNT_業者食材一覧表示項目] "
    xSql = xSql & " WHERE   [MNT_業者食材一覧表示項目].[表示区分] IN (1,2) "
    xSql = xSql & "  AND    [MNT_業者食材一覧表示項目].[表示順] > 0 "
    xSql = xSql & "  AND    [MNT_業者食材一覧表示項目].[表示対象区分] IN (0,1) "
    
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
    
    xSql = xSql & " ORDER BY [MNT_業者食材一覧表示項目].[表示順] "
    
    If vMode = 0 Then
        Select Case cfMkArraySearchData_Param(xSql, xParameterList, apRight_Default_Cnt, apRight_Default_Tbl, "afGetRightDefault(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
            Case SQL_NG         apintDefault_ErrCd = 99
	        Case SQL_DATA_NONE  apintDefault_ErrCd = 5
	        Case Else   		afGetRightDefault = True
	    End Select
    Else
        Select Case cfMkArraySearchData_Param(xSql, xParameterList, apRight_Setting_Cnt, apRight_Setting_Tbl, "afGetRightDefault(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
            Case SQL_NG         apintDefault_ErrCd = 99
	        Case SQL_DATA_NONE  apintDefault_ErrCd = 5
	        Case Else   		afGetRightDefault = True
	    End Select
	End If
    
    Set xParameterList = Nothing
	
End Function
%>

<%
Function afGetRightSetting()
'************************************************************************
'*  関数名      : Function afGetRightSetting()
'*  機能概要    : 設定表示項目一覧のデータ取得（画面右）
'*  引数        : 無し
'*  備考        : ﾃﾞﾌｫﾙﾄ表示ﾌﾗｸﾞもここで立てる
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetRightSetting = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [MNT_業者食材一覧表示項目].[項目ID] "
    xSql = xSql & " ,[MNT_業者食材一覧表示項目].[表示項目名] "
    xSql = xSql & " ,[M_業者食材一覧表示項目設定].[表示固定区分] "
    xSql = xSql & " ,ISNULL([M_業者食材一覧表示項目設定].[表示順], 0) "
    xSql = xSql & " FROM [M_業者食材一覧表示項目設定] "
    xSql = xSql & "     INNER JOIN [MNT_業者食材一覧表示項目] "
    xSql = xSql & "     ON  [MNT_業者食材一覧表示項目].[項目ID] = [M_業者食材一覧表示項目設定].[項目ID] "
    xSql = xSql & "     AND [M_業者食材一覧表示項目設定].[業者CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'業者CD…Numeric(8,0)
    xSql = xSql & " WHERE [MNT_業者食材一覧表示項目].[表示区分] IN (1,2) "
    xSql = xSql & "  AND  [MNT_業者食材一覧表示項目].[項目ID] > 0 "
    xSql = xSql & "  AND  [M_業者食材一覧表示項目設定].[表示対象区分] = 1 "
    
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
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apRight_Setting_Cnt, apRight_Setting_Tbl, "afGetRightSetting(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintDefault_ErrCd = 99
	Case SQL_DATA_NONE
	    '■設定表示項目一覧のデフォルトデータ取得（画面右）
	    If Not afGetRightDefault(1) Then Exit Function
	    apDefaultFlg = true
	    afGetRightSetting = True
	Case Else
	    apDefaultFlg = false
		afGetRightSetting = True
	End Select
    
    Set xParameterList = Nothing
	
End Function



%>
