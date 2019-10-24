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
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************

    '■食材特殊フォーマット使用フラグ（M_発注基本[特殊ﾌｫｰﾏｯﾄ]）による項目の表示制御
	 If Not afGetFormat() Then Exit Sub
	
	'■食材特殊フォーマット使用フラグ（M_発注ｺﾝﾄﾛｰﾙ）による項目の表示制御
	If Not afGetFormat2() Then Exit Sub
	
	'■食材特殊フォーマット使用フラグ（M_発注基本[食材親CD]）による項目の表示制御
	If Not afGetFormat3() Then Exit Sub
    
    '■N価利用区分による項目の表示制御
	If Not afGetFormat4() Then Exit Sub
	
	'■食の安心情報ｻｰﾋﾞｽ使用区分による項目の表示制御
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
'*  機能概要    : 食材特殊フォーマット使用フラグ（M_発注基本）による項目の表示制御
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode

    afGetFormat = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [M_発注基本].[食材特殊フォーマット使用フラグ] "
    xSql = xSql & " FROM [M_発注基本] " 
    xSql = xSql & " WHERE [M_発注基本].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormat(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    apTokusyuFlg = xTempTbl(0,0)
		afGetFormat = True
    Case SQL_DATA_NONE
	    apTokusyuFlg = "0"
		afGetFormat = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select
    
    Set xParameterList = Nothing
	
End Function
%>

<!-- 特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2取得 -->
<%
Function afGetFormat2()
'************************************************************************
'*  関数名      : Function afGetFormat()
'*  機能概要    : 食材特殊フォーマット使用フラグ2（M_発注ｺﾝﾄﾛｰﾙ）による項目の表示制御
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode

    afGetFormat2 = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " 0 "
    xSql = xSql & " FROM [M_発注ｺﾝﾄﾛｰﾙ] " 
    xSql = xSql & " WHERE [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormat2(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    apTokusyuFlg2 = "1"
		afGetFormat2 = True
    Case SQL_DATA_NONE
	    apTokusyuFlg2 = "0"
		afGetFormat2 = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select

    Set xParameterList = Nothing
	
End Function
%>

<!-- 特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ3取得 -->
<%
Function afGetFormat3()
'************************************************************************
'*  関数名      : Function afGetFormat3()
'*  機能概要    : 食材特殊フォーマット使用フラグ3（M_発注基本）による項目の表示制御
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode

    afGetFormat3 = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [M_発注基本].[食材親ｺｰﾄﾞ使用区分] "
    xSql = xSql & " FROM [M_発注基本] " 
    xSql = xSql & " WHERE [M_発注基本].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormat3(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    apTokusyuFlg3 = xTempTbl(0,0)
		afGetFormat3 = True
    Case SQL_DATA_NONE
	    apTokusyuFlg3 = "0"
		afGetFormat3 = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select
    
    Set xParameterList = Nothing
	
End Function
%>

<!-- 特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ4取得 -->
<%
Function afGetFormat4()
'************************************************************************
'*  関数名      : Function afGetFormat4
'*  機能概要    : N価利用区分による項目の表示制御
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode

    afGetFormat4 = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [M_取引設定].[N価使用区分] "
    xSql = xSql & " FROM [M_取引設定] " 
    xSql = xSql & " WHERE [M_取引設定].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " AND N価使用区分 = 1"

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormat4(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    apTokusyuFlg4 = "1"
		afGetFormat4 = True
    Case SQL_DATA_NONE
	    apTokusyuFlg4 = "0"
		afGetFormat4 = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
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
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode

    afGetLeftDefault = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & "  [MNT_企業食材一覧表示項目].[項目ID] "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[表示項目名] "
    xSql = xSql & " ,IsNull([MNT_企業食材一覧表示項目].[表示順],0) "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[表示固定区分] "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[項目説明ID] "
    xSql = xSql & " FROM  [MNT_企業食材一覧表示項目] "
    xSql = xSql & " WHERE [MNT_企業食材一覧表示項目].[表示区分] IN (1,2) "
    xSql = xSql & "   AND [MNT_企業食材一覧表示項目].[項目ID] > 0 "
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If Cint(apTokusyuFlg) = 1 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[表示項目名] <> 'ロス管理対象区分' "
    ElseIf Cint(apTokusyuFlg) <> 2 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[表示項目名] <> '自社管理項目' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[表示項目名] <> 'ロス管理対象区分' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If Cint(apTokusyuFlg2) = 0 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '小数発注' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者小数発注' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ3により判断
    If Cint(apTokusyuFlg3) = 0 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '食材親CD' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ4により判断
    If Cint(apTokusyuFlg4) = 0 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用しない場合
    If apintUseSafetyFoodKubun = 0 Then
        xSql = xSql & " AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '商品情報管理区分' "
    End If
    
    xSql = xSql & " ORDER BY [MNT_企業食材一覧表示項目].[項目ID] "  

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apLeft_Default_Cnt, apLeft_Default_Tbl, "afGetLeftDefault(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetLeftDefault = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = 5
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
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
'*	戻り値		: True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode

    afGetLeftSetting = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & "  [MNT_企業食材一覧表示項目].[項目ID] "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[表示項目名] "
    xSql = xSql & " ,IsNull([M_企業食材一覧表示項目設定].[項目ID],0) "
    xSql = xSql & " ,[M_企業食材一覧表示項目設定].[表示固定区分] "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[項目説明ID] "
    xSql = xSql & " FROM [MNT_企業食材一覧表示項目] "
    xSql = xSql & "     LEFT JOIN [M_企業食材一覧表示項目設定] "
    xSql = xSql & "     ON  [MNT_企業食材一覧表示項目].[項目ID] = [M_企業食材一覧表示項目設定].[項目ID] "
    xSql = xSql & "     AND [M_企業食材一覧表示項目設定].[企業CD] = ? "
    xSql = xSql & "     AND [M_企業食材一覧表示項目設定].[表示対象区分] = 1 "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " WHERE [MNT_企業食材一覧表示項目].[表示区分] IN (1,2) "
    xSql = xSql & "   AND [MNT_企業食材一覧表示項目].[項目ID] > 0 "    
       
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If Cint(apTokusyuFlg) = 1 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[表示項目名] <> 'ロス管理対象区分' "
    ElseIf Cint(apTokusyuFlg) <> 2 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[表示項目名] <> '自社管理項目' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[表示項目名] <> 'ロス管理対象区分' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If Cint(apTokusyuFlg2) = 0 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '小数発注' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者小数発注' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ3により判断
    If Cint(apTokusyuFlg3) = 0 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '食材親CD' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ4により判断
    If Cint(apTokusyuFlg4) = 0 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用しない場合
    If apintUseSafetyFoodKubun = 0 Then
        xSql = xSql & " AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '商品情報管理区分' "
    End If
    
    xSql = xSql & " ORDER BY [MNT_企業食材一覧表示項目].[項目ID] "  

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apLeft_Setting_Cnt, apLeft_Setting_Tbl, "afGetLeftSetting(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetLeftSetting = True
    Case SQL_DATA_NONE
        afGetLeftSetting = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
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
'*	戻り値		: True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode

    afGetRightDefault = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [MNT_企業食材一覧表示項目].[項目ID] "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[表示項目名] "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[表示固定区分] "
    xSql = xSql & " ,0"
    xSql = xSql & " FROM    [MNT_企業食材一覧表示項目] "
    xSql = xSql & " WHERE   [MNT_企業食材一覧表示項目].[表示区分] IN (1,2) "    
    xSql = xSql & "  AND    [MNT_企業食材一覧表示項目].[表示対象区分] IN (0,1) "
    xSql = xSql & "  AND    [MNT_企業食材一覧表示項目].[表示順] > 0 "
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If Cint(apTokusyuFlg) = 1 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[表示項目名] <> 'ロス管理対象区分' "
    ElseIf Cint(apTokusyuFlg) <> 2 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[表示項目名] <> '自社管理項目' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[表示項目名] <> 'ロス管理対象区分' "        
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If Cint(apTokusyuFlg2) = 0 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '小数発注' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者小数発注' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ3により判断
    If Cint(apTokusyuFlg3) = 0 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '食材親CD' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ4により判断
    If Cint(apTokusyuFlg4) = 0 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用しない場合
    If apintUseSafetyFoodKubun = 0 Then
        xSql = xSql & " AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '商品情報管理区分' "
    End If
    
    xSql = xSql & " ORDER BY [MNT_企業食材一覧表示項目].[表示順] "
    
    If vMode = 0 Then
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apRight_Default_Cnt, apRight_Default_Tbl, "afGetRightDefault(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            afGetRightDefault = True
        Case SQL_DATA_NONE
            apintDefault_ErrCd = 5
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintDefault_ErrCd = 99
            End If
        End Select
    Else
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apRight_Setting_Cnt, apRight_Setting_Tbl, "afGetRightDefault(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            afGetRightDefault = True
        Case SQL_DATA_NONE
            apintDefault_ErrCd = 5
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintDefault_ErrCd = 99
            End If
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
'*	戻り値		: True:正常時、False:異常時
'*  備考        : ﾃﾞﾌｫﾙﾄ表示ﾌﾗｸﾞもここで立てる
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode

    afGetRightSetting = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [MNT_企業食材一覧表示項目].[項目ID] "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[表示項目名] "
    xSql = xSql & " ,[M_企業食材一覧表示項目設定].[表示固定区分] "
    xSql = xSql & " ,ISNULL([M_企業食材一覧表示項目設定].[表示順], 0) "
    xSql = xSql & " FROM [M_企業食材一覧表示項目設定] "
    xSql = xSql & "     INNER JOIN [MNT_企業食材一覧表示項目] "
    xSql = xSql & "     ON  [MNT_企業食材一覧表示項目].[項目ID] = [M_企業食材一覧表示項目設定].[項目ID] "
    xSql = xSql & "     AND [M_企業食材一覧表示項目設定].[企業CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " WHERE [MNT_企業食材一覧表示項目].[表示区分] IN (1,2) "
    xSql = xSql & "  AND  [MNT_企業食材一覧表示項目].[項目ID] > 0 "
    xSql = xSql & "  AND  [M_企業食材一覧表示項目設定].[表示対象区分] = 1 "

    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If Cint(apTokusyuFlg) = 1 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[表示項目名] <> 'ロス管理対象区分' "
    ElseIf Cint(apTokusyuFlg) <> 2 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[表示項目名] <> '自社管理項目' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[表示項目名] <> 'ロス管理対象区分' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If Cint(apTokusyuFlg2) = 0 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '小数発注' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者小数発注' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ3により判断
    If Cint(apTokusyuFlg3) = 0 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '食材親CD' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ4により判断
    If Cint(apTokusyuFlg4) = 0 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用しない場合
    If apintUseSafetyFoodKubun = 0 Then
        xSql = xSql & " AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '商品情報管理区分' "
    End If
    
    xSql = xSql & " ORDER BY [M_企業食材一覧表示項目設定].[表示順] " 

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apRight_Setting_Cnt, apRight_Setting_Tbl, "afGetRightSetting(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    apDefaultFlg = false
		afGetRightSetting = True
    Case SQL_DATA_NONE
	    '■設定表示項目一覧のデフォルトデータ取得（画面右）
	    If Not afGetRightDefault(1) Then Exit Function
	    apDefaultFlg = true
	    afGetRightSetting = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select
    
    Set xParameterList = Nothing
	
End Function



%>
