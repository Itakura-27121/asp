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
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'************************************************************************
	
	'■ダウンロードファイル表示設定データの取得（ヘッダ出力ありなし）
	If Not afGetHeaderDefaultDL() Then Exit Sub   'デフォルトデータ
	If Not afGetHeaderSettingDL() Then Exit Sub   '設定済データ
    
    '■食材特殊フォーマット使用フラグ（M_発注基本）による項目の表示制御
	If Not afGetFormatDL() Then Exit Sub
	
	'■食材特殊フォーマット使用フラグ（M_発注ｺﾝﾄﾛｰﾙ）による項目の表示制御
	If Not afGetFormatDL2() Then Exit Sub
    
    '■食材特殊フォーマット使用フラグ（M_発注基本[食材親CD]）による項目の表示制御
	If Not afGetFormatDL3() Then Exit Sub
	
	'■N価利用区分による項目の表示制御
	If Not afGetFormatDL4() Then Exit Sub
	
	'■食の安心情報ｻｰﾋﾞｽ使用区分による項目の表示制御
	If Not afGetSafetyFoodKubun(apintUseSafetyFoodKubun) Then Exit Sub
	
    '■表示項目一覧のデータ取得（画面左）
	If Not afGetLeftDefaultDL() Then Exit Sub     'デフォルトデータ
	If Not afGetLeftSettingDL() Then Exit Sub     '設定済データ
	
	'■設定表示項目一覧のデータ取得（画面右）
	If Not afGetRightDefaultDL(0) Then Exit Sub    'デフォルトデータ
	If Not afGetRightSettingDL() Then Exit Sub    '設定済データ
		
End Sub

%>
<!-- ﾍｯﾀﾞｰ有無ﾌﾗｸﾞ取得 -->
<%
Function afGetHeaderDefaultDL()
'************************************************************************
'*  関数名      : Function afGetHeaderDefaultDL()
'*  機能概要    : ヘッダー出力区分のデフォルト値取得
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

    afGetHeaderDefaultDL = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [MNT_企業食材一覧表示項目].[表示順] "
    xSql = xSql & " FROM [MNT_企業食材一覧表示項目] " 
    xSql = xSql & " WHERE [MNT_企業食材一覧表示項目].[項目ID] = 0 "  

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetHeaderDefaultDL(koumoku_DL_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    apHeaderDefaultFlg = xTempTbl(0,0)
		afGetHeaderDefaultDL = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = 99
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

<%
Function afGetHeaderSettingDL()
'************************************************************************
'*  関数名      : Function afGetHeaderSettingDL()
'*  機能概要    : ヘッダー出力区分の設定値取得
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

    afGetHeaderSettingDL = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [M_企業食材一覧表示項目設定].[表示順] "
    xSql = xSql & " FROM [M_企業食材一覧表示項目設定] " 
    xSql = xSql & " WHERE [M_企業食材一覧表示項目設定].[企業CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " AND [M_企業食材一覧表示項目設定].[項目ID] = 0 "  

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetHeaderSettingDL(koumoku_DL_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    apHeaderSetteingFlg = xTempTbl(0,0)
		afGetHeaderSettingDL = True
    Case SQL_DATA_NONE
		afGetHeaderSettingDL = True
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

<!-- 特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ取得 -->
<%
Function afGetFormatDL()
'************************************************************************
'*  関数名      : Function afGetFormatDL()
'*  機能概要    : 食材特殊フォーマット使用フラグの取得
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

    afGetFormatDL = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [M_発注基本].[食材特殊フォーマット使用フラグ] "
    xSql = xSql & " FROM [M_発注基本] " 
    xSql = xSql & " WHERE [M_発注基本].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormatDL(koumoku_DL_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    apTokusyuFlg = xTempTbl(0,0)
		afGetFormatDL = True
    Case SQL_DATA_NONE
	    apTokusyuFlg = "0"
		afGetFormatDL = True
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
Function afGetFormatDL2()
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

    afGetFormatDL2 = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " 0 "
    xSql = xSql & " FROM [M_発注ｺﾝﾄﾛｰﾙ] " 
    xSql = xSql & " WHERE [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormatDL2(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    apTokusyuFlg2 = "1"
		afGetFormatDL2 = True
    Case SQL_DATA_NONE
	    apTokusyuFlg2 = "0"
		afGetFormatDL2 = True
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
Function afGetFormatDL3()
'************************************************************************
'*  関数名      : Function afGetFormatDL3()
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

    afGetFormatDL3 = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [M_発注基本].[食材親ｺｰﾄﾞ使用区分] "
    xSql = xSql & " FROM [M_発注基本] " 
    xSql = xSql & " WHERE [M_発注基本].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormatDL3(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    apTokusyuFlg3 = xTempTbl(0,0)
		afGetFormatDL3 = True
    Case SQL_DATA_NONE
	    apTokusyuFlg3 = "0"
		afGetFormatDL3 = True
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
Function afGetFormatDL4()
'************************************************************************
'*  関数名      : Function afGetFormatDL4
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

    afGetFormatDL4 = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [M_取引設定].[N価使用区分] "
    xSql = xSql & " FROM [M_取引設定] " 
    xSql = xSql & " WHERE [M_取引設定].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " AND N価使用区分 = 1"

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormatDL4(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    apTokusyuFlg4 = "1"
		afGetFormatDL4 = True
    Case SQL_DATA_NONE
	    apTokusyuFlg4 = "0"
		afGetFormatDL4 = True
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
Function afGetLeftDefaultDL()
'************************************************************************
'*  関数名      : Function afGetLeftDefaultDL()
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

    afGetLeftDefaultDL = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & "  [MNT_企業食材一覧表示項目].[項目ID] "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[TBL項目名] "
    xSql = xSql & " ,IsNull([MNT_企業食材一覧表示項目].[DL表示順],0) "
    xSql = xSql & " , NULL "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[項目説明ID] "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[選択必須項目区分] "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[出力ﾌｫｰﾏｯﾄ] "
    xSql = xSql & " FROM  [MNT_企業食材一覧表示項目] "
    xSql = xSql & " WHERE [MNT_企業食材一覧表示項目].[表示区分] IN (1,3) "
    xSql = xSql & "   AND [MNT_企業食材一覧表示項目].[項目ID] > 0 "

    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If apTokusyuFlg = "1" Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> 'ロス管理対象区分' "
    ElseIf apTokusyuFlg <> "2" Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '自社管理項目' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> 'ロス管理対象区分' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If apTokusyuFlg2 = "0" Then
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
    If apTokusyuFlg3 = "0" Then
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

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apLeft_Default_Cnt, apLeft_Default_Tbl, "afGetLeftDefaultDL(koumoku_DL_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetLeftDefaultDL = True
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
Function afGetLeftSettingDL()
'************************************************************************
'*  関数名      : Function afGetLeftSettingDL()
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

    afGetLeftSettingDL = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & "  [MNT_企業食材一覧表示項目].[項目ID] "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[TBL項目名] "
    xSql = xSql & " ,IsNull([M_企業食材一覧表示項目設定].[項目ID],0) "
    xSql = xSql & " , NULL "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[項目説明ID] "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[選択必須項目区分] "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[出力ﾌｫｰﾏｯﾄ] "
    xSql = xSql & " FROM [MNT_企業食材一覧表示項目] "
    xSql = xSql & "     LEFT JOIN [M_企業食材一覧表示項目設定] "
    xSql = xSql & "     ON  [MNT_企業食材一覧表示項目].[項目ID] = [M_企業食材一覧表示項目設定].[項目ID] "
    xSql = xSql & "     AND [M_企業食材一覧表示項目設定].[企業CD] = ? "
    xSql = xSql & "     AND [M_企業食材一覧表示項目設定].[表示対象区分] = 2 "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " WHERE [MNT_企業食材一覧表示項目].[表示区分] IN (1,3) "
    xSql = xSql & "   AND [MNT_企業食材一覧表示項目].[項目ID] > 0 "    

    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If apTokusyuFlg = "1" Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> 'ロス管理対象区分' "
    ElseIf apTokusyuFlg <> "2" Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '自社管理項目' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> 'ロス管理対象区分' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If apTokusyuFlg2 = "0" Then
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
    If apTokusyuFlg3 = "0" Then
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

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apLeft_Setting_Cnt, apLeft_Setting_Tbl, "afGetLeftSettingDL(koumoku_DL_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
            afGetLeftSettingDL = True
    Case SQL_DATA_NONE
            afGetLeftSettingDL = True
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
Function afGetRightDefaultDL(vMode)
'************************************************************************
'*  関数名      : Function afGetRightDefaultDL()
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

    afGetRightDefaultDL = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [MNT_企業食材一覧表示項目].[項目ID] "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[TBL項目名] "
    xSql = xSql & " ,NULL "
    xSql = xSql & " ,0"
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[出力ﾌｫｰﾏｯﾄ] "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[選択必須項目区分]"

    xSql = xSql & " FROM    [MNT_企業食材一覧表示項目] "
    xSql = xSql & " WHERE   [MNT_企業食材一覧表示項目].[表示対象区分] IN (0,2) "    
    xSql = xSql & "  AND    [MNT_企業食材一覧表示項目].[表示区分] IN (1,3) "
    xSql = xSql & "  AND    [MNT_企業食材一覧表示項目].[DL表示順] > 0 "    
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If apTokusyuFlg = "1" Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> 'ロス管理対象区分' "
    ElseIf apTokusyuFlg <> "2" Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '自社管理項目' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> 'ロス管理対象区分' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If apTokusyuFlg2 = "0" Then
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
    If apTokusyuFlg3 = "0" Then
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
    
    xSql = xSql & " ORDER BY [MNT_企業食材一覧表示項目].[DL表示順] "
    
    If vMode = 0 Then
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apRight_Default_Cnt, apRight_Default_Tbl, "afGetRightDefaultDL(koumoku_DL_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            afGetRightDefaultDL = True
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
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apRight_Setting_Cnt, apRight_Setting_Tbl, "afGetRightDefaultDL(koumoku_DL_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            afGetRightDefaultDL = True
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
Function afGetRightSettingDL()
'************************************************************************
'*  関数名      : Function afGetRightSettingDL()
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

    afGetRightSettingDL = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "    
    xSql = xSql & " [MNT_企業食材一覧表示項目].[項目ID] "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[TBL項目名] "
    xSql = xSql & " ,NULL "
    xSql = xSql & " ,ISNULL([M_企業食材一覧表示項目設定].[表示順], 0) "
    xSql = xSql & " ,[M_企業食材一覧表示項目設定].[出力ﾌｫｰﾏｯﾄ] "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[選択必須項目区分] "
    xSql = xSql & " FROM [M_企業食材一覧表示項目設定] "
    xSql = xSql & "     INNER JOIN [MNT_企業食材一覧表示項目] "
    xSql = xSql & "     ON  [MNT_企業食材一覧表示項目].[項目ID] = [M_企業食材一覧表示項目設定].[項目ID] "
    xSql = xSql & "     AND [M_企業食材一覧表示項目設定].[企業CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " WHERE [MNT_企業食材一覧表示項目].[表示区分] IN (1,3) "
    xSql = xSql & "  AND  [M_企業食材一覧表示項目設定].[表示順] > 0 "
    xSql = xSql & "  AND  [M_企業食材一覧表示項目設定].[表示対象区分] = 2 "    
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If apTokusyuFlg = "1" Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> 'ロス管理対象区分' "
    ElseIf apTokusyuFlg <> "2" Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '自社管理項目' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> 'ロス管理対象区分' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If apTokusyuFlg2 = "0" Then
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
    If apTokusyuFlg3 = "0" Then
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

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apRight_Setting_Cnt, apRight_Setting_Tbl, "afGetRightSettingDL(koumoku_DL_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    '■設定表示項目一覧のUNIONデータ取得（画面右）
	    If Not afGetRightSettingDL_Union() Then Exit Function
	    apDefaultFlg = false
		afGetRightSettingDL = True
    Case SQL_DATA_NONE
	    '■設定表示項目一覧のデフォルトデータ取得（画面右）
	    If Not afGetRightDefaultDL(1) Then Exit Function
	    apDefaultFlg = true
	    afGetRightSettingDL = True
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

<%
Function afGetRightSettingDL_Union()
'************************************************************************
'*  関数名      : Function afGetRightSettingDL_Union()
'*  機能概要    : 設定表示項目一覧のデータ取得(UNION)（画面右）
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

    afGetRightSettingDL_Union = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT inview.* FROM ( SELECT "    
    xSql = xSql & " [MNT_企業食材一覧表示項目].[項目ID] "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[TBL項目名] "
    xSql = xSql & " ,NULL a "
    xSql = xSql & " ,ISNULL([M_企業食材一覧表示項目設定].[表示順], 0) b "
    xSql = xSql & " ,[M_企業食材一覧表示項目設定].[出力ﾌｫｰﾏｯﾄ] "
    xSql = xSql & " ,[MNT_企業食材一覧表示項目].[選択必須項目区分] "
    xSql = xSql & " FROM [M_企業食材一覧表示項目設定] "
    xSql = xSql & "     INNER JOIN [MNT_企業食材一覧表示項目] "
    xSql = xSql & "     ON  [MNT_企業食材一覧表示項目].[項目ID] = [M_企業食材一覧表示項目設定].[項目ID] "
    xSql = xSql & "     AND [M_企業食材一覧表示項目設定].[企業CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " WHERE [MNT_企業食材一覧表示項目].[表示区分] IN (1,3) "
    xSql = xSql & "  AND  [M_企業食材一覧表示項目設定].[表示順] > 0 "
    xSql = xSql & "  AND  [M_企業食材一覧表示項目設定].[表示対象区分] = 2 "    
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If apTokusyuFlg = "1" Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> 'ロス管理対象区分' "
    ElseIf apTokusyuFlg <> "2" Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '自社管理項目' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> 'ロス管理対象区分' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If apTokusyuFlg2 = "0" Then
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
    If apTokusyuFlg3 = "0" Then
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
    
    xSql = xSql & " UNION SELECT a.項目ID,a.TBL項目名,Null,ISNULL(a.DL表示順, 0),a.出力ﾌｫｰﾏｯﾄ,a.選択必須項目区分 "
    xSql = xSql & "     FROM  [MNT_企業食材一覧表示項目] AS a "
    xSql = xSql & "     LEFT JOIN [M_企業食材一覧表示項目設定] as b "
    xSql = xSql & "         ON a.[項目ID] = b.[項目ID] "
    xSql = xSql & "         AND b.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)    
    xSql = xSql & "         AND a.表示区分 IN (1,3) "
    xSql = xSql & "         AND b.表示対象区分 = 2 "
    
    xSql = xSql & "     WHERE a.選択必須項目区分 = 1 "
    xSql = xSql & "         AND b.企業CD IS NULL "    
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If apTokusyuFlg = "1" Then
        xSql = xSql & "     AND a.TBL項目名 <> 'ロス管理対象区分' "
    ElseIf apTokusyuFlg <> "2" Then
        xSql = xSql & "     AND a.TBL項目名 <> '自社管理項目' "
        xSql = xSql & "     AND a.TBL項目名 <> 'ロス管理対象区分' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If apTokusyuFlg2 = "0" Then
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
        xSql = xSql & "     AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & "     AND a.TBL項目名 <> '備考' "
        xSql = xSql & "     AND a.TBL項目名 <> '備考2' "
        xSql = xSql & "     AND a.TBL項目名 <> '備考3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者備考' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者備考2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ3により判断
    If apTokusyuFlg3 = "0" Then
        xSql = xSql & "     AND a.TBL項目名 <> '食材親CD' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ4により判断
    If Cint(apTokusyuFlg4) = 0 Then
        xSql = xSql & "     AND a.TBL項目名 <> '本部旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '新単価開始日2' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注入数2' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位2' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位名称2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者新単価開始日2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注入数2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位名称2' "
        xSql = xSql & "     AND a.TBL項目名 <> '備考2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者備考2' "
        
        xSql = xSql & "     AND a.TBL項目名 <> '本部旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '新単価開始日3' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注入数3' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位3' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位名称3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者新単価開始日3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注入数3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位名称3' "
        xSql = xSql & "     AND a.TBL項目名 <> '備考3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者備考3' "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用しない場合
    If apintUseSafetyFoodKubun = 0 Then
        xSql = xSql & " AND a.TBL項目名 <> '商品情報管理区分' "
    End If
    
    xSql = xSql & " ) inview "
    xSql = xSql & " ORDER BY b " 

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apRight_Setting_Cnt, apRight_Setting_Tbl, "afGetRightSettingDL(koumoku_DL_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    apDefaultFlg = false
		afGetRightSettingDL_Union = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = 99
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
