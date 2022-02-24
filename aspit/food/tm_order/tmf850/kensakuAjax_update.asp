<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmf850/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_update.asp
'*  機能概要    : 登録(更新)処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'*  　　　　    : Rev 16.03.01 No.15_068 配送部門の振替伝票制御 by 江崎
'*  　　　　    : Rev 16.05.09 No.16_009 棚卸入力検索条件(半製品）追加 by 江崎
'*  　　　　    : Rev 16.05.30 No.16_007 ホンダ開発(病院給食) 備考追加 by 佐藤
'*              : Rev 17.9.25  【保守対応】旧→新在庫への切替時タイムアウトエラー改善(help-1542) by 末永
'*              : Rev 19.9.4 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'*              : Rev 22.2.22 No.240  棚卸入力における半製品の評価単価自動更新（s-1100） by 川上
'************************************************************************
    Dim UpdateFlg                           '登録(更新)判定用flg
    Dim xCurTankaCalcKubunMethod            '単価計算区分(既存設定)
    Dim xCurTankaCalcKubunHanSeihinMethod   '単価計算区分_半製品(既存設定)
    Dim xCurDataTransferflg                 'データ移行済みフラグ(既存設定)

    UpdateFlg = 0

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfValidateSessionConnection) Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                                = apRequestDataMap.GetStr("strLogName")
    apstrShimeYear                              = apRequestDataMap.GetStr("strShimeYear")
    apstrShimeMonth                             = apRequestDataMap.GetStr("strShimeMonth")
    apstrShimeYearSel                           = apRequestDataMap.GetStr("strShimeYearSel")
    apstrShimeMonthSel                          = apRequestDataMap.GetStr("strShimeMonthSel")
    apintchkTargetTankaAraigae                  = apRequestDataMap.GetStr("intchkTargetTankaAraigae")
    apintTanaorosiSyokuzaiMethod                = apRequestDataMap.GetStr("intTanaorosiSyokuzaiMethod")
    apintKeihiKamokuMethod                      = apRequestDataMap.GetStr("intKeihiKamokuMethod")
    apintTankaCalcUnitMethod                    = apRequestDataMap.GetStr("intTankaCalcUnitMethod")
    apintTankaCalcKubunMethod                   = apRequestDataMap.GetStr("intTankaCalcKubunMethod")
    apintTankaCalcKubunHanSeihinMethod          = apRequestDataMap.GetStr("intTankaCalcKubunHanSeihinMethod")
    apintTankaCalcDetailMethod                  = apRequestDataMap.GetStr("intTankaCalcDetailMethod")
    apintTankaCalcDetailMethodMonth             = apRequestDataMap.GetStr("intTankaCalcDetailMethodMonth")
    apintTanaorosiImplementUnitMethod           = apRequestDataMap.GetStr("intTanaorosiImplementUnitMethod")
    apintTanaorosiImplementKubunMethod          = apRequestDataMap.GetStr("intTanaorosiImplementKubunMethod")
    apintTanaorosiCalUseKubunMethod             = apRequestDataMap.GetStr("intTanaorosiCalUseKubunMethod")
    apintTanaorosiEndMonthKubunMethod           = apRequestDataMap.GetStr("intTanaorosiEndMonthKubunMethod")
    apintchkTanaorosiOnlyEndMonth               = apRequestDataMap.GetStr("intchkTanaorosiOnlyEndMonth")
    apintTanaorosiWeekKubunMethod               = apRequestDataMap.GetStr("intTanaorosiWeekKubunMethod")
    apintChkTanaorosiYoubi_1                    = apRequestDataMap.GetStr("intChkTanaorosiYoubi_1")
    apintChkTanaorosiYoubi_2                    = apRequestDataMap.GetStr("intChkTanaorosiYoubi_2")
    apintChkTanaorosiYoubi_3                    = apRequestDataMap.GetStr("intChkTanaorosiYoubi_3")
    apintChkTanaorosiYoubi_4                    = apRequestDataMap.GetStr("intChkTanaorosiYoubi_4")
    apintChkTanaorosiYoubi_5                    = apRequestDataMap.GetStr("intChkTanaorosiYoubi_5")
    apintChkTanaorosiYoubi_6                    = apRequestDataMap.GetStr("intChkTanaorosiYoubi_6")
    apintChkTanaorosiYoubi_7                    = apRequestDataMap.GetStr("intChkTanaorosiYoubi_7")
    apintTanaorosiDispKubunMethod               = apRequestDataMap.GetStr("intTanaorosiDispKubunMethod")
    apintTanaorosiDispRecentKubunMethod         = apRequestDataMap.GetStr("intTanaorosiDispRecentKubunMethod")
    apintChkTanaorosiUseUnit_1                  = apRequestDataMap.GetStr("intChkTanaorosiUseUnit_1")
    apintChkTanaorosiUseUnit_11                 = apRequestDataMap.GetStr("intChkTanaorosiUseUnit_11")
    apintChkTanaorosiUseUnit_2                  = apRequestDataMap.GetStr("intChkTanaorosiUseUnit_2")
    apintChkTanaorosiUseUnit_3                  = apRequestDataMap.GetStr("intChkTanaorosiUseUnit_3")
    apintChkTanaorosiUseUnit_4                  = apRequestDataMap.GetStr("intChkTanaorosiUseUnit_4")
    apintChkJissekiDispKubun_1                  = apRequestDataMap.GetStr("intChkJissekiDispKubun_1")
    apintChkJissekiDispKubun_2                  = apRequestDataMap.GetStr("intChkJissekiDispKubun_2")
    apintChkJissekiDispKubun_3                  = apRequestDataMap.GetStr("intChkJissekiDispKubun_3")
    apintChkJissekiDispKubun_4                  = apRequestDataMap.GetStr("intChkJissekiDispKubun_4")
    apintTanaorosiRequiredSyokuzaiMethod        = apRequestDataMap.GetStr("intTanaorosiRequiredSyokuzaiMethod")
    apintTanaorosiNumValidChkMethod             = apRequestDataMap.GetStr("intTanaorosiNumValidChkMethod")
    apintHaisoAutoFurikaeMethod                 = apRequestDataMap.GetStr("intHaisoAutoFurikaeMethod")
    apintHaisoFurikaeTenpoControlMethod         = apRequestDataMap.GetStr("intHaisoFurikaeTenpoControlMethod")
    apintHaisoFurikaeShokuzaiControlMethod      = apRequestDataMap.GetStr("intHaisoFurikaeShokuzaiControlMethod")
    apintTenpoHanseihinControl                  = apRequestDataMap.GetStr("intTenpoHanseihinControl")
    apintBikoDispMethod                         = apRequestDataMap.GetStr("intBikoMethod")
    apintTanaorosiEndMonthFutureDayPermission   = apRequestDataMap.GetStr("intTanaorosiEndMonthFutureDayPermissionMethod")

    apintErrorCode                              = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------------
    ' POST値変換
    '--------------------------------------------------------
    Call asConvert()

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    asMain_Insert()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_MeisaiUpdate()
    Set apRequestDataMap = Nothing
    

Sub asConvert()
'************************************************************************
'*  関数名      : Sub asConvert()
'*  機能概要    : 登録更新前値変換処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'*              : Rev 19.9.4 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'************************************************************************

    '出庫単価洗替対象外区分
    If apintchkTargetTankaAraigae = "" Then
       	apintchkTargetTankaAraigae = 0
    End if
    
    '単価計算区分詳細
	If apintTankaCalcDetailMethod = "0" Then
    	apintTankaCalcDetailMethodMonth = 0
    End If    

    '棚卸曜日指定1
    If apintChkTanaorosiYoubi_1 = "" Then
        apintChkTanaorosiYoubi_1 = 0    
    End if

    '棚卸曜日指定2
    If apintChkTanaorosiYoubi_2 = "" Then
        apintChkTanaorosiYoubi_2 = 0    
    End if

    '棚卸曜日指定3
    If apintChkTanaorosiYoubi_3 = "" Then
        apintChkTanaorosiYoubi_3 = 0    
    End if

    '棚卸曜日指定4
    If apintChkTanaorosiYoubi_4 = "" Then
        apintChkTanaorosiYoubi_4 = 0    
    End if

    '棚卸曜日指定5
    If apintChkTanaorosiYoubi_5 = "" Then
        apintChkTanaorosiYoubi_5 = 0    
    End if

    '棚卸曜日指定6
    If apintChkTanaorosiYoubi_6 = "" Then
        apintChkTanaorosiYoubi_6 = 0    
    End if

    '棚卸曜日指定7
    If apintChkTanaorosiYoubi_7 = "" Then
        apintChkTanaorosiYoubi_7 = 0    
    End if

    '月末棚卸区分
    If apintchkTanaorosiOnlyEndMonth = "1" Then
        apintTanaorosiEndMonthKubunMethod = 2
    End If

    '単価単位使用区分
    If apintChkTanaorosiUseUnit_1 = "" Then
        apintChkTanaorosiUseUnit_1 = 2
    Else
        apintChkTanaorosiUseUnit_1 = 1
    End if

    '発注単位使用区分
    If apintChkTanaorosiUseUnit_2 = "" Then
        apintChkTanaorosiUseUnit_2 = 0
    End if

    '棚卸単位使用区分
    If apintChkTanaorosiUseUnit_3 = "" Then
        apintChkTanaorosiUseUnit_3 = 0
    End if

    '調理単位使用区分
    If apintChkTanaorosiUseUnit_4 = "" Then
        apintChkTanaorosiUseUnit_4 = 0
    End if

    '理論在庫表示区分
    If apintChkJissekiDispKubun_1 = "" Then
        apintChkJissekiDispKubun_1 = 0
    End if

    '前回棚卸数表示区分
    If apintChkJissekiDispKubun_2 = "" Then
        apintChkJissekiDispKubun_2 = 0
    End if

    '入庫数表示区分
    If apintChkJissekiDispKubun_3 = "" Then
        apintChkJissekiDispKubun_3 = 0
    End if

    '出庫数表示区分
    If apintChkJissekiDispKubun_4 = "" Then
        apintChkJissekiDispKubun_4 = 0
    End if

    '当月末棚卸未来日許可ﾌﾗｸﾞ
    If apintTanaorosiEndMonthFutureDayPermission = "" Then
        apintTanaorosiEndMonthFutureDayPermission = 0
    End if

End Sub    
    
    
Sub asMain_Insert()
'************************************************************************
'*  関数名      : Sub asMain_Insert()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
    
    '--------------------------------------------------------
    ' 存在チェック且つ既存情報取得
    '--------------------------------------------------------
    asValidate_Exist_ForInsert()
    
    '--------------------------------------------------------
    ' 更新(登録)処理
    '--------------------------------------------------------
    If UpdateFlg = 1 Then

        'トランザクション開始
        objConn.BeginTrans	                

        '--------------------------------------------------------
        ' G_在庫履歴F更新処理
        '--------------------------------------------------------
        ' ﾃﾞｰﾀ移行済みﾌﾗｸﾞ(0:未実施) 且つ 既存単価計算区分あり時(0:最終仕入単価1:月別総平均単価)
        if xCurDataTransferflg = 0 And xCurTankaCalcKubunMethod < 2 Then
            If Not afUpdateGZaikoRirekiTable() Then
                'ロールバック
    			objConn.RollbackTrans
    			Exit Sub
            End If 
        End If
        
        '--------------------------------------------------------
        ' M_在庫ｺﾝﾄﾛｰﾙ更新処理
        '--------------------------------------------------------
        If Not afUpdateTable() Then
            'ロールバック
			objConn.RollbackTrans
			Exit Sub
        End If

        'コミット
        objConn.CommitTrans             

    Else
        '--------------------------------------------------------
        ' M_在庫ｺﾝﾄﾛｰﾙ登録処理
        '--------------------------------------------------------
        asInsertTable()    
    End If
    
End Sub


Sub asValidate_Exist_ForInsert()
'************************************************************************
'*  関数名      : Sub asValidate_Exist_ForInsert
'*  機能概要    : M_在庫ｺﾝﾄﾛｰﾙ存在有無チェック
'*  引数        : 無し
'*  備考        : 存在チェックとあわせて既存データの単価計算区分、
'*              : データ移行済みフラグを取得
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'*  		    : Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = "SELECT"
    xSql = xSql & "  [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] "
    xSql = xSql & " ,[M_在庫ｺﾝﾄﾛｰﾙ].[単価計算区分] "
    xSql = xSql & " ,[M_在庫ｺﾝﾄﾛｰﾙ].[ﾃﾞｰﾀ移行済ﾌﾗｸﾞ] "
    xSql = xSql & " ,[M_在庫ｺﾝﾄﾛｰﾙ].[単価計算区分_半製品] "
    xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ] "
    xSql = xSql & " WHERE [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afValidate_Exist_ForInsert(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintErrorCode = G_CON_RESULT_CODE_NG
        Exit Sub
    Case SQL_DATA_NONE
        'OK
    Case Else
        '既存あり
        apintErrorCode = G_CON_RESULT_CODE_DUPLICATE
        UpdateFlg = 1        
        xCurTankaCalcKubunMethod             = CLng(xTempTbl(1,0))
        xCurDataTransferflg                  = CLng(xTempTbl(2,0))
        xCurTankaCalcKubunHanSeihinMethod    = CLng(xTempTbl(3,0))
    End Select

    Set xParameterList = Nothing
    
End Sub


Sub asInsertTable()
'************************************************************************
'*  関数名      : Sub asInsertTable
'*  機能概要    : 実テーブルへの登録
'*  引数        : 無し
'*  備考        : M_在庫ｺﾝﾄﾛｰﾙ登録
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'*  　　　　    : Rev 16.03.01 No.15_068 配送部門の振替伝票制御 by 江崎
'*  　　　　    : Rev 16.05.09 No.16_009 棚卸入力検索条件(半製品）追加 by 江崎
'*  　　　　    : Rev 16.05.30 No.16_007 ホンダ開発(病院給食) 備考追加 by 佐藤
'*              : Rev 19.9.4 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
	Dim xstrSysDate
    
	'システム日付取得(yyyy/mm/dd)
    xstrSysDate = cfSetDatetime()

	Set xParameterList = New ParameterList

   	xSql = ""
   	xSql = xSql & "INSERT INTO [M_在庫ｺﾝﾄﾛｰﾙ]( "
   	xSql = xSql & "  企業CD "
   	xSql = xSql & "	,締年月 "
   	xSql = xSql & "	,出庫単価洗替対象外区分 "
    xSql = xSql & " ,棚卸理論値使用区分 "
    xSql = xSql & " ,経費科目在庫計上区分 "
    xSql = xSql & " ,単価計算区分2 "
    xSql = xSql & " ,単価計算区分 "
    xSql = xSql & " ,単価計算区分詳細 "
    xSql = xSql & " ,棚卸実施区分 "
    xSql = xSql & " ,分類別棚卸区分 "
    xSql = xSql & " ,棚卸ｶﾚﾝﾀﾞｰ使用区分 "
    xSql = xSql & " ,月末棚卸区分 "
    xSql = xSql & " ,週棚卸区分 "
    xSql = xSql & " ,曜日棚卸区分1 "
    xSql = xSql & " ,曜日棚卸区分2 "
    xSql = xSql & " ,曜日棚卸区分3 "
    xSql = xSql & " ,曜日棚卸区分4 "
    xSql = xSql & " ,曜日棚卸区分5 "
    xSql = xSql & " ,曜日棚卸区分6 "
    xSql = xSql & " ,曜日棚卸区分7 "
    xSql = xSql & " ,棚卸日表示区分 "
    xSql = xSql & " ,棚卸日直近表示区分 "
    xSql = xSql & " ,単価単位使用区分 "
    xSql = xSql & " ,発注単位使用区分 "
    xSql = xSql & " ,棚卸単位使用区分 "
    xSql = xSql & " ,調理単位使用区分 "
    xSql = xSql & " ,理論在庫表示区分 "
    xSql = xSql & " ,前回棚卸数表示区分 "
    xSql = xSql & " ,入庫数表示区分 "
    xSql = xSql & " ,出庫数表示区分 "
    xSql = xSql & " ,棚卸入力警告機能使用ﾌﾗｸﾞ "
    xSql = xSql & " ,棚卸入力数ﾁｪｯｸ機能使用ﾌﾗｸﾞ "
    xSql = xSql & " ,自動振替確定区分 "
    xSql = xSql & " ,ﾃﾞｰﾀ移行済ﾌﾗｸﾞ "
    xSql = xSql & " ,配送部門振替店舗制御機能使用ﾌﾗｸﾞ "
    xSql = xSql & " ,配送部門振替食材制御機能使用ﾌﾗｸﾞ "
    xSql = xSql & " ,半製品区分制御機能使用ﾌﾗｸﾞ "
    xSql = xSql & " ,備考表示ﾌﾗｸﾞ "
    xSql = xSql & " ,当月末棚卸未来日許可ﾌﾗｸﾞ "
    xSql = xSql & " ,単価計算区分_半製品 "
   	xSql = xSql & "	,ユーザID " 
   	xSql = xSql & "	,更新日付) " 
   	xSql = xSql & "VALUES( "
   	xSql = xSql & "					 ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
   	xSql = xSql & "					,? "
    Call xParameterList.AddVarchar(apstrShimeYearSel & "/" & Right("00" & apstrShimeMonthSel, 2), 7)
    xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintchkTargetTankaAraigae, 1, 0)
   	xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintTanaorosiSyokuzaiMethod, 1, 0)
   	xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintKeihiKamokuMethod, 1, 0)
   	xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintTankaCalcUnitMethod, 1, 0)
   	xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintTankaCalcKubunMethod, 1, 0)
    xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintTankaCalcDetailMethodMonth, 2, 0)
   	xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintTanaorosiImplementUnitMethod, 1, 0)
   	xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintTanaorosiImplementKubunMethod, 1, 0)
   	xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintTanaorosiCalUseKubunMethod, 1, 0)
   	xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintTanaorosiEndMonthKubunMethod, 1, 0)
   	xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintTanaorosiWeekKubunMethod, 1, 0)
    xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintChkTanaorosiYoubi_1, 1, 0)
    xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintChkTanaorosiYoubi_2, 1, 0)
    xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintChkTanaorosiYoubi_3, 1, 0)
    xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintChkTanaorosiYoubi_4, 1, 0)
    xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintChkTanaorosiYoubi_5, 1, 0)
    xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintChkTanaorosiYoubi_6, 1, 0)
    xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintChkTanaorosiYoubi_7, 1, 0)
   	xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintTanaorosiDispKubunMethod, 1, 0)
   	xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintTanaorosiDispRecentKubunMethod, 1, 0)
    xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintChkTanaorosiUseUnit_1, 1, 0)
    xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintChkTanaorosiUseUnit_2, 1, 0)
    xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintChkTanaorosiUseUnit_3, 1, 0)
    xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintChkTanaorosiUseUnit_4, 1, 0)
    xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintChkJissekiDispKubun_1, 1, 0)
    xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintChkJissekiDispKubun_2, 1, 0)
    xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintChkJissekiDispKubun_3, 1, 0)
    xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintChkJissekiDispKubun_4, 1, 0)
   	xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintTanaorosiRequiredSyokuzaiMethod, 1, 0)
   	xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintTanaorosiNumValidChkMethod, 1, 0)
   	xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintHaisoAutoFurikaeMethod, 1, 0)
   	xSql = xSql & "					,1 "
   	xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintHaisoFurikaeTenpoControlMethod, 1, 0)
   	xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintHaisoFurikaeShokuzaiControlMethod, 1, 0)
   	xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintTenpoHanseihinControl, 1, 0)
   	xSql = xSql & "					,? "
    Call xParameterList.AddNumeric(apintBikoDispMethod, 1, 0)
   	xSql = xSql & "					,? " 
    Call xParameterList.AddNumeric(apintTanaorosiEndMonthFutureDayPermission, 1, 0)
   	xSql = xSql & "					,? " 
   	Call xParameterList.AddNumeric(apintTankaCalcKubunHanSeihinMethod, 1, 0)
   	xSql = xSql & "					,? "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
   	xSql = xSql & "					,?) " 
   	Call xParameterList.AddVarchar(xstrSysDate, 19)

	If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "asInsertTable(kensakuAjax_update)", apstrLogName, apblnConst_DebugMode)) Then
		'DBアクセスエラー
		call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		Set xParameterList = Nothing   
	    apintErrorCode = SQL_NG
		Exit sub
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
	Set xParameterList = Nothing    
    
End Sub


Function afUpdateTable()
'************************************************************************
'*  関数名      : Function afUpdateTable
'*  機能概要    : 実テーブルの更新
'*  戻り値      : True:正常時、False:異常時
'*  引数        : 無し
'*  備考        : M_在庫ｺﾝﾄﾛｰﾙ更新
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'*  　　　　    : Rev 16.03.01 No.15_068 配送部門の振替伝票制御 by 江崎
'*  　　　　    : Rev 16.05.09 No.16_009 棚卸入力検索条件(半製品）追加 by 江崎
'*  　　　　    : Rev 16.05.30 No.16_007 ホンダ開発(病院給食) 備考追加 by 佐藤
'*              : Rev 19.9.4 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xstrSysDate
    
	'システム日付取得(yyyy/mm/dd)
    xstrSysDate = cfSetDatetime()

	Set xParameterList = New ParameterList
	
	afUpdateTable = false

   	xSql = ""
   	xSql = xSql & "UPDATE M_在庫ｺﾝﾄﾛｰﾙ SET "
   	xSql = xSql & "  締年月 = ? "
   	if apstrShimeYearSel <> "" Then
        Call xParameterList.AddVarchar(apstrShimeYearSel & "/" & Right("00" & apstrShimeMonthSel, 2), 7)
    Else
        Call xParameterList.AddVarchar(apstrShimeYear & "/" & Right("00" & apstrShimeMonth, 2), 7)
    End If
   	xSql = xSql & " ,出庫単価洗替対象外区分 = ? "
	Call xParameterList.AddNumeric(apintchkTargetTankaAraigae, 1, 0)
    xSql = xSql & " ,棚卸理論値使用区分 = ? "
    Call xParameterList.AddNumeric(apintTanaorosiSyokuzaiMethod, 1, 0)
    xSql = xSql & " ,経費科目在庫計上区分 = ? "
    Call xParameterList.AddNumeric(apintKeihiKamokuMethod, 1, 0)
    xSql = xSql & " ,単価計算区分2 = ? "
    Call xParameterList.AddNumeric(apintTankaCalcUnitMethod, 1, 0)
    xSql = xSql & " ,単価計算区分 = ? "
    Call xParameterList.AddNumeric(apintTankaCalcKubunMethod, 1, 0)
    xSql = xSql & " ,単価計算区分詳細 = ? "
    Call xParameterList.AddNumeric(apintTankaCalcDetailMethodMonth, 2, 0)
    xSql = xSql & " ,棚卸実施区分 = ? "
    Call xParameterList.AddNumeric(apintTanaorosiImplementUnitMethod, 1, 0)
    xSql = xSql & " ,分類別棚卸区分 = ? "
    Call xParameterList.AddNumeric(apintTanaorosiImplementKubunMethod, 1, 0)
    xSql = xSql & " ,棚卸ｶﾚﾝﾀﾞｰ使用区分 = ? "
    Call xParameterList.AddNumeric(apintTanaorosiCalUseKubunMethod, 1, 0)
    xSql = xSql & " ,月末棚卸区分 = ? "
    Call xParameterList.AddNumeric(apintTanaorosiEndMonthKubunMethod, 1, 0)
    xSql = xSql & " ,週棚卸区分 = ? "
    Call xParameterList.AddNumeric(apintTanaorosiWeekKubunMethod, 1, 0)
    xSql = xSql & " ,曜日棚卸区分1 = ? "
    Call xParameterList.AddNumeric(apintChkTanaorosiYoubi_1, 1, 0)
    xSql = xSql & " ,曜日棚卸区分2 = ? "
    Call xParameterList.AddNumeric(apintChkTanaorosiYoubi_2, 1, 0)
    xSql = xSql & " ,曜日棚卸区分3 = ? "
    Call xParameterList.AddNumeric(apintChkTanaorosiYoubi_3, 1, 0)
    xSql = xSql & " ,曜日棚卸区分4 = ? "
    Call xParameterList.AddNumeric(apintChkTanaorosiYoubi_4, 1, 0)
    xSql = xSql & " ,曜日棚卸区分5 = ? "
    Call xParameterList.AddNumeric(apintChkTanaorosiYoubi_5, 1, 0)
    xSql = xSql & " ,曜日棚卸区分6 = ? "
    Call xParameterList.AddNumeric(apintChkTanaorosiYoubi_6, 1, 0)
    xSql = xSql & " ,曜日棚卸区分7 = ? "
    Call xParameterList.AddNumeric(apintChkTanaorosiYoubi_7, 1, 0)
    xSql = xSql & " ,棚卸日表示区分 = ? "
    Call xParameterList.AddNumeric(apintTanaorosiDispKubunMethod, 1, 0)
    xSql = xSql & " ,棚卸日直近表示区分 = ? "
    Call xParameterList.AddNumeric(apintTanaorosiDispRecentKubunMethod, 1, 0)
    xSql = xSql & " ,単価単位使用区分 = ? "
    Call xParameterList.AddNumeric(apintChkTanaorosiUseUnit_1, 1, 0)
    xSql = xSql & " ,発注単位使用区分 = ? "
    Call xParameterList.AddNumeric(apintChkTanaorosiUseUnit_2, 1, 0)
    xSql = xSql & " ,棚卸単位使用区分 = ? "
    Call xParameterList.AddNumeric(apintChkTanaorosiUseUnit_3, 1, 0)
    xSql = xSql & " ,調理単位使用区分 = ? "
    Call xParameterList.AddNumeric(apintChkTanaorosiUseUnit_4, 1, 0)
    xSql = xSql & " ,理論在庫表示区分 = ? "
    Call xParameterList.AddNumeric(apintChkJissekiDispKubun_1, 1, 0)
    xSql = xSql & " ,前回棚卸数表示区分 = ? "
    Call xParameterList.AddNumeric(apintChkJissekiDispKubun_2, 1, 0)
    xSql = xSql & " ,入庫数表示区分 = ? "
    Call xParameterList.AddNumeric(apintChkJissekiDispKubun_3, 1, 0)
    xSql = xSql & " ,出庫数表示区分 = ? "
    Call xParameterList.AddNumeric(apintChkJissekiDispKubun_4, 1, 0)
    xSql = xSql & " ,棚卸入力警告機能使用ﾌﾗｸﾞ = ? "
    Call xParameterList.AddNumeric(apintTanaorosiRequiredSyokuzaiMethod, 1, 0)
    xSql = xSql & " ,棚卸入力数ﾁｪｯｸ機能使用ﾌﾗｸﾞ = ? "
    Call xParameterList.AddNumeric(apintTanaorosiNumValidChkMethod, 1, 0)
    xSql = xSql & " ,自動振替確定区分 = ? "
    Call xParameterList.AddNumeric(apintHaisoAutoFurikaeMethod, 1, 0)
    xSql = xSql & " ,ﾃﾞｰﾀ移行済ﾌﾗｸﾞ = 1 "
    xSql = xSql & " ,配送部門振替店舗制御機能使用ﾌﾗｸﾞ = ? "
    Call xParameterList.AddNumeric(apintHaisoFurikaeTenpoControlMethod, 1, 0)
    xSql = xSql & " ,配送部門振替食材制御機能使用ﾌﾗｸﾞ = ? "
    Call xParameterList.AddNumeric(apintHaisoFurikaeShokuzaiControlMethod, 1, 0)
    xSql = xSql & " ,半製品区分制御機能使用ﾌﾗｸﾞ = ? "
    Call xParameterList.AddNumeric(apintTenpoHanseihinControl, 1, 0)
    xSql = xSql & " ,備考表示ﾌﾗｸﾞ = ? "
    Call xParameterList.AddNumeric(apintBikoDispMethod, 1, 0)
    xSql = xSql & "	,当月末棚卸未来日許可ﾌﾗｸﾞ = ? " 
    Call xParameterList.AddNumeric(apintTanaorosiEndMonthFutureDayPermission, 1, 0)
    xSql = xSql & " ,単価計算区分_半製品 = ? "
    Call xParameterList.AddNumeric(apintTankaCalcKubunHanSeihinMethod, 1, 0)
   	xSql = xSql & " ,ユーザID = ? "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
   	xSql = xSql & "	,更新日付 = ? " 
   	Call xParameterList.AddVarchar(xstrSysDate, 19)
    xSql = xSql & "WHERE [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

	If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "asUpdateTable(kensakuAjax_update)", apstrLogName, apblnConst_DebugMode)) Then
		'DBアクセスエラー
		call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		Set xParameterList = Nothing   
	    apintErrorCode = SQL_NG
		Exit Function
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
	Set xParameterList = Nothing    
	
	afUpdateTable = true

End Function


Function afUpdateGZaikoRirekiTable()
'************************************************************************
'*  関数名      : Function afUpdateGZaikoRirekiTable
'*  機能概要    : G_在庫履歴Fテーブルの更新
'*  戻り値      : True:正常時、False:異常時
'*  引数        : 無し
'*  備考        : G_在庫履歴F更新(ﾃﾞｰﾀ移行)
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'*              : Rev 17.9.25  【保守対応】旧→新在庫への切替時タイムアウトエラー改善(help-1542) by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xTempTbl()
    Dim xTempCnt
    Dim xIdx
    
	Set xParameterList = New ParameterList

    afUpdateGZaikoRirekiTable = false

    '更新年月リスト取得
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & " 年月"
    xSql = xSql & " ,半製品区分"
    xSql = xSql & " FROM G_在庫履歴F WITH(NOLOCK, INDEX(ID_G_在庫履歴F))"
    xSql = xSql & " LEFT JOIN M_企業食材 WITH(NOLOCK)"
    xSql = xSql & "        ON G_在庫履歴F.企業CD = M_企業食材.企業CD"
    xSql = xSql & "       AND G_在庫履歴F.企業食材CD = M_企業食材.企業食材CD"
    xSql = xSql & " WHERE G_在庫履歴F.企業CD = ?"
    xSql = xSql & " GROUP BY 年月, 半製品区分"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afUpdateGZaikoRirekiTable(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing   
        apintErrorCode = G_CON_RESULT_CODE_NG
        Exit Function
    Case SQL_DATA_NONE
        'OK
    Case Else
        For xIdx = 0 To CLng(UBound(xTempTbl,2))

            if xTempTbl(1,xIdx) <> "1" Or xCurTankaCalcKubunHanSeihinMethod <> 2 Then
                xParameterList.Clear()

   	            xSql = ""
   	            xSql = xSql & "UPDATE G_在庫履歴F SET "
                If xCurTankaCalcKubunMethod = 0 Then
       	            xSql = xSql & "  当月末棚卸単価 = 当月末最終仕入単価 "
                End If
                If xCurTankaCalcKubunMethod = 1 Then
       	            xSql = xSql & "  当月末棚卸単価 = CASE WHEN 当月末月別総平均単価 >= 0 THEN 当月末月別総平均単価 ELSE 当月末最終仕入単価 END "
                End If
                xSql = xSql & " WHERE G_在庫履歴F.年月 = ?"
                xSql = xSql & "   AND G_在庫履歴F.企業CD = ?"
                Call xParameterList.AddVarChar(xTempTbl(0,xIdx), 7)
                Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

	            If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateGZaikoRirekiTable(kensakuAjax_update)", apstrLogName, apblnConst_DebugMode)) Then
		            'DBアクセスエラー
		            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		            Set xParameterList = Nothing   
	                apintErrorCode = SQL_NG
		            Exit Function
	            End If
	
	            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
            End If
        
        Next 

    End Select


	Set xParameterList = Nothing  
	  
    afUpdateGZaikoRirekiTable = true
    
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
    Dim xMessage
    Select Case apintErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"登録が終了しました。"
        xMessage = MSG_INF001
    Case G_CON_RESULT_CODE_DUPLICATE
        '"更新が終了しました。"
        xMessage = MSG_INF003
    Case Else
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"    : <% cwStr(apintErrorCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
}
<%
End Sub
%>
