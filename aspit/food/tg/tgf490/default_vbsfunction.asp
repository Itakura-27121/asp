<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'*  更新履歴    : Rev 18.4.27  No.18_028 取引終了仕入先の買掛締データ自動作成(s-860) by 土井
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case 101
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case 102
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case 103
    	xMessage = Replace(MSG_INF005, "{0}", "在庫基本")
    Case Else
        xMessage = MSG_ERR001
    End Select
    
    afGetMessage = xMessage
    
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:620px; text-align:center;"></div>
</div>
<%
End Sub




Function afGetZaikoControlM()
'************************************************************************
'*  関数名      : Function afGetZaikoControlM
'*  機能概要    : 在庫基本マスタデータ(M_在庫ｺﾝﾄﾛｰﾙ)を取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xStrShimeDay
    
    afGetZaikoControlM = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
	xSql = xSql & "   [締年月]"
    xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ] "
    xSql = xSql & " WHERE [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
    
    Select Case cfGetSearchData_Param(xSql, xParameterList, xStrShimeDay, "afGetZaikoControlM(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG , SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetZaikoControlM(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
        Exit Function
    Case Else
        'SQL_SUCCESS
    End Select
    
    apstrZaikoShimeDate = Left(DateAdd("m","1",CStr(xStrShimeDay)),7)
    
    Set xParameterList = Nothing
    
    afGetZaikoControlM = True
    
End Function



Function afGetZaikoShimeKanriF()
'************************************************************************
'*  関数名      : Function afGetZaikoShimeKanriF
'*  機能概要    : G_在庫締管理F(前回実行結果の詳細)のデータを取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xStrEndDay
    
    afGetZaikoShimeKanriF = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
	xSql = xSql & "   [締年月]"
	If apintShoriMode = P_CON_SHORI_MODE_ZAIKOSHIME Then
		xSql = xSql & "  ,ISNULL([処理ｽﾃｰﾀｽ],0)"
		xSql = xSql & "  ,ISNULL([処理ﾒｯｾｰｼﾞ],'')"
		xSql = xSql & "  ,ISNULL([処理開始日],'')"
		xSql = xSql & "  ,ISNULL([処理終了日],'')"
		xSql = xSql & "  ,ISNULL([画面遷移区分],9)"
	Else
		xSql = xSql & "  ,ISNULL(処理ｽﾃｰﾀｽ_単価洗替,0)"
		xSql = xSql & "  ,ISNULL(処理ﾒｯｾｰｼﾞ_単価洗替,'')"
		xSql = xSql & "  ,ISNULL([処理開始日],'')"
		xSql = xSql & "  ,ISNULL(実施日時_単価洗替,'')"
		xSql = xSql & "  ,ISNULL(画面遷移区分_単価洗替,9)"
	End If
    xSql = xSql & " FROM [G_在庫締管理F] "
    xSql = xSql & " WHERE "
    xSql = xSql & "      [締年月] = ( "
    xSql = xSql & "                  SELECT MAX(締年月) "
    xSql = xSql & "                  FROM  [G_在庫締管理F] "
    xSql = xSql & "                  WHERE [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
	If apintShoriMode = P_CON_SHORI_MODE_ZAIKOSHIME Then
		xSql = xSql & "                AND ( [処理ｽﾃｰﾀｽ] = 1 OR ISNULL([処理終了日],'') <> '' ) "
	Else
		xSql = xSql & "                AND ( [処理ｽﾃｰﾀｽ_単価洗替] = 1 OR ISNULL([実施日時_単価洗替],'') <> '' ) "
	End If
    xSql = xSql & "                 ) "
    xSql = xSql & "  AND [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngZaikoShimeKanriCnt, aparrZaikoShimeKanriTbl, "afGetZaikoControlM(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG 
        Call csOutputSqlLogError_Param("afGetZaikoControlM(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
        Exit Function
	Case SQL_DATA_NONE
    Case Else
        'SQL_SUCCESS
        apstrZaikoShimeDate_Zenkai = CStr(aparrZaikoShimeKanriTbl(0,0))
        If( CDbl(aparrZaikoShimeKanriTbl(P_CON_COL_ZAIKO_CONTROL_SHORI_STATUS,0)) = P_CON_SHIME_STATUS_PROCESSING )Then
	        If( CStr(DateAdd("s",P_CON_BATCH_PROCESS_TIMEOUT,CStr(aparrZaikoShimeKanriTbl(P_CON_COL_ZAIKO_CONTROL_SHORI_KAISHIBI,0)))) <= CStr(cfSetDateTime()) )Then
	        	apintKyouseiSyuryoFlg = 1
				'前回結果が実行中で、かつ、60分以上経過していた場合、強制終了の更新を行う
			    If Not afTimeOutUpdZaikoShimeKanriF() Then
					apintResultCode = G_CON_RESULT_CODE_NG
					Exit Function
				End If
				'エラー詳細をDELETEする
			    If Not afDeleteZaikoShimeErrorDetail() Then
					apintResultCode = G_CON_RESULT_CODE_NG
					Exit Function
				End If
				'前回結果を再取得する
			    If Not afGetZaikoShimeKanriF() Then
					apintResultCode = G_CON_RESULT_CODE_NG
					Exit Function
				End If
	        End If
	    End If
    End Select
    
    Set xParameterList = Nothing
    
    afGetZaikoShimeKanriF = True
    
End Function


Function afDeleteZaikoShimeErrorDetail()
'************************************************************************
'*  関数名      : Function afGetZaikoShimeErrorDetail
'*  機能概要    : L_在庫締結果ｴﾗｰ詳細(前回実行結果のエラー詳細)のデータを削除する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xRecCnt
    Dim xParameterList
    
    afDeleteZaikoShimeErrorDetail = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " DELETE FROM [L_在庫締結果ｴﾗｰ詳細] "
	If apintShoriMode = P_CON_SHORI_MODE_ZAIKOSHIME Then
		xSql = xSql & " WHERE  [処理区分] = 1"
	Else
		xSql = xSql & " WHERE  [処理区分] = 2"
	End If
	xSql = xSql & "   AND  [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)

    If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afDeleteZaikoShimeErrorDetail(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode) Then
	    Set xParameterList = Nothing
	    apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afDeleteZaikoShimeErrorDetail = True
    
End Function



Function afGetZaikoShimeErrorDetail()
'************************************************************************
'*  関数名      : Function afGetZaikoShimeErrorDetail
'*  機能概要    : L_在庫締結果ｴﾗｰ詳細(前回実行結果のエラー詳細)のデータを取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xStrErrMsg
    
    afGetZaikoShimeErrorDetail = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
	xSql = xSql & "    [ｴﾗｰ詳細]"
    xSql = xSql & " FROM [L_在庫締結果ｴﾗｰ詳細] "
	If apintShoriMode = P_CON_SHORI_MODE_ZAIKOSHIME Then
		xSql = xSql & " WHERE  [処理区分] = 1"
	Else
		xSql = xSql & " WHERE  [処理区分] = 2"
	End If
	xSql = xSql & "   AND  [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
    xSql = xSql & " ORDER BY "
	xSql = xSql & "     [SEQ]"

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngZaikoShimeErrorCnt, aparrZaikoShimeErrorTbl, "afGetZaikoShimeErrorDetail(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG 
        Call csOutputSqlLogError_Param("afGetZaikoControlM(default_vbsfunction.asp):SQL_DATA_NG", xSql, xParameterList)
        Exit Function
    Case Else
        'SQL_SUCCESS
    End Select
    
    Set xParameterList = Nothing
    
    afGetZaikoShimeErrorDetail = True
    
End Function


Function afTimeOutUpdZaikoShimeKanriF()
'************************************************************************
'*  関数名      : Function afTimeOutUpdZaikoShimeKanriF
'*  機能概要    : G_在庫締管理F(前回実行結果の詳細)のデータを強制終了扱いとして更新する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRecCnt
    Dim xDateTimeNow
    
	afTimeOutUpdZaikoShimeKanriF = False
	
    Set xParameterList = New ParameterList
	
	xDateTimeNow = cfSetDatetime()

	xSql = ""
	xSql = xSql & " UPDATE [G_在庫締管理F] SET "
	If apintShoriMode = P_CON_SHORI_MODE_ZAIKOSHIME Then
		xSql = xSql & "  [処理ｽﾃｰﾀｽ] = 9 "
		xSql = xSql & " ,[処理ﾒｯｾｰｼﾞ] = 'サーバー処理で不測のエラーが発生しました。システムへ連絡してください。' "
		xSql = xSql & " ,[画面遷移区分] = 9 "
		xSql = xSql & " ,[処理終了日] = ?"
		Call xParameterList.AddVarchar(xDateTimeNow, 19)         '現在時刻, varchar(19)
	Else
		xSql = xSql & "  [処理ｽﾃｰﾀｽ_単価洗替] = 9 "
		xSql = xSql & " ,[処理ﾒｯｾｰｼﾞ_単価洗替] = 'サーバー処理で不測のエラーが発生しました。システムへ連絡してください。' "
		xSql = xSql & " ,[画面遷移区分_単価洗替] = 9 "
		xSql = xSql & " ,[実施日時_単価洗替] = ? "
		Call xParameterList.AddVarchar(xDateTimeNow, 19)         '現在時刻, varchar(19)
		'単価再計算処理の際は、処理終了日は更新しない[処理終了日は在庫締専用項目]
	End If
	xSql = xSql & " ,[更新日付] = ?"
    Call xParameterList.AddVarchar(xDateTimeNow, 19)         '現在時刻, varchar(19)
    xSql = xSql & " FROM [G_在庫締管理F] "
	xSql = xSql & " WHERE  [企業CD] = ? "
	xSql = xSql & "   AND  [締年月] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrZaikoShimeDate_Zenkai, 7)   '前回締年月:Varchar(7)
    
    If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afTimeOutUpdZaikoShimeKanriF(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode) Then
	    Set xParameterList = Nothing
	    apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    
    Set xParameterList = Nothing

	afTimeOutUpdZaikoShimeKanriF = True

End Function

Function afGetTankaAraigaeTenpo()
'************************************************************************
'*  関数名      : Function afGetTankaAraigaeTenpo
'*  機能概要    : WG_単価洗替店舗のデータを取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetTankaAraigaeTenpo = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
	xSql = xSql & "    [店舗名称]"
    xSql = xSql & " FROM  [WG_単価洗替店舗] "
	xSql = xSql & " WHERE "
	xSql = xSql & "    [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
    xSql = xSql & " ORDER BY "
	xSql = xSql & "     [店舗CD]"

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngTankaAraigaeTenpoCnt, apstrTankaAraigaeTenpoTbl, "afGetTankaAraigaeTenpo(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Call csOutputSqlLogError_Param("afGetZaikoControlM(default_vbsfunction.asp):SQL_DATA_NG", xSql, xParameterList)
        Exit Function
    Case Else
        'SQL_SUCCESS
    End Select
    
    Set xParameterList = Nothing
    
    afGetTankaAraigaeTenpo = True
End Function



Function afChkProcess_ZaikoShime_TankaAraigae()
'************************************************************************
'*  関数名      : Function afChkProcess_ZaikoShime_TankaAraigae
'*  機能概要    : 締実行のときは単価再計算が実行中でないかどうかのチェック
'*              : 単価再計算のときは締実行が実行中でないかどうかのチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xlngZaikoShimeKanriCnt
    Dim xarrZaikoShimeKanriTbl()
    
    afChkProcess_ZaikoShime_TankaAraigae = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
	xSql = xSql & "   [締年月]"
	If( apintShoriMode = P_CON_SHORI_MODE_ZAIKOSHIME )Then
		xSql = xSql & "  ,ISNULL(処理ｽﾃｰﾀｽ_単価洗替," & P_CON_SHIME_STATUS_SUCCESS & ")"
	Else
		xSql = xSql & "  ,ISNULL(処理ｽﾃｰﾀｽ," & P_CON_SHIME_STATUS_SUCCESS & ")"
	End If
    xSql = xSql & " FROM [G_在庫締管理F] "
    xSql = xSql & " WHERE "
    xSql = xSql & "      [締年月] = ( "
    xSql = xSql & "                  SELECT MAX(締年月) "
    xSql = xSql & "                  FROM  [G_在庫締管理F] "
    xSql = xSql & "                  WHERE [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
    xSql = xSql & "                 ) "
    xSql = xSql & "  AND [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xlngZaikoShimeKanriCnt, xarrZaikoShimeKanriTbl, "afChkProcess_ZaikoShime_TankaAraigae(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG 
        Call csOutputSqlLogError_Param("afChkProcess_ZaikoShime_TankaAraigae(kensakuLoad_meisai.asp):SQL_DATA_NONE", xSql, xParameterList)
        Exit Function
	Case SQL_DATA_NONE
    Case Else
        'SQL_SUCCESS
        If( CDbl(xarrZaikoShimeKanriTbl(1,0)) = P_CON_SHIME_STATUS_PROCESSING )Then
        	Exit Function
        End If
    End Select
    
    Set xParameterList = Nothing
    
    afChkProcess_ZaikoShime_TankaAraigae = True
    
End Function


Sub asCreateHtml_ShimeInfo()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ShimeInfo()
'*  機能概要    : 明細検索・表示画面のAjax定期リロード部分のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
Dim xIdx
Dim xblnZenkaiShoriEnd			'前回締処理が終了しているかの判断ﾌﾗｸﾞ
Dim xstrZenkaiShoriNengetu		'前回締処理年月
Dim xstrZenkaiShoriNichiji		'前回処理日時
Dim xstrShoriMsg				'前回処理内容ﾒｯｾｰｼﾞ
Dim xstrLinkHrefTagStart		'買掛締or在庫照会へのリンク<a>開始タグ
Dim xstrLinkHrefTagEnd			'買掛締or在庫照会へのリンク<a>終了タグ
Dim xintStatusNumber			'前回処理の処理状況
Dim xintRedColorInfoNumber		'明細の上に赤文字で表示する文字

	'前回締or洗替処理の処理状況を変数へ格納
    If aplngZaikoShimeKanriCnt = 0 Then
    	xintStatusNumber    = P_CON_SHIME_STATUS_SUCCESS
    Else
        xintStatusNumber    = CDbl(aparrZaikoShimeKanriTbl(P_CON_COL_ZAIKO_CONTROL_SHORI_STATUS,0))
	End If

	'前回締or洗替処理が終了しているかどうかを判断
	xblnZenkaiShoriEnd      = False
	If( xintStatusNumber <> P_CON_SHIME_STATUS_PROCESSING )Then
		xblnZenkaiShoriEnd  = True
	End If
	
	'前回処理内容について変数格納(前回処理が無い場合は、空白)
	xstrZenkaiShoriNengetu = ""
	xstrZenkaiShoriNichiji = ""
	xstrShoriMsg           = ""
    xstrLinkHrefTagStart   = ""
    xstrLinkHrefTagEnd     = ""
	If( aplngZaikoShimeKanriCnt > 0 )Then
		xstrZenkaiShoriNengetu = Left(aparrZaikoShimeKanriTbl(P_CON_COL_ZAIKO_CONTROL_SHIMENENGETU,0),4) & "年" & Right(aparrZaikoShimeKanriTbl(P_CON_COL_ZAIKO_CONTROL_SHIMENENGETU,0),2) & "月度"
		xstrZenkaiShoriNichiji = aparrZaikoShimeKanriTbl(P_CON_COL_ZAIKO_CONTROL_SHORI_SYURYOBI,0)
		xstrShoriMsg           = aparrZaikoShimeKanriTbl(P_CON_COL_ZAIKO_CONTROL_SHORI_MSG,0)
		If aplngTankaAraigaeTenpoCnt > 0 AND xintStatusNumber <> P_CON_SHIME_STATUS_PROCESSING Then
			xstrShoriMsg = xstrShoriMsg & "  (" & CStr(apstrTankaAraigaeTenpoTbl(0,0)) & cfIIf( aplngTankaAraigaeTenpoCnt > 1 ,"　他　" & aplngTankaAraigaeTenpoCnt-1 & "件 ）"," ）")
		End If
        If ( CDbl(aparrZaikoShimeKanriTbl(P_CON_COL_ZAIKO_CONTROL_GAMEN_SENNI_KBN,0)) <> 9)Then
            xstrLinkHrefTagStart = "<a href='" & cfIIf(CDbl(aparrZaikoShimeKanriTbl(P_CON_COL_ZAIKO_CONTROL_GAMEN_SENNI_KBN,0))=1,LOAD_MAPPATH_2 & P_CON_URL_TKF110,P_CON_URL_TGK480) & "'>"
            xstrLinkHrefTagEnd   = "</a>"
        End If
	End If

'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <colgroup>
        <col width="60px">
        <col width="110px">
        <col width="*">
    </colgroup>
    <tr>
        <td class="cell_header"colspan="2">
            <% = cfIIf( apintShoriMode = P_CON_SHORI_MODE_ZAIKOSHIME , "締年月" , "処理対象年月") %>
        </td>
        <td class="cell_field" >
            <% cwStr( Left(apstrZaikoShimeDate,4) & "年" & Right(apstrZaikoShimeDate,2) & "月度" ) %>
        </td>
    </tr>
    <% If( apintShoriMode = P_CON_SHORI_MODE_TANKA_ARAIGAE )Then %>
    	<% If xblnZenkaiShoriEnd Then %>
		    <tr>
		        <td class="cell_header_search TenpoSearchAreaOpenerSecond"colspan="2">
		            処理対象店舗名
		            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
		            <input type="hidden" class="Id_SelectBox" value="intTenpoCsv" />
		            <input type="hidden" class="LayerTop"  value="" />
		            <input type="hidden" class="LayerLeft" value="350" />
		        </td>
		        <td class="cell_field" style="padding:8px 8px 8px 8px;">
		            <select id="intTenpoCsv" class="sel_100per" multiple size="5">
		            </select>
		            <input type="hidden" aspitignore="true" id="intTenpoCsv_FlagNoSelect"  value="1">
		            <input type="hidden" aspitignore="true" id="intTenpoCsv_FlagKeepSelected"  value="1">
		            <input type="hidden" aspitignore="true" id="intTenpoCsv_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
		        </td>
		    </tr>
		<% Else %>
		    <tr>
		        <td class="cell_header"colspan="2">
		            処理対象店舗名
		        </td>
		        <td class="cell_field" style="padding:8px 8px 8px 8px;">
		        	<% If aplngTankaAraigaeTenpoCnt > 0 Then %>
						<% cwStr(apstrTankaAraigaeTenpoTbl(0,0)) %><% = cfIIf( aplngTankaAraigaeTenpoCnt > 1 ,"　他　" & aplngTankaAraigaeTenpoCnt-1 & "件","") %>
					<% End If %>
		        </td>
		    </tr>
		<% End If %>
    <% Else %>
    <tr>
        <td class="cell_header" colspan="2">
            締日
        </td>
        <td class="cell_field" colspan="2">
            <% cwStr( cfIIf( apintKessanDay=99,"月末",Right(apintKessanDay,2) & "日" ) ) %>
        </td>
    </tr>
    <% End If %>
    <% If xblnZenkaiShoriEnd Then %>
	    <tr>
	        <td class="cell_header" rowspan="<% = aplngZaikoShimeErrorCnt + 3 %>">
	            前回
	        </td>
	        <td class="cell_header">
	            処理年月
	        </td>
	        <td class="cell_field">
				<% cwStr(xstrZenkaiShoriNengetu) %>
	        </td>
	    </tr>
	    <tr>
	        <td class="cell_header">
	            処理日時
	        </td>
	        <td class="cell_field">
	        	<% If( aplngZaikoShimeKanriCnt > 0 )Then %>
	            	<% cwStr( xstrZenkaiShoriNichiji ) %>
	            <% End If %>
	        </td>
	    </tr>
	    <tr>
	        <td class="cell_header">
	            処理結果
	        </td>
	        <td class="cell_field" style="line-height:17px; padding:4px 4px 4px 4px;">
            	<% = xstrLinkHrefTagStart %>
                <% cwStr(xstrShoriMsg) %>
                <% = xstrLinkHrefTagEnd %>
	        </td>
	    </tr>
	    <% For xIdx = 0 to aplngZaikoShimeErrorCnt - 1 %>
		    <tr>
			    <% If xIdx = 0 Then %>
			        <td class="cell_header" rowspan="<% cwStr(aplngZaikoShimeErrorCnt) %>">
			            処理エラー詳細
			        </td>
			    <% End If %>
		        <td class="cell_field">
		            <% cwStr(aparrZaikoShimeErrorTbl(P_CON_COL_SHIME_ERR_DETAIL_MSG,xIdx)) %>
		        </td>
		    </tr>
	    <% Next %>
	<% Else %>
	    <tr>
	        <td class="cell_header" colspan="2">
	            処理状況
	        </td>
	        <td class="cell_field">
	            <marquee scrolldelay="20" truespeed scrollamount="1">
	                <% cwStr(xstrShoriMsg) %>
	            </marquee>
	        </td>
	    </tr>
	<% End If %>
    </table>
    
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(apintFcMode) %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(apintTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmShime" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />
    
    <input type="hidden" id="intKessanDay"          name="intKessanDay"          value="<% cwStr(apintKessanDay) %>" />
    <input type="hidden" id="intGatsudoFlg"         name="intGatsudoFlg"         value="<% cwStr(apintGatsudoFlg) %>" />
    <input type="hidden" id="strZaikoShimeKitenDay" name="strZaikoShimeKitenDay" value="<% cwStr(apstrZaikoShimeKitenDay) %>" />
    <input type="hidden" id="strZaikoShimeEndDay"   name="strZaikoShimeEndDay"   value="<% cwStr(apstrZaikoShimeEndDay) %>" />

	<input type="hidden" id="strZaikoShimeDate" name="strZaikoShimeDate"  value="<% cwStr( Left(apstrZaikoShimeDate,4) & "年" & Right(apstrZaikoShimeDate,2) & "月度" ) %>" />
	<input type="hidden" id="dateZaikoShimeDate" value="<% cwStr(apstrZaikoShimeDate) %>" />
	<input type="hidden" id="dateZaikoShimeDate_Zenkai" value="<% cwStr(apstrZaikoShimeDate_Zenkai) %>" />
	
	<input type="hidden" id="intShimeStatusNumber" value="<% cwStr(xintStatusNumber) %>" />
	<input type="hidden" id="intRedColorInfoNumber" value="<% cwStr(xintRedColorInfoNumber) %>" />

	<input type="hidden" id="intKyouseiSyuryoFlg"  value="<% cwStr(apintKyouseiSyuryoFlg) %>" />
	<input type="hidden" id="strShimebiIsToday" value="<% cwStr(apblnShimebiIsToday) %>" />
<%
End Sub
%>
