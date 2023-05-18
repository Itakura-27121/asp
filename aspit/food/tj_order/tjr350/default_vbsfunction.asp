<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'*              : Rev 23.5.09 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        '"企業マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case P_CON_RESULT_CODE_TENPO_MASTER_NONE
        '"店舗マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case P_CON_RESULT_CODE_JUCHU_KIHON_MASTER_NONE
        '"受注基本マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "受注基本")
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。"
        xMessage = MSG_ERR057
    End Select
    
    afGetMessage = xMessage
    
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJokenMessage" style="width:720px; text-align:center;"></div>
</div>
<%
End Sub


Function afGetNohinDateLabelText(ByRef rstrNohinDateLabel)
'************************************************************************
'*  関数名      : Function afGetNohinDateLabelText()
'*  機能概要    : MNT_特別ﾗﾍﾞﾙ置換より"納品予定日"の置換ラベル取得処理
'*  引数        : rstrNohinDateLabel : ラベル文字列セット変数
'*  戻り値      : True:成功  False:失敗
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetNohinDateLabelText = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT [置換ﾗﾍﾞﾙ] "
    xSql = xSql & "  FROM [MNT_特別ﾗﾍﾞﾙ置換] "
    xSql = xSql & " WHERE 元ﾗﾍﾞﾙ   = '納品予定日' "
    xSql = xSql & "   AND 企業区分 = 2 "
    xSql = xSql & "   AND 企業CD   = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)   '仕入先CD:Numeric(8, 0)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetNohinDateLabelText(kensaku_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrNohinDateLabel = CStr(xDBResult.FirstData)
    Case SQL_DATA_NONE
        rstrNohinDateLabel = "納品予定日"
    Case Else
        'SQL_NG
        afGetNohinDateLabelText = False
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    afGetNohinDateLabelText = True
End Function


Function afInsertLogTable(ByVal vstrSessionId , ByVal vstrWorkCreateDate, ByVal vstrServerName , ByVal vlngShoriKubun , ByVal vlngOutputExtensionKubun ,  ByVal vstrRirekiId ,  ByRef rstrShoriId)
'************************************************************************
'*  関数名      : Function afInsertLogTable
'*  機能概要    : [L_受注予定出力ログ]へ登録
'*  引数        : ByVal vstrSessionId             : セッションID(IN)
'*              : ByVal vstrWorkCreateDate        : 作成日時(IN)
'*              : ByVal vstrServerName            : ｻｰﾊﾞｰ名(IN)
'*              : ByVal vlngShoriKubun            : 処理区分(IN)
'*              : ByVal vlngOutputExtensionKubun  : ファイル区分(IN)
'*              : ByVal vstrRirekiId              : 履歴ID(IN)
'*              : ByRef rstrShoriId               : 発行処理ID(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xTemp
    Dim xValue
    Dim xIdx
    Dim xHyojijunCnt
    
    afInsertLogTable = False
    
    Set xParameterList = New ParameterList

    '--------------------------------------------------
    ' [L_受注予定出力ログ]へ登録
    '--------------------------------------------------
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [L_受注予定出力ログ] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[ｻｰﾊﾞｰ名]"
    xSql = xSql & ",[処理ｽﾃｰﾀｽ]"
    xSql = xSql & ",[ﾌｧｲﾙ名]"
    xSql = xSql & ",[保存先ﾌｧｲﾙﾊﾟｽ]"
    xSql = xSql & ",[処理区分]"
    xSql = xSql & ",[ﾌｧｲﾙ区分]"
    xSql = xSql & ",[履歴ID]"
    xSql = xSql & ",[帳票設定_ページ番号]"
    xSql = xSql & ",[帳票設定_出力日付]"
    xSql = xSql & ",[帳票設定_出力時間]"
    xSql = xSql & ")"
    xSql = xSql & " VALUES"
    xSql = xSql & "(?"
    xSql = xSql & ",?"
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(vstrSessionId, 20)      '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(vstrWorkCreateDate, 19) '<作成日時 , varchar(19),>
    Call xParameterList.AddVarchar(vstrServerName, 20)     '<ｻｰﾊﾞｰ名  , varchar(20),>
    xSql = xSql & ",0"    '<処理ｽﾃｰﾀｽ, numeric(1,0),>
    xSql = xSql & ",'' "    '<ﾌｧｲﾙ名>
    xSql = xSql & ",'' "    '<保存先ﾌｧｲﾙﾊﾟｽ>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(vlngShoriKubun, 1, 0)            '<処理区分, numeric(1,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(vlngOutputExtensionKubun, 1, 0)  '<ファイル区分, numeric(1,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(vstrRirekiId, 32, 0)             '<履歴ID, numeric(32,0),>
    xSql = xSql & ",? "
    Call xParameterList.AddNumeric(aplngFormatPage, 1, 0)           '帳票設定_ページ番号 , numeric(1,0)
    xSql = xSql & ",? "
    Call xParameterList.AddNumeric(aplngFormatDate, 1, 0)           '帳票設定_出力日付 , numeric(1,0)
    xSql = xSql & ",? "
    Call xParameterList.AddNumeric(aplngFormatTime, 1, 0)           '帳票設定_出力時間 , numeric(1,0)
    xSql = xSql & ")"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertLogTable(kensakuAjax_SearchExecuteFromLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()

    'SQL文(IDの取得)
    xSql = "SELECT"
    xSql = xSql & " @@IDENTITY"
    xSql = xSql & " FROM [L_受注予定出力ログ]"
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afInsertLogTable(kensakuAjax_SearchExecuteFromLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrShoriId = CStr(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afInsertLogTable = True
    
End Function


Function afExecuteBatch(ByVal vstrShoriId)
'************************************************************************
'*  関数名      : Function afExecuteBatch
'*  機能概要    : バッチ処理EXEを実行
'*  引数        : ByVal vstrShoriId  : 処理ID(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xExe        '実行するバッチコマンドのフルパス＋引数
    Dim xWshShell   'WScript.Shellオブジェクト
    
    afExecuteBatch = False
    
    'TSP180.exe (起動タイプ) (処理ID)
    xExe = ""
    xExe = xExe & SERVER_EXEPATH & "\BATCH\TJP360\TJP360.exe"
    xExe = xExe & " """ & vstrShoriId & """"
    If agblnDebugMode Then
        Call csWriteDebugLog("afExecuteBatch(kensakuAjax_SearchExecuteFromLayer.asp)", "xExe=" & xExe)
    End If
    
On Error Resume Next 'Require For ExecuteBatch : バッチ起動の為に必要
    
    'EXE実行
    Set xWshShell = Server.CreateObject("WScript.Shell")
    xWshShell.Run xExe
    Set xWshShell = Nothing
    If err <> 0 Then
        Call csWriteErrorLog("afExecuteBatch(kensakuAjax_SearchExecuteFromLayer.asp)", "バッチ起動エラー:" & err.Description)
        Exit Function
    End If
    
    afExecuteBatch = True
    
End Function


Function afGetResultMessage(ByVal vFileKubun , ByVal vShoriStatus)
'************************************************************************
'*  関数名      : Function afGetResultMessage
'*  機能概要    : L_受注予定出力ログ.処理ｽﾃｰﾀｽよりエラー文字列取得
'*  引数        : ByVal vFileKubun   : ファイル区分(IN)
'*              : ByVal vShoriStatus : 処理ｽﾃｰﾀｽ(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xMessage
    
    If CLng(vShoriStatus) >= 100 Then
        Select Case CLng(vShoriStatus)
        Case P_CON_SHORI_STATUS_SUCCESS
            xMessage = ""
        Case P_CON_SHORI_STATUS_DATA_NONE
    	    '「検索データはありませんでした。」
            xMessage = MSG_INF007
        Case Else
    	    If CLng(vFileKubun) = P_CON_OUTPUT_EXTENSION_KUBUN_PDF Then
    		    '「プレビューに失敗しました。」
        	    xMessage = MSG_ERR023
    	    Else
    		    '「ダウンロードに失敗しました。」
        	    xMessage = MSG_ERR022
    	    End If
        End Select
    Else
        xMessage = ""
    End If
    
    afGetResultMessage = xMessage
    
End Function

Function selectExistAllEigyoshoControlFlg()
    '************************************************************************
    '*  関数名      : Function afselectExistAll()
    '*  機能概要    : ログイン営業所CD = 0 かつ M_仕入先.営業所無しユーザ全営業所操作フラグ = True であるかどうか判定
    '*  引数        : なし
	'*  戻り値      : True/False
    '*  備考        : TJR240からコピー
	'*  更新履歴    : Rev 23.4.28 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
    '************************************************************************
	Dim xSql
	Dim xParameterList
    Dim rListTbl()
    Dim rListCnt
    selectExistAllEigyoshoControlFlg = False
	Set xParameterList = New ParameterList
	
	xSql = "SELECT"
	xSql = xSql & " [M_仕入先].[営業所無しユーザ全営業所操作フラグ]"
	xSql = xSql & " FROM [M_仕入先] WITH(NOLOCK)" 
	xSql = xSql & " WHERE [M_仕入先].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "selectExistAllEigyoshoControlFlg(default_vbsfunction.asp)", agstrLogName, agblnDebugMode)
	Case SQL_SUCCESS
		'SQL_SUCCESS
        If aplngLogonEigyoshoCd = 0 Then
	        apblnEigyoshoResultFlg = rListTbl(0, 0)
        End If
		selectExistAllEigyoshoControlFlg = True
	Case Else
	End Select
	Set xParameterList = Nothing

End Function

%>
