<!-- kensakuAjax_torikomi.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb60/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_torikomi.asp
'*  機能概要    : 速報データ取込処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'*              : Rev 17.5.10 No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'************************************************************************

    If agblnDebugMode Then
        agstrLogName = SESSION("PROCID") & "_DebugMode"
    Else
        agstrLogName = SESSION("PROCID")
    End If

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If

	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	aplngKigyoCD	     = apRequestDataMap.GetLng("lngKigyo", 0)
	apintTenpoCD         = apRequestDataMap.GetInt("intTenpo", 0)
    apintExeKickFlg      = apRequestDataMap.GetInt("intExeKickFlg", 0)
    aplngShuturyoku      = apRequestDataMap.GetInt("lngShuturyoku", 0)
    apdateUriagebi       = apRequestDataMap.GetStr("dateUriagebi")
    aplngHyojijouken     = apRequestDataMap.GetInt("lngHyojijouken", 0)
    apstrWorkCreateDate  = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	aplngResultCode      = G_CON_RESULT_CODE_SUCCESSFUL

    Call csCollectOperationLog("取込実行 企業CD：" & aplngKigyoCD & " 店舗CD：" & apintTenpoCD)

    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then

        'メイン処理呼び出し
        Call asAjaxMain()

        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If

    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_Torikomi
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'*              : Rev 17.5.10 No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'************************************************************************
        
    If apintExeKickFlg = P_CON_EXE_KICK Then                
	    '--------------------------------------------------------
	    ' 実テーブルの更新
	    '--------------------------------------------------------
	    '取込ボタンを押したところ→「処理中」
        If Not afUpdateWork_TorikomiShoriStatus_Shorityuu() Then
		    Exit Sub
	    End If
        
        '取込ボタンが押されていないところ→取込ボタン非表示
        If Not afUpdateWork_TorikomiShoriStatus_Hihyouji() Then
		    Exit Sub
	    End If

	    '--------------------------------------------------------
	    ' 取込処理EXEのパスを取得
	    '--------------------------------------------------------
	    If Not afGetTorikomiExePath(apstrTorikomiExePath) Then
		    Exit Sub
	    End If
            
	    '--------------------------------------------------------
	    ' 取込処理を起動
	    '--------------------------------------------------------
	    If Not afKickBatchExe(apstrTorikomiExePath) Then
		    Exit Sub
	    End If
    End If

	'--------------------------------------------------------
	' 取込処理ｽﾃｰﾀｽと行番号を取得
	'--------------------------------------------------------    
	If Not afGetWork_TorikomiShoriStatus() Then
		Exit Sub
	End If

	'--------------------------------------------------------
	' 実テーブルの更新
	'--------------------------------------------------------
    If apMeisaiDBResult.RecordTbl(0,0) = "9" Then        
        '更新日付を取得
	    If Not afGetWork_ResetDate() Then
		    Exit Sub
	    End If
        If apMeisaiDBResult_ResetDate.RecordCnt = 0 Then
            'データ無し→「取込データ無し」
            If Not afUpdateWork_TorikomiShoriStatus_DataNone() Then
		        Exit Sub
	        End If
        Else
            'ワークの作成日時と取得した更新日付を比較
            If CDate(apstrWorkCreateDate) < CDate(apMeisaiDBResult_ResetDate.RecordTbl(0,0)) Then
	            '店舗明細更新
                If Not afUpdateWorkDataList() Then
		            Exit Sub
	            End If
                '総合計更新
                If aplngShuturyoku = P_CON_SOU_GOUKEI Or aplngShuturyoku = P_CON_MEISAI_GOUKEI Then            
	                If Not afUpdateWorkDataList_Goukei() Then
		                Exit Sub
	                End If
                End If
            Else
                '更新日付が更新されていない→「取込データ無し」
                If Not afUpdateWork_TorikomiShoriStatus_DataNone() Then
		            Exit Sub
	            End If
            End If
        End If
    End If
    If apMeisaiDBResult.RecordTbl(0,0) <> "2" Then
        '取込処理を行っていないところ→取込ボタン表示
        If Not afUpdateWork_TorikomiShoriStatus_Hyouji() Then
		    Exit Sub
	    End If
    End If
End Sub

Function afUpdateWork_TorikomiShoriStatus_Shorityuu()
'************************************************************************
'*  関数名      : Function afUpdateWork_TorikomiShoriStatus_Shorityuu
'*  機能概要    : 取込処理ｽﾃｰﾀｽを更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_TorikomiShoriStatus_Shorityuu = False
    
    Set xParameterList = New ParameterList        
    'SQL文
    xSql = ""
    xSql = xSql & " UPDATE [WTA_売上速報]"
    xSql = xSql & " SET [取込処理ｽﾃｰﾀｽ] = 2"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCD, 5, 0)          '店舗CD, numeric(5, 0)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_TorikomiShoriStatus_Shorityuu(kensakuAjax_torikomi.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_TorikomiShoriStatus_Shorityuu = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
     
End Function

Function afUpdateWork_TorikomiShoriStatus_Hihyouji()
'************************************************************************
'*  関数名      : Function afUpdateWork_TorikomiShoriStatus_Hihyouji
'*  機能概要    : 取込処理ｽﾃｰﾀｽを更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_TorikomiShoriStatus_Hihyouji = False
    
    Set xParameterList = New ParameterList        
    'SQL文
    xSql = ""
    xSql = xSql & " UPDATE [WTA_売上速報]"
    xSql = xSql & " SET [取込処理ｽﾃｰﾀｽ] = 1"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [取込処理ｽﾃｰﾀｽ] = 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_TorikomiShoriStatus_Hihyouji(kensakuAjax_torikomi.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_TorikomiShoriStatus_Hihyouji = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
     
End Function

Function afUpdateWork_TorikomiShoriStatus_Hyouji()
'************************************************************************
'*  関数名      : Function afUpdateWork_TorikomiShoriStatus_Hyouji
'*  機能概要    : 取込処理ｽﾃｰﾀｽを更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_TorikomiShoriStatus_Hyouji = False
    
    Set xParameterList = New ParameterList        
    'SQL文
    xSql = ""
    xSql = xSql & " UPDATE [WTA_売上速報]"
    xSql = xSql & " SET [取込処理ｽﾃｰﾀｽ] = 0"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [店舗CD] <> 99999"
    xSql = xSql & " AND [取込処理ｽﾃｰﾀｽ] = 1"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_TorikomiShoriStatus_Hyouji(kensakuAjax_torikomi.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_TorikomiShoriStatus_Hyouji = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
     
End Function

Function afUpdateWork_TorikomiShoriStatus_DataNone()
'************************************************************************
'*  関数名      : Function afUpdateWork_TorikomiShoriStatus_DataNone
'*  機能概要    : 取込処理ｽﾃｰﾀｽを更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_TorikomiShoriStatus_DataNone = False
    
    Set xParameterList = New ParameterList        
    'SQL文
    xSql = ""
    xSql = xSql & " UPDATE [WTA_売上速報]"
    xSql = xSql & " SET [取込処理ｽﾃｰﾀｽ] = 7"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCD, 5, 0)          '店舗CD, numeric(5, 0)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_TorikomiShoriStatus_DataNone(kensakuAjax_torikomi.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_TorikomiShoriStatus_DataNone = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
     
End Function

Function afKickBatchExe(ByVal vstrTorikomiExePath)
'************************************************************************
'*  関数名      : Function afKickBatchExe
'*  機能概要    : 取込処理を起動
'*  引数        : ByVal vstrTorikomiExePath：取込処理EXEのパス(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'*              : Rev 17.5.10 No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'************************************************************************
	Dim objWScript
	Dim xExe
	
	afKickBatchExe = False
	
On Error Resume Next
	
	'--------------------------------------------------
	' バッチ処理EXEを実行
	'   引数１．SESSIONID
	'   引数２．作成日時
	'   引数３．サーバー名
	'   引数４．企業CD
	'   引数５．店舗CD
	'--------------------------------------------------
	xExe = ""
	xExe = xExe & SERVER_EXEPATH & vstrTorikomiExePath
	xExe = xExe & " """ & Session.SessionID & """"
	xExe = xExe & " """ & apstrWorkCreateDate & """"
	xExe = xExe & " """ & apstrServerName & """"
	xExe = xExe & " """ & aplngKigyoCD & """"
	xExe = xExe & " """ & apintTenpoCD & """"
	Call csOutputLogDebug("afKickBatchExe(kensakuAjax_torikomi.asp)", "【Exe】" & xExe, apblnConst_DebugMode)
	
	'EXE実行
	Set objWScript = Server.CreateObject("WScript.Shell")
	objWScript.Run xExe
	Set objWScript = Nothing
	If err <> 0 Then
		aplngResultCode = G_CON_RESULT_CODE_NG
		Call csOutputLogTxt(err.number, "afKickBatchExe(kensakuAjax_torikomi.asp):バッチ起動に失敗:" & err.Description & "【Exe】" & xExe, "Error", "tafb60")
		Exit Function
	End If
	
	afKickBatchExe = True
	
End Function

Function afGetWork_TorikomiShoriStatus()
'************************************************************************
'*  関数名      : Function afGetWork_TorikomiShoriStatus
'*  機能概要    : 取込処理ｽﾃｰﾀｽと行番号を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWork_TorikomiShoriStatus = False
        
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [取込処理ｽﾃｰﾀｽ]"'0:index
    xSql = xSql & ",[行番号]"'1
    xSql = xSql & " FROM [WTA_売上速報] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCD, 5, 0)          '店舗CD, numeric(5, 0)

    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWork_TorikomiShoriStatus(kensakuAjax_torikomi.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
        afGetWork_TorikomiShoriStatus = True
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
     
End Function

Function afGetWork_ResetDate()
'************************************************************************
'*  関数名      : Function afGetWork_ResetDate
'*  機能概要    : 更新日付を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWork_ResetDate = False
        
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [更新日付]"'0:index
    xSql = xSql & " FROM [A_速報_日別売上F] WITH(NOLOCK)"
    xSql = xSql & " WHERE A_速報_日別売上F.企業CD = ?"
    xSql = xSql & " AND A_速報_日別売上F.店舗CD = ?"
    xSql = xSql & " AND A_速報_日別売上F.売上日 = ?"
    Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCD, 5, 0)          '店舗CD, numeric(5, 0)
    Call xParameterList.AddVarchar(apdateUriagebi, 19)          '売上日, varchar(19)

    Set apMeisaiDBResult_ResetDate = cfSelectArrayData(xSql, xParameterList, "afGetWork_ResetDate(kensakuAjax_torikomi.asp)")
    Select Case apMeisaiDBResult_ResetDate.Code
    Case SQL_SUCCESS
        afGetWork_ResetDate = True
    Case SQL_DATA_NONE
        afGetWork_ResetDate = True
    Case Else
        'SQL_NG
        If apMeisaiDBResult_ResetDate.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
     
End Function

Function afUpdateWorkDataList()
'************************************************************************
'*  関数名      : Function afUpdateWorkDataList
'*  機能概要    : 店舗明細を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWorkDataList = False
    
    Set xParameterList = New ParameterList        
    'SQL文
    xSql = ""
    xSql = xSql & " UPDATE WTA_売上速報 SET"
    xSql = xSql & " 速報日別存在ﾌﾗｸﾞ   = 1"
    xSql = xSql & ",速報時間別存在ﾌﾗｸﾞ = TorikomiData.速報時間別存在ﾌﾗｸﾞ"
    xSql = xSql & ",速報ﾒﾆｭｰ別存在ﾌﾗｸﾞ = TorikomiData.速報ﾒﾆｭｰ別存在ﾌﾗｸﾞ"
    xSql = xSql & ",速報ﾃﾞｰﾀ作成日時   = TorikomiData.速報ﾃﾞｰﾀ作成日時"
    xSql = xSql & ",予算金額		   = TorikomiData.金額"
    xSql = xSql & ",未会計件数		   = TorikomiData.未会計件数"
    xSql = xSql & ",未会計金額		   = TorikomiData.未会計金額"
    xSql = xSql & ",売上金額		   = TorikomiData.売上金額"
    xSql = xSql & ",客数			   = TorikomiData.客数"
    xSql = xSql & ",組数			   = TorikomiData.組数"
    xSql = xSql & ",ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数  = TorikomiData.ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数"
    xSql = xSql & ",ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額  = TorikomiData.POSﾒﾆｭｰ取消金額"
    xSql = xSql & ",POSﾒﾆｭｰ取消件数	   = TorikomiData.POSﾒﾆｭｰ取消件数"
    xSql = xSql & ",POSﾒﾆｭｰ取消金額	   = TorikomiData.POSﾒﾆｭｰ取消金額"
    xSql = xSql & ",会計前一括取消件数 = TorikomiData.会計前一括取消件数"
    xSql = xSql & ",会計前一括取消金額 = TorikomiData.会計前一括取消金額"
    xSql = xSql & ",会計後一括取消件数 = TorikomiData.会計後一括取消件数"
    xSql = xSql & ",会計後一括取消金額 = TorikomiData.会計後一括取消金額"
    xSql = xSql & ",最終取込日時	   = TorikomiData.更新日付"
    xSql = xSql & " FROM WTA_売上速報"
    xSql = xSql & " INNER JOIN ("
    xSql = xSql & " SELECT"
    xSql = xSql & " A_速報_日別売上F.企業CD"
    xSql = xSql & ",A_速報_日別売上F.速報ﾃﾞｰﾀ作成日時"
    xSql = xSql & ",A_日別売上予算F.金額"
    xSql = xSql & ",A_速報_日別売上F.未会計件数"
    xSql = xSql & ",A_速報_日別売上F.未会計金額"    
    If aplngHyojijouken = P_CON_JUN_URIAGE_ZEIKOMI Then
        xSql = xSql & ",ISNULL([A_速報_日別売上F].[純売上]+[A_速報_日別売上F].[消費税],0) AS 売上金額"
    ElseIf aplngHyojijouken = P_CON_JUN_URIAGE_ZEINUKI Then
        xSql = xSql & ",ISNULL([A_速報_日別売上F].[純売上],0) AS 売上金額"
    ElseIf aplngHyojijouken = P_CON_SOU_URIAGE_ZEIKOMI Then
        xSql = xSql & ",ISNULL([A_速報_日別売上F].[総売上]+[A_速報_日別売上F].[消費税],0) AS 売上金額"
    ElseIf aplngHyojijouken = P_CON_SOU_URIAGE_ZEINUKI Then
        xSql = xSql & ",ISNULL([A_速報_日別売上F].[総売上],0) AS 売上金額"
    End If
    xSql = xSql & ",A_速報_日別売上F.客数"
    xSql = xSql & ",A_速報_日別売上F.組数"
    xSql = xSql & ",A_速報_日別売上F.ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数"
    xSql = xSql & ",A_速報_日別売上F.ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額"
    xSql = xSql & ",A_速報_日別売上F.POSﾒﾆｭｰ取消件数"
    xSql = xSql & ",A_速報_日別売上F.POSﾒﾆｭｰ取消金額"
    xSql = xSql & ",A_速報_日別売上F.会計前一括取消件数"
    xSql = xSql & ",A_速報_日別売上F.会計前一括取消金額"
    xSql = xSql & ",A_速報_日別売上F.会計後一括取消件数"
    xSql = xSql & ",A_速報_日別売上F.会計後一括取消金額"
    xSql = xSql & ",A_速報_日別売上F.更新日付"
    xSql = xSql & ",CASE WHEN EXISTS (SELECT * FROM A_速報_日別時間別売上F WHERE 企業CD = ? AND 店舗CD = ? AND 売上日 = ?) THEN 1 ELSE 0 END 速報時間別存在ﾌﾗｸﾞ"
    Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCD, 5, 0)          '店舗CD, numeric(5, 0)
    Call xParameterList.AddVarchar(apdateUriagebi, 19)          '売上日, varchar(19)
    xSql = xSql & ",CASE WHEN EXISTS (SELECT * FROM A_速報_日別ﾒﾆｭｰF WHERE 企業CD = ? AND 店舗CD = ? AND 売上日 = ?) THEN 1 ELSE 0 END 速報ﾒﾆｭｰ別存在ﾌﾗｸﾞ"
    Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCD, 5, 0)          '店舗CD, numeric(5, 0)
    Call xParameterList.AddVarchar(apdateUriagebi, 19)          '売上日, varchar(19)
    xSql = xSql & " FROM A_速報_日別売上F"
    xSql = xSql & " LEFT JOIN A_日別売上予算F"
    xSql = xSql & " ON A_日別売上予算F.企業CD = A_速報_日別売上F.企業CD"
    xSql = xSql & " AND A_日別売上予算F.店舗CD = A_速報_日別売上F.店舗CD"
    xSql = xSql & " AND A_日別売上予算F.売上日 = A_速報_日別売上F.売上日"
    xSql = xSql & " WHERE A_速報_日別売上F.企業CD = ?"
    xSql = xSql & " AND A_速報_日別売上F.店舗CD = ?"
    xSql = xSql & " AND A_速報_日別売上F.売上日 = ?"
    Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCD, 5, 0)          '店舗CD, numeric(5, 0)
    Call xParameterList.AddVarchar(apdateUriagebi, 19)          '売上日, varchar(19)
    xSql = xSql & " ) TorikomiData"
    xSql = xSql & " ON WTA_売上速報.企業CD = TorikomiData.企業CD"
    xSql = xSql & " WHERE WTA_売上速報.SESSIONID = ?"
    xSql = xSql & " AND WTA_売上速報.作成日時 = ?"
    xSql = xSql & " AND WTA_売上速報.サーバー名 = ?"
    xSql = xSql & " AND WTA_売上速報.企業CD = ?"
    xSql = xSql & " AND WTA_売上速報.店舗CD = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCD, 5, 0)          '店舗CD, numeric(5, 0)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkDataList(kensakuAjax_torikomi.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWorkDataList = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
     
End Function

Function afUpdateWorkDataList_Goukei()
'************************************************************************
'*  関数名      : Function afUpdateWorkDataList_Goukei
'*  機能概要    : 総合計を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWorkDataList_Goukei = False

    '売上基本マスタ相違判断(時間別)
    If Not afCheckUriageKihonMaster_jikanbetu() Then
        Exit Function
    End If
    '売上基本マスタ相違判断(ﾒﾆｭｰ別)
    If Not afCheckUriageKihonMaster_menubetu() Then
        Exit Function
    End If
    
    Set xParameterList = New ParameterList        
    'SQL文
    xSql = ""    
    xSql = xSql & " UPDATE WTA_売上速報 SET"
    xSql = xSql & " 速報日別存在ﾌﾗｸﾞ   = 1"
    xSql = xSql & ",速報時間別存在ﾌﾗｸﾞ = TorikomiData.速報時間別存在ﾌﾗｸﾞ"
    xSql = xSql & ",速報ﾒﾆｭｰ別存在ﾌﾗｸﾞ = TorikomiData.速報ﾒﾆｭｰ別存在ﾌﾗｸﾞ"
    xSql = xSql & ",予算金額		   = TorikomiData.予算金額"
    xSql = xSql & ",未会計件数		   = TorikomiData.未会計件数"
    xSql = xSql & ",未会計金額		   = TorikomiData.未会計金額"
    xSql = xSql & ",売上金額		   = TorikomiData.売上金額"
    xSql = xSql & ",客数			   = TorikomiData.客数"
    xSql = xSql & ",組数			   = TorikomiData.組数"
    xSql = xSql & ",ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数  = TorikomiData.ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数"
    xSql = xSql & ",ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額  = TorikomiData.POSﾒﾆｭｰ取消金額"
    xSql = xSql & ",POSﾒﾆｭｰ取消件数	   = TorikomiData.POSﾒﾆｭｰ取消件数"
    xSql = xSql & ",POSﾒﾆｭｰ取消金額	   = TorikomiData.POSﾒﾆｭｰ取消金額"
    xSql = xSql & ",会計前一括取消件数 = TorikomiData.会計前一括取消件数"
    xSql = xSql & ",会計前一括取消金額 = TorikomiData.会計前一括取消金額"
    xSql = xSql & ",会計後一括取消件数 = TorikomiData.会計後一括取消件数"
    xSql = xSql & ",会計後一括取消金額 = TorikomiData.会計後一括取消金額"
    xSql = xSql & " FROM WTA_売上速報"
    xSql = xSql & " INNER JOIN ("
    xSql = xSql & " SELECT"
    xSql = xSql & " 99999999 企業CD"
    xSql = xSql & ",CASE WHEN COUNT([WTA_売上速報].[店舗CD]) = COUNT([WTA_売上速報].[予算金額]) THEN SUM([WTA_売上速報].[予算金額]) ELSE NULL END AS 予算金額"
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[未会計件数]),0) AS 未会計件数"
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[未会計金額]),0) AS 未会計金額"
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[売上金額]),0) AS 売上金額"
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[客数]),0) AS 客数"
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[組数]),0) AS 組数"
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数]),0) AS ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数"
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額]),0) AS ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額"
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[POSﾒﾆｭｰ取消件数]),0) AS POSﾒﾆｭｰ取消件数"
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[POSﾒﾆｭｰ取消金額]),0) AS POSﾒﾆｭｰ取消金額"
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[会計前一括取消件数]),0) AS 会計前一括取消件数"
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[会計前一括取消金額]),0) AS 会計前一括取消金額"
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[会計後一括取消件数]),0) AS 会計後一括取消件数"
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[会計後一括取消金額]),0) AS 会計後一括取消金額"
    xSql = xSql & ",CASE WHEN SUM([WTA_売上速報].[速報時間別存在ﾌﾗｸﾞ]) = 0 OR SUM([WTA_売上速報].[速報時間別存在ﾌﾗｸﾞ]) IS NULL THEN 0 ELSE"
    If apblnFlgUriKihonDiff_jikanbetu Then
        xSql = xSql & " 2 END 速報時間別存在ﾌﾗｸﾞ"
    Else
        xSql = xSql & " 1 END 速報時間別存在ﾌﾗｸﾞ"
    End If
    xSql = xSql & ",CASE WHEN SUM([WTA_売上速報].[速報ﾒﾆｭｰ別存在ﾌﾗｸﾞ]) = 0 OR SUM([WTA_売上速報].[速報ﾒﾆｭｰ別存在ﾌﾗｸﾞ]) IS NULL THEN 0 ELSE"
    If apblnFlgUriKihonDiff_menubetu Then
        xSql = xSql & " 2 END 速報ﾒﾆｭｰ別存在ﾌﾗｸﾞ"
    Else
        xSql = xSql & " 1 END 速報ﾒﾆｭｰ別存在ﾌﾗｸﾞ"
    End If
    xSql = xSql & " FROM WTA_売上速報"
    xSql = xSql & " INNER JOIN [A_速報_日別売上F]"
    xSql = xSql & " ON [WTA_売上速報].[企業CD] = [A_速報_日別売上F].[企業CD]"
    xSql = xSql & " AND [WTA_売上速報].[店舗CD] = [A_速報_日別売上F].[店舗CD]"
    xSql = xSql & " AND [A_速報_日別売上F].[売上日] = ?"
    xSql = xSql & " WHERE WTA_売上速報.SESSIONID = ?"
    xSql = xSql & " AND WTA_売上速報.作成日時 = ?"
    xSql = xSql & " AND WTA_売上速報.サーバー名 = ?"
    Call xParameterList.AddVarchar(apdateUriagebi, 19)          '売上日, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " ) TorikomiData"
    xSql = xSql & " ON WTA_売上速報.企業CD = TorikomiData.企業CD"
    xSql = xSql & " WHERE WTA_売上速報.SESSIONID = ?"
    xSql = xSql & " AND WTA_売上速報.作成日時 = ?"
    xSql = xSql & " AND WTA_売上速報.サーバー名 = ?"
    xSql = xSql & " AND WTA_売上速報.店舗CD = 99999"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkDataList_Goukei(kensakuAjax_torikomi.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWorkDataList_Goukei = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
     
End Function

Function afGetTorikomiExePath(ByRef rstrTorikomiExePath)
'************************************************************************
'*  関数名      : Function afGetTorikomiExePath
'*  機能概要    : 取込処理EXEのパスを取得
'*  引数        : ByRef rstrTorikomiExePath：取込処理EXEのパス(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.5.10 No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetTorikomiExePath = False
        
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT TOP 1"
    xSql = xSql & " 速報取込exeパス"
    xSql = xSql & " FROM MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ WITH(NOLOCK)"
    xSql = xSql & " WHERE"
    xSql = xSql & "   EXISTS (" 
    xSql = xSql & "     SELECT *"
    xSql = xSql & "     FROM M_売上ﾃﾞｰﾀ取込管理_付加情報 WITH(NOLOCK)"
    xSql = xSql & "     WHERE"
    xSql = xSql & "       MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ.POS種別 = M_売上ﾃﾞｰﾀ取込管理_付加情報.POS種別" 
    xSql = xSql & "       AND 企業CD = ?" 
    xSql = xSql & "       AND 店舗CD = ?"
    xSql = xSql & "   )" 
    Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)          '店舗CD, numeric(4, 0)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetTorikomiExePath(kensakuAjax_torikomi.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afGetTorikomiExePath = True
        rstrTorikomiExePath = xDBResult.RecordTbl(0,0)
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NG
        Call csOutputSqlLogError_Param("afGetTorikomiExePath(kensakuAjax_torikomi.asp):SQL_DATA_NONE", xSql, xParameterList)
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

End Function

Sub asCreateHtml_Torikomi()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Torikomi()
'*  機能概要    : 取込処理結果のHTMLを出力する
'*  引数        :
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
%>
<input type="hidden" id="hidExecuteTorikomi_ReloadKigyoCD"   value="<%cwStr(aplngKigyoCD)%>" />
<input type="hidden" id="hidExecuteTorikomi_ReloadTenpoCD"   value="<%cwStr(apintTenpoCD)%>" />
<input type="hidden" id="hidExecuteTorikomi_ReloadStatus"    value="<%cwStr(apMeisaiDBResult.RecordTbl(0,0))%>" />
<input type="hidden" id="hidExecuteTorikomi_ReloadRowNumber" value="<%cwStr(apMeisaiDBResult.RecordTbl(1,0))%>" />
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidExecuteTorikomi_Status" value="<%cwStr(P_CON_STATUS_ERROR)%>" />
<%  
End Sub
%>