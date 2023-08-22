
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--include_ajax.aspファイルはRev 23.8.18で追加したインクルードファイル(include_ajax_shokuzai_kick_zaikoTankaBatch等)にまとめました-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_kick_zaikoTankaBatch.asp
'*  機能概要    : 在庫単価計算共通バッチを実行する。待ち合わせも担う。
'*  備考        : 以下の流れで処理する。
'*              : 【バッチ実行時】
'*              : 　①W_在庫単価計算対象 に登録
'*              : 　②W_バッチ実行経過 に登録
'*              : 　③在庫単価計算共通バッチ を実行
'*              : 【バッチ待ち合わせ時】
'*              : 　①W_バッチ実行経過 の処理ステータスを取得
'*              : 　②処理ステータスを返却
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                     = apRequestDataMap.GetStr("strLogName")
    apstrExeKickDateTime             = apRequestDataMap.GetStrNullToDefault("strExeKickDateTime", cfSetDatetimeMilliSec())
    apstrSourceId                    = apRequestDataMap.GetStr("strSourceId")
    apintFcMode                      = apRequestDataMap.GetInt("idSelect_Common_Mode", G_CON_FC_MODE_NORMAL)
	apstrKitenDay                    = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    
    apstrdateTanaoroshiDate          = cfIIf( apRequestDataMap.GetStr("selTanaoroshiDate") <> "0" , apRequestDataMap.GetStr("selTanaoroshiDate") , apRequestDataMap.GetStr("dateTanaoroshiDate") )
    apintHyojijun                    = apRequestDataMap.GetInt("hidHyojijun", apRequestDataMap.GetInt("intHyojijun", P_CON_HYOJIJUN_SHOKUZAI_CODE))
    apintShuturyokuTanni             = apRequestDataMap.GetInt("hidShuturyokuTanni", apRequestDataMap.GetInt("intShuturyokuTanni", P_CON_SHUTURYOKU_TANNI_KIGYO))
    aplngKigyoCd                     = apRequestDataMap.GetLng("lngKigyo", 0)
    apintTenpoCd                     = apRequestDataMap.GetInt("intTenpo", apintLogonTenpoCd)
    apintBumonCd                     = apRequestDataMap.GetLng("intBumon", 0)
    apstrHacchuBunrui                = apRequestDataMap.GetStr("lngHacchuBunrui")
    apintDaiBunrui                   = apRequestDataMap.GetInt("intDaiBunrui", 0)
    apintChuBunrui                   = apRequestDataMap.GetInt("intChuBunrui", 0)
    
    apintBumonListExistFlg           = apRequestDataMap.GetInt("hidBumonListExistFlg",0)
    apintJittanaHyojiKubun           = apRequestDataMap.GetInt("intJittanaHyojiKubun", P_CON_JITTANA_HYOJI_KUBUN_NO)
    apintJittanaMinyuryokuHyojiKubun = apRequestDataMap.GetInt("hidJittanaMinyuryokuHyojiKubun", apRequestDataMap.GetInt("intJittanaMinyuryokuHyojiKubun", P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_NO))
    
    aplngMeisaiSelListCnt            = apRequestDataMap.GetLng("hidlngMeisaiSelListCnt",0)
    
    If( apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_KIGYO )Then
		aplngMeisaiSelCd             = apRequestDataMap.GetStrNullToDefault("lngKigyo_meisai", "")
	Else
		If( apintBumonListExistFlg = 1 AND apstrSourceId = "lngBumon_meisai")Then
			aplngMeisaiSelCd         = apRequestDataMap.GetStrNullToDefault("lngBumon_meisai", "")
		Else
			aplngMeisaiSelCd         = apRequestDataMap.GetStrNullToDefault("lngTenpo_meisai", "")
		End If
	End If

    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL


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
        apintResultCode = G_CON_RESULT_CODE_NG
    End If

    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Call asCreateJSON()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    '・引継パラメータ
    Dim xblnIsKick     'true：バッチ実行、false：待ち合わせ

    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    xblnIsKick         = apRequestDataMap.GetBool("blnIsKick")
    
    If xblnIsKick Then
        'バッチ実行
   
	    '操作監視履歴(開始)
	    If PG_KANSHI="ON" Then
		    Call cfSrchWriteLog_Param(Left(apstrExeKickDateTime, 19))
	    End If

        '--------------------------------------------------------
        ' W_在庫単価計算対象 登録
        '--------------------------------------------------------
        If Not afInsertWork_ZaikoTankaBatch() Then
            Exit Sub
        End If

        '--------------------------------------------------------
        ' W_バッチ実行経過 登録
        '--------------------------------------------------------
        If Not afInsertWBatchExecutionProgress() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' バッチ起動
        '--------------------------------------------------------
        If Not afKickZaikoTankaBatch() Then
            Exit Sub
        End If
        
        '操作監視履歴(終了)
        '・明細表示終了時 or 帳票表示終了時 にて実施するのでスキップ
	    'If PG_KANSHI="ON" Then
		'   Call cfSrchWriteEndLog_Param(Left(apstrExeKickDateTime, 19))
	    'End If

        apintResultCode = P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT
    
    Else
        '待ち合わせ
    
        '--------------------------------------------------------
        ' W_バッチ実行経過 取得
        '--------------------------------------------------------
        If Not afGetShoriStatus() Then
            Exit Sub
        End If

    End If

End Sub

Function afInsertWBatchExecutionProgress()
'************************************************************************
'*  関数名      : Function afInsertWBatchExecutionProgress()
'*  機能概要    : [W_バッチ実行経過]登録処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWBatchExecutionProgress = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [W_バッチ実行経過] ("
    xSql = xSql & "  [作成日時]"
    xSql = xSql & " ,[AspitId]"
    xSql = xSql & " ,[実行ユーザID]"
    xSql = xSql & " ,[ログオン利用者区分]"
    xSql = xSql & " ,[作業ユーザ企業CD]"
    xSql = xSql & " ,[作業ユーザ店舗CD]"
    xSql = xSql & ") VALUES ( "
    xSql = xSql & "   ? "
    Call xParameterList.AddVarchar(apstrExeKickDateTime, 26)    '作成日時, varchar(26)
    xSql = xSql & " , ? "
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID, varchar(60)
    xSql = xSql & " , ? "
    Call xParameterList.AddVarchar(SESSION("LogonId"), 8)       '実行ユーザID, varchar(8)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(SESSION("ComType"), 1, 0)	'ログオン利用者区分, numeric(1,0)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(SESSION("WK_ComCD"), 8, 0)   '作業ユーザ企業CD, numeric(8,0)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(SESSION("WK_BrcCD"), 4, 0)   '作業ユーザ店舗CD, numeric(4,0)
    xSql = xSql & " )"
        
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWBatchExecutionProgress(kensakuAjax_kick_zaikoTankaBatch.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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

    afInsertWBatchExecutionProgress = True

End Function

Function afGetShoriStatus()
'************************************************************************
'*  関数名      : Function afGetShoriStatus()
'*  機能概要    : W_バッチ実行経過の[処理ステータス]を取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xlngShoriStatus
    
    afGetShoriStatus = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT 処理ステータス "
    xSql = xSql & " FROM [W_バッチ実行経過] WITH(NOLOCK)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & "   AND [AspitId] = ?"
    Call xParameterList.AddVarchar(apstrExeKickDateTime, 26)    '作成日時, varchar(26)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID , varchar(60)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetShoriStatus(kensakuAjax_kick_zaikoTankaBatch.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '[バッチ処理進捗率]よりメッセージの判断を行う
        xlngShoriStatus = CLng(xDBResult.FirstData)
        If xlngShoriStatus < 100 Then
            apintResultCode = P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT
        ElseIf xlngShoriStatus = 100 Then
            apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afGetShoriStatus = True
    
End Function

Function afKickZaikoTankaBatch()
'************************************************************************
'*  関数名      : Sub afKickZaikoTankaBatch()
'*  機能概要    : 在庫単価計算共通バッチ起動処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xExe        '実行するバッチコマンドのフルパス＋引数
    Dim xWshShell   'WScript.Shellオブジェクト
    
    afKickZaikoTankaBatch = False

    'ZaikoTanka_Batch.exe (作成日時) (AspitId)
    xExe = ""
    xExe = xExe & SERVER_EXEPATH & "\BATCH\ZaikoTanka_Batch\ZaikoTanka_Batch.exe"
    xExe = xExe & " """ & apstrExeKickDateTime & """"
    xExe = xExe & " """ & SESSION("AspitID") & """"
    If agblnDebugMode Then
        Call csWriteDebugLog("afKickZaikoTankaBatch(kensakuAjax_kick_zaikoTankaBatch.asp)", "xExe=" & xExe)
    End If
    
On Error Resume Next 'Require For ExecuteBatch : バッチ起動の為に必要
    
    'EXE実行
    Set xWshShell = Server.CreateObject("WScript.Shell")
    xWshShell.Run xExe
    Set xWshShell = Nothing
    If err <> 0 Then
        Call csWriteErrorLog("afKickZaikoTankaBatch(kensakuAjax_kick_zaikoTankaBatch.asp)", "バッチ起動エラー:" & err.Description)
        Exit Function
    End If

On Error GoTo 0

    afKickZaikoTankaBatch = True

End Function 


Sub asCreateJSON()
'************************************************************************
'*  関数名      : Sub asCreateJSON()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL , P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT
        xMessage = ""
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"データの取得に失敗しました。<br>再度実行してください。<br>問題が解決しない場合は、お手数ですがアスピットまでお問い合わせください。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"      : <% cwStr(apintResultCode) %>
,"strResultMessage"   : "<% Response.Write xMessage %>"
,"strExeKickDateTime" : "<% cwStr(apstrExeKickDateTime) %>"
}
<%
End Sub
%>