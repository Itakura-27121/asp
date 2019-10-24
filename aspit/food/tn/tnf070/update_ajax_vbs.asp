<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf070/const.asp"-->
<!--#INCLUDE FILE="../tnf070/default_html.asp"-->
<!--#INCLUDE FILE="../tnf070/denpyo_vbs.asp"-->
<!--#INCLUDE FILE="../tnf070/update_ajax_html.asp"-->
<!--#INCLUDE FILE="../tnf070/update_ajax_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : update_ajax_vbs.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'*              : Rev 16.6.20  不正データ防止対応 by 田坂
'************************************************************************
	'■定数宣言
	Const X_CON_DENPYO_TYPE_NORMAL          = 0     '画面入力情報の登録
	Const X_CON_DENPYO_TYPE_TEISEI_RED      = 1     '訂正伝票（赤伝）情報の登録
	
	'■変数宣言
	Dim apstrButtonId                   '再表示時の起動ボタン
	Dim apdateUpdateTime                '更新日付
	
	Dim apstrJuchuKakuteiSoushinName    '受注確定書送信先("Nohinsaki"/"Motoshiire")
	Dim apstrJuchuKakuteiSoushinsakiLbl '受注確定書送信先表示名称
	Dim apintJuchuKakuteiSoushinMethod  '受注確定書送信方法区分
	Dim apstrJuchuKakutei_FAX           '受注確定書送信先(FAX)
	Dim apstrJuchuKakutei_MAIL          '受注確定書送信先(MAIL)
	Dim apintJuchuKakuteiSoushinStatus  '受注確定書送信ステータス
	
	Dim apstrHacchuSoushinsakiLbl       '発注書送信先表示名称
	Dim apintHacchuSoushinMethod        '発注書送信方法区分
	Dim apstrHacchu_FAX                 '発注書送信先(FAX)
	Dim apstrHacchu_MAIL                '発注書送信先(MAIL)
	Dim apintHacchuSoushinStatus        '発注書送信ステータス
	
	Dim apintTransmitResult             '送信結果
	
	
    apstrTeiseimotoDenpyoNumber = ""
    apdateUpdateTime = cfSetDateTime()
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apintDefault_ShoriMode      = apRequestDataMap.GetInt("intShoriMode", P_CON_SHORI_MODE_SHINKI)
	apstrWorkCreateDate			= apRequestDataMap.GetStr("strWorkCreateDate")
	apstrButtonId               = apRequestDataMap.GetStr("strButtonId")
	apstrDenpyoNumber			= apRequestDataMap.GetStr("strDenpyoNumber")
	apintDenpyoKubun            = apRequestDataMap.GetInt("intDenpyoKubun", P_CON_DENPYOU_KUBUN_NORMAL)
	apstrDefaultDenpyoNumber    = apRequestDataMap.GetStr("strDefaultDenpyoNumber")
	apstrTeiseimotoDenpyoNumber = apRequestDataMap.GetStr("strTeiseimotoDenpyoNumber")
	apstrHacchumotoDenpyoNumber = apRequestDataMap.GetStr("strHacchumotoDenpyoNumber")
	apdateDefaultNouhinbi       = apRequestDataMap.GetStr("dateDefaultNouhinbi")
	apdateHacchubi	            = apRequestDataMap.GetStr("dateHacchubi")
    apdateNouhinbi              = apRequestDataMap.GetStr("dateNouhinbi")
	aplngKigyoCd				= apRequestDataMap.GetLng("lngShiiresakiHacchuKigyo", 0)
	apintTenpoCd                = apRequestDataMap.GetLng("lngShiiresakiHacchuTenpo", 0)
    aplngShiiresakiCd           = apRequestDataMap.GetLng("lngHacchuSakiShiiresaki",0)
    apstrShiiresakiCd_Jisha     = apRequestDataMap.GetStr("strHacchuSakiShiiresakiText")
    apintEigyoshoCd             = apRequestDataMap.GetInt("intEigyoshoCd", 0)
	aplngHacchumotoShiiresakiCd = apRequestDataMap.GetLng("lngHacchuMotoShiiresaki", 0)
	apintHacchumotoEigyoshoCd   = apRequestDataMap.GetInt("intHacchuMotoEigyosho", 0)
    apstrNouhinBikou            = apRequestDataMap.GetStr("strNouhinBikou")
    apstrJuchuKakuteiBikou_1    = apRequestDataMap.GetStr("strJuchuKakuteiBikou_1")
    apstrJuchuKakuteiBikou_2    = apRequestDataMap.GetStr("strJuchuKakuteiBikou_2")
    apstrJuchuKakuteiBikou_3    = apRequestDataMap.GetStr("strJuchuKakuteiBikou_3")
    apstrHacchuBikou_1          = apRequestDataMap.GetStr("strHacchuBikou_1")
    apstrHacchuBikou_2          = apRequestDataMap.GetStr("strHacchuBikou_2")
    apstrHacchuBikou_3          = apRequestDataMap.GetStr("strHacchuBikou_3")
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Select Case apstrButtonId
	Case ""
	    Call asMain_DenpyoUpdate()
	Case "idTransmitLbl_Nohinsaki", _
	    "idTransmitLbl_Motoshiire", _
	    "idTransmitLbl_Hacchusaki"
	    Call asMain_RirekiUpdate()
	Case Else
	    Call asMain_RedisplayTransmitDiv()
	End Select
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	
	Response.Clear()
	If apstrButtonId = "" Then
	    Call asCreateHtml_DenpyoUpdate()
	    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
	        Call asCreateJavascriptHtml_afterUpdate()
	    End If
	Else
	    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
	        Select Case apstrButtonId
	        Case "idTransmit_Hacchusaki", "idTransmitLbl_Hacchusaki", "idReTransmit_Hacchu", "idDownload_Hacchusaki"
	            Call asCreateHtml_TransmitMeisai(P_CON_SOUSHIN_INFO_KUBUN_HACCHU, _
                                             apstrHacchuSoushinsakiLbl, _
                                             apintHacchuSoushinMethod, _
                                             apstrHacchu_FAX, _
                                             apstrHacchu_MAIL, _
                                             apintHacchuSoushinStatus, _
                                             "Hacchusaki", _
                                             apstrDefaultDenpyoNumber, _
                                             apdateDefaultNouhinbi)
	        Case Else
	            Call asCreateHtml_TransmitMeisai(P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI, _
                                             apstrJuchuKakuteiSoushinsakiLbl, _
                                             apintJuchuKakuteiSoushinMethod, _
                                             apstrJuchuKakutei_FAX, _
                                             apstrJuchuKakutei_MAIL, _
                                             apintJuchuKakuteiSoushinStatus, _
                                             apstrJuchuKakuteiSoushinName, _
                                             apstrDefaultDenpyoNumber, _
                                             apdateDefaultNouhinbi)
            End Select    
	    Else
	        Call asCreateHtml_ResultMessage(MSG_ERR001)
	    End If
	End If
		
	
	Set apRequestDataMap = Nothing
	
Sub asMain_DenpyoUpdate()
'************************************************************************
'*  関数名      : Sub asMain_DenpyoUpdate()
'*  機能概要    : メイン処理（伝票更新）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'*              : Rev 16.6.20  不正データ防止対応 by 田坂
'************************************************************************
    '--------------------------------------------------------
    'サーバー側入力チェック
    '--------------------------------------------------------
    If Not afValidateInputData() Then
    	Exit Sub
    End If
	
	If apintDefault_ShoriMode = P_CON_SHORI_MODE_KOUSHIN Then
	    '--------------------------------------------------------
	    '更新対象データの存在チェック
	    '--------------------------------------------------------
    	If Not afValidate_Exist_UpdateData() Then
    	    Exit Sub
    	End If
    
    End If
	
	'▼▼トランザクション▼▼
	objConn.BeginTrans
	
	Select Case apintDefault_ShoriMode
	Case P_CON_SHORI_MODE_SHINKI
        '◆新規伝票登録◆
        '--------------------------------------------------------
	    ' 伝票番号を取得（ストアド実行）
	    '--------------------------------------------------------
	    If Not afExecute_PN_GetShiiresakiDenpyoNumber() Then
	        objConn.RollbackTrans
	        Exit Sub
	    End If
	    
	    '--------------------------------------------------------
	    ' 実テーブルの登録
	    '--------------------------------------------------------
	    apstrDefaultDenpyoNumber    = apstrDenpyoNumber
	    apdateDefaultNouhinbi       = apdateNouhinbi
	    '--N_入出荷予定伝票HF
	    If Not afInsertDenpyoHeaderFile(X_CON_DENPYO_TYPE_NORMAL) Then
	        objConn.RollbackTrans
	        Exit Sub
	    End If
    	
    	'--N_入出荷予定伝票MF
	    If Not afInsertDenpyoMeisaiFile(X_CON_DENPYO_TYPE_NORMAL) Then
	        objConn.RollbackTrans
	        Exit Sub
	    End If
	    
	    '--N_入出荷予定伝票MF_コード無し
	    If Not afInsertDenpyoMeisaiFile_CodeNone() Then
	        objConn.RollbackTrans
	        Exit Sub
	    End If
	    
	Case P_CON_SHORI_MODE_HENPIN
	    '◆返品伝票登録◆
	    '--------------------------------------------------------
	    ' 伝票番号を取得（ストアド実行）
	    '--------------------------------------------------------
	    If Not afExecute_PN_GetShiiresakiDenpyoNumber() Then
	        objConn.RollbackTrans
	        Exit Sub
	    End If
	    '--------------------------------------------------------
	    ' 実テーブルの登録
	    '--------------------------------------------------------
	    apstrTeiseimotoDenpyoNumber = apstrDefaultDenpyoNumber
	    apstrDefaultDenpyoNumber    = apstrDenpyoNumber
	    
	    '--N_入出荷予定伝票HF
	    If Not afInsertDenpyoHeaderFile(X_CON_DENPYO_TYPE_NORMAL) Then
	        objConn.RollbackTrans
	        Exit Sub
	    End If
    	
    	'--N_入出荷予定伝票MF
	    If Not afInsertDenpyoMeisaiFile(X_CON_DENPYO_TYPE_NORMAL) Then
	        objConn.RollbackTrans
	        Exit Sub
	    End If
	    
	Case P_CON_SHORI_MODE_TEISEI
	    '◆訂正伝票登録◆
	    '--------------------------------------------------------
	    ' 伝票番号を取得（ストアド実行）
	    '--------------------------------------------------------
	    If Not afExecute_PN_GetShiiresakiDenpyoNumber() Then
	        objConn.RollbackTrans
	        Exit Sub
	    End If
	    '--------------------------------------------------------
	    ' 実テーブルの登録（赤伝）
	    '--------------------------------------------------------
	    apstrTeiseimotoDenpyoNumber = apstrDefaultDenpyoNumber
	    
	    '--N_入出荷予定伝票HF
	    If Not afInsertDenpyoHeaderFile(X_CON_DENPYO_TYPE_TEISEI_RED) Then
	        objConn.RollbackTrans
	        Exit Sub
	    End If
    	
    	'--N_入出荷予定伝票MF
	    If Not afInsertDenpyoMeisaiFile(X_CON_DENPYO_TYPE_TEISEI_RED) Then
	        objConn.RollbackTrans
	        Exit Sub
	    End If
	    
	    '--------------------------------------------------------
	    ' 伝票番号を取得（ストアド実行）
	    '--------------------------------------------------------
	    If Not afExecute_PN_GetShiiresakiDenpyoNumber() Then
	        objConn.RollbackTrans
	        Exit Sub
	    End If
	    '--------------------------------------------------------
	    ' 実テーブルの登録（黒伝）
	    '--------------------------------------------------------
	    apstrTeiseimotoDenpyoNumber = apstrDefaultDenpyoNumber
	    apstrDefaultDenpyoNumber    = apstrDenpyoNumber
	    '--N_入出荷予定伝票HF
	    If Not afInsertDenpyoHeaderFile(X_CON_DENPYO_TYPE_NORMAL) Then
	        objConn.RollbackTrans
	        Exit Sub
	    End If
    	
    	'--N_入出荷予定伝票MF
	    If Not afInsertDenpyoMeisaiFile(X_CON_DENPYO_TYPE_NORMAL) Then
	        objConn.RollbackTrans
	        Exit Sub
	    End If
	    
	Case Else
	    '◆伝票更新◆
	    '--------------------------------------------------------
	    ' 実テーブルの削除
	    '--------------------------------------------------------
    	If Not afDelteDenpyoTable() Then
    		apintResultCode = G_CON_RESULT_CODE_NG
    		objConn.RollbackTrans
    		Exit Sub
    	End If
    	
    	'--------------------------------------------------------
	    ' 実テーブルの登録
	    '--------------------------------------------------------
	    apstrDenpyoNumber = apstrDefaultDenpyoNumber
	    
	    '--N_入出荷予定伝票HF
	    If Not afInsertDenpyoHeaderFile(X_CON_DENPYO_TYPE_NORMAL) Then
	        objConn.RollbackTrans
	        Exit Sub
	    End If
    	
    	'--N_入出荷予定伝票MF
	    If Not afInsertDenpyoMeisaiFile(X_CON_DENPYO_TYPE_NORMAL) Then
	        objConn.RollbackTrans
	        Exit Sub
	    End If
	    
	    '--N_入出荷予定伝票MF_コード無し
	    If Not afInsertDenpyoMeisaiFile_CodeNone() Then
	        objConn.RollbackTrans
	        Exit Sub
	    End If
	
	End Select
	
	objConn.CommitTrans
	'▲▲コミット▲▲
	
	'--------------------------------------------------------
	' 受発注情報送信設定を取得
	'--------------------------------------------------------
	'--受注確定書送信設定
	If Not afGetJuchuKakuteiTransmitMethod() Then
	    apintResultCode = G_CON_RESULT_CODE_NG
	    Exit Sub
	End If
	
	'--発注書送信設定
	If Not afGetHacchuTransmitMethod() Then
	    apintResultCode = G_CON_RESULT_CODE_NG
	    Exit Sub
	End If
	
	If apstrShiiresakiCd_Jisha = "" Then
		'--発注先仕入先自社管理CD 取得
		If Not afGetHacchusakiShiiresakiJishaKanriCd() Then
		    apintResultCode = G_CON_RESULT_CODE_NG
		    Exit Sub
		End If
	End If
	
	
End Sub

Sub asMain_RirekiUpdate()
'************************************************************************
'*  関数名      : Sub asMain_RirekiUpdate()
'*  機能概要    : メイン処理（受発注情報送信履歴更新）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
    Dim xSoushinInfoKubun   '送信内容区分
    Dim xTransmitCount      '最大送信回数
    
    
    '▼▼トランザクション▼▼
	objConn.BeginTrans
	
	'--------------------------------------------------------
	' 履歴テーブルのロック
	'--------------------------------------------------------
	If Not afLockRirekiTable(xTransmitCount) Then
	    objConn.RollbackTrans
	    apintResultCode = G_CON_RESULT_CODE_NG
	    Exit Sub
	End If
	
	'--------------------------------------------------------
	' 直近履歴フラグの更新
	'--------------------------------------------------------
	If Not afUpdateRecentlyFlg() Then
	    objConn.RollbackTrans
	    apintResultCode = G_CON_RESULT_CODE_NG
	    Exit Sub
	End If
	
	'--------------------------------------------------------
	' 履歴データの登録
	'--------------------------------------------------------
	If Not afInsertRirekiTable(xTransmitCount) Then
	    objConn.RollbackTrans
	    apintResultCode = G_CON_RESULT_CODE_NG
	    Exit Sub
	End If
	
	objConn.CommitTrans
	'▲▲コミット▲▲
	
	
	
	
	'--------------------------------------------------------
	' 受発注情報の取得
	'--------------------------------------------------------
	If apstrButtonId = "idTransmitLbl_Hacchusaki" Then
	    '--発注書送信設定
	    If Not afGetHacchuTransmitMethod() Then
	        apintResultCode = G_CON_RESULT_CODE_NG
	        Exit Sub
	    End If
	    
        apintHacchuSoushinStatus = P_CON_SOUSHIN_STATUS_TRANSMIT_SUCCESS
	Else
	    '--受注確定書送信設定
	    If Not afGetJuchuKakuteiTransmitMethod() Then
	        apintResultCode = G_CON_RESULT_CODE_NG
	        Exit Sub
	    End If
    	    
        apintJuchuKakuteiSoushinStatus = P_CON_SOUSHIN_STATUS_TRANSMIT_SUCCESS
	End If
	
	
	

End Sub

Sub asMain_RedisplayTransmitDiv()
'************************************************************************
'*  関数名      : Sub asMain_RedisplayTransmitDiv()
'*  機能概要    : メイン処理（伝票送信部再表示）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
    
    '--------------------------------------------------------
	' 受発注情報の取得
	'--------------------------------------------------------
	Select Case apstrButtonId
	Case "idTransmit_Hacchusaki", "idDownload_Hacchusaki", "idReTransmit_Hacchu"
	    '--発注書送信設定
	    If Not afGetHacchuTransmitMethod() Then
	        apintResultCode = G_CON_RESULT_CODE_NG
	        Exit Sub
	    End If
	    
	Case Else
	    '--受注確定書送信設定
	    If Not afGetJuchuKakuteiTransmitMethod() Then
	        apintResultCode = G_CON_RESULT_CODE_NG
	        Exit Sub
	    End If
    	    
	End Select
	
	
    Select Case apstrButtonId
    Case "idTransmit_Nohinsaki","idTransmit_Motoshiire"
        '処理結果の取得
        apintTransmitResult = apRequestDataMap.GetInt("hidDenpyoRedispTransmitResult", P_CON_BATCH_TRANSMIT_ERROR)
        If apintTransmitResult = P_CON_BATCH_TRANSMIT_ERROR Then
            apintJuchuKakuteiSoushinStatus = P_CON_SOUSHIN_STATUS_TRANSMIT_ERROR
        Else
            apintJuchuKakuteiSoushinStatus = P_CON_SOUSHIN_STATUS_TRANSMIT_SUCCESS
        End If
    Case "idTransmit_Hacchusaki"
        '処理結果の取得
        apintTransmitResult = apRequestDataMap.GetInt("hidDenpyoRedispTransmitResult", P_CON_BATCH_TRANSMIT_ERROR)
        If apintTransmitResult = P_CON_BATCH_TRANSMIT_ERROR Then
            apintHacchuSoushinStatus = P_CON_SOUSHIN_STATUS_TRANSMIT_ERROR
        Else
            apintHacchuSoushinStatus = P_CON_SOUSHIN_STATUS_TRANSMIT_SUCCESS
        End If
    Case "idDownload_Hacchusaki"
        '処理結果の取得
        apintTransmitResult = apRequestDataMap.GetInt("hidDenpyoRedispTransmitResult", P_CON_BATCH_DOWNLOAD_ERROR)
        If apintTransmitResult = P_CON_BATCH_DOWNLOAD_ERROR Then
            apintHacchuSoushinStatus = P_CON_SOUSHIN_STATUS_DOWNLOAD_ERROR
        Else
            apintHacchuSoushinStatus = P_CON_SOUSHIN_STATUS_DOWNLOAD_SUCCESS
        End If
    Case "idReTransmit_JuchuKakutei"
        If apintJuchuKakuteiSoushinStatus <> P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT Then
            apintJuchuKakuteiSoushinStatus = P_CON_SOUSHIN_STATUS_RE_TRANSMIT
        End If
    Case "idReTransmit_Hacchu"
        If apintHacchuSoushinStatus <> P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT Then
            apintHacchuSoushinStatus = P_CON_SOUSHIN_STATUS_RE_TRANSMIT
        End If
    Case Else
    End Select

End Sub

Function afValidateInputData()
'************************************************************************
'*  関数名      : Function afValidateInputData
'*  機能概要    : サーバー側入力チェック
'*  引数        : 無し
'*  戻り値      : True:入力チェックOK、False:入力チェックNG
'*  備考        :
'*  更新履歴    : Rev 16.6.20  不正データ防止対応 by 田坂
'************************************************************************
	afValidateInputData = False

    '店舗CD入力必須
    If apintTenpoCd = 0 Then
        apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Call csOutputLogTxt("", "afValidateInputData(update_ajax_vbs.asp):店舗CDが不正です  店舗CD:" & apintTenpoCd, "Error", apstrLogName)
        Exit Function
    End If
	
	afValidateInputData = True
End Function

Function afValidate_Exist_UpdateData()
'************************************************************************
'*  関数名      : Function afValidate_Exist_UpdateData
'*  機能概要    : 変更データの有無をチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	
	afValidate_Exist_UpdateData = False
	
	Set xParameterList = New ParameterList
	
	'◆ヘッダーファイルの情報をチェック
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & " FROM [N_入出荷予定伝票HF] WITH(NOLOCK)"
	
	xSql = xSql & " WHERE [発注元仕入先CD] = ?"
	xSql = xSql & " AND [発注元仕入先買掛伝票番号] = ?"
	xSql = xSql & " AND [伝票作成時納品日] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrDefaultDenpyoNumber, 18)	            '伝票番号, varchar(18)
	Call xParameterList.AddVarchar(apdateDefaultNouhinbi, 10)		            '伝票作成時納品日, varchar(10)
	'変更項目チェック
	xSql = xSql & " AND ("
	xSql = xSql & " [納品日] <> ?"
	Call xParameterList.AddVarchar(apdateNouhinbi, 10)	                 '納品日, varchar(10)
	xSql = xSql & " OR [発注書備考1] <> ?"
	Call xParameterList.AddVarchar(apstrHacchuBikou_1, 100)	            '発注書備考1, varchar(100)
	xSql = xSql & " OR [発注書備考2] <> ?"
	Call xParameterList.AddVarchar(apstrHacchuBikou_2, 100)	            '発注書備考2, varchar(100)
	xSql = xSql & " OR [発注書備考3] <> ?"
	Call xParameterList.AddVarchar(apstrHacchuBikou_3, 100)	            '発注書備考3, varchar(100)
	xSql = xSql & " OR [発注書納品備考] <> ?"
	Call xParameterList.AddVarchar(apstrNouhinBikou, 50)	            '納品備考, varchar(50)
	xSql = xSql & " OR [受注確定書備考1] <> ?"
	Call xParameterList.AddVarchar(apstrJuchuKakuteiBikou_1, 100)	    '受注確定書書備考1, varchar(100)
	xSql = xSql & " OR [受注確定書備考2] <> ?"
	Call xParameterList.AddVarchar(apstrJuchuKakuteiBikou_2, 100)	    '受注確定書書備考2, varchar(100)
	xSql = xSql & " OR [受注確定書備考3] <> ?"
	Call xParameterList.AddVarchar(apstrJuchuKakuteiBikou_3, 100)	    '受注確定書書備考3, varchar(100)
	xSql = xSql & " )"
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_UpdateData[HF情報](update_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    Set xParameterList = Nothing
	    apintResultCode = G_CON_RESULT_CODE_NG
	    Exit Function
	Case SQL_SUCCESS
	    Set xParameterList = Nothing
	    afValidate_Exist_UpdateData = True
	    Exit Function
	Case Else
	    'SQL_DATA_NONE
	    xSql = ""
	    xParameterList.clear()
	End Select
	
	'◆明細ファイルの情報をチェック
	xSql = xSql & "SELECT *"
	xSql = xSql & " FROM [WTN_発注伝票入力] WITH(NOLOCK)"
	
	xSql = xSql & " LEFT JOIN [N_入出荷予定伝票MF] WITH(NOLOCK)"
	xSql = xSql & " ON [N_入出荷予定伝票MF].[発注元仕入先CD] = ?"
	xSql = xSql & " AND [N_入出荷予定伝票MF].[発注元仕入先買掛伝票番号] = ?"
	xSql = xSql & " AND [N_入出荷予定伝票MF].[伝票作成時納品日] = ?"
	xSql = xSql & " AND [N_入出荷予定伝票MF].[行番号] = [WTN_発注伝票入力].[行番号]"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrDefaultDenpyoNumber, 18)	            '伝票番号, varchar(18)
	Call xParameterList.AddVarchar(apdateDefaultNouhinbi, 10)		            '伝票作成時納品日, varchar(10)
	
	xSql = xSql & " WHERE [WTN_発注伝票入力].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注伝票入力].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	xSql = xSql & " AND ( [WTN_発注伝票入力].[数量] <> [N_入出荷予定伝票MF].[数量]"
	xSql = xSql & "  OR [発注元受信伝票番号] <> ?)"
	Call xParameterList.AddVarchar(apstrHacchumotoDenpyoNumber, 18)	                 '発注元受信伝票番号, varchar(18)
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_UpdateData[MF情報](update_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    Set xParameterList = Nothing
	    apintResultCode = G_CON_RESULT_CODE_NG
	    Exit Function
	Case SQL_SUCCESS
	    Set xParameterList = Nothing
	    afValidate_Exist_UpdateData = True
	    Exit Function
	Case Else
	    'SQL_DATA_NONE
	    xSql = ""
	    xParameterList.clear()
	End Select
	
	'◆明細ファイルの行数をチェック
	xSql = xSql & "SELECT *"
	xSql = xSql & " FROM [WTN_発注伝票入力] WITH(NOLOCK)"
	
	xSql = xSql & " WHERE [WTN_発注伝票入力].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注伝票入力].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	xSql = xSql & " AND [WTN_発注伝票入力].[行番号] > ("
	xSql = xSql & " SELECT Max(TMP.[行番号])"
	xSql = xSql & " FROM [N_入出荷予定伝票MF] AS TMP"
	xSql = xSql & " WHERE TMP.[発注元仕入先CD] = ?"
	xSql = xSql & " AND TMP.[発注元仕入先買掛伝票番号] = ?"
	xSql = xSql & " AND TMP.[伝票作成時納品日] = ?"
	xSql = xSql & " )"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrDefaultDenpyoNumber, 18)	            '伝票番号, varchar(18)
	Call xParameterList.AddVarchar(apdateDefaultNouhinbi, 10)		            '伝票作成時納品日, varchar(10)
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_UpdateData[MF件数](update_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    Set xParameterList = Nothing
	    apintResultCode = G_CON_RESULT_CODE_NG
	    Exit Function
	Case SQL_SUCCESS
	    Set xParameterList = Nothing
	    afValidate_Exist_UpdateData = True
	    Exit Function
	Case Else
	    'SQL_DATA_NONE
	    xSql = ""
	    xParameterList.clear()
	End Select
	
	
	'◆明細ファイルコード無しの情報をチェック
	xSql = xSql & "SELECT *"
	xSql = xSql & " FROM [WTN_発注伝票入力] WITH(NOLOCK)"
	
	xSql = xSql & " LEFT JOIN [N_入出荷予定伝票MF_コード無し] WITH(NOLOCK)"
	xSql = xSql & " ON [N_入出荷予定伝票MF_コード無し].[発注元仕入先CD] = ?"
	xSql = xSql & " AND [N_入出荷予定伝票MF_コード無し].[発注元仕入先買掛伝票番号] = ?"
	xSql = xSql & " AND [N_入出荷予定伝票MF_コード無し].[伝票作成時納品日] = ?"
	xSql = xSql & " AND [N_入出荷予定伝票MF_コード無し].[行番号] = [WTN_発注伝票入力].[行番号]"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrDefaultDenpyoNumber, 18)	            '伝票番号, varchar(18)
	Call xParameterList.AddVarchar(apdateDefaultNouhinbi, 10)		            '伝票作成時納品日, varchar(10)
	
	xSql = xSql & " WHERE [WTN_発注伝票入力].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注伝票入力].[作成日時] = ?"
	xSql = xSql & " AND IsNull([WTN_発注伝票入力].[仕入先食材CD],'') = ''"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	xSql = xSql & " AND ("
	xSql = xSql & " [WTN_発注伝票入力].[企業食材CD] <> [N_入出荷予定伝票MF_コード無し].[企業食材CD]"
	xSql = xSql & " OR [WTN_発注伝票入力].[食材名] <> [N_入出荷予定伝票MF_コード無し].[食材名称]"
	xSql = xSql & " OR [WTN_発注伝票入力].[規格] <> [N_入出荷予定伝票MF_コード無し].[規格]"
	xSql = xSql & " OR [WTN_発注伝票入力].[入数] <> [N_入出荷予定伝票MF_コード無し].[入数]"
	xSql = xSql & " )"
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_UpdateData[MF_コード無し情報](update_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    Set xParameterList = Nothing
	    apintResultCode = G_CON_RESULT_CODE_NG
	    Exit Function
	Case SQL_SUCCESS
	    Set xParameterList = Nothing
	    afValidate_Exist_UpdateData = True
	    Exit Function
	Case Else
	    apintResultCode = P_CON_ERROR_CODE_UPDATEDATA_NONE
	    Set xParameterList = Nothing
	End Select
	

End Function

Function afDelteDenpyoTable()
'************************************************************************
'*  関数名      : Function afDelteDenpyoTable
'*  機能概要    : [N_入出荷予定伝票HF/MF/MF_コード無し]の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
	Dim xintRowNumber
	
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDelteDenpyoTable = False
	
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [N_入出荷予定伝票HF] "
	xSql = xSql & " WHERE [発注元仕入先CD] = ?"
	xSql = xSql & " AND [発注元仕入先買掛伝票番号] = ?"
	xSql = xSql & " AND [伝票作成時納品日] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrDefaultDenpyoNumber, 18)	            '伝票番号, varchar(18)
	Call xParameterList.AddVarchar(apdateDefaultNouhinbi, 10)		            '伝票作成時納品日, varchar(10)
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDelteDenpyoTable[N_入出荷予定伝票HF](denpyo_ajax_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "DELETE FROM [N_入出荷予定伝票MF] "
	xSql = xSql & " WHERE [発注元仕入先CD] = ?"
	xSql = xSql & " AND [発注元仕入先買掛伝票番号] = ?"
	xSql = xSql & " AND [伝票作成時納品日] = ?"
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDelteDenpyoTable[N_入出荷予定伝票MF](denpyo_ajax_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "DELETE FROM [N_入出荷予定伝票MF_コード無し] "
	xSql = xSql & " WHERE [発注元仕入先CD] = ?"
	xSql = xSql & " AND [発注元仕入先買掛伝票番号] = ?"
	xSql = xSql & " AND [伝票作成時納品日] = ?"
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDelteDenpyoTable[N_入出荷予定伝票MF_コード無し](denpyo_ajax_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afDelteDenpyoTable = True
	
End Function

Function afExecute_PN_GetShiiresakiDenpyoNumber()
'************************************************************************
'*  関数名      : Function afExecute_PN_GetShiiresakiDenpyoNumber
'*  機能概要    : ストアドプロシージャ「PN_仕入先買掛伝票番号取得」の実行
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************

Dim xCommand
Dim xErrorCd
	
	
	afExecute_PN_GetShiiresakiDenpyoNumber = False
	
	
	Set xCommand = Server.CreateObject ("ADODB.Command")
	
	With xCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定
		.CommandText = "PN_仕入先買掛伝票番号取得"
		
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("numShiiresakiCd", 3, 1, 8, aplngLogonShiiresakiCd)	'仕入先CD
		.Parameters.Append .CreateParameter("varGetDenpyoNo", 200, 4, 18)							'実行結果(取得した伝票番号)
		
		'Call csOutputLogTxt(0, "afExecute_PN_GetShiiresakiDenpyoNumber(update_ajax_vbs.asp):【PN_仕入先買掛伝票番号取得】numShiiresakiCd =" & aplngLogonShiiresakiCd, "Debug", apstrLogName)
		
		'実行
		.Execute
		
		'ｴﾗｰｺｰﾄﾞｾｯﾄ
		If .Parameters("varGetDenpyoNo").Value = "" Then
			xErrorCd = 99
		Else
			apstrDenpyoNumber = .Parameters("varGetDenpyoNo").Value
			'Call csOutputLogTxt(0, "afExecute_PN_GetShiiresakiDenpyoNumber(update_ajax_vbs.asp):【PN_仕入先買掛伝票番号取得】varGetDenpyoNo =" & apstrDenpyoNumber, "Debug", apstrLogName)
		End If
		If xErrorCd <> 0 Then
			apintResultCode = G_CON_RESULT_CODE_NG
			Call csOutputLogTxt(Err.Number, "afExecute_PN_GetShiiresakiDenpyoNumber(update_ajax_vbs.asp):" & xErrorCd & ":" & Err.Description, "Error", apstrLogName)
			Set xCommand = Nothing
			Exit Function
		End If
		
	End With
	
	Set xCommand = Nothing
	
	afExecute_PN_GetShiiresakiDenpyoNumber = True
	
End Function

Function afInsertDenpyoHeaderFile(ByVal vintDenpyoType)
'************************************************************************
'*  関数名      : Function afInsertDenpyoHeaderFile
'*  機能概要    : [N_入出荷予定伝票HF]にデータを登録
'*  引数        : ByVal vintDenpyoType : 伝票タイプ（0:通常 1:訂正(赤伝)）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	
	afInsertDenpyoHeaderFile = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [N_入出荷予定伝票HF] "
	xSql = xSql & "([発注元仕入先CD]"
	xSql = xSql & ",[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[伝票作成時納品日]"
	xSql = xSql & ",[発注元営業所CD]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[発注先営業所CD]"
	xSql = xSql & ",[発注日]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",[伝票区分]"
	xSql = xSql & ",[訂正元買掛伝票番号]"
	xSql = xSql & ",[食材コード無し明細存在フラグ]"
	xSql = xSql & ",[発注書備考1]"
	xSql = xSql & ",[発注書備考2]"
	xSql = xSql & ",[発注書備考3]"
	xSql = xSql & ",[発注書納品備考]"
	xSql = xSql & ",[受注確定書備考1]"
	xSql = xSql & ",[受注確定書備考2]"
	xSql = xSql & ",[受注確定書備考3]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	Select Case vintDenpyoType
	Case X_CON_DENPYO_TYPE_NORMAL
	    xSql = xSql & " ? AS [発注元仕入先CD]"
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	    xSql = xSql & ",? AS [発注元仕入先買掛伝票番号]"
	    Call xParameterList.AddVarchar(apstrDefaultDenpyoNumber, 18)	            '伝票番号, varchar(18)
	    xSql = xSql & ",? AS [伝票作成時納品日]"
	    Call xParameterList.AddVarchar(apdateDefaultNouhinbi, 10)		            '伝票作成時納品日, varchar(10)
	    xSql = xSql & ",? AS [発注元営業所CD]"
	    Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		            'ﾛｸﾞｵﾝ営業所CD, numeric(3, 0)
	    xSql = xSql & ",? AS [発注先仕入先CD]"
	    Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)		                '発注先仕入先CD, numeric(8, 0)
	    xSql = xSql & ",? AS [発注先営業所CD]"
	    Call xParameterList.AddNumeric(apintEigyoshoCd, 3, 0)		                '発注先営業所CD, numeric(3, 0)
	    xSql = xSql & ",? AS [発注日]"
	    Call xParameterList.AddVarchar(apdateHacchubi, 10)	                        '発注日, varchar(10)
	    xSql = xSql & ",? AS [納品日]"
	    Call xParameterList.AddVarchar(apdateNouhinbi, 10)	                        '納品日, varchar(10)
	    xSql = xSql & ",? AS [伝票区分]"
	    Call xParameterList.AddNumeric(apintDenpyoKubun, 1, 0)		                '伝票区分, numeric(1, 0)
	    xSql = xSql & ",? AS [訂正元買掛伝票番号]"
	    Call xParameterList.AddVarchar(apstrTeiseimotoDenpyoNumber, 18)	            '伝票番号, varchar(18)
	    xSql = xSql & " , IsNull("
        xSql = xSql & "     ("
        xSql = xSql & "       SELECT"
        xSql = xSql & "         1"
        xSql = xSql & "       FROM"
        xSql = xSql & "         [WTN_発注伝票入力] WITH (NOLOCK)"
        xSql = xSql & "       WHERE"
        xSql = xSql & "         [WTN_発注伝票入力].[SESSIONID] = ?"
        xSql = xSql & "         AND [WTN_発注伝票入力].[作成日時] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
        xSql = xSql & "         AND IsNull([WTN_発注伝票入力].[仕入先食材CD],'') = ''"
        xSql = xSql & "       GROUP BY"
        xSql = xSql & "         [WTN_発注伝票入力].[SESSIONID]"
        xSql = xSql & "        ,[WTN_発注伝票入力].[作成日時]"
        xSql = xSql & "     )"
        xSql = xSql & "     , 0) AS 食材コード無し明細存在フラグ"
        xSql = xSql & ",? AS[発注書備考1]"
        Call xParameterList.AddVarchar(apstrHacchuBikou_1, 100)	            '発注書備考1, varchar(100)
	    xSql = xSql & ",? AS[発注書備考2]"
	    Call xParameterList.AddVarchar(apstrHacchuBikou_2, 100)	            '発注書備考2, varchar(100)
	    xSql = xSql & ",? AS[発注書備考3]"
	    Call xParameterList.AddVarchar(apstrHacchuBikou_3, 100)	            '発注書備考3, varchar(100)
	    xSql = xSql & ",? AS[発注書納品備考]"
	    Call xParameterList.AddVarchar(apstrNouhinBikou, 50)	            '納品備考, varchar(50)
	    xSql = xSql & ",? AS[受注確定書備考1]"
	    Call xParameterList.AddVarchar(apstrJuchuKakuteiBikou_1, 100)	    '受注確定書書備考1, varchar(100)
	    xSql = xSql & ",? AS[受注確定書備考2]"
	    Call xParameterList.AddVarchar(apstrJuchuKakuteiBikou_2, 100)	    '受注確定書書備考2, varchar(100)
	    xSql = xSql & ",? AS[受注確定書備考3]"
	    Call xParameterList.AddVarchar(apstrJuchuKakuteiBikou_3, 100)	    '受注確定書書備考3, varchar(100)
	    xSql = xSql & ",? AS[ﾕｰｻﾞID]"
	    Call xParameterList.AddVarchar(apstrLogonUserId, 8)	                'ﾕｰｻﾞID, varchar(8)
	    xSql = xSql & ",? AS[更新日付]"
	    Call xParameterList.AddVarchar(apdateUpdateTime, 19)	            '更新日付, varchar(19)
	Case Else
	    xSql = xSql & " 元伝票データ.[発注元仕入先CD]"
	    xSql = xSql & ",? AS [発注元仕入先買掛伝票番号]"
	    xSql = xSql & ",? AS [伝票作成時納品日]"
	    Call xParameterList.AddVarchar(apstrDenpyoNumber, 18)	            '伝票番号, varchar(18)
	    Call xParameterList.AddVarchar(apdateDefaultNouhinbi, 10)	        '伝票作成時納品日, varchar(10)
	    xSql = xSql & ",元伝票データ.[発注元営業所CD]"
	    xSql = xSql & ",元伝票データ.[発注先仕入先CD]"
	    xSql = xSql & ",元伝票データ.[発注先営業所CD]"
	    xSql = xSql & ",元伝票データ.[発注日]"
	    xSql = xSql & ",元伝票データ.[納品日]"
	    xSql = xSql & "," & P_CON_DENPYOU_KUBUN_HENPIN & " AS [伝票区分]"
	    xSql = xSql & ",? AS [訂正元買掛伝票番号]"
	    Call xParameterList.AddVarchar(apstrTeiseimotoDenpyoNumber, 18)	    '伝票番号, varchar(18)
	    xSql = xSql & ",0 AS [食材コード無し明細存在フラグ]"
	    xSql = xSql & ",IsNull(元伝票データ.[発注書備考1],'')"
	    xSql = xSql & ",IsNull(元伝票データ.[発注書備考2],'')"
	    xSql = xSql & ",IsNull(元伝票データ.[発注書備考3],'')"
	    xSql = xSql & ",IsNull(元伝票データ.[発注書納品備考],'')"
	    xSql = xSql & ",IsNull(元伝票データ.[受注確定書備考1],'')"
	    xSql = xSql & ",IsNull(元伝票データ.[受注確定書備考2],'')"
	    xSql = xSql & ",IsNull(元伝票データ.[受注確定書備考3],'')"
	    xSql = xSql & ",? AS[ﾕｰｻﾞID]"
	    Call xParameterList.AddVarchar(apstrLogonUserId, 8)	                'ﾕｰｻﾞID, varchar(8)
	    xSql = xSql & ",? AS[更新日付]"
	    Call xParameterList.AddVarchar(apdateUpdateTime, 19)	            '更新日付, varchar(19)
	    
	    xSql = xSql & "FROM [N_入出荷予定伝票HF] AS 元伝票データ WITH(NOLOCK) "
	    xSql = xSql & " WHERE 元伝票データ.[発注元仕入先CD] = ?"
	    xSql = xSql & " AND 元伝票データ.[発注元仕入先買掛伝票番号] = ?"
	    xSql = xSql & " AND 元伝票データ.[伝票作成時納品日] = ?"
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	    Call xParameterList.AddVarchar(apstrDefaultDenpyoNumber, 18)	            '伝票番号, varchar(18)
	    Call xParameterList.AddVarchar(apdateDefaultNouhinbi, 10)		            '伝票作成時納品日, varchar(10)
	    
	End Select
    
    'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertDenpyoHeaderFile(update_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	If xRcdCount = 0 Then
	    apintResultCode = G_CON_RESULT_CODE_NG
	    Call csOutputSqlLog_Param(err.number, err.Description, "afInsertDenpyoHeaderFile(update_ajax_vbs.asp):DATA_NONE", xSql, xParameterList, "Error", apstrLogName, True)
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
    
    
    
    afInsertDenpyoHeaderFile = True
	
End Function


Function afInsertDenpyoMeisaiFile(ByVal vintDenpyoType)
'************************************************************************
'*  関数名      : Function afInsertDenpyoMeisaiFile
'*  機能概要    : [N_入出荷予定伝票MF]にデータを登録
'*  引数        : ByVal vintDenpyoType : 伝票タイプ（0:通常 1:訂正(赤伝)）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	
	afInsertDenpyoMeisaiFile = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [N_入出荷予定伝票MF] "
	xSql = xSql & "([発注元仕入先CD]"
	xSql = xSql & ",[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[伝票作成時納品日]"
	xSql = xSql & ",[行番号]"
	xSql = xSql & ",[発注元仕入先食材CD]"
	xSql = xSql & ",[発注先仕入先食材CD]"
	xSql = xSql & ",[数量]"
	xSql = xSql & ",[単位CD]"
	xSql = xSql & ",[単位区分]"
	xSql = xSql & ",[帳合先仕入先CD]"
	xSql = xSql & ",[帳合先営業所CD]"
	xSql = xSql & ",[納品先企業CD]"
	xSql = xSql & ",[納品先店舗CD]"
	xSql = xSql & ",[発注元受信伝票番号]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ")"
	xSql = xSql & "SELECT"
	If vintDenpyoType = X_CON_DENPYO_TYPE_NORMAL Then
	    xSql = xSql & " ? AS [発注元仕入先CD]"
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	    xSql = xSql & ",? AS [発注元仕入先買掛伝票番号]"
	    Call xParameterList.AddVarchar(apstrDefaultDenpyoNumber, 18)	            '伝票番号, varchar(18)
	    xSql = xSql & ",? AS [伝票作成時納品日]"
	    Call xParameterList.AddVarchar(apdateDefaultNouhinbi, 10)		            '伝票作成時納品日, varchar(10)
	    xSql = xSql & ",[WTN_発注伝票入力].[行番号]"
	    xSql = xSql & ",IsNull([WTN_発注伝票入力].[仕入先食材CD],'') AS [発注元仕入先食材CD]"
	    xSql = xSql & ",'' AS [発注先仕入先食材CD]"
	    xSql = xSql & ",[WTN_発注伝票入力].[数量]"
	    xSql = xSql & ",CASE WHEN IsNull([WTN_発注伝票入力].[仕入先食材CD],'') = ''"
	    xSql = xSql & "      THEN (CASE WHEN [WTN_発注伝票入力].[単位区分] = " & P_CON_TANNI_KUBUN_CASE
	    xSql = xSql & "                 THEN " & G_CON_TANNI_CODE_CASE
	    xSql = xSql & "                 ELSE " & G_CON_TANNI_CODE_BARA
	    xSql = xSql & "            END)"
	    xSql = xSql & "     ELSE (CASE WHEN [WTN_発注伝票入力].[単位区分] = " & P_CON_TANNI_KUBUN_CASE
	    xSql = xSql & "                THEN [M_業者食材].[ケース発注単位CD]"
	    xSql = xSql & "                ELSE [M_業者食材].[バラ発注単位CD]"
	    xSql = xSql & "           END)"
	    xSql = xSql & " END AS [単位CD]"
	    xSql = xSql & ",[WTN_発注伝票入力].[単位区分]"
	    xSql = xSql & ",? AS [帳合先仕入先CD]"
	    Call xParameterList.AddNumeric(aplngHacchumotoShiiresakiCd, 8, 0)	'中帳合仕入先CD, numeric(8, 0)
	    xSql = xSql & ",? AS [帳合先営業所CD]"
	    Call xParameterList.AddNumeric(apintHacchumotoEigyoshoCd, 3, 0)		'中帳合営業所CD, numeric(3, 0)
	    xSql = xSql & ",? AS [納品先企業CD]"
	    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		            '企業CD, numeric(8, 0)
	    xSql = xSql & ",? AS [納品先店舗CD]"
	    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)		            '企業CD, numeric(4, 0)
	    xSql = xSql & ",? AS [発注元受信伝票番号]"
	    Call xParameterList.AddVarchar(apstrHacchumotoDenpyoNumber, 18)	    '発注元受信伝票番号, varchar(18)
	    xSql = xSql & ",? AS [ﾕｰｻﾞID]"
	    Call xParameterList.AddVarchar(apstrLogonUserId, 8)	                'ﾕｰｻﾞID, varchar(8)
	    xSql = xSql & ",? AS [更新日付]"
	    Call xParameterList.AddVarchar(apdateUpdateTime, 19)	            '更新日付, varchar(19)
    	
	    xSql = xSql & " FROM [WTN_発注伝票入力] WITH(NOLOCK)"
    	
	    xSql = xSql & " LEFT JOIN [M_業者食材] WITH(NOLOCK)"
	    xSql = xSql & " ON [M_業者食材].[仕入先CD] = ? "
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	    'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	    xSql = xSql & " AND [M_業者食材].[仕入先食材CD] = [WTN_発注伝票入力].[仕入先食材CD] "
    	
	    xSql = xSql & " WHERE [WTN_発注伝票入力].[SESSIONID] = ?"
	    xSql = xSql & " AND [WTN_発注伝票入力].[作成日時] = ?"
	    Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	Else
	    xSql = xSql & " 元伝票データ.[発注元仕入先CD]"
	    xSql = xSql & ",? AS [発注元仕入先買掛伝票番号]"
	    xSql = xSql & ",? AS [伝票作成時納品日]"
	    Call xParameterList.AddVarchar(apstrDenpyoNumber, 18)	            '伝票番号, varchar(18)
	    Call xParameterList.AddVarchar(apdateDefaultNouhinbi, 10)		    '伝票作成時納品日, varchar(10)
	    xSql = xSql & ",元伝票データ.[行番号]"
	    xSql = xSql & ",元伝票データ.[発注元仕入先食材CD]"
	    xSql = xSql & ",元伝票データ.[発注先仕入先食材CD]"
	    xSql = xSql & ",元伝票データ.[数量]"
	    xSql = xSql & ",元伝票データ.[単位CD]"
	    xSql = xSql & ",元伝票データ.[単位区分]"
	    xSql = xSql & ",元伝票データ.[帳合先仕入先CD]"
	    xSql = xSql & ",元伝票データ.[帳合先営業所CD]"
	    xSql = xSql & ",元伝票データ.[納品先企業CD]"
	    xSql = xSql & ",元伝票データ.[納品先店舗CD]"
	    xSql = xSql & ",元伝票データ.[発注元受信伝票番号]"
	    xSql = xSql & ",? AS [ﾕｰｻﾞID]"
	    Call xParameterList.AddVarchar(apstrLogonUserId, 8)	                'ﾕｰｻﾞID, varchar(8)
	    xSql = xSql & ",? AS [更新日付]"
	    Call xParameterList.AddVarchar(apdateUpdateTime, 19)	            '更新日付, varchar(19)
	    
	    xSql = xSql & " FROM [N_入出荷予定伝票MF] AS 元伝票データ WITH(NOLOCK)"
	    
	    xSql = xSql & " WHERE 元伝票データ.[発注元仕入先CD] = ?"
	    xSql = xSql & " AND 元伝票データ.[発注元仕入先買掛伝票番号] = ?"
	    xSql = xSql & " AND 元伝票データ.[伝票作成時納品日] = ?"
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	    Call xParameterList.AddVarchar(apstrDefaultDenpyoNumber, 18)	            '伝票番号, varchar(18)
	    Call xParameterList.AddVarchar(apdateDefaultNouhinbi, 10)		            '伝票作成時納品日, varchar(10)    
	
	End If
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertDenpyoMeisaiFile(update_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	If xRcdCount = 0 Then
	    apintResultCode = G_CON_RESULT_CODE_NG
	    Call csOutputSqlLog_Param(err.number, err.Description, "afInsertDenpyoMeisaiFile(update_ajax_vbs.asp):DATA_NONE", xSql, xParameterList, "Error", apstrLogName, True)
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertDenpyoMeisaiFile = True

End Function

Function afInsertDenpyoMeisaiFile_CodeNone()
'************************************************************************
'*  関数名      : Function afInsertDenpyoMeisaiFile_CodeNone
'*  機能概要    : [N_入出荷予定伝票MF_コード無し]にデータを登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	
	afInsertDenpyoMeisaiFile_CodeNone = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [N_入出荷予定伝票MF_コード無し] "
	xSql = xSql & "([発注元仕入先CD]"
	xSql = xSql & ",[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[伝票作成時納品日]"
	xSql = xSql & ",[行番号]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[食材名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[入数]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ")"
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [発注元仕入先CD]"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	xSql = xSql & ",? AS [発注元仕入先買掛伝票番号]"
	Call xParameterList.AddVarchar(apstrDefaultDenpyoNumber, 18)	            '伝票番号, varchar(18)
	xSql = xSql & ",? AS [伝票作成時納品日]"
	Call xParameterList.AddVarchar(apdateDefaultNouhinbi, 10)		            '伝票作成時納品日, varchar(10)
	xSql = xSql & ",[WTN_発注伝票入力].[行番号]"
	xSql = xSql & ",[WTN_発注伝票入力].[企業食材CD]"
	xSql = xSql & ",[WTN_発注伝票入力].[食材名]"
	xSql = xSql & ",[WTN_発注伝票入力].[規格]"
	xSql = xSql & ",[WTN_発注伝票入力].[入数]"
	xSql = xSql & ",? AS [ﾕｰｻﾞID]"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)	                'ﾕｰｻﾞID, varchar(8)
	xSql = xSql & ",? AS [更新日付]"
	Call xParameterList.AddVarchar(apdateUpdateTime, 19)	            '更新日付, varchar(19)
	
	xSql = xSql & " FROM [WTN_発注伝票入力] WITH(NOLOCK)"
	xSql = xSql & " WHERE [WTN_発注伝票入力].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注伝票入力].[作成日時] = ?"
	xSql = xSql & " AND IsNull([WTN_発注伝票入力].[仕入先食材CD],'') = ''"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertDenpyoMeisaiFile_CodeNone(update_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertDenpyoMeisaiFile_CodeNone = True
	
End Function

Function afLockRirekiTable(ByRef rTransmitCount)
'************************************************************************
'*  関数名      : Function afLockRirekiTable
'*  機能概要    : 履歴テーブルのロック
'*  引数        : ByRef rTransmitCount : 最大送信回数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTemp
    
    afLockRirekiTable = False
    
    Set xParameterList = New ParameterList
    
    '◆[N_入出荷予定伝票HF_受発注情報送信履歴]のロック
    'SQL文
    xSql = ""
	xSql = xSql & " SELECT Max(履歴テーブル.[送信回数]) "
	xSql = xSql & " FROM [N_入出荷予定伝票HF_受発注情報送信履歴] AS 履歴テーブル WITH (ROWLOCK, UPDLOCK)"
	xSql = xSql & " WHERE 履歴テーブル.[発注元仕入先CD] = ?"
	xSql = xSql & " AND 履歴テーブル.[発注元仕入先買掛伝票番号] = ?"
	xSql = xSql & " AND 履歴テーブル.[伝票作成時納品日] = ?"
	xSql = xSql & " AND 履歴テーブル.[送信先企業区分] = ?"
	xSql = xSql & " AND 履歴テーブル.[送信先企業CD] = ?"
	xSql = xSql & " AND 履歴テーブル.[送信先店舗CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrDefaultDenpyoNumber, 18)	            '伝票番号, varchar(18)
	Call xParameterList.AddVarchar(apdateDefaultNouhinbi, 10)		            '伝票作成時納品日, varchar(10)
	Select Case apstrButtonId
	Case "idTransmitLbl_Hacchusaki"
	    Call xParameterList.AddNumeric(P_CON_KIGYO_KUBUN_SHIIRESAKI, 1, 0)		'送信先企業区分, numeric(1, 0)
	    Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)		            '送信先企業CD, numeric(8, 0)
	    Call xParameterList.AddNumeric(apintEigyoshoCd, 3, 0)		            '送信先店舗CD, numeric(3, 0)
	Case "idTransmitLbl_Motoshiire"
	    Call xParameterList.AddNumeric(P_CON_KIGYO_KUBUN_SHIIRESAKI, 1, 0)		'送信先企業区分, numeric(1, 0)
	    Call xParameterList.AddNumeric(aplngHacchumotoShiiresakiCd, 8, 0)		'送信先企業CD, numeric(8, 0)
	    Call xParameterList.AddNumeric(apintHacchumotoEigyoshoCd, 4, 0)		    '送信先店舗CD, numeric(4, 0)
	Case Else
	    'idTransmitLbl_Nohinsaki
	    Call xParameterList.AddNumeric(P_CON_KIGYO_KUBUN_KIGYO, 1, 0)		    '送信先企業区分, numeric(1, 0)
	    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		                '送信先企業CD, numeric(8, 0)
	    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)		                '送信先店舗CD, numeric(4, 0)
	End Select
	    
	
	'SQL実行
    Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afLockRirekiTable(update_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	    rTransmitCount = 0
	Case Else
	    'SQL_SUCCESS
	    rTransmitCount = cfTryCInt(xTemp,0)
	End Select

    afLockRirekiTable = True

End Function

Function afUpdateRecentlyFlg()
'************************************************************************
'*  関数名      : Function afUpdateRecentlyFlg
'*  機能概要    : 直近履歴フラグの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateRecentlyFlg = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [N_入出荷予定伝票HF_受発注情報送信履歴]"
	xSql = xSql & "SET [直近履歴フラグ] = 0"
	xSql = xSql & " WHERE [発注元仕入先CD] = ?"
	xSql = xSql & " AND [発注元仕入先買掛伝票番号] = ?"
	xSql = xSql & " AND [伝票作成時納品日] = ?"
	xSql = xSql & " AND [送信先企業区分] = ?"
	xSql = xSql & " AND [送信先企業CD] = ?"
	xSql = xSql & " AND [送信先店舗CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrDefaultDenpyoNumber, 18)	            '伝票番号, varchar(18)
	Call xParameterList.AddVarchar(apdateDefaultNouhinbi, 10)		            '伝票作成時納品日, varchar(10)
	Select Case apstrButtonId
	Case "idTransmitLbl_Hacchusaki"
	    Call xParameterList.AddNumeric(P_CON_KIGYO_KUBUN_SHIIRESAKI, 1, 0)		'送信先企業区分, numeric(1, 0)
	    Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)		            '送信先企業CD, numeric(8, 0)
	    Call xParameterList.AddNumeric(apintEigyoshoCd, 3, 0)		            '送信先店舗CD, numeric(3, 0)
	Case "idTransmitLbl_Motoshiire"
	    Call xParameterList.AddNumeric(P_CON_KIGYO_KUBUN_SHIIRESAKI, 1, 0)		'送信先企業区分, numeric(1, 0)
	    Call xParameterList.AddNumeric(aplngHacchumotoShiiresakiCd, 8, 0)		'送信先企業CD, numeric(8, 0)
	    Call xParameterList.AddNumeric(apintHacchumotoEigyoshoCd, 3, 0)		    '送信先店舗CD, numeric(3, 0)
	Case Else
	    'idTransmitLbl_Nohinsaki
	    Call xParameterList.AddNumeric(P_CON_KIGYO_KUBUN_KIGYO, 1, 0)		    '送信先企業区分, numeric(1, 0)
	    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		                '送信先企業CD, numeric(8, 0)
	    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)		                '送信先店舗CD, numeric(4, 0)
	End Select
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateRecentlyFlg(update_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateRecentlyFlg = True

End Function

Function afInsertRirekiTable(ByVal vTransmitCount)
'************************************************************************
'*  関数名      : Function afInsertRirekiTable
'*  機能概要    : 履歴テーブルの登録
'*  引数        : ByVal vTransmitCount : 最大送信回数(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertRirekiTable = False
	
	Set xParameterList = New ParameterList
	
    'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [N_入出荷予定伝票HF_受発注情報送信履歴]"
	xSql = xSql & "([発注元仕入先CD]"
	xSql = xSql & ",[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[伝票作成時納品日]"
	xSql = xSql & ",[送信内容区分]"
	xSql = xSql & ",[送信先区分]"
	xSql = xSql & ",[送信先企業区分]"
	xSql = xSql & ",[送信先企業CD]"
	xSql = xSql & ",[送信先店舗CD]"
	xSql = xSql & ",[送信方法区分]"
	xSql = xSql & ",[送信先]"
	xSql = xSql & ",[送信元企業区分]"
	xSql = xSql & ",[送信元企業CD]"
	xSql = xSql & ",[送信元店舗CD]"
	xSql = xSql & ",[送信回数]"
	xSql = xSql & ",[送信時納品日]"
	xSql = xSql & ",[直近履歴フラグ]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ")"
	xSql = xSql & " SELECT "
	xSql = xSql & " [N_入出荷予定伝票HF].[発注元仕入先CD]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[伝票作成時納品日]"
	xSql = xSql & ",? AS [送信内容区分]"
	xSql = xSql & ",? AS [送信先区分]"
	xSql = xSql & ",? AS [送信先企業区分]"
	xSql = xSql & ",? AS [送信先企業CD]"
	xSql = xSql & ",? AS [送信先店舗CD]"
	Select Case apstrButtonId
	Case "idTransmitLbl_Hacchusaki"
	    Call xParameterList.AddNumeric(P_CON_SOUSHIN_INFO_KUBUN_HACCHU, 1, 0)	                '送信内容区分, numeric(1, 0)
	    Call xParameterList.AddNumeric(P_CON_SOUSHINSAKI_KUBUN_HACCHUSAKI_SHIIRESAKI, 1, 0)		'送信先区分, numeric(1, 0)
	    Call xParameterList.AddNumeric(P_CON_KIGYO_KUBUN_SHIIRESAKI, 1, 0)		                '送信先企業区分, numeric(1, 0)
	    Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)		                            '送信先企業CD, numeric(8, 0)
	    Call xParameterList.AddNumeric(apintEigyoshoCd, 3, 0)		                            '送信先店舗CD, numeric(3, 0)
	Case "idTransmitLbl_Motoshiire"
	    Call xParameterList.AddNumeric(P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI, 1, 0)	            '送信内容区分, numeric(1, 0)
	    Call xParameterList.AddNumeric(P_CON_SOUSHINSAKI_KUBUN_NAKACHOAI, 1, 0)		            '送信先区分, numeric(1, 0)
	    Call xParameterList.AddNumeric(P_CON_KIGYO_KUBUN_SHIIRESAKI, 1, 0)		                '送信先企業区分, numeric(1, 0)
	    Call xParameterList.AddNumeric(aplngHacchumotoShiiresakiCd, 8, 0)		                '送信先企業CD, numeric(8, 0)
	    Call xParameterList.AddNumeric(apintHacchumotoEigyoshoCd, 4, 0)		                    '送信先店舗CD, numeric(4, 0)
	Case Else
	    'idTransmitLbl_Nohinsaki
	    Call xParameterList.AddNumeric(P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI, 1, 0)	            '送信内容区分, numeric(1, 0)
	    Call xParameterList.AddNumeric(P_CON_SOUSHINSAKI_KUBUN_NOUHINSAKI, 1, 0)		        '送信先区分, numeric(1, 0)
	    Call xParameterList.AddNumeric(P_CON_KIGYO_KUBUN_KIGYO, 1, 0)		                    '送信先企業区分, numeric(1, 0)
	    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		                                '送信先企業CD, numeric(8, 0)
	    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)		                                '送信先店舗CD, numeric(4, 0)
	End Select
	xSql = xSql & ",送信方法マスタ.[送信方法区分]"
	xSql = xSql & ",'' AS [送信先]"
	xSql = xSql & "," & P_CON_KIGYO_KUBUN_SHIIRESAKI & " AS [送信元企業区分]"
	xSql = xSql & ",? AS [送信元企業CD]"
	xSql = xSql & ",? AS [送信元店舗CD]"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		            'ﾛｸﾞｵﾝ営業所CD, numeric(3, 0)
	xSql = xSql & ",? AS [送信回数]"
	Call xParameterList.AddNumeric(vTransmitCount + 1, 3, 0)		            '送信回数, numeric(3, 0)
	xSql = xSql & ",[N_入出荷予定伝票HF].[納品日] AS 送信時納品日"
	xSql = xSql & ",1 AS [直近履歴フラグ]"
	xSql = xSql & ",? AS[ﾕｰｻﾞID]"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)	                'ﾕｰｻﾞID, varchar(8)
	xSql = xSql & ",? AS[更新日付]"
	Call xParameterList.AddVarchar(apdateUpdateTime, 19)	            '更新日付, varchar(19)
	
	xSql = xSql & " FROM [N_入出荷予定伝票HF] WITH(NOLOCK)"
	If apstrButtonId = "idTransmitLbl_Hacchusaki" Then
	    xSql = xSql & " LEFT JOIN  [M_仕入先発注_発注書送信方法] AS 送信方法マスタ WITH(NOLOCK)"
	    xSql = xSql & " ON 送信方法マスタ.[発注元仕入先CD] = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	    xSql = xSql & " AND 送信方法マスタ.[発注元営業所CD] = [N_入出荷予定伝票HF].[発注元営業所CD]"
	    xSql = xSql & " AND 送信方法マスタ.[発注先仕入先CD] = [N_入出荷予定伝票HF].[発注先仕入先CD]"
	    xSql = xSql & " AND 送信方法マスタ.[発注先営業所CD] = [N_入出荷予定伝票HF].[発注先営業所CD]"
	Else
	    xSql = xSql & " LEFT JOIN  [M_仕入先発注_受注確定書送信方法] AS 送信方法マスタ WITH(NOLOCK)"
	    If apstrButtonId = "idTransmitLbl_Motoshiire" Then
	        xSql = xSql & " ON 送信方法マスタ.[発注元企業区分] = " & P_CON_KIGYO_KUBUN_SHIIRESAKI
	        xSql = xSql & " AND 送信方法マスタ.[発注元企業CD] = ?"
	        xSql = xSql & " AND 送信方法マスタ.[発注元店舗CD] = ?"
	        Call xParameterList.AddNumeric(aplngHacchumotoShiiresakiCd, 8, 0)		'発注元企業CD, numeric(8, 0)
	        Call xParameterList.AddNumeric(apintHacchumotoEigyoshoCd, 3, 0)		    '発注元店舗CD, numeric(3, 0)
	    Else
	        xSql = xSql & " ON 送信方法マスタ.[発注元企業区分] = " & P_CON_KIGYO_KUBUN_KIGYO
	        xSql = xSql & " AND 送信方法マスタ.[発注元企業CD] = ?"
	        xSql = xSql & " AND 送信方法マスタ.[発注元店舗CD] = ?"
	        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		                '発注元企業CD, numeric(8, 0)
	        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)		                '発注元店舗CD, numeric(4, 0)
	    End If
	    xSql = xSql & " AND 送信方法マスタ.[発注先仕入先CD] = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	    xSql = xSql & " AND 送信方法マスタ.[発注先営業所CD] = [N_入出荷予定伝票HF].[発注元営業所CD]"
	    
	End If
	xSql = xSql & " WHERE [N_入出荷予定伝票HF].[発注元仕入先CD] = ?"
	xSql = xSql & " AND [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] = ?"
	xSql = xSql & " AND [N_入出荷予定伝票HF].[伝票作成時納品日] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrDefaultDenpyoNumber, 18)	            '伝票番号, varchar(18)
	Call xParameterList.AddVarchar(apdateDefaultNouhinbi, 10)		            '伝票作成時納品日, varchar(10)
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertRirekiTable(update_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertRirekiTable = True
    
End Function

Function afGetJuchuKakuteiTransmitMethod()
'************************************************************************
'*  関数名      : Function afGetJuchuKakuteiTransmitMethod
'*  機能概要    : 受注確定書送信設定の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得した値は変数に入れる
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetJuchuKakuteiTransmitMethod = False
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT"
	'--*納品先情報*--
	xSql = xSql & " 納品先受注確定書送信方法.[送信方法区分] AS [納品先送信方法区分]"
	xSql = xSql & ",CASE WHEN IsNull(納品先自社管理情報.[宛先表示名称],'') = ''"
	xSql = xSql & " THEN 納品先企業マスタ.[企業名称] + ' ' + 納品先店舗マスタ.[店舗名称] "
	xSql = xSql & " ELSE 納品先自社管理情報.[宛先表示名称] END AS 納品先表示名称"
	xSql = xSql & ",納品先店舗マスタ.[FAX番号] AS [納品先FAX番号]"
	xSql = xSql & ",納品先自社管理情報.[ﾒｰﾙｱﾄﾞﾚｽ] AS [納品先ﾒｰﾙｱﾄﾞﾚｽ]"
	'--*中帳合情報*--
	xSql = xSql & ",中帳合受注確定書送信方法.[送信方法区分] AS [中帳合送信方法区分]"
	xSql = xSql & ",CASE WHEN IsNull(中帳合自社管理情報.[宛先表示名称],'') = ''"
	xSql = xSql & " THEN 中帳合仕入先マスタ.[仕入先名称] + ' ' + 中帳合営業所マスタ.[営業所名称] "
	xSql = xSql & " ELSE 中帳合自社管理情報.[宛先表示名称] END AS 中帳合表示名称"
	xSql = xSql & ",中帳合営業所マスタ.[FAX番号] AS [中帳合FAX番号]"
	xSql = xSql & ",中帳合自社管理情報.[ﾒｰﾙｱﾄﾞﾚｽ] AS [中帳合ﾒｰﾙｱﾄﾞﾚｽ]"
	
	'--*納品先情報*--
	'---M_企業【納品先企業マスタ】
	xSql = xSql & " FROM [M_企業] AS 納品先企業マスタ WITH(NOLOCK)"
	'---M_店舗【納品先店舗マスタ】
	xSql = xSql & " LEFT JOIN [M_店舗] AS 納品先店舗マスタ WITH(NOLOCK)"
	xSql = xSql & " ON  納品先店舗マスタ.[企業CD]       = 納品先企業マスタ.[企業CD] "
	xSql = xSql & " AND 納品先店舗マスタ.[店舗CD]       = ? "
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)	            '店舗CD:Numeric(4, 0)
	'---M_自社管理情報_仕入先ﾕｰｻﾞ_取引店舗【納品先自社管理情報】
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗] AS 納品先自社管理情報 WITH(NOLOCK)"
	xSql = xSql & " ON  納品先自社管理情報.[仕入先CD]   = ? "
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND 納品先自社管理情報.[企業CD]     = 納品先企業マスタ.[企業CD]"
	xSql = xSql & " AND 納品先自社管理情報.[店舗CD]     = 納品先店舗マスタ.[店舗CD]"
	'---M_仕入先発注_受注確定書送信方法【納品先受注確定書送信方法】
	xSql = xSql & " LEFT JOIN [M_仕入先発注_受注確定書送信方法] AS 納品先受注確定書送信方法 WITH (NOLOCK)"
	xSql = xSql & " ON 納品先受注確定書送信方法.[発注元企業区分] = " & P_CON_KIGYO_KUBUN_KIGYO
	xSql = xSql & " AND 納品先受注確定書送信方法.[発注元企業CD] = 納品先企業マスタ.[企業CD]"
	xSql = xSql & " AND 納品先受注確定書送信方法.[発注元店舗CD] = 納品先店舗マスタ.[店舗CD]"
	xSql = xSql & " AND 納品先受注確定書送信方法.[発注先仕入先CD] = ?"
	xSql = xSql & " AND 納品先受注確定書送信方法.[発注先営業所CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)	
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)	    '営業所CD:Numeric(3, 0)
	'--*中帳合情報*--
	'---M_仕入先【中帳合仕入先マスタ】
	xSql = xSql & " LEFT JOIN [M_仕入先] AS 中帳合仕入先マスタ WITH(NOLOCK)"
	xSql = xSql & " ON  中帳合仕入先マスタ.[仕入先CD]       = ?"
	Call xParameterList.AddNumeric(aplngHacchumotoShiiresakiCd, 8, 0)	    '仕入先CD:Numeric(8, 0)
	'---M_仕入先営業所【中帳合営業所マスタ】
	xSql = xSql & " LEFT JOIN [M_仕入先営業所] AS 中帳合営業所マスタ WITH(NOLOCK)"
	xSql = xSql & " ON  中帳合営業所マスタ.[仕入先CD]       = 中帳合仕入先マスタ.[仕入先CD]"
	xSql = xSql & " AND 中帳合営業所マスタ.[営業所CD]       = ?"
	Call xParameterList.AddNumeric(apintHacchumotoEigyoshoCd, 3, 0)	        '営業所CD:Numeric(3, 0)
	'---M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所【中帳合自社管理情報】
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所] AS 中帳合自社管理情報 WITH(NOLOCK)"
	xSql = xSql & " ON  中帳合自社管理情報.[仕入先CD]     = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	        '仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND 中帳合自社管理情報.[取引仕入先CD] = 中帳合仕入先マスタ.[仕入先CD]"
	xSql = xSql & " AND 中帳合自社管理情報.[取引営業所CD] = 中帳合営業所マスタ.[営業所CD]"
	'---M_仕入先発注_受注確定書送信方法【中帳合受注確定書送信方法】
	xSql = xSql & " LEFT JOIN [M_仕入先発注_受注確定書送信方法] AS 中帳合受注確定書送信方法 WITH (NOLOCK)"
	xSql = xSql & " ON 中帳合受注確定書送信方法.[発注元企業区分] = " & P_CON_KIGYO_KUBUN_SHIIRESAKI
	xSql = xSql & " AND 中帳合受注確定書送信方法.[発注元企業CD] = 中帳合仕入先マスタ.[仕入先CD]"
	xSql = xSql & " AND 中帳合受注確定書送信方法.[発注元店舗CD] = 中帳合営業所マスタ.[営業所CD]"
	xSql = xSql & " AND 中帳合受注確定書送信方法.[発注先仕入先CD] = ?"
	xSql = xSql & " AND 中帳合受注確定書送信方法.[発注先営業所CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	        '仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)	            '営業所CD:Numeric(3, 0)
	
	xSql = xSql & " WHERE 納品先企業マスタ.[企業CD] = ? "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	            '企業CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetJuchuKakuteiTransmitMethod(denpyo_ajax_header.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
	    Call csOutputSqlLog_Param(err.number, err.Description, "afGetJuchuKakuteiTransmitMethod(update_ajax_vbs.asp):DATA_NONE", xSql, xParameterList, "Error", apstrLogName, True)
		Set xParameterList = Nothing
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Function
	Case  Else
	    apintJuchuKakuteiSoushinMethod  = cfTryCInt(xTempTbl(0,0),P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED)
	    If apintJuchuKakuteiSoushinMethod <> 0 Then
	    '--*納品先が"送信不要"出ない場合
	        apstrJuchuKakuteiSoushinName    = "Nohinsaki"
		    apstrJuchuKakuteiSoushinsakiLbl = cfTryCstr(xTempTbl(1,0))
		    apstrJuchuKakutei_FAX           = cfTryCstr(xTempTbl(2,0))
		    apstrJuchuKakutei_MAIL          = cfTryCstr(xTempTbl(3,0))
		    apintJuchuKakuteiSoushinStatus  = P_CON_SOUSHIN_STATUS_CAN_TRANSMIT
		    
		Else
		'--*納品先が"送信不要"の場合
		    If aplngHacchumotoShiiresakiCd = 0 Then
		    '---*中帳合がない場合
		        apstrJuchuKakuteiSoushinName    = "Nohinsaki"
		        apstrJuchuKakuteiSoushinsakiLbl = cfTryCstr(xTempTbl(1,0))
		        apstrJuchuKakutei_FAX           = cfTryCstr(xTempTbl(2,0))
		        apstrJuchuKakutei_MAIL          = cfTryCstr(xTempTbl(3,0))
		        apintJuchuKakuteiSoushinStatus  = P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT
		    Else
		        apintJuchuKakuteiSoushinMethod  = cfTryCInt(xTempTbl(4,0),P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED)
		        apstrJuchuKakuteiSoushinName    = "Motoshiire"
		        apstrJuchuKakuteiSoushinsakiLbl = cfTryCstr(xTempTbl(5,0))
		        apstrJuchuKakutei_FAX           = cfTryCstr(xTempTbl(6,0))
		        apstrJuchuKakutei_MAIL          = cfTryCstr(xTempTbl(7,0))
		        If apintJuchuKakuteiSoushinMethod = P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED Then
		            apintJuchuKakuteiSoushinStatus  = P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT
		        Else
		            apintJuchuKakuteiSoushinStatus  = P_CON_SOUSHIN_STATUS_CAN_TRANSMIT
		        End If
		    End If
		End If
	
    End Select
    
    Set xParameterList = Nothing
	
	
	afGetJuchuKakuteiTransmitMethod = True

End Function

Function afGetHacchuTransmitMethod()
'************************************************************************
'*  関数名      : Function afGetHacchuTransmitMethod
'*  機能概要    : 発注書送信設定の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得した値は変数に入れる
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()

    afGetHacchuTransmitMethod = False
    
    Set xParameterList = New ParameterList
	'納品先企業のデータを取得
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 発注先発注書送信方法.[送信方法区分]"
	xSql = xSql & ",CASE WHEN IsNull(発注先自社管理情報.[宛先表示名称],'') = ''"
	xSql = xSql & " THEN 発注先仕入先マスタ.[仕入先名称] + ' ' + 発注先営業所マスタ.[営業所名称] "
	xSql = xSql & " ELSE 発注先自社管理情報.[宛先表示名称] END AS 発注先表示名称"
	xSql = xSql & ",発注先営業所マスタ.[FAX番号]"
	xSql = xSql & ",発注先自社管理情報.[ﾒｰﾙｱﾄﾞﾚｽ]"
	
	'---M_仕入先【発注先仕入先マスタ】
	xSql = xSql & " FROM [M_仕入先] AS 発注先仕入先マスタ WITH(NOLOCK)"
	
	'---M_仕入先営業所【発注先営業所マスタ】
	xSql = xSql & " LEFT JOIN [M_仕入先営業所] AS 発注先営業所マスタ WITH(NOLOCK)"
	xSql = xSql & " ON  発注先営業所マスタ.[仕入先CD]       = 発注先仕入先マスタ.[仕入先CD]"
	xSql = xSql & " AND 発注先営業所マスタ.[営業所CD]       = ?"
	Call xParameterList.AddNumeric(apintEigyoshoCd, 3, 0)	        '発注先営業所CD:Numeric(4, 0)
	'---M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所【発注先自社管理情報】
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所] AS 発注先自社管理情報 WITH(NOLOCK)"
	xSql = xSql & " ON  発注先自社管理情報.[仕入先CD]     = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND 発注先自社管理情報.[取引仕入先CD] = 発注先仕入先マスタ.[仕入先CD]"
	xSql = xSql & " AND 発注先自社管理情報.[取引営業所CD] = 発注先営業所マスタ.[営業所CD]"
	'---M_仕入先発注_発注書送信方法【発注先発注書送信方法】
	xSql = xSql & " LEFT JOIN  [M_仕入先発注_発注書送信方法] AS 発注先発注書送信方法 WITH(NOLOCK)"
	xSql = xSql & " ON 発注先発注書送信方法.[発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND 発注先発注書送信方法.[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)	    '営業所CD:Numeric(3, 0)
	xSql = xSql & " AND 発注先発注書送信方法.[発注先仕入先CD] = 発注先仕入先マスタ.[仕入先CD]"
	xSql = xSql & " AND 発注先発注書送信方法.[発注先営業所CD] = 発注先営業所マスタ.[営業所CD]"
		
	xSql = xSql & " WHERE 発注先仕入先マスタ.[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)	        '発注先仕入先CD:Numeric(8, 0)
	
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetHacchuTransmitMethod(denpyo_ajax_header.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
	    Call csOutputSqlLog_Param(err.number, err.Description, "afGetHacchuTransmitMethod(update_ajax_vbs.asp):DATA_NONE", xSql, xParameterList, "Error", apstrLogName, True)
	    Set xParameterList = Nothing
	    apintResultCode = G_CON_RESULT_CODE_NG
	    Exit Function
	Case Else
	    'SQL_SUCCESS
	    apintHacchuSoushinMethod  = cfTryCInt(xTempTbl(0,0),P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED)
	    apstrHacchuSoushinsakiLbl = cfTryCstr(xTempTbl(1,0))
		apstrHacchu_FAX           = cfTryCstr(xTempTbl(2,0))
		apstrHacchu_MAIL          = cfTryCstr(xTempTbl(3,0))
		Select Case apintHacchuSoushinMethod
		Case P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED
		    apintHacchuSoushinStatus = P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT
		Case P_CON_SOUSHIN_METHOD_KUBUN_CSVDL
		    apintHacchuSoushinStatus = P_CON_SOUSHIN_STATUS_MANUAL_TRANSMIT
		Case Else
		    apintHacchuSoushinStatus = P_CON_SOUSHIN_STATUS_CAN_TRANSMIT
		End Select
	End Select
	
	Set xParameterList = Nothing
	
	afGetHacchuTransmitMethod = True
    
End Function


Function afGetHacchusakiShiiresakiJishaKanriCd()
'************************************************************************
'*  関数名      : Function afGetHacchusakiShiiresakiJishaKanriCd
'*  機能概要    : 発注先仕入先CDから、発注先仕入先自社管理CDを取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得した値は変数に入れる
'*              : Rev 15.3.19 新規作成 by 藤本
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTemp

    afGetHacchusakiShiiresakiJishaKanriCd = False
    
    Set xParameterList = New ParameterList
	'納品先企業のデータを取得
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & " 発注先自社管理情報.[取引仕入先自社管理CD] "

	'---M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所【発注先自社管理情報】
	xSql = xSql & " FROM [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] AS 発注先自社管理情報 WITH(NOLOCK)"
		
	xSql = xSql & " WHERE 発注先自社管理情報.[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    'ﾛｸﾞｵﾝ仕入先CD:Numeric(8, 0)
	
	xSql = xSql & " AND 発注先自社管理情報.[取引仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)	        '発注先仕入先CD:Numeric(8, 0)
	
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp , "afGetHacchusakiShiiresakiJishaKanriCd(denpyo_ajax_header.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    Set xParameterList = Nothing
	    apintResultCode = G_CON_RESULT_CODE_NG
	    Exit Function
	Case SQL_DATA_NONE
		apstrShiiresakiCd_Jisha = ""
	Case Else
	    'SQL_SUCCESS
	    apstrShiiresakiCd_Jisha  = CStr(xTemp)
	End Select
	
	Set xParameterList = Nothing
	
	afGetHacchusakiShiiresakiJishaKanriCd = True
    
End Function


%>