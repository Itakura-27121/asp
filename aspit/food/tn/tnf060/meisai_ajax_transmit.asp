<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->             <% 'VBScript標準関数ファイル（HTML用機能） %>

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf060/const.asp"-->
<!--#INCLUDE FILE="../tnf060/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tnf060/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_transmit.asp
'*  機能概要    : 送信処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
	'■変数宣言
	Dim apstrServerName                 'サーバー名
    Dim apstrSoushinName                '送信先("Nohinsaki"/"Motoshiire"/"Hacchusaki")
	Dim apintSoushinMethodKubun         '送信方法区分
	Dim apstrSoushinsaki                '送信先
	Dim apintResultCode			        '処理結果コード
	Dim apstrTransmitDate               'WTN_受発注情報送信対象・作成日時
	
	Dim apstrProcId     '呼び出し元画面(tnf060/tnf070)
	
	Dim apRequestDataMap
	'Dim xTimer1
	'Dim xTimer2
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	'xTimer1 = CDbl(Timer())
	Set apRequestDataMap = New RequestDataMap
	'xTimer2 = CDbl(Timer())
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrWorkCreateDate     	= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apintMeisaiType             = apRequestDataMap.GetInt("intMeisaiType",P_CON_MEISAI_TYPE_SEARCH)
	apstrServerName	            = apRequestDataMap.GetStr("strSeverName")
	apstrSoushinName		    = apRequestDataMap.GetStr("strSoushinName")
	apstrShiteiDenpyoNo		    = apRequestDataMap.GetStr("strDenpyoNo")
	apstrDenpyoCreateNouhinbi   = apRequestDataMap.GetStr("strCreateNouhinbi")
	apintSoushinMethodKubun     = apRequestDataMap.GetInt("intSoushinMethod",0)
	apstrSoushinsaki	        = apRequestDataMap.GetStr("strSoushinsaki")
    apstrTransmitDate           = apRequestDataMap.GetStrNullToDefault("strTransmitDate", cfSetDatetime())
    apstrProcId                 = apRequestDataMap.GetStrNullToDefault("strProcId", "TNF060")
    apintResultCode             = 0
    'Call csOutputLogDebug("(meisai_ajax_search.asp)呼び出し元ﾌﾟﾛｸﾞﾗﾑID", apstrProcId, True)
	'Call csOutputLogDebug("(meisai_ajax_search.asp)", err.Description & ":リクエストパラメータ処理秒数=" & (xTimer2 - xTimer1), True)
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_MeisaiTransmit()
	
	'--------------------------------------------------------
	' ワークテーブルの更新
	'--------------------------------------------------------
	If apintResultCode <> P_CON_BATCH_TRANSMIT_UNPROCESSED Then
	    If apstrProcId = "TNF060" Then
	        '*伝票一覧から送信時のみ[WTN_発注伝票一覧],[WTN_発注伝票一覧_受注一括送信]を更新
	        If apintMeisaiType = P_CON_MEISAI_TYPE_SEARCH Then
	        '【検索からの送信時】
	            Call asUpdateWkSearch(apintMeisaiType)
	        Else
	        '【受注確定書一括送信時】
	            '--[WTN_発注伝票一覧_受注一括送信]の更新
	            Call asUpdateWk_JuchuKakuteiAllTransmit()
	            
	            If apintResultCode = P_CON_BATCH_TRANSMIT_SUCCESS Then
	                '--[WTN_発注伝票一覧]の更新（送信成功時のみ）
	                Call asUpdateWkSearch(apintMeisaiType)
	            End If
	        End If
	        
	    End If
	End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	
	Call asCreateHtml_MeisaiTransmit()
	
	Set apRequestDataMap = Nothing
	
Sub asMain_MeisaiTransmit()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiTransmit()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	Dim objWshNetwork
	
	If apstrServerName = "" Then
	    '--------------------------------------------------------
	    ' ワークテーブルのキー用の値を取得する
	    '--------------------------------------------------------
	    Set objWshNetwork = CreateObject("WScript.Network")
	    apstrServerName = Left(objWshNetwork.ComputerName, 20)
	    Set objWshNetwork = Nothing
    	
	    '--------------------------------------------------------
	    ' ワークテーブル内のデータ事前削除
	    '--------------------------------------------------------
	    If Not afDeleteWork_MeisaiTransmit() Then
		    apintResultCode = P_CON_BATCH_TRANSMIT_ERROR
		    Exit Sub
	    End If
    	
	    '--------------------------------------------------------
	    ' 送信対象データをワークテーブルに登録
	    '--------------------------------------------------------
	    If Not afInsertWork_MeisaiTransmit() Then
		    apintResultCode = P_CON_BATCH_TRANSMIT_ERROR
		    Exit Sub
	    End If

	    '--------------------------------------------------------
	    ' バッチ起動
	    '--------------------------------------------------------
        If Not afKickBatchExe() Then
            Exit Sub
        End If
    End If

	'--------------------------------------------------------
	' バッチ処理結果を取得
	'--------------------------------------------------------
	If Not afGetTransmitResult() Then
		Exit Sub
	End If

	
	
End Sub


Function afDeleteWork_MeisaiTransmit()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiTransmit
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteWork_MeisaiTransmit = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [WTN_受発注情報送信対象] "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	    'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrTransmitDate, 19)	    '作成日時, varchar(19)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiTransmit(meisai_ajax_transmit.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteWork_MeisaiTransmit = True
	
End Function



Function afInsertWork_MeisaiTransmit()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiTransmit
'*  機能概要    : 送信情報をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
	Dim xSoushinInfoKubun           '送信内容区分
	Dim xSoushinsakiKubun           '送信先区分
	Dim xSoushinsakiKigyoKubun      '送信先企業区分
	
	
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertWork_MeisaiTransmit = False
	
	'送信先から区分値を設定
	Select Case apstrSoushinName
    Case "Nohinsaki"
    '--*納品先の場合
        xSoushinInfoKubun       = P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI
        xSoushinsakiKubun       = P_CON_SOUSHINSAKI_KUBUN_NOUHINSAKI
        xSoushinsakiKigyoKubun  = P_CON_KIGYO_KUBUN_KIGYO
    Case "Motoshiire"
    '--*中帳合の場合
        xSoushinInfoKubun       = P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI
        xSoushinsakiKubun       = P_CON_SOUSHINSAKI_KUBUN_NAKACHOAI
        xSoushinsakiKigyoKubun  = P_CON_KIGYO_KUBUN_SHIIRESAKI
    Case "Hacchusaki"
    '--*発注先の場合
        xSoushinInfoKubun       = P_CON_SOUSHIN_INFO_KUBUN_HACCHU
        xSoushinsakiKubun       = P_CON_SOUSHINSAKI_KUBUN_HACCHUSAKI_SHIIRESAKI
        xSoushinsakiKigyoKubun  = P_CON_KIGYO_KUBUN_SHIIRESAKI
    End Select
    
    If apintMeisaiType = P_CON_MEISAI_TYPE_ALLTRANSMIT Then
    '【受注確定書一括送信時】
        xSoushinInfoKubun = P_CON_SOUSHIN_INFO_KUBUN_ALLTRANSMIT_JUCHUKAKUTEI
    End If
	
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WTN_受発注情報送信対象] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[サーバー名]"
	xSql = xSql & ",[スレッドINDEX]"
	xSql = xSql & ",[発注元仕入先CD]"
	xSql = xSql & ",[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[伝票作成時納品日]"
	xSql = xSql & ",[送信内容区分]"
	xSql = xSql & ",[送信方法区分]"
	xSql = xSql & ",[送信先区分]"
	xSql = xSql & ",[送信先企業区分]"
	xSql = xSql & ",[送信先企業CD]"
	xSql = xSql & ",[送信先店舗CD]"
	xSql = xSql & ",[送信先]"
	xSql = xSql & ",[送信元企業区分]"
	xSql = xSql & ",[送信元企業CD]"
	xSql = xSql & ",[送信元店舗CD]"
'	xSql = xSql & ",[処理結果区分]"     '▼※テスト用
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ")"
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	xSql = xSql & ",? AS [サーバー名]"
	xSql = xSql & ",0 AS [スレッドINDEX]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			    'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrTransmitDate, 19)	            '作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)	                'サーバー名, varchar(20)
	xSql = xSql & ",TEMP_伝票データ.[発注元仕入先CD]"
	xSql = xSql & ",TEMP_伝票データ.[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",TEMP_伝票データ.[伝票作成時納品日]"
	xSql = xSql & ",? AS [送信内容区分]"
	Call xParameterList.AddNumeric(xSoushinInfoKubun, 1, 0)	            '送信内容区分, numeric(1, 0)
	If apintSoushinMethodKubun <> 0 Then
	    xSql = xSql & ",? AS [送信方法区分]"
	    Call xParameterList.AddNumeric(apintSoushinMethodKubun, 1, 0)	    '送信方法区分, numeric(1, 0)
	Else
	    Select Case apstrSoushinName
        Case "Nohinsaki"
            xSql = xSql & ",TEMP_伝票データ.[納品先送信方法区分] AS [送信方法区分]"
        Case "Motoshiire"
            xSql = xSql & ",TEMP_伝票データ.[中帳合送信方法区分] AS [送信方法区分]"
        Case "Hacchusaki"
            xSql = xSql & ",TEMP_伝票データ.[発注先送信方法区分] AS [送信方法区分]"
        End Select
	End If
	xSql = xSql & ",? AS [送信先区分]"
	Call xParameterList.AddNumeric(xSoushinsakiKubun, 1, 0)	            '送信先区分, numeric(1, 0)
	xSql = xSql & ",? AS [送信先企業区分]"
	Call xParameterList.AddNumeric(xSoushinsakiKigyoKubun, 1, 0)	    '送信先企業区分, numeric(1, 0)
	Select Case apstrSoushinName
    Case "Nohinsaki"
        xSql = xSql & ",TEMP_伝票データ.[納品先企業CD] AS [送信先企業CD]"
        xSql = xSql & ",TEMP_伝票データ.[納品先店舗CD] AS [送信先店舗CD]"
    Case "Motoshiire"
        xSql = xSql & ",TEMP_伝票データ.[中帳合仕入先CD] AS [送信先企業CD]"
        xSql = xSql & ",TEMP_伝票データ.[中帳合営業所CD] AS [送信先店舗CD]"
    Case "Hacchusaki"
        xSql = xSql & ",TEMP_伝票データ.[発注先仕入先CD] AS [送信先企業CD]"
        xSql = xSql & ",TEMP_伝票データ.[発注先営業所CD] AS [送信先店舗CD]"
    End Select
    If apstrSoushinsaki <> "" Then
	    xSql = xSql & ",? AS [送信先]"
	    Call xParameterList.AddVarchar(apstrSoushinsaki, 100)	        '送信先, varchar(100)
	Else
	    Select Case apstrSoushinName
        Case "Nohinsaki"
            xSql = xSql & ",(CASE WHEN TEMP_伝票データ.[納品先送信方法区分] = " & P_CON_SOUSHIN_METHOD_KUBUN_FAX
            xSql = xSql & "       THEN TEMP_伝票データ.[納品先FAX番号]"
            xSql = xSql & "       WHEN TEMP_伝票データ.[納品先送信方法区分] = " & P_CON_SOUSHIN_METHOD_KUBUN_MAIL
            xSql = xSql & "       THEN TEMP_伝票データ.[納品先メールアドレス]"
            xSql = xSql & "       ELSE ''"
            xSql = xSql & " END) AS [送信先]"
        Case "Motoshiire"
            xSql = xSql & ",(CASE WHEN TEMP_伝票データ.[中帳合送信方法区分] = " & P_CON_SOUSHIN_METHOD_KUBUN_FAX
            xSql = xSql & "       THEN TEMP_伝票データ.[中帳合FAX番号]"
            xSql = xSql & "       WHEN TEMP_伝票データ.[中帳合送信方法区分] = " & P_CON_SOUSHIN_METHOD_KUBUN_MAIL
            xSql = xSql & "       THEN TEMP_伝票データ.[中帳合メールアドレス]"
            xSql = xSql & "       ELSE ''"
            xSql = xSql & " END) AS [送信先]"
        Case "Hacchusaki"
            xSql = xSql & ",(CASE WHEN TEMP_伝票データ.[発注先送信方法区分] = " & P_CON_SOUSHIN_METHOD_KUBUN_FAX
            xSql = xSql & "       THEN TEMP_伝票データ.[発注先FAX番号]"
            xSql = xSql & "       WHEN TEMP_伝票データ.[発注先送信方法区分] = " & P_CON_SOUSHIN_METHOD_KUBUN_MAIL
            xSql = xSql & "       THEN TEMP_伝票データ.[発注先メールアドレス]"
            xSql = xSql & "       ELSE ''"
            xSql = xSql & " END) AS [送信先]"
        End Select
	End If
	xSql = xSql & "," & P_CON_KIGYO_KUBUN_SHIIRESAKI & " AS [送信元企業区分]"
	xSql = xSql & ",? AS [送信元企業CD]"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	xSql = xSql & ",? AS [送信元店舗CD]"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		    'ﾛｸﾞｵﾝ営業所CD, numeric(3, 0)
'	xSql = xSql & ",9 AS [処理結果区分] "    '▼※テスト用 
	xSql = xSql & ",? AS [ﾕｰｻﾞID]"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)	                'ﾕｰｻﾞID, varchar(8)
    '***起動区分によって伝票データの取得元を分岐***
    Select Case apstrProcId
    Case "TNF060"
        '--*発注伝票一覧の場合
        If apintMeisaiType = P_CON_MEISAI_TYPE_SEARCH Then
            '【検索時】
            xSql = xSql & " FROM [WTN_発注伝票一覧] AS TEMP_伝票データ WITH(NOLOCK)"
            xSql = xSql & " WHERE [SESSIONID] = ?"
	        xSql = xSql & " AND [作成日時] = ?"
	        xSql = xSql & " AND [発注元仕入先買掛伝票番号] = ?"
	        xSql = xSql & " AND [伝票作成時納品日] = ?"
	        Call xParameterList.AddVarchar(Session.SessionID, 20)	            'SESSIONID, varchar(20)
	        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	            '作成日時, varchar(19)
	        Call xParameterList.AddVarchar(apstrShiteiDenpyoNo, 18)	            '伝票番号, varchar(18)
	        Call xParameterList.AddVarchar(apstrDenpyoCreateNouhinbi, 10)		'伝票作成時納品日, varchar(10)
	    Else
	        '【受注確定書一括送信時】
	        xSql = xSql & " FROM [WTN_発注伝票一覧] AS TEMP_伝票データ WITH(NOLOCK)"
            xSql = xSql & " WHERE [SESSIONID] = ?"
	        xSql = xSql & " AND [作成日時] = ?"
	        Call xParameterList.AddVarchar(Session.SessionID, 20)	            'SESSIONID, varchar(20)
	        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	            '作成日時, varchar(19)
	        xSql = xSql & " AND [行番号] = (SELECT [行番号] FROM [WTN_発注伝票一覧]"
	        xSql = xSql & "                 WHERE [SESSIONID] = ?"
	        xSql = xSql & "                 AND [作成日時] = ?"
	        xSql = xSql & "                 AND [発注元仕入先買掛伝票番号] = ?"
	        xSql = xSql & "                 AND [伝票作成時納品日] = ?)"
	        Call xParameterList.AddVarchar(Session.SessionID, 20)	            'SESSIONID, varchar(20)
	        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	            '作成日時, varchar(19)
	        Call xParameterList.AddVarchar(apstrShiteiDenpyoNo, 18)	            '伝票番号, varchar(18)
	        Call xParameterList.AddVarchar(apstrDenpyoCreateNouhinbi, 10)		'伝票作成時納品日, varchar(10)
	        
	    End If
	Case "TNF070"
	    '--*発注伝票入力の場合
	    xSql = xSql & " FROM ("
	    xSql = xSql & " SELECT"
	    xSql = xSql & " [N_入出荷予定伝票HF].[発注元仕入先CD]"
	    xSql = xSql & ",[N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	    xSql = xSql & ",[N_入出荷予定伝票HF].[伝票作成時納品日]"
	    Select Case apstrSoushinName
        Case "Hacchusaki"
	        xSql = xSql & ",[N_入出荷予定伝票HF].[発注先仕入先CD]"
	        xSql = xSql & ",[N_入出荷予定伝票HF].[発注先営業所CD]"
	        xSql = xSql & ",発注先発注書送信方法.[送信方法区分]  AS 発注先送信方法区分"
	        xSql = xSql & ",発注先営業所マスタ.[FAX番号] AS 発注先FAX番号"
	        xSql = xSql & ",発注先自社管理情報.[ﾒｰﾙｱﾄﾞﾚｽ] AS 発注先メールアドレス"
	    Case "Nohinsaki"
	        xSql = xSql & ",[N_入出荷予定伝票MF].[納品先企業CD]"
	        xSql = xSql & ",[N_入出荷予定伝票MF].[納品先店舗CD]"
	        xSql = xSql & ",納品先受注確定書送信方法.[送信方法区分] AS 納品先送信方法区分"
	        xSql = xSql & ",納品先店舗マスタ.[FAX番号] AS 納品先FAX番号"
	        xSql = xSql & ",納品先自社管理情報.[ﾒｰﾙｱﾄﾞﾚｽ] AS 納品先メールアドレス"
	    Case "Motoshiire"
	        xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先仕入先CD] AS 中帳合仕入先CD"
	        xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先営業所CD] AS 中帳合営業所CD"
	        xSql = xSql & ",中帳合受注確定書送信方法.[送信方法区分] AS 中帳合送信方法区分"
	        xSql = xSql & ",中帳合営業所マスタ.[FAX番号] AS 中帳合FAX番号"
	        xSql = xSql & ",中帳合自社管理情報.[ﾒｰﾙｱﾄﾞﾚｽ] AS 中帳合メールアドレス"
	    End Select
	    
	    xSql = xSql & " FROM [N_入出荷予定伝票HF] WITH(NOLOCK)"
	    '====Join====
	    If apstrSoushinName <> "Hacchusaki" Then
	        xSql = xSql & " LEFT JOIN [N_入出荷予定伝票MF] WITH(NOLOCK)"
	        xSql = xSql & " ON  [N_入出荷予定伝票MF].[発注元仕入先CD]           = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	        xSql = xSql & " AND [N_入出荷予定伝票MF].[発注元仕入先買掛伝票番号] = [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	        xSql = xSql & " AND [N_入出荷予定伝票MF].[伝票作成時納品日]         = [N_入出荷予定伝票HF].[伝票作成時納品日]"
	    End If
	    Select Case apstrSoushinName
        Case "Hacchusaki"
            '---M_仕入先営業所【発注先営業所マスタ】
	        xSql = xSql & " LEFT JOIN [M_仕入先営業所] AS 発注先営業所マスタ WITH(NOLOCK)"
	        xSql = xSql & " ON  発注先営業所マスタ.[仕入先CD]       = [N_入出荷予定伝票HF].[発注先仕入先CD]"
	        xSql = xSql & " AND 発注先営業所マスタ.[営業所CD]       = [N_入出荷予定伝票HF].[発注先営業所CD]"
	        '---M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所【発注先自社管理情報】
	        xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所] AS 発注先自社管理情報 WITH(NOLOCK)"
	        xSql = xSql & " ON  発注先自社管理情報.[仕入先CD]     = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	        xSql = xSql & " AND 発注先自社管理情報.[取引仕入先CD] = [N_入出荷予定伝票HF].[発注先仕入先CD]"
	        xSql = xSql & " AND 発注先自社管理情報.[取引営業所CD] = [N_入出荷予定伝票HF].[発注先営業所CD]"
	        '---M_仕入先発注_発注書送信方法【発注先発注書送信方法】
	        xSql = xSql & " LEFT JOIN [M_仕入先発注_発注書送信方法] AS 発注先発注書送信方法 WITH(NOLOCK)"
	        xSql = xSql & " ON  発注先発注書送信方法.[発注元仕入先CD]    = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	        xSql = xSql & " AND 発注先発注書送信方法.[発注元営業所CD]    = [N_入出荷予定伝票HF].[発注元営業所CD]"
	        xSql = xSql & " AND 発注先発注書送信方法.[発注先仕入先CD]    = [N_入出荷予定伝票HF].[発注先仕入先CD]"
	        xSql = xSql & " AND 発注先発注書送信方法.[発注先営業所CD]    = [N_入出荷予定伝票HF].[発注先営業所CD]"    
        Case "Nohinsaki"
            '---M_店舗【納品先店舗マスタ】
	        xSql = xSql & " LEFT JOIN [M_店舗] AS 納品先店舗マスタ WITH(NOLOCK)"
	        xSql = xSql & " ON  納品先店舗マスタ.[企業CD]       = [N_入出荷予定伝票MF].[納品先企業CD]"
	        xSql = xSql & " AND 納品先店舗マスタ.[店舗CD]       = [N_入出荷予定伝票MF].[納品先店舗CD]"
	        '---M_自社管理情報_仕入先ﾕｰｻﾞ_取引店舗【納品先自社管理情報】
	        xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗] AS 納品先自社管理情報 WITH(NOLOCK)"
	        xSql = xSql & " ON  納品先自社管理情報.[仕入先CD]   = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	        xSql = xSql & " AND 納品先自社管理情報.[企業CD]     = [N_入出荷予定伝票MF].[納品先企業CD]"
	        xSql = xSql & " AND 納品先自社管理情報.[店舗CD]     = [N_入出荷予定伝票MF].[納品先店舗CD]"
	        '---M_仕入先発注_受注確定書送信方法【納品先受注確定書送信方法】
	        xSql = xSql & " LEFT JOIN [M_仕入先発注_受注確定書送信方法] AS 納品先受注確定書送信方法 WITH(NOLOCK)"
	        xSql = xSql & " ON  納品先受注確定書送信方法.[発注先仕入先CD]    = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	        xSql = xSql & " AND 納品先受注確定書送信方法.[発注先営業所CD]    = [N_入出荷予定伝票HF].[発注元営業所CD]"
	        xSql = xSql & " AND 納品先受注確定書送信方法.[発注元企業区分]    = " & P_CON_KIGYO_KUBUN_KIGYO
	        xSql = xSql & " AND 納品先受注確定書送信方法.[発注元企業CD]    = [N_入出荷予定伝票MF].[納品先企業CD]"
	        xSql = xSql & " AND 納品先受注確定書送信方法.[発注元店舗CD]    = [N_入出荷予定伝票MF].[納品先店舗CD]"    
	    Case "Motoshiire"
	        '---M_仕入先営業所【中帳合営業所マスタ】
	        xSql = xSql & " LEFT JOIN [M_仕入先営業所] AS 中帳合営業所マスタ WITH(NOLOCK)"
	        xSql = xSql & " ON  中帳合営業所マスタ.[仕入先CD]       = [N_入出荷予定伝票MF].[帳合先仕入先CD]"
	        xSql = xSql & " AND 中帳合営業所マスタ.[営業所CD]       = [N_入出荷予定伝票MF].[帳合先営業所CD]"
	        '---M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所【中帳合自社管理情報】
	        xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所] AS 中帳合自社管理情報 WITH(NOLOCK)"
	        xSql = xSql & " ON  中帳合自社管理情報.[仕入先CD]     = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	        xSql = xSql & " AND 中帳合自社管理情報.[取引仕入先CD] = [N_入出荷予定伝票MF].[帳合先仕入先CD]"
	        xSql = xSql & " AND 中帳合自社管理情報.[取引営業所CD] = [N_入出荷予定伝票MF].[帳合先営業所CD]"
	        '---M_仕入先発注_受注確定書送信方法【中帳合受注確定書送信方法】
	        xSql = xSql & " LEFT JOIN [M_仕入先発注_受注確定書送信方法] AS 中帳合受注確定書送信方法 WITH(NOLOCK)"
	        xSql = xSql & " ON  中帳合受注確定書送信方法.[発注先仕入先CD]    = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	        xSql = xSql & " AND 中帳合受注確定書送信方法.[発注先営業所CD]    = [N_入出荷予定伝票HF].[発注元営業所CD]"
	        xSql = xSql & " AND 中帳合受注確定書送信方法.[発注元企業区分]    = " & P_CON_KIGYO_KUBUN_SHIIRESAKI
	        xSql = xSql & " AND 中帳合受注確定書送信方法.[発注元企業CD]    = [N_入出荷予定伝票MF].[帳合先仕入先CD]"
	        xSql = xSql & " AND 中帳合受注確定書送信方法.[発注元店舗CD]    = [N_入出荷予定伝票MF].[帳合先営業所CD]"
	    End Select
	    
	    '====Where====
	    xSql = xSql & " WHERE [N_入出荷予定伝票HF].[発注元仕入先CD] = ?"
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	    xSql = xSql & " AND [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] = ?"
	    Call xParameterList.AddVarchar(apstrShiteiDenpyoNo, 18)	                    '伝票番号, varchar(18)
	    xSql = xSql & " AND [N_入出荷予定伝票HF].[伝票作成時納品日] = ?"
	    Call xParameterList.AddVarchar(apstrDenpyoCreateNouhinbi, 10)		        '伝票作成時納品日, varchar(10)
	    
	    '====GroupBy==== 
	    xSql = xSql & " GROUP BY"
	    xSql = xSql & " [N_入出荷予定伝票HF].[発注元仕入先CD]"
	    xSql = xSql & ",[N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	    xSql = xSql & ",[N_入出荷予定伝票HF].[伝票作成時納品日]"
	    Select Case apstrSoushinName
        Case "Hacchusaki"
	        xSql = xSql & ",[N_入出荷予定伝票HF].[発注先仕入先CD]"
	        xSql = xSql & ",[N_入出荷予定伝票HF].[発注先営業所CD]"
	        xSql = xSql & ",発注先発注書送信方法.[送信方法区分]"
	        xSql = xSql & ",発注先営業所マスタ.[FAX番号]"
	        xSql = xSql & ",発注先自社管理情報.[ﾒｰﾙｱﾄﾞﾚｽ]"
	    Case "Nohinsaki"
	        xSql = xSql & ",[N_入出荷予定伝票MF].[納品先企業CD]"
	        xSql = xSql & ",[N_入出荷予定伝票MF].[納品先店舗CD]"
	        xSql = xSql & ",納品先受注確定書送信方法.[送信方法区分]"
	        xSql = xSql & ",納品先店舗マスタ.[FAX番号]"
	        xSql = xSql & ",納品先自社管理情報.[ﾒｰﾙｱﾄﾞﾚｽ]"
	    Case "Motoshiire"
	        xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先仕入先CD]"
	        xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先営業所CD]"
	        xSql = xSql & ",中帳合受注確定書送信方法.[送信方法区分]"
	        xSql = xSql & ",中帳合営業所マスタ.[FAX番号]"
	        xSql = xSql & ",中帳合自社管理情報.[ﾒｰﾙｱﾄﾞﾚｽ]"
	    End Select
	    xSql = xSql & " ) AS TEMP_伝票データ"
	End Select

	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiTransmit(meisai_ajax_transmit.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertWork_MeisaiTransmit = True
	
End Function

Function afKickBatchExe()
'************************************************************************
'*  関数名      : Function afKickBatchExe
'*  機能概要    : 伝票送信バッチ開始処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.25   No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	Dim objWScript
	Dim xExe
	
	afKickBatchExe = False
	
On Error Resume Next
	
	'--------------------------------------------------
	' バッチ処理EXEを実行
	'   引数１．SessionID
	'   引数２．作成日時
	'   引数３．サーバー名
	'   引数４．スレッドINDEX
	'   引数５．メール送信フラグ（固定：0）
	'   引数６．明細履歴保存フラグ（固定：1）
	'--------------------------------------------------
	xExe = ""
	'★exeをSRC直下から個別フォルダに移動させ、以下の呼び出しパスを修正すること★
	xExe = xExe & SERVER_EXEPATH & "TNP030.exe"
	xExe = xExe & " """ & Session.SessionID & """"
	xExe = xExe & " """ & apstrTransmitDate & """"
	xExe = xExe & " """ & apstrServerName & """"
	xExe = xExe & " """ & 0 & """"
	xExe = xExe & " """ & 0 & """"
	xExe = xExe & " """ & 1 & """"
	Call csOutputLogDebug("afKickBatchExe(meisai_ajax_transmit.asp)", "【Exe】" & xExe, apblnConst_DebugMode)
	
	'EXE実行
	Set objWScript = Server.CreateObject("WScript.Shell")
	objWScript.Run xExe
	Set objWScript = Nothing
	If err <> 0 Then
		apintResultCode = P_CON_BATCH_TRANSMIT_ERROR
		Call csOutputLogTxt(err.number, "afKickBatchExe(meisai_ajax_transmit.asp):バッチ起動に失敗:" & err.Description & "【Exe】" & xExe, "Error", apstrLogName)
		Exit Function
	End If
	
	afKickBatchExe = True
	
End Function

Function afGetTransmitResult()
'************************************************************************
'*  関数名      : Function afGetTransmitResult
'*  機能概要    : バッチ処理結果を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTemp
	
	
	afGetTransmitResult = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [処理結果区分]"
	xSql = xSql & " FROM [WTN_受発注情報送信対象]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [サーバー名] = ?"
	xSql = xSql & " AND [スレッドINDEX] = 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	            'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrTransmitDate, 19)	            '作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)	                'サーバー名, varchar(20)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetTransmitResult(meisai_ajax_transmit.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    apintResultCode = P_CON_BATCH_TRANSMIT_ERROR
	Case SQL_DATA_NONE
	    Call csOutputSqlLogError_Param("afGetTransmitResult(meisai_ajax_transmit.asp):SQL_DATA_NONE", xSql, xParameterList)
		apintResultCode = P_CON_BATCH_TRANSMIT_ERROR
	Case Else
		apintResultCode = cfTryCInt(xTemp,0)
		afGetTransmitResult = True    
	End Select
	
	Set xParameterList = Nothing

End Function

Sub asUpdateWkSearch(ByVal vintMeisaiType)
'************************************************************************
'*  関数名      : Sub asUpdateWkSearch
'*  機能概要    : 送信後情報をワークテーブルに反映
'*  引数        : ByVal vintMeisaiType  :明細表示タイプ(IN)
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
	Dim xSoushinName
	Dim xTempStatus
	
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	Select Case apintResultCode
	Case P_CON_BATCH_TRANSMIT_ERROR
	    xTempStatus = P_CON_SOUSHIN_STATUS_TRANSMIT_ERROR
	Case P_CON_BATCH_TRANSMIT_SUCCESS
	    xTempStatus = P_CON_BATCH_TRANSMIT_SUCCESS
	End Select
	
	Select Case apstrSoushinName
    Case "Nohinsaki"
        xSoushinName = "納品先"
    Case "Motoshiire"
        xSoushinName = "中帳合"
    Case "Hacchusaki"
        xSoushinName = "発注先"
    End Select
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTN_発注伝票一覧] SET"
	xSql = xSql & " [" & xSoushinName & "送信ステータス] = ? "
	Call xParameterList.AddNumeric(xTempStatus, 1, 0)		'処理結果ステータス, numeric(1, 0)
	xSql = xSql & ",[" & xSoushinName & "最終送信日時] = 送信先送信履歴.[更新日付] "
	xSql = xSql & " FROM [WTN_発注伝票一覧] "
	Select Case apstrSoushinName
    Case "Nohinsaki"
        xSql = xSql & " LEFT JOIN [N_入出荷予定伝票HF_受発注情報送信履歴] AS 送信先送信履歴 "
	    xSql = xSql & " ON  送信先送信履歴.[発注元仕入先CD]           = [WTN_発注伝票一覧].[発注元仕入先CD]"
	    xSql = xSql & " AND 送信先送信履歴.[発注元仕入先買掛伝票番号] = [WTN_発注伝票一覧].[発注元仕入先買掛伝票番号]"
	    xSql = xSql & " AND 送信先送信履歴.[伝票作成時納品日]         = [WTN_発注伝票一覧].[伝票作成時納品日]"
	    xSql = xSql & " AND 送信先送信履歴.[送信先企業区分]           = " & P_CON_KIGYO_KUBUN_KIGYO
	    xSql = xSql & " AND 送信先送信履歴.[送信先企業CD]             = [WTN_発注伝票一覧].[納品先企業CD]"
	    xSql = xSql & " AND 送信先送信履歴.[送信先店舗CD]             = [WTN_発注伝票一覧].[納品先店舗CD]"
	    'xSql = xSql & " AND 送信先送信履歴.[送信内容区分]             = " & cfIIf(vintMeisaiType = P_CON_MEISAI_TYPE_SEARCH, P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI, P_CON_SOUSHIN_INFO_KUBUN_ALLTRANSMIT_JUCHUKAKUTEI)
	    xSql = xSql & " AND 送信先送信履歴.[送信内容区分]             = " & P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI
	    xSql = xSql & " AND 送信先送信履歴.[送信先区分]               = " & P_CON_SOUSHINSAKI_KUBUN_NOUHINSAKI
	    xSql = xSql & " AND 送信先送信履歴.[直近履歴フラグ]           = 1 "
    Case "Motoshiire"
	    xSql = xSql & " LEFT JOIN [N_入出荷予定伝票HF_受発注情報送信履歴] AS 送信先送信履歴 "
	    xSql = xSql & " ON  送信先送信履歴.[発注元仕入先CD]           = [WTN_発注伝票一覧].[発注元仕入先CD]"
	    xSql = xSql & " AND 送信先送信履歴.[発注元仕入先買掛伝票番号] = [WTN_発注伝票一覧].[発注元仕入先買掛伝票番号]"
	    xSql = xSql & " AND 送信先送信履歴.[伝票作成時納品日]         = [WTN_発注伝票一覧].[伝票作成時納品日]"
	    xSql = xSql & " AND 送信先送信履歴.[送信先企業区分]           = " & P_CON_KIGYO_KUBUN_SHIIRESAKI
	    xSql = xSql & " AND 送信先送信履歴.[送信先企業CD]             = [WTN_発注伝票一覧].[中帳合仕入先CD]"
	    xSql = xSql & " AND 送信先送信履歴.[送信先店舗CD]             = [WTN_発注伝票一覧].[中帳合営業所CD]"
	    xSql = xSql & " AND 送信先送信履歴.[送信内容区分]             = " & P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI
	    xSql = xSql & " AND 送信先送信履歴.[送信先区分]               = " & P_CON_SOUSHINSAKI_KUBUN_NAKACHOAI
	    xSql = xSql & " AND 送信先送信履歴.[直近履歴フラグ]           = 1 "
        
    Case "Hacchusaki"
        xSql = xSql & " LEFT JOIN [N_入出荷予定伝票HF_受発注情報送信履歴] AS 送信先送信履歴 "
	    xSql = xSql & " ON  送信先送信履歴.[発注元仕入先CD]           = [WTN_発注伝票一覧].[発注元仕入先CD]"
	    xSql = xSql & " AND 送信先送信履歴.[発注元仕入先買掛伝票番号] = [WTN_発注伝票一覧].[発注元仕入先買掛伝票番号]"
	    xSql = xSql & " AND 送信先送信履歴.[伝票作成時納品日]         = [WTN_発注伝票一覧].[伝票作成時納品日]"
	    xSql = xSql & " AND 送信先送信履歴.[送信先企業区分]           = " & P_CON_KIGYO_KUBUN_SHIIRESAKI
	    xSql = xSql & " AND 送信先送信履歴.[送信先企業CD]             = [WTN_発注伝票一覧].[発注先仕入先CD]"
	    xSql = xSql & " AND 送信先送信履歴.[送信先店舗CD]             = [WTN_発注伝票一覧].[発注先営業所CD]"
	    xSql = xSql & " AND 送信先送信履歴.[送信内容区分]             = " & P_CON_SOUSHIN_INFO_KUBUN_HACCHU
	    xSql = xSql & " AND 送信先送信履歴.[送信先区分]               = " & P_CON_SOUSHINSAKI_KUBUN_HACCHUSAKI_SHIIRESAKI
	    xSql = xSql & " AND 送信先送信履歴.[直近履歴フラグ]           = 1 "
    End Select	
	
	xSql = xSql & " WHERE [WTN_発注伝票一覧].[SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		        'SESSIONID, varchar(20)
	xSql = xSql & " AND [WTN_発注伝票一覧].[作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		        '作成日時, varchar(19)
	If vintMeisaiType = P_CON_MEISAI_TYPE_SEARCH Then
	    xSql = xSql & " AND [WTN_発注伝票一覧].[発注元仕入先買掛伝票番号] = ?"
	    Call xParameterList.AddVarchar(apstrShiteiDenpyoNo, 18)		        '伝票番号, varchar(18)
	    xSql = xSql & " AND [WTN_発注伝票一覧].[伝票作成時納品日] = ?"
	    Call xParameterList.AddVarchar(apstrDenpyoCreateNouhinbi, 10)		'伝票作成時納品日, varchar(10)
	Else
	    xSql = xSql & " AND [WTN_発注伝票一覧].[行番号] = (SELECT [行番号] FROM [WTN_発注伝票一覧]"
	    xSql = xSql & "                                    WHERE [SESSIONID] = ?"
	    xSql = xSql & "                                    AND [作成日時] = ?"
	    xSql = xSql & "                                    AND [発注元仕入先買掛伝票番号] = ?"
	    xSql = xSql & "                                    AND [伝票作成時納品日] = ?)"
	    Call xParameterList.AddVarchar(Session.SessionID, 20)	            'SESSIONID, varchar(20)
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	            '作成日時, varchar(19)
	    Call xParameterList.AddVarchar(apstrShiteiDenpyoNo, 18)	            '伝票番号, varchar(18)
	    Call xParameterList.AddVarchar(apstrDenpyoCreateNouhinbi, 10)		'伝票作成時納品日, varchar(10)
	End If
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "asUpdateWkSearch(meisai_ajax_transmit.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = P_CON_ERROR_CODE_ERROR_ELSE
	End If
	
	Set xParameterList = Nothing
	
	
End Sub

Sub asUpdateWk_JuchuKakuteiAllTransmit()
'************************************************************************
'*  関数名      : Sub asUpdateWk_JuchuKakuteiAllTransmit
'*  機能概要    : 送信後情報をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
	Dim xSoushinName
	Dim xTempStatus
	
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	Select Case apintResultCode
	Case P_CON_BATCH_TRANSMIT_ERROR
	    xTempStatus = P_CON_SOUSHIN_STATUS_TRANSMIT_ERROR
	Case P_CON_BATCH_TRANSMIT_SUCCESS
	    xTempStatus = P_CON_BATCH_TRANSMIT_SUCCESS
	End Select
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTN_発注伝票一覧_受注一括送信] SET"
	xSql = xSql & " [送信ステータス] = ? "
	Call xParameterList.AddNumeric(xTempStatus, 1, 0)		'処理結果ステータス, numeric(1, 0)
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	            'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	            '作成日時, varchar(19)
	xSql = xSql & " AND [行番号] = (SELECT [行番号] FROM [WTN_発注伝票一覧]"
	xSql = xSql & "                 WHERE [SESSIONID] = ?"
	xSql = xSql & "                 AND [作成日時] = ?"
	xSql = xSql & "                 AND [発注元仕入先買掛伝票番号] = ?"
	xSql = xSql & "                 AND [伝票作成時納品日] = ?)"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	            'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	            '作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrShiteiDenpyoNo, 18)	            '伝票番号, varchar(18)
	Call xParameterList.AddVarchar(apstrDenpyoCreateNouhinbi, 10)		'伝票作成時納品日, varchar(10)
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "asUpdateWk_JuchuKakuteiAllTransmit(meisai_ajax_transmit.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = P_CON_ERROR_CODE_ERROR_ELSE
	End If
	
	Set xParameterList = Nothing
		
	
End Sub

Sub asCreateHtml_MeisaiTransmit()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiTransmit()
'*  機能概要    : 送信処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	
    Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	If apintResultCode = P_CON_ERROR_CODE_ERROR_ELSE Then
	    '送信ステータス更新失敗時のみメッセージを表示
	    Call asCreateHtml_ResultMessage_Layer(MSG_ERR001)
	End If
%>
<input type="hidden" id="hidTransmitDate"           value="<% = apstrTransmitDate %>" />
<input type="hidden" id="hidMeisaiTransmitResult"   value="<% = apintResultCode %>" />
<input type="hidden" id="hidTransmitServerName"     value="<% = apstrServerName %>" />
<input type="hidden" id="hidTransmitDenpyoNumber"   value="<% = apstrShiteiDenpyoNo %>" />
<input type="hidden" id="hidTransmitCreateNouhinbi" value="<% = apstrDenpyoCreateNouhinbi %>" />
<input type="hidden" id="hidTransmitSoushinName"  value="<% = apstrSoushinName %>" />
<%	
End Sub
%>
