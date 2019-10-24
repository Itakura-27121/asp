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
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'*              : Rev15.3.18　検索条件に発注元伝票番号、企業食材コードを追加 by 藤本
'************************************************************************
		
	'■変数宣言	
	Dim apstrSourceId				'イベント起動元ID
	Dim apintDefault_ErrCd			'エラーコード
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
	apintMeisaiType             = apRequestDataMap.GetInt("hidMeisaiType", P_CON_MEISAI_TYPE_SEARCH)
	aplngHacchumotoShiiresakiCd = apRequestDataMap.GetLng("lngHacchuMotoShiiresaki", 0)
	aplngKigyoCd				= apRequestDataMap.GetLng("lngShiiresakiHacchuKigyo", 0)
	aplngTenpoCd                = apRequestDataMap.GetLng("lngShiiresakiHacchuTenpo", 0)
    apdateShiteiDateFrom	    = apRequestDataMap.GetStr("dateShiteiDateFrom")
    apdateShiteiDateTo          = apRequestDataMap.GetStr("dateShiteiDateTo")
    apintDateRangeKubun         = apRequestDataMap.GetInt("intDateRangeKubun", P_CON_DATE_RANGE_KUBUN_A_DAY)
    apintShiteiDateKubun        = apRequestDataMap.GetInt("intShiteiDateKubun", P_CON_SHITEI_DATE_HACCHU)
    apintDenpyoNumberKubun      = apRequestDataMap.GetInt("intDenpyoNumberKubun", P_CON_DENPYO_NUMBER_KUBUN_JISHA)
    apstrShiiresakiCodeFrom	    = apRequestDataMap.GetStr("strShiiresakiCodeFrom")
    apstrShiiresakiCodeTo	    = apRequestDataMap.GetStr("strShiiresakiCodeTo")
    apstrShiiresakiCode		    = apRequestDataMap.GetStr("strShiiresakiCode")
    apintShiiresakiCodeMethod   = apRequestDataMap.GetInt("intShiiresakiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrShiiresakiName         = apRequestDataMap.GetStr("strShiiresakiName")
	apstrDenpyoNumberFrom		= apRequestDataMap.GetStr("strDenpyoNumberFrom")
	apstrDenpyoNumberTo		    = apRequestDataMap.GetStr("strDenpyoNumberTo")
	apstrDenpyoNumber			= apRequestDataMap.GetStr("strDenpyoNumber")
	apintDenpyoNumberMethod	    = apRequestDataMap.GetInt("intDenpyoNumberShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apintJuchuSoushinKubun      = apRequestDataMap.GetInt("intJuchuSoushinKubun", P_CON_SOUSHIN_KUBUN_ALL)
    apintHacchuSoushinKubun     = apRequestDataMap.GetInt("intHacchuSoushinKubun", P_CON_SOUSHIN_KUBUN_ALL)
    apintShokuzaiCodeKubun      = apRequestDataMap.GetInt("intShokuzaiCodeShiteiKubun", P_CON_SHOKUZAI_CODE_JISHA)
	apstrShokuzaiCodeFrom       = apRequestDataMap.GetStr("strShokuzaiCodeFrom")
	apstrShokuzaiCodeTo         = apRequestDataMap.GetStr("strShokuzaiCodeTo")
	apstrShokuzaiCode           = apRequestDataMap.GetStr("strShokuzaiCode")
	apintShokuzaiCodeMethod     = apRequestDataMap.GetInt("intShokuzaiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
	apintDisplayCount			= apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	apintDisplayOrder           = apRequestDataMap.GetInt("intDisplayOrder", apRequestDataMap.GetInt("hidDispOrder", P_CON_DISPLAY_ORDER_DENPYONUMBER))
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apintCurrentPage			= apRequestDataMap.GetInt("intCurrentPage", 1)
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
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
	Call asMain_MeisaiSearch()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	If apintDefault_ErrCd = 0 Then
		Call asCreateHtml_MeisaiSearch(P_CON_CREATE_MEISAI_CALL_KUBUN_AJAX, apintMeisaiType)
	Else
		Call asCreateHtml_MeisaiSearch_Error()
	End If
	Set apRequestDataMap = Nothing
	
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
	
	
	If apstrSourceId = "" Then
		'--------------------------------------------------------
		' ワークテーブル内のデータ事前削除
		'--------------------------------------------------------
		If apintMeisaiType = P_CON_MEISAI_TYPE_ALLTRANSMIT Then
		'--『受注確定書一括送信』の場合
		    If Not afDeleteWork_Meisai(P_CON_WK_TABLE_JUCHUKAKUTEI_ALLTRANSMIT) Then
			    Exit Sub
		    End If
		End If
		
		If Not afDeleteWork_Meisai(P_CON_WK_TABLE_DENPYO_ICHIRAN) Then
			Exit Sub
		End If
		
		'--------------------------------------------------------
		' 検索結果を全てワークテーブルに登録
		'--------------------------------------------------------
		If apintMeisaiType = P_CON_MEISAI_TYPE_ALLTRANSMIT Then
		'--『受注確定書一括送信』の場合
		    '[WTN_発注伝票一覧_受注一括送信]の登録
		    If Not afInsertWork_MeisaiJuchuAllTransmit() Then
			    Exit Sub
		    End If
		    '[WTN_発注伝票一覧]の登録
		    If Not afInsertWork_MeisaiSearch() Then
			    Exit Sub
		    End If
		    '[WTN_発注伝票一覧_受注一括送信]の送信ステータスのセット
		    If Not afSetWork_JuchuKakuteiAllTransmitSoushinStatus() Then
			    Exit Sub
		    End If
		Else
		    If Not afInsertWork_MeisaiSearch() Then
			    Exit Sub
		    End If
		
		End If
		
    ElseIf apstrSourceId = "btnReTransmission" Then
    '【再送信ボタン押下時】
        '--------------------------------------------------------
		' ワークテーブルの送信ステータスを更新
		'--------------------------------------------------------
		If apintMeisaiType = P_CON_MEISAI_TYPE_SEARCH Then
		'--『検索』の場合
		    If Not afUpdateWork_SoushinStatus() Then
		        Exit Sub
		    End If
		Else
		'--『受注確定一括送信』の場合
		    If Not afUpdateWork_JuchuAllTransmit_SoushinStatus() Then
		        Exit Sub
		    End If
		End If
	End If
	

	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If apintMeisaiType = P_CON_MEISAI_TYPE_SEARCH Then
	'--『検索』の場合
	    If Not afGetWorkDataList() Then
		    Exit Sub
	    End If
	Else
	'--『受注確定一括送信』の場合
	    If Not afGetWorkDataList_JuchuAllTransmit() Then
		    Exit Sub
	    End If
	End If
	If apstrSourceId = "" And aplngDataCount = 0 Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_MEISAI_DATA_NONE
	End If
	
End Sub

Function afDeleteWork_Meisai(ByVal vTable)
'************************************************************************
'*  関数名      : Function afDeleteWork_Meisai
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : ByVal vTable : 削除対象のワークテーブル
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteWork_Meisai = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [" & vTable & "] "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteWork_Meisai = True
	
End Function

Function afInsertWork_MeisaiJuchuAllTransmit()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiJuchuAllTransmit
'*  機能概要    : 検索結果をワークテーブルに登録([WTN_発注伝票一覧_受注一括送信])
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	
	afInsertWork_MeisaiJuchuAllTransmit = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WTN_発注伝票一覧_受注一括送信] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[納品先企業CD]"
	xSql = xSql & ",[納品先店舗CD]"
	xSql = xSql & ",[中帳合仕入先CD]"
	xSql = xSql & ",[中帳合営業所CD]"
	xSql = xSql & ",[発注日]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",[発注元受信伝票番号]"
	xSql = xSql & ",[送信ステータス]"
	xSql = xSql & ",[行番号]"
	xSql = xSql & ")"
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & ",TMP_入出荷予定伝票MF.[納品先企業CD]"
	xSql = xSql & ",TMP_入出荷予定伝票MF.[納品先店舗CD]"
	xSql = xSql & ",TMP_入出荷予定伝票MF.[帳合先仕入先CD]"
	xSql = xSql & ",TMP_入出荷予定伝票MF.[帳合先営業所CD]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[発注日]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[納品日]"
	xSql = xSql & ",IsNull(TMP_入出荷予定伝票MF.[発注元受信伝票番号],'') AS [発注元受信伝票番号]"
	xSql = xSql & "," & P_CON_SOUSHIN_STATUS_CAN_TRANSMIT & " AS 送信ステータス"  '最初は全て「送信可」で登録
	xSql = xSql & ",ROW_NUMBER() OVER "
	xSql = xSql & "(ORDER BY"
	xSql = xSql & " TMP_入出荷予定伝票MF.[納品先企業CD]"
	xSql = xSql & ",TMP_入出荷予定伝票MF.[納品先店舗CD]"
	xSql = xSql & ",TMP_入出荷予定伝票MF.[帳合先仕入先CD]"
	xSql = xSql & ",TMP_入出荷予定伝票MF.[帳合先営業所CD]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[発注日]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[納品日]"
	xSql = xSql & ",TMP_入出荷予定伝票MF.[発注元受信伝票番号]"
	xSql = xSql & ") AS [行番号]"
	
	'===From===
	xSql = xSql & " FROM [N_入出荷予定伝票HF] WITH(NOLOCK)"
	'====Join====
	'---N_入出荷予定伝票MF
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & " SELECT "
	xSql = xSql & " [N_入出荷予定伝票MF].[発注元仕入先CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[伝票作成時納品日]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[発注元受信伝票番号]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[納品先企業CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[納品先店舗CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先仕入先CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先営業所CD]"
	xSql = xSql & " FROM [N_入出荷予定伝票MF] WITH(NOLOCK)"
	xSql = xSql & " GROUP BY"
	xSql = xSql & " [N_入出荷予定伝票MF].[発注元仕入先CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[伝票作成時納品日]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[発注元受信伝票番号]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[納品先企業CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[納品先店舗CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先仕入先CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先営業所CD]"
	xSql = xSql & " ) AS TMP_入出荷予定伝票MF"
	xSql = xSql & " ON  TMP_入出荷予定伝票MF.[発注元仕入先CD]           = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	xSql = xSql & " AND TMP_入出荷予定伝票MF.[発注元仕入先買掛伝票番号] = [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND TMP_入出荷予定伝票MF.[伝票作成時納品日]         = [N_入出荷予定伝票HF].[伝票作成時納品日]"
	
    If apintJuchuSoushinKubun = P_CON_SOUSHIN_KUBUN_UNSENT_ONLY Then
    '--*受注確定書送信が「未送信のみ」の場合
	    '---M_仕入先発注_受注確定書送信方法【納品先受注確定書送信方法】
	    xSql = xSql & " LEFT JOIN [M_仕入先発注_受注確定書送信方法] AS 納品先受注確定書送信方法 WITH(NOLOCK)"
	    xSql = xSql & " ON  納品先受注確定書送信方法.[発注先仕入先CD]    = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	    xSql = xSql & " AND 納品先受注確定書送信方法.[発注先営業所CD]    = [N_入出荷予定伝票HF].[発注元営業所CD]"
	    xSql = xSql & " AND 納品先受注確定書送信方法.[発注元企業区分]    = " & P_CON_KIGYO_KUBUN_KIGYO
	    xSql = xSql & " AND 納品先受注確定書送信方法.[発注元企業CD]    = TMP_入出荷予定伝票MF.[納品先企業CD]"
	    xSql = xSql & " AND 納品先受注確定書送信方法.[発注元店舗CD]    = TMP_入出荷予定伝票MF.[納品先店舗CD]"
	    
	    '---N_入出荷予定伝票HF_受発注情報送信履歴【納品先受注確定書送信履歴】
	    xSql = xSql & " LEFT JOIN [N_入出荷予定伝票HF_受発注情報送信履歴] AS 納品先受注確定書送信履歴 WITH(NOLOCK)"
	    xSql = xSql & " ON  納品先受注確定書送信履歴.[発注元仕入先CD]           = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	    xSql = xSql & " AND 納品先受注確定書送信履歴.[発注元仕入先買掛伝票番号] = [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	    xSql = xSql & " AND 納品先受注確定書送信履歴.[伝票作成時納品日]         = [N_入出荷予定伝票HF].[伝票作成時納品日]"
	    xSql = xSql & " AND 納品先受注確定書送信履歴.[送信先企業区分]           = " & P_CON_KIGYO_KUBUN_KIGYO
	    xSql = xSql & " AND 納品先受注確定書送信履歴.[送信先企業CD]             = TMP_入出荷予定伝票MF.[納品先企業CD]"
	    xSql = xSql & " AND 納品先受注確定書送信履歴.[送信先店舗CD]             = TMP_入出荷予定伝票MF.[納品先店舗CD]"
	    xSql = xSql & " AND 納品先受注確定書送信履歴.[送信内容区分]             = " & P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI
	    xSql = xSql & " AND 納品先受注確定書送信履歴.[送信先区分]               = " & P_CON_SOUSHINSAKI_KUBUN_NOUHINSAKI
	    xSql = xSql & " AND 納品先受注確定書送信履歴.[直近履歴フラグ]           = 1 "
	    
	    '---M_仕入先発注_受注確定書送信方法【中帳合受注確定書送信方法】
	    xSql = xSql & " LEFT JOIN [M_仕入先発注_受注確定書送信方法] AS 中帳合受注確定書送信方法 WITH(NOLOCK)"
	    xSql = xSql & " ON  中帳合受注確定書送信方法.[発注先仕入先CD]    = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	    xSql = xSql & " AND 中帳合受注確定書送信方法.[発注先営業所CD]    = [N_入出荷予定伝票HF].[発注元営業所CD]"
	    xSql = xSql & " AND 中帳合受注確定書送信方法.[発注元企業区分]    = " & P_CON_KIGYO_KUBUN_SHIIRESAKI
	    xSql = xSql & " AND 中帳合受注確定書送信方法.[発注元企業CD]    = TMP_入出荷予定伝票MF.[帳合先仕入先CD]"
	    xSql = xSql & " AND 中帳合受注確定書送信方法.[発注元店舗CD]    = TMP_入出荷予定伝票MF.[帳合先営業所CD]"
    	
	    '---N_入出荷予定伝票HF_受発注情報送信履歴【中帳合受注確定書送信履歴】
	    xSql = xSql & " LEFT JOIN [N_入出荷予定伝票HF_受発注情報送信履歴] AS 中帳合受注確定書送信履歴 WITH(NOLOCK)"
	    xSql = xSql & " ON  中帳合受注確定書送信履歴.[発注元仕入先CD]           = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	    xSql = xSql & " AND 中帳合受注確定書送信履歴.[発注元仕入先買掛伝票番号] = [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	    xSql = xSql & " AND 中帳合受注確定書送信履歴.[伝票作成時納品日]         = [N_入出荷予定伝票HF].[伝票作成時納品日]"
	    xSql = xSql & " AND 中帳合受注確定書送信履歴.[送信先企業区分]           = " & P_CON_KIGYO_KUBUN_SHIIRESAKI
	    xSql = xSql & " AND 中帳合受注確定書送信履歴.[送信先企業CD]             = TMP_入出荷予定伝票MF.[帳合先仕入先CD]"
	    xSql = xSql & " AND 中帳合受注確定書送信履歴.[送信先店舗CD]             = TMP_入出荷予定伝票MF.[帳合先営業所CD]"
	    xSql = xSql & " AND 中帳合受注確定書送信履歴.[送信内容区分]             = " & P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI
	    xSql = xSql & " AND 中帳合受注確定書送信履歴.[送信先区分]               = " & P_CON_SOUSHINSAKI_KUBUN_NAKACHOAI
	    xSql = xSql & " AND 中帳合受注確定書送信履歴.[直近履歴フラグ]           = 1 "
	End If
	
	'====Where====
	xSql = xSql & afCreate_WhereSQL(apintMeisaiType, xParameterList)
	
	'===GroupBy===
	xSql = xSql & " GROUP BY"
	xSql = xSql & " TMP_入出荷予定伝票MF.[納品先企業CD]"
	xSql = xSql & ",TMP_入出荷予定伝票MF.[納品先店舗CD]"
	xSql = xSql & ",TMP_入出荷予定伝票MF.[帳合先仕入先CD]"
	xSql = xSql & ",TMP_入出荷予定伝票MF.[帳合先営業所CD]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[発注日]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[納品日]"
	xSql = xSql & ",TMP_入出荷予定伝票MF.[発注元受信伝票番号]"
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiJuchuAllTransmit(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertWork_MeisaiJuchuAllTransmit = True
	
End Function

Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録([WTN_発注伝票一覧])
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	
	afInsertWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WTN_発注伝票一覧] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[発注元仕入先CD]"
	xSql = xSql & ",[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[伝票作成時納品日]"
	xSql = xSql & ",[発注元受信伝票番号]"
	xSql = xSql & ",[伝票最終更新日時]"
	xSql = xSql & ",[発注日]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",[伝票区分]"
	xSql = xSql & ",[明細行数]"
	'--*発注先情報*--
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[発注先営業所CD]"
	xSql = xSql & ",[発注先表示名称]"
	xSql = xSql & ",[発注先送信方法区分]"
	xSql = xSql & ",[発注先FAX番号]"
	xSql = xSql & ",[発注先メールアドレス]"
	xSql = xSql & ",[発注先最終送信日時]"
	xSql = xSql & ",[発注先送信ステータス]"
	'--*納品先情報*--
	xSql = xSql & ",[納品先企業CD]"
	xSql = xSql & ",[納品先店舗CD]"
	xSql = xSql & ",[納品先表示名称]"
	xSql = xSql & ",[納品先送信方法区分]"
	xSql = xSql & ",[納品先FAX番号]"
	xSql = xSql & ",[納品先メールアドレス]"
	xSql = xSql & ",[納品先最終送信日時]"
	xSql = xSql & ",[納品先送信ステータス]"
	'--*中帳合（発注元仕入先）情報*--
	xSql = xSql & ",[中帳合仕入先CD]"
	xSql = xSql & ",[中帳合営業所CD]"
	xSql = xSql & ",[中帳合表示名称]"
	xSql = xSql & ",[中帳合送信方法区分]"
	xSql = xSql & ",[中帳合FAX番号]"
	xSql = xSql & ",[中帳合メールアドレス]"
	xSql = xSql & ",[中帳合最終送信日時]"
	xSql = xSql & ",[中帳合送信ステータス]"
	
	xSql = xSql & ",[行番号]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & ",[N_入出荷予定伝票HF].[発注元仕入先CD]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[伝票作成時納品日]"
	xSql = xSql & ",IsNull(TMP_入出荷予定伝票MF.[発注元受信伝票番号],'') AS [発注元受信伝票番号]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[更新日付] AS 伝票最終更新日時"
	xSql = xSql & ",[N_入出荷予定伝票HF].[発注日]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[納品日]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[伝票区分]"
	xSql = xSql & ",TMP_入出荷予定伝票MF.[明細行数]"
	'--*発注先情報*--
	xSql = xSql & ",[N_入出荷予定伝票HF].[発注先仕入先CD]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[発注先営業所CD]"
	xSql = xSql & ",CASE WHEN IsNull(発注先自社管理情報.[宛先表示名称],'') = ''"
	xSql = xSql & " THEN 発注先仕入先マスタ.[仕入先名称] + ' ' + 発注先営業所マスタ.[営業所名称] "
	xSql = xSql & " ELSE 発注先自社管理情報.[宛先表示名称] END AS 発注先表示名称"
	xSql = xSql & ",発注先発注書送信方法.[送信方法区分]"
	xSql = xSql & ",発注先営業所マスタ.[FAX番号]"
	xSql = xSql & ",発注先自社管理情報.[ﾒｰﾙｱﾄﾞﾚｽ]"
	xSql = xSql & ",発注先発注書送信履歴.[更新日付]"
	xSql = xSql & ",(CASE WHEN 発注先発注書送信方法.[送信方法区分] IS NULL"
	xSql = xSql & " THEN " & P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT
	xSql = xSql & " WHEN 発注先発注書送信方法.[送信方法区分] = " & P_CON_SOUSHIN_METHOD_KUBUN_CSVDL
	xSql = xSql & " THEN " & P_CON_SOUSHIN_STATUS_MANUAL_TRANSMIT
	xSql = xSql & " WHEN [N_入出荷予定伝票HF].[更新日付] <= 発注先発注書送信履歴.[更新日付] "
	xSql = xSql & " THEN " & P_CON_SOUSHIN_STATUS_ALREADY_TRANSMITTED
	xSql = xSql & " ELSE " & P_CON_SOUSHIN_STATUS_CAN_TRANSMIT
	xSql = xSql & " END) AS [発注先送信ステータス]"
	'--*納品先情報*--
	xSql = xSql & ",TMP_入出荷予定伝票MF.[納品先企業CD]"
	xSql = xSql & ",TMP_入出荷予定伝票MF.[納品先店舗CD]"
	xSql = xSql & ",CASE WHEN IsNull(納品先自社管理情報.[宛先表示名称],'') = ''"
	xSql = xSql & " THEN 納品先企業マスタ.[企業名称] + ' ' + 納品先店舗マスタ.[店舗名称] "
	xSql = xSql & " ELSE 納品先自社管理情報.[宛先表示名称] END AS 納品先表示名称"
	xSql = xSql & ",納品先受注確定書送信方法.[送信方法区分]"
	xSql = xSql & ",納品先店舗マスタ.[FAX番号]"
	xSql = xSql & ",納品先自社管理情報.[ﾒｰﾙｱﾄﾞﾚｽ]"
	xSql = xSql & ",納品先受注確定書送信履歴.[更新日付]"
	xSql = xSql & ",(CASE WHEN IsNull(納品先受注確定書送信方法.[送信方法区分]," & P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED & ") = " & P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED
	xSql = xSql & " THEN " & P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT
	xSql = xSql & " WHEN [N_入出荷予定伝票HF].[更新日付] <= 納品先受注確定書送信履歴.[更新日付] "
	xSql = xSql & " THEN " & P_CON_SOUSHIN_STATUS_ALREADY_TRANSMITTED
	xSql = xSql & " ELSE " & P_CON_SOUSHIN_STATUS_CAN_TRANSMIT
	xSql = xSql & " END) AS [納品先送信ステータス]"
	
	'--*中帳合情報*--
	xSql = xSql & ",TMP_入出荷予定伝票MF.[帳合先仕入先CD]"
	xSql = xSql & ",TMP_入出荷予定伝票MF.[帳合先営業所CD]"
	xSql = xSql & ",CASE WHEN IsNull(中帳合自社管理情報.[宛先表示名称],'') = ''"
	xSql = xSql & " THEN 中帳合仕入先マスタ.[仕入先名称] + ' ' + 中帳合営業所マスタ.[営業所名称] "
	xSql = xSql & " ELSE 中帳合自社管理情報.[宛先表示名称] END AS 中帳合表示名称"
	xSql = xSql & ",中帳合受注確定書送信方法.[送信方法区分]"
	xSql = xSql & ",中帳合営業所マスタ.[FAX番号]"
	xSql = xSql & ",中帳合自社管理情報.[ﾒｰﾙｱﾄﾞﾚｽ]"
	xSql = xSql & ",中帳合受注確定書送信履歴.[更新日付]"
	xSql = xSql & ",(CASE WHEN IsNull(中帳合受注確定書送信方法.[送信方法区分]," & P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED & ") = " & P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED
	xSql = xSql & " THEN " & P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT
	xSql = xSql & " WHEN [N_入出荷予定伝票HF].[更新日付] <= 中帳合受注確定書送信履歴.[更新日付] "
	xSql = xSql & " THEN " & P_CON_SOUSHIN_STATUS_ALREADY_TRANSMITTED
	xSql = xSql & " ELSE " & P_CON_SOUSHIN_STATUS_CAN_TRANSMIT
	xSql = xSql & " END) AS [中帳合送信ステータス]" 
	
	If apintMeisaiType = P_CON_MEISAI_TYPE_SEARCH Then
	'【検索押下時】
	    xSql = xSql & ",ROW_NUMBER() OVER "
	    xSql = xSql & "(ORDER BY"
	    Select Case apintDisplayOrder
	    Case P_CON_DISPLAY_ORDER_DENPYONUMBER
	        '--*伝票番号の場合
	        xSql = xSql & " [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	    Case P_CON_DISPLAY_ORDER_HACCHUSAKI
	        '--*発注先の場合
	        xSql = xSql & " [N_入出荷予定伝票HF].[発注先仕入先CD]"
	        xSql = xSql & ",[N_入出荷予定伝票HF].[発注先営業所CD]"
	        xSql = xSql & ",[N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	    Case P_CON_DISPLAY_ORDER_NOUHINSAKI
	        '--*納品先の場合
	        xSql = xSql & " TMP_入出荷予定伝票MF.[納品先企業CD]"
	        xSql = xSql & ",TMP_入出荷予定伝票MF.[納品先店舗CD]"
	        xSql = xSql & ",[N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	    End Select
	    xSql = xSql & ") AS [行番号]"
	Else
	'【受注確定書一括送信押下時】
	    xSql = xSql & ",[WTN_発注伝票一覧_受注一括送信].[行番号]"
	End If
	
	
	xSql = xSql & " FROM [N_入出荷予定伝票HF] WITH(NOLOCK)"
	'====Join====
	'---N_入出荷予定伝票MF
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & " SELECT "
	xSql = xSql & " [N_入出荷予定伝票MF].[発注元仕入先CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[伝票作成時納品日]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[発注元受信伝票番号]"
	xSql = xSql & ", COUNT(*) AS 明細行数"
	xSql = xSql & ",[N_入出荷予定伝票MF].[納品先企業CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[納品先店舗CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先仕入先CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先営業所CD]"
	xSql = xSql & " FROM [N_入出荷予定伝票MF] WITH(NOLOCK)"
	xSql = xSql & " GROUP BY"
	xSql = xSql & " [N_入出荷予定伝票MF].[発注元仕入先CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[伝票作成時納品日]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[発注元受信伝票番号]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[納品先企業CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[納品先店舗CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先仕入先CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先営業所CD]"
	xSql = xSql & " ) AS TMP_入出荷予定伝票MF"
	xSql = xSql & " ON  TMP_入出荷予定伝票MF.[発注元仕入先CD]           = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	xSql = xSql & " AND TMP_入出荷予定伝票MF.[発注元仕入先買掛伝票番号] = [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND TMP_入出荷予定伝票MF.[伝票作成時納品日]         = [N_入出荷予定伝票HF].[伝票作成時納品日]"
	
	If apintMeisaiType = P_CON_MEISAI_TYPE_ALLTRANSMIT Then
	    xSql = xSql & " INNER JOIN [WTN_発注伝票一覧_受注一括送信] WITH(NOLOCK)"
	    xSql = xSql & " ON [WTN_発注伝票一覧_受注一括送信].[SESSIONID] = ?"
	    xSql = xSql & " AND [WTN_発注伝票一覧_受注一括送信].[作成日時] = ?"
	    Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	    xSql = xSql & " AND [WTN_発注伝票一覧_受注一括送信].[納品先企業CD] = TMP_入出荷予定伝票MF.[納品先企業CD]"
	    xSql = xSql & " AND [WTN_発注伝票一覧_受注一括送信].[納品先店舗CD] = TMP_入出荷予定伝票MF.[納品先店舗CD]"
	    xSql = xSql & " AND [WTN_発注伝票一覧_受注一括送信].[中帳合仕入先CD] = TMP_入出荷予定伝票MF.[帳合先仕入先CD]"
	    xSql = xSql & " AND [WTN_発注伝票一覧_受注一括送信].[中帳合営業所CD] = TMP_入出荷予定伝票MF.[帳合先営業所CD]"
	    xSql = xSql & " AND [WTN_発注伝票一覧_受注一括送信].[発注日] = [N_入出荷予定伝票HF].[発注日]"
	    xSql = xSql & " AND [WTN_発注伝票一覧_受注一括送信].[納品日] = [N_入出荷予定伝票HF].[納品日]"
	    xSql = xSql & " AND [WTN_発注伝票一覧_受注一括送信].[発注元受信伝票番号] = TMP_入出荷予定伝票MF.[発注元受信伝票番号]"
	End If
	
	'--*発注先情報*--
	'---M_仕入先【発注先仕入先マスタ】
	xSql = xSql & " LEFT JOIN [M_仕入先] AS 発注先仕入先マスタ WITH(NOLOCK)"
	xSql = xSql & " ON 発注先仕入先マスタ.[仕入先CD] = [N_入出荷予定伝票HF].[発注先仕入先CD] "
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
	'---N_入出荷予定伝票HF_受発注情報送信履歴【発注先発注書送信履歴】
	xSql = xSql & " LEFT JOIN [N_入出荷予定伝票HF_受発注情報送信履歴] AS 発注先発注書送信履歴 WITH(NOLOCK)"
	xSql = xSql & " ON  発注先発注書送信履歴.[発注元仕入先CD]           = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	xSql = xSql & " AND 発注先発注書送信履歴.[発注元仕入先買掛伝票番号] = [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND 発注先発注書送信履歴.[伝票作成時納品日]         = [N_入出荷予定伝票HF].[伝票作成時納品日]"
	xSql = xSql & " AND 発注先発注書送信履歴.[送信先企業区分]           = " & P_CON_KIGYO_KUBUN_SHIIRESAKI
	xSql = xSql & " AND 発注先発注書送信履歴.[送信先企業CD]             = [N_入出荷予定伝票HF].[発注先仕入先CD]"
	xSql = xSql & " AND 発注先発注書送信履歴.[送信先店舗CD]             = [N_入出荷予定伝票HF].[発注先営業所CD]"
	xSql = xSql & " AND 発注先発注書送信履歴.[送信内容区分]             = " & P_CON_SOUSHIN_INFO_KUBUN_HACCHU
	xSql = xSql & " AND 発注先発注書送信履歴.[送信先区分]               = " & P_CON_SOUSHINSAKI_KUBUN_HACCHUSAKI_SHIIRESAKI
	xSql = xSql & " AND 発注先発注書送信履歴.[直近履歴フラグ]           = 1 "
	If apstrShiiresakiCodeFrom <> "" Or apstrShiiresakiCodeTo <> "" Or apstrShiiresakiCode <> "" Then
	'--*仕入先CDが指定されている場合
	    '---M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先
	    xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先]"
	    xSql = xSql & " ON  [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[仕入先CD]     = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	    xSql = xSql & " AND [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先CD] = [N_入出荷予定伝票HF].[発注先仕入先CD]"
	End If
	'--*納品先情報*--
	'---M_企業【納品先企業マスタ】
	xSql = xSql & " LEFT JOIN [M_企業] AS 納品先企業マスタ WITH(NOLOCK)"
	xSql = xSql & " ON 納品先企業マスタ.[企業CD] = TMP_入出荷予定伝票MF.[納品先企業CD] "
	'---M_店舗【納品先店舗マスタ】
	xSql = xSql & " LEFT JOIN [M_店舗] AS 納品先店舗マスタ WITH(NOLOCK)"
	xSql = xSql & " ON  納品先店舗マスタ.[企業CD]       = TMP_入出荷予定伝票MF.[納品先企業CD]"
	xSql = xSql & " AND 納品先店舗マスタ.[店舗CD]       = TMP_入出荷予定伝票MF.[納品先店舗CD]"
	'---M_自社管理情報_仕入先ﾕｰｻﾞ_取引店舗【納品先自社管理情報】
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗] AS 納品先自社管理情報 WITH(NOLOCK)"
	xSql = xSql & " ON  納品先自社管理情報.[仕入先CD]   = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	xSql = xSql & " AND 納品先自社管理情報.[企業CD]     = TMP_入出荷予定伝票MF.[納品先企業CD]"
	xSql = xSql & " AND 納品先自社管理情報.[店舗CD]     = TMP_入出荷予定伝票MF.[納品先店舗CD]"
	'---M_仕入先発注_受注確定書送信方法【納品先受注確定書送信方法】
	xSql = xSql & " LEFT JOIN [M_仕入先発注_受注確定書送信方法] AS 納品先受注確定書送信方法 WITH(NOLOCK)"
	xSql = xSql & " ON  納品先受注確定書送信方法.[発注先仕入先CD]    = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	xSql = xSql & " AND 納品先受注確定書送信方法.[発注先営業所CD]    = [N_入出荷予定伝票HF].[発注元営業所CD]"
	xSql = xSql & " AND 納品先受注確定書送信方法.[発注元企業区分]    = " & P_CON_KIGYO_KUBUN_KIGYO
	xSql = xSql & " AND 納品先受注確定書送信方法.[発注元企業CD]    = TMP_入出荷予定伝票MF.[納品先企業CD]"
	xSql = xSql & " AND 納品先受注確定書送信方法.[発注元店舗CD]    = TMP_入出荷予定伝票MF.[納品先店舗CD]"
	'---N_入出荷予定伝票HF_受発注情報送信履歴【納品先受注確定書送信履歴】
	xSql = xSql & " LEFT JOIN [N_入出荷予定伝票HF_受発注情報送信履歴] AS 納品先受注確定書送信履歴 WITH(NOLOCK)"
	xSql = xSql & " ON  納品先受注確定書送信履歴.[発注元仕入先CD]           = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	xSql = xSql & " AND 納品先受注確定書送信履歴.[発注元仕入先買掛伝票番号] = [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND 納品先受注確定書送信履歴.[伝票作成時納品日]         = [N_入出荷予定伝票HF].[伝票作成時納品日]"
	xSql = xSql & " AND 納品先受注確定書送信履歴.[送信先企業区分]           = " & P_CON_KIGYO_KUBUN_KIGYO
	xSql = xSql & " AND 納品先受注確定書送信履歴.[送信先企業CD]             = TMP_入出荷予定伝票MF.[納品先企業CD]"
	xSql = xSql & " AND 納品先受注確定書送信履歴.[送信先店舗CD]             = TMP_入出荷予定伝票MF.[納品先店舗CD]"
	xSql = xSql & " AND 納品先受注確定書送信履歴.[送信内容区分]             = " & P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI
	xSql = xSql & " AND 納品先受注確定書送信履歴.[送信先区分]               = " & P_CON_SOUSHINSAKI_KUBUN_NOUHINSAKI
	xSql = xSql & " AND 納品先受注確定書送信履歴.[直近履歴フラグ]           = 1 "
	'--*中帳合情報*--
	'---M_仕入先【中帳合仕入先マスタ】
	xSql = xSql & " LEFT JOIN [M_仕入先] AS 中帳合仕入先マスタ WITH(NOLOCK)"
	xSql = xSql & " ON  中帳合仕入先マスタ.[仕入先CD]       = TMP_入出荷予定伝票MF.[帳合先仕入先CD]"
	'---M_仕入先営業所【中帳合営業所マスタ】
	xSql = xSql & " LEFT JOIN [M_仕入先営業所] AS 中帳合営業所マスタ WITH(NOLOCK)"
	xSql = xSql & " ON  中帳合営業所マスタ.[仕入先CD]       = TMP_入出荷予定伝票MF.[帳合先仕入先CD]"
	xSql = xSql & " AND 中帳合営業所マスタ.[営業所CD]       = TMP_入出荷予定伝票MF.[帳合先営業所CD]"
	'---M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所【中帳合自社管理情報】
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所] AS 中帳合自社管理情報 WITH(NOLOCK)"
	xSql = xSql & " ON  中帳合自社管理情報.[仕入先CD]     = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	xSql = xSql & " AND 中帳合自社管理情報.[取引仕入先CD] = TMP_入出荷予定伝票MF.[帳合先仕入先CD]"
	xSql = xSql & " AND 中帳合自社管理情報.[取引営業所CD] = TMP_入出荷予定伝票MF.[帳合先営業所CD]"
	'---M_仕入先発注_受注確定書送信方法【中帳合受注確定書送信方法】
	xSql = xSql & " LEFT JOIN [M_仕入先発注_受注確定書送信方法] AS 中帳合受注確定書送信方法 WITH(NOLOCK)"
	xSql = xSql & " ON  中帳合受注確定書送信方法.[発注先仕入先CD]    = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	xSql = xSql & " AND 中帳合受注確定書送信方法.[発注先営業所CD]    = [N_入出荷予定伝票HF].[発注元営業所CD]"
	xSql = xSql & " AND 中帳合受注確定書送信方法.[発注元企業区分]    = " & P_CON_KIGYO_KUBUN_SHIIRESAKI
	xSql = xSql & " AND 中帳合受注確定書送信方法.[発注元企業CD]    = TMP_入出荷予定伝票MF.[帳合先仕入先CD]"
	xSql = xSql & " AND 中帳合受注確定書送信方法.[発注元店舗CD]    = TMP_入出荷予定伝票MF.[帳合先営業所CD]"
	'---N_入出荷予定伝票HF_受発注情報送信履歴【中帳合受注確定書送信履歴】
	xSql = xSql & " LEFT JOIN [N_入出荷予定伝票HF_受発注情報送信履歴] AS 中帳合受注確定書送信履歴 WITH(NOLOCK)"
	xSql = xSql & " ON  中帳合受注確定書送信履歴.[発注元仕入先CD]           = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[発注元仕入先買掛伝票番号] = [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[伝票作成時納品日]         = [N_入出荷予定伝票HF].[伝票作成時納品日]"
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[送信先企業区分]           = " & P_CON_KIGYO_KUBUN_SHIIRESAKI
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[送信先企業CD]             = TMP_入出荷予定伝票MF.[帳合先仕入先CD]"
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[送信先店舗CD]             = TMP_入出荷予定伝票MF.[帳合先営業所CD]"
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[送信内容区分]             = " & P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[送信先区分]               = " & P_CON_SOUSHINSAKI_KUBUN_NAKACHOAI
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[直近履歴フラグ]           = 1 "
	
	'====Where====
	If apintMeisaiType = P_CON_MEISAI_TYPE_SEARCH Then
	    xSql = xSql & afCreate_WhereSQL(apintMeisaiType, xParameterList)
	End If

	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertWork_MeisaiSearch = True
	
End Function


Function afCreate_WhereSQL(ByVal vintMeisaiType, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreate_WhereSQL() 
'*  機能概要    : 検索SQLのWhere句を作成する
'*  引数        : ByVal vintMeisaiType      : 明細表示タイプ(1:検索実行押下時 2:受注確定書一括送信押下時)(IN)
'*              : ByRef rParameterList      : パラメータリスト(OUT)
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'*              : Rev15.3.18　検索条件に発注元伝票番号、企業食材コードを追加 by 藤本
'************************************************************************
    Dim xSql
    Dim xArray
	Dim xIdx
	Dim xDenpyoNumberKoumokumei
	Dim xShokuzaiCodeKoumokumei
	
	xDenpyoNumberKoumokumei = ""
	'--**自社伝票番号指定か、発注元伝票番号指定かで、絞り込むSQLの項目名を分ける
	If( apintDenpyoNumberKubun = P_CON_DENPYO_NUMBER_KUBUN_JISHA )Then
		xDenpyoNumberKoumokumei = "[N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	Else
		xDenpyoNumberKoumokumei = "[TMP_入出荷予定伝票MF].[発注元受信伝票番号]"
	End If
	
	xShokuzaiCodeKoumokumei = ""
	'--**自社食材コード指定か、企業食材コード指定かで、絞り込むSQLの項目名を分ける
	If( apintShokuzaiCodeKubun = P_CON_SHOKUZAI_CODE_JISHA )Then
		xShokuzaiCodeKoumokumei = "[N_入出荷予定伝票MF].[発注元仕入先食材CD]"
	Else
		xShokuzaiCodeKoumokumei = "[M_仕入先発注_ｵｰﾀﾞｰﾌﾞｯｸ].[企業食材CD]"
	End If
	
	xSql = ""
	'====Where====
	xSql = xSql & " WHERE [N_入出荷予定伝票HF].[発注元仕入先CD] = ?"
	Call rParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	xSql = xSql & " AND [N_入出荷予定伝票HF].[発注元営業所CD] = ?"
	Call rParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		            'ﾛｸﾞｵﾝ営業所CD, numeric(3, 0)
	
	'--**伝票番号が「値指定」Or「複数指定」の場合は伝票番号の条件のみで絞り込み**--
	If apintDenpyoNumberMethod = G_CON_SHITEI_METHOD_VALUE And apstrDenpyoNumberFrom <> "" Then
	    xSql = xSql & " AND " & xDenpyoNumberKoumokumei & " = ?"
	    Call rParameterList.AddVarchar(apstrDenpyoNumberFrom, 18)	        '発注元仕入先買掛伝票番号or発注元受信伝票番号, varchar(18)
	ElseIf apintDenpyoNumberMethod = G_CON_SHITEI_METHOD_MULTIPLE And apstrDenpyoNumber <> "" Then
	    xArray = Split(apstrDenpyoNumber, vbLf)
	        xSql = xSql & " AND " & xDenpyoNumberKoumokumei & " IN ("
	        For xIdx = 0 To UBound(xArray)
		        If xIdx > 0 Then
			        xSql = xSql & ", ?"
		        Else
			        xSql = xSql & "?"
		        End If
		        Call rParameterList.AddVarchar(Trim(xArray(xIdx)), 18)	        '発注元仕入先買掛伝票番号or発注元受信伝票番号, varchar(18)
	        Next
	        xSql = xSql & ")"
	Else
	'--**それ以外の場合はすべての条件を加味して絞り込み**--
	
	    If aplngHacchumotoShiiresakiCd <> 0 Then
	    '--*中帳合（発注元仕入先）が選択されている場合 
	        xSql = xSql & " AND TMP_入出荷予定伝票MF.[帳合先仕入先CD] = ? "
	        Call rParameterList.AddNumeric(cfIIf(aplngHacchumotoShiiresakiCd=-1,0,aplngHacchumotoShiiresakiCd), 8, 0)		'発注元仕入先CD, numeric(8, 0)
	    End If
	    If aplngKigyoCd <> 0 Then
	    '--*企業が選択されている場合
	        xSql = xSql & " AND TMP_入出荷予定伝票MF.[納品先企業CD] = ? "
	        Call rParameterList.AddNumeric(aplngKigyoCd, 8, 0)		                '納品先企業CD, numeric(8, 0)
	    End If
	    If aplngTenpoCd <> 0 Then
	    '--*店舗が選択されている場合
	        xSql = xSql & " AND TMP_入出荷予定伝票MF.[納品先店舗CD] = ? "
	        Call rParameterList.AddNumeric(aplngTenpoCd, 8, 0)		                '納品先店舗CD, numeric(8, 0)
	    End If
	    If apintShiteiDateKubun = P_CON_SHITEI_DATE_HACCHU Then
	    '【発注日】選択時
	        If apintDateRangeKubun = P_CON_DATE_RANGE_KUBUN_A_DAY Then
	        '---*単日指定の場合
                xSql = xSql & " AND [N_入出荷予定伝票HF].[発注日] = ? "
	            Call rParameterList.AddVarchar(apdateShiteiDateFrom, 10)		            '発注日, varchar(10)
	        Else
	        '---*範囲指定の場合
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[発注日] >= ? "
	            Call rParameterList.AddVarchar(apdateShiteiDateFrom, 10)		            '発注日, varchar(10)
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[発注日] <= ? "
	            Call rParameterList.AddVarchar(apdateShiteiDateTo, 10)		                '発注日, varchar(10)
	        End If
	    Else
	    '【納品日】選択時
	        If apintDateRangeKubun = P_CON_DATE_RANGE_KUBUN_A_DAY Then
	        '---*単日指定の場合
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[納品日] = ? "
	            Call rParameterList.AddVarchar(apdateShiteiDateFrom, 10)		            '納品日, varchar(10)
	        Else
	        '---*範囲指定の場合
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[納品日] >= ? "
	            Call rParameterList.AddVarchar(apdateShiteiDateFrom, 10)		            '納品日, varchar(10)
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[納品日] <= ? "
	            Call rParameterList.AddVarchar(apdateShiteiDateTo, 10)		                '納品日, varchar(10)
	        End If
    	
	    End If
	    If vintMeisaiType = P_CON_MEISAI_TYPE_SEARCH Then
	    '【検索押下時のみ】
	        '--*仕入先コードが指定されている場合
	        Select Case apintShiiresakiCodeMethod
	            Case G_CON_SHITEI_METHOD_VALUE
	                If apstrShiiresakiCodeFrom <> "" Then
	                    xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_入出荷予定伝票HF].[発注先仕入先CD])) = ?"
	                    Call rParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)	'取引仕入先自社管理CD, varchar(20)
	                End If
	            Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
	                If apstrShiiresakiCodeFrom <> "" Then
	                    xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_入出荷予定伝票HF].[発注先仕入先CD])) LIKE ?"
	                    Call rParameterList.AddVarchar(apstrShiiresakiCodeFrom & "%", 21)	'取引仕入先自社管理CD, varchar(20)
	                End If
	            Case G_CON_SHITEI_METHOD_RANGE
	                If apstrShiiresakiCodeFrom <> "" Then
	                    xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_入出荷予定伝票HF].[発注先仕入先CD])) >= ?"
	                    Call rParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)	'取引仕入先自社管理CD, varchar(20)
	                End If
	                If apstrShiiresakiCodeTo <> "" Then
	                    xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_入出荷予定伝票HF].[発注先仕入先CD])) <= ?"
	                    Call rParameterList.AddVarchar(apstrShiiresakiCodeTo, 20)	'取引仕入先自社管理CD, varchar(20)
	                End If
	            Case G_CON_SHITEI_METHOD_MULTIPLE
	                If apstrShiiresakiCode <> "" Then
	                    xArray = Split(apstrShiiresakiCode, vbLf)
	                    xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_入出荷予定伝票HF].[発注先仕入先CD])) IN ("
	                    For xIdx = 0 To UBound(xArray)
		                    If xIdx > 0 Then
			                    xSql = xSql & ", ?"
		                    Else
			                    xSql = xSql & "?"
		                    End If
		                    Call rParameterList.AddVarchar(Trim(xArray(xIdx)), 20)	'取引仕入先自社管理CD, varchar(20)
	                    Next
	                    xSql = xSql & ")"
	                End If
	        End Select
        	
	        '--*仕入先名が指定されている場合
	        If apstrShiiresakiName <> "" Then
	            xSql = xSql & " AND ( 発注先仕入先マスタ.[仕入先名称] LIKE ? "
	            xSql = xSql & " OR 発注先仕入先マスタ.[仕入先ｶﾅ名称] LIKE ? "
	            xSql = xSql & " OR 発注先仕入先マスタ.[仕入先略称] LIKE ? ) "
	            Call rParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)		'仕入先名称, varchar(52)
	            Call rParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)		'仕入先名称, varchar(52)
	            Call rParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)		'仕入先名称, varchar(52)
	        End If
    	End If
    	
	    '--*伝票番号が指定されている場合
	    Select Case apintDenpyoNumberMethod
	    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
	        If apstrDenpyoNumberFrom <> "" Then
	            xSql = xSql & " AND " & xDenpyoNumberKoumokumei & " LIKE ?"
	            Call rParameterList.AddVarchar(apstrDenpyoNumberFrom & "%", 19)	    '発注元仕入先買掛伝票番号or発注元受信伝票番号, varchar(18)
	        End If
	    Case G_CON_SHITEI_METHOD_RANGE
	        If apstrDenpyoNumberFrom <> "" Then
	            xSql = xSql & " AND " & xDenpyoNumberKoumokumei & " >= ?"
	            Call rParameterList.AddVarchar(apstrDenpyoNumberFrom, 18)	        '発注元仕入先買掛伝票番号or発注元受信伝票番号, varchar(18)
	        End If
	        If apstrDenpyoNumberTo <> "" Then
	            xSql = xSql & " AND ISNULL(" & xDenpyoNumberKoumokumei & ",'') > '' "
	            xSql = xSql & " AND " & xDenpyoNumberKoumokumei & " <= ? "
	            Call rParameterList.AddVarchar(apstrDenpyoNumberTo, 18)	            '発注元仕入先買掛伝票番号or発注元受信伝票番号, varchar(18)
	        End If
	    End Select
	    
    	If vintMeisaiType = P_CON_MEISAI_TYPE_SEARCH Then
    	'【検索押下時のみ】
	        '--*発注書送信が「未送信のみ」の場合
	        If apintHacchuSoushinKubun = P_CON_SOUSHIN_KUBUN_UNSENT_ONLY Then
	            xSql = xSql & " AND (発注先発注書送信履歴.[更新日付] IS NULL"
	            xSql = xSql & "     OR 発注先発注書送信履歴.[更新日付] < [N_入出荷予定伝票HF].[更新日付])"
	            xSql = xSql & " AND 発注先発注書送信方法.[送信方法区分] <> " & P_CON_SOUSHIN_METHOD_KUBUN_CSVDL
	        End If
	    End If
	    
	    '--*受注確定書送信が「未送信のみ」の場合
	    If apintJuchuSoushinKubun = P_CON_SOUSHIN_KUBUN_UNSENT_ONLY Then	    
	        xSql = xSql & " AND ("
	        xSql = xSql & "      (納品先受注確定書送信方法.[送信方法区分] <> " & P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED
	        xSql = xSql & "      AND (納品先受注確定書送信履歴.[更新日付] IS NULL"
	        xSql = xSql & "           OR 納品先受注確定書送信履歴.[更新日付] < [N_入出荷予定伝票HF].[更新日付])"
	        xSql = xSql & "      ) OR"
	        xSql = xSql & "     (納品先受注確定書送信方法.[送信方法区分] = " & P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED
	        xSql = xSql & "      AND 中帳合受注確定書送信方法.[送信方法区分] <> " & P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED
	        xSql = xSql & "      AND(中帳合受注確定書送信履歴.[更新日付] IS NULL"
	        xSql = xSql & "          OR 中帳合受注確定書送信履歴.[更新日付] < [N_入出荷予定伝票HF].[更新日付])"
	        xSql = xSql & "      )"
	        xSql = xSql & " )"
	    End If
	    
	    '--*食材コードが指定されている場合
	    If( apstrShokuzaiCodeFrom <> "" OR apstrShokuzaiCodeTo <> "" OR apstrShokuzaiCode <> "" )Then
	    	xSql = xSql & " AND EXISTS ( "
	    	xSql = xSql & "      SELECT * "
	    	xSql = xSql & "      FROM   N_入出荷予定伝票MF "
	    	If( apintShokuzaiCodeKubun = P_CON_SHOKUZAI_CODE_KIGYOSHOKUZAI )Then
	    		xSql = xSql & "        LEFT JOIN M_仕入先発注_ｵｰﾀﾞｰﾌﾞｯｸ "
	    		xSql = xSql & "               ON M_仕入先発注_ｵｰﾀﾞｰﾌﾞｯｸ.仕入先CD      = N_入出荷予定伝票MF.発注元仕入先CD "
	    		xSql = xSql & "              AND M_仕入先発注_ｵｰﾀﾞｰﾌﾞｯｸ.企業CD        = N_入出荷予定伝票MF.納品先企業CD "
	    		xSql = xSql & "              AND M_仕入先発注_ｵｰﾀﾞｰﾌﾞｯｸ.仕入先食材CD  = N_入出荷予定伝票MF.発注元仕入先食材CD "
	    		xSql = xSql & "        LEFT JOIN N_入出荷予定伝票MF_コード無し "
	    		xSql = xSql & "               ON N_入出荷予定伝票MF_コード無し.発注元仕入先CD           = N_入出荷予定伝票MF.発注元仕入先CD "
	    		xSql = xSql & "              AND N_入出荷予定伝票MF_コード無し.発注元仕入先買掛伝票番号 = N_入出荷予定伝票MF.発注元仕入先買掛伝票番号 "
	    		xSql = xSql & "              AND N_入出荷予定伝票MF_コード無し.伝票作成時納品日         = N_入出荷予定伝票MF.伝票作成時納品日 "
	    		xSql = xSql & "              AND N_入出荷予定伝票MF_コード無し.行番号                   = N_入出荷予定伝票MF.行番号 "
	    		xSql = xSql & "              AND N_入出荷予定伝票MF.発注元仕入先食材CD                  = '' "
	    	End If
	    	xSql = xSql & "      WHERE  "
	    	xSql = xSql & "             N_入出荷予定伝票MF.発注元仕入先CD           = TMP_入出荷予定伝票MF.発注元仕入先CD "
	    	xSql = xSql & "        AND  N_入出荷予定伝票MF.発注元仕入先買掛伝票番号 = TMP_入出荷予定伝票MF.発注元仕入先買掛伝票番号 "
	    	xSql = xSql & "        AND  N_入出荷予定伝票MF.伝票作成時納品日         = TMP_入出荷予定伝票MF.伝票作成時納品日 "
		    
	        Select Case apintShokuzaiCodeMethod
            Case G_CON_SHITEI_METHOD_VALUE
                If apstrShokuzaiCodeFrom <> "" Then
                    xSql = xSql & " AND (" & xShokuzaiCodeKoumokumei & " = ? "
                    Call rParameterList.AddVarchar(apstrShokuzaiCodeFrom, 20)		'食材CD(From), varchar(20)
	    			If( apintShokuzaiCodeKubun = P_CON_SHOKUZAI_CODE_KIGYOSHOKUZAI )Then
	                    xSql = xSql & " OR N_入出荷予定伝票MF_コード無し.企業食材CD = ? "
	                    Call rParameterList.AddVarchar(apstrShokuzaiCodeFrom, 20)		'食材CD(From), varchar(20)
	                End If
	                xSql = xSql & " ) "
                End If
            Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
                If apstrShokuzaiCodeFrom <> "" Then
                    xSql = xSql & " AND (" & xShokuzaiCodeKoumokumei & " LIKE ? "
                    Call rParameterList.AddVarchar(apstrShokuzaiCodeFrom & "%", 21)	'食材CD(From), varchar(21)
	    			If( apintShokuzaiCodeKubun = P_CON_SHOKUZAI_CODE_KIGYOSHOKUZAI )Then
	                    xSql = xSql & " OR N_入出荷予定伝票MF_コード無し.企業食材CD LIKE ? "
                    	Call rParameterList.AddVarchar(apstrShokuzaiCodeFrom & "%", 21)	'食材CD(From), varchar(21)
	                End If
	                xSql = xSql & " ) "
                End If
            Case G_CON_SHITEI_METHOD_RANGE
                If apstrShokuzaiCodeFrom <> "" Then
                    xSql = xSql & " AND (" & xShokuzaiCodeKoumokumei & " >= ?"
                    Call rParameterList.AddVarchar(apstrShokuzaiCodeFrom, 20)		'食材CD(From), varchar(20)
	    			If( apintShokuzaiCodeKubun = P_CON_SHOKUZAI_CODE_KIGYOSHOKUZAI )Then
	                    xSql = xSql & " OR N_入出荷予定伝票MF_コード無し.企業食材CD >= ? "
                    	Call rParameterList.AddVarchar(apstrShokuzaiCodeFrom, 20)		'食材CD(From), varchar(20)
	                End If
	                xSql = xSql & " ) "
                End If
                If apstrShokuzaiCodeTo <> "" Then
                	'企業食材CDが空白のものは除く
                    xSql = xSql & " AND ( (ISNULL(" & xShokuzaiCodeKoumokumei & ",'') > '' AND " & xShokuzaiCodeKoumokumei & " <= ? ) "
                    Call rParameterList.AddVarchar(apstrShokuzaiCodeTo, 20)			'食材CD(To), varchar(20)
	    			If( apintShokuzaiCodeKubun = P_CON_SHOKUZAI_CODE_KIGYOSHOKUZAI )Then
	                    xSql = xSql & " OR (ISNULL(N_入出荷予定伝票MF_コード無し.企業食材CD,'') > '' AND N_入出荷予定伝票MF_コード無し.企業食材CD <= ? ) "
                    	Call rParameterList.AddVarchar(apstrShokuzaiCodeTo, 20)			'食材CD(To), varchar(20)
	                End If
	                xSql = xSql & " ) "
                End If
            Case G_CON_SHITEI_METHOD_MULTIPLE
                If apstrShokuzaiCode <> "" Then
                    xArray = Split(apstrShokuzaiCode, vbLf)
                    xSql = xSql & " AND (" & xShokuzaiCodeKoumokumei & " IN ("
                    For xIdx = 0 To UBound(xArray)
	                    If xIdx > 0 Then
		                    xSql = xSql & ", ?"
	                    Else
		                    xSql = xSql & "?"
	                    End If
	                    Call rParameterList.AddVarchar(Trim(xArray(xIdx)), 20)		'食材CD(複数指定), varchar(20)
                    Next
                    xSql = xSql & ")"
                    
	    			If( apintShokuzaiCodeKubun = P_CON_SHOKUZAI_CODE_KIGYOSHOKUZAI )Then
	                    xSql = xSql & "  OR N_入出荷予定伝票MF_コード無し.企業食材CD IN ("
	                    For xIdx = 0 To UBound(xArray)
		                    If xIdx > 0 Then
			                    xSql = xSql & ", ?"
		                    Else
			                    xSql = xSql & "?"
		                    End If
		                    Call rParameterList.AddVarchar(Trim(xArray(xIdx)), 20)		'食材CD(複数指定), varchar(20)
	                    Next
                        xSql = xSql & ")"
	                End If
	                xSql = xSql & " ) "
                    
                End If
	        End Select
	        xSql = xSql & " ) "
	    End If
	    
	End If
	
	afCreate_WhereSQL = xSql

End Function

Function afSetWork_JuchuKakuteiAllTransmitSoushinStatus()
'************************************************************************
'*  関数名      : Function afSetWork_JuchuKakuteiAllTransmitSoushinStatus
'*  機能概要    : [WTN_発注伝票一覧_受注確定書一括送信].[送信ステータス]のセット
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : [WTN_発注伝票一覧]の伝票ごとの送信ステータスを基に判断する
'*  更新履歴    : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afSetWork_JuchuKakuteiAllTransmitSoushinStatus = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	'--発注先送信ステータスの更新
	xSql = xSql & " UPDATE [WTN_発注伝票一覧_受注一括送信]"
	xSql = xSql & " SET [WTN_発注伝票一覧_受注一括送信].[送信ステータス] = (CASE WHEN TEMP_発注伝票一覧.納品先送信ステータス <> 0 OR 中帳合存在フラグ =0"
	xSql = xSql & "                                                              THEN TEMP_発注伝票一覧.納品先送信ステータス"
	xSql = xSql & "                                                              ELSE TEMP_発注伝票一覧.中帳合送信ステータス"
	xSql = xSql & "                                                         END)"
	xSql = xSql & " FROM [WTN_発注伝票一覧_受注一括送信]"
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & "             SELECT [WTN_発注伝票一覧].[SESSIONID]"
	xSql = xSql & "                   ,[WTN_発注伝票一覧].[作成日時]"
	xSql = xSql & "                   ,[WTN_発注伝票一覧].[納品先企業CD]"
	xSql = xSql & "                   ,[WTN_発注伝票一覧].[納品先店舗CD]"
	xSql = xSql & "                   ,[WTN_発注伝票一覧].[中帳合仕入先CD]"
	xSql = xSql & "                   ,[WTN_発注伝票一覧].[中帳合営業所CD]"
	xSql = xSql & "                   ,[WTN_発注伝票一覧].[発注日]"
	xSql = xSql & "                   ,[WTN_発注伝票一覧].[納品日]"
	xSql = xSql & "                   ,[WTN_発注伝票一覧].[発注元受信伝票番号]"
	xSql = xSql & "                   ,MIN([WTN_発注伝票一覧].[納品先送信ステータス]) AS 納品先送信ステータス"
	xSql = xSql & "                   ,MIN([WTN_発注伝票一覧].[中帳合送信ステータス]) AS 中帳合送信ステータス"
	xSql = xSql & "                   ,(CASE WHEN IsNull([WTN_発注伝票一覧].[中帳合仕入先CD],0) = 0"
	xSql = xSql & "                          THEN 0"
	xSql = xSql & "                          ELSE 1"
	xSql = xSql & "                     END) AS 中帳合存在フラグ"
	xSql = xSql & "             FROM [WTN_発注伝票一覧]"
	xSql = xSql & "             GROUP BY"
	xSql = xSql & "                    [WTN_発注伝票一覧].[SESSIONID]"
	xSql = xSql & "                   ,[WTN_発注伝票一覧].[作成日時]"
	xSql = xSql & "                   ,[WTN_発注伝票一覧].[納品先企業CD]"
	xSql = xSql & "                   ,[WTN_発注伝票一覧].[納品先店舗CD]"
	xSql = xSql & "                   ,[WTN_発注伝票一覧].[中帳合仕入先CD]"
	xSql = xSql & "                   ,[WTN_発注伝票一覧].[中帳合営業所CD]"
	xSql = xSql & "                   ,[WTN_発注伝票一覧].[発注日]"
	xSql = xSql & "                   ,[WTN_発注伝票一覧].[納品日]"
	xSql = xSql & "                   ,[WTN_発注伝票一覧].[発注元受信伝票番号]"
	xSql = xSql & "            ) AS TEMP_発注伝票一覧"
	xSql = xSql & " ON TEMP_発注伝票一覧.[SESSIONID] = [WTN_発注伝票一覧_受注一括送信].[SESSIONID]"
	xSql = xSql & " AND TEMP_発注伝票一覧.[作成日時] = [WTN_発注伝票一覧_受注一括送信].[作成日時]"
	xSql = xSql & " AND TEMP_発注伝票一覧.[納品先企業CD] = [WTN_発注伝票一覧_受注一括送信].[納品先企業CD]"
	xSql = xSql & " AND TEMP_発注伝票一覧.[納品先店舗CD] = [WTN_発注伝票一覧_受注一括送信].[納品先店舗CD]"
	xSql = xSql & " AND TEMP_発注伝票一覧.[中帳合仕入先CD] = [WTN_発注伝票一覧_受注一括送信].[中帳合仕入先CD]"
	xSql = xSql & " AND TEMP_発注伝票一覧.[中帳合営業所CD] = [WTN_発注伝票一覧_受注一括送信].[中帳合営業所CD]"
	xSql = xSql & " AND TEMP_発注伝票一覧.[発注日] = [WTN_発注伝票一覧_受注一括送信].[発注日]"
	xSql = xSql & " AND TEMP_発注伝票一覧.[納品日] = [WTN_発注伝票一覧_受注一括送信].[納品日]"
	xSql = xSql & " AND TEMP_発注伝票一覧.[発注元受信伝票番号] = [WTN_発注伝票一覧_受注一括送信].[発注元受信伝票番号]"

	xSql = xSql & " WHERE [WTN_発注伝票一覧_受注一括送信].[SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [WTN_発注伝票一覧_受注一括送信].[作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSetWork_JuchuKakuteiAllTransmitSoushinStatus(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
    
    afSetWork_JuchuKakuteiAllTransmitSoushinStatus = True
    
    Set xParameterList = Nothing

End Function

Function afUpdateWork_SoushinStatus()
'************************************************************************
'*  関数名      : Function afUpdateWork_SoushinStatus
'*  機能概要    : 送信ステータスの更新（通常検索の明細で再送信押下時に使用）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 「送信済み(=3)」・「送信失敗(=8)」・「送信成功(=9)」
'*                  のデータを「再送信(=5)」に更新
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_SoushinStatus = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	'--発注先送信ステータスの更新
	xSql = xSql & "UPDATE [WTN_発注伝票一覧] SET"
	xSql = xSql & " [発注先送信ステータス] = " & P_CON_SOUSHIN_STATUS_RE_TRANSMIT
	xSql = xSql & " WHERE [WTN_発注伝票一覧].[SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [WTN_発注伝票一覧].[作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [WTN_発注伝票一覧].[発注先送信ステータス] in (" & P_CON_SOUSHIN_STATUS_ALREADY_TRANSMITTED & _
	                                                                 "," & P_CON_SOUSHIN_STATUS_TRANSMIT_ERROR & _
	                                                                 "," & P_CON_SOUSHIN_STATUS_TRANSMIT_SUCCESS & ") "
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_SoushinStatus【発注先】(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	xParameterList.Clear()
	xSql = ""
	
	'--納品先送信ステータスの更新
	xSql = xSql & "UPDATE [WTN_発注伝票一覧] SET"
	xSql = xSql & " [納品先送信ステータス] = " & P_CON_SOUSHIN_STATUS_RE_TRANSMIT
	xSql = xSql & " WHERE [WTN_発注伝票一覧].[SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [WTN_発注伝票一覧].[作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [WTN_発注伝票一覧].[納品先送信ステータス] in (" & P_CON_SOUSHIN_STATUS_ALREADY_TRANSMITTED & _
	                                                                 "," & P_CON_SOUSHIN_STATUS_TRANSMIT_ERROR & _
	                                                                 "," & P_CON_SOUSHIN_STATUS_TRANSMIT_SUCCESS & ") "
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_SoushinStatus【納品先】(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	xParameterList.Clear()
	xSql = ""
	
	'--中帳合送信ステータスの更新
	xSql = xSql & "UPDATE [WTN_発注伝票一覧] SET"
	xSql = xSql & " [中帳合送信ステータス] = " & P_CON_SOUSHIN_STATUS_RE_TRANSMIT
	xSql = xSql & " WHERE [WTN_発注伝票一覧].[SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [WTN_発注伝票一覧].[作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [WTN_発注伝票一覧].[中帳合送信ステータス] in (" & P_CON_SOUSHIN_STATUS_ALREADY_TRANSMITTED & _
	                                                                 "," & P_CON_SOUSHIN_STATUS_TRANSMIT_ERROR & _
	                                                                 "," & P_CON_SOUSHIN_STATUS_TRANSMIT_SUCCESS & ") "
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_SoushinStatus【中帳合】(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_SoushinStatus = True

End Function

Function afUpdateWork_JuchuAllTransmit_SoushinStatus()
'************************************************************************
'*  関数名      : Function afUpdateWork_JuchuAllTransmit_SoushinStatus
'*  機能概要    : 送信ステータスの更新（受注確定書一括送信時の明細で再送信押下時に使用）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 「送信済み(=3)」・「送信失敗(=8)」・「送信成功(=9)」
'*                  のデータを「再送信(=5)」に更新
'*  更新履歴    : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_JuchuAllTransmit_SoushinStatus = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	'--発注先送信ステータスの更新
	xSql = xSql & "UPDATE [WTN_発注伝票一覧_受注一括送信] SET"
	xSql = xSql & " [送信ステータス] = " & P_CON_SOUSHIN_STATUS_RE_TRANSMIT
	xSql = xSql & " WHERE [WTN_発注伝票一覧_受注一括送信].[SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [WTN_発注伝票一覧_受注一括送信].[作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [WTN_発注伝票一覧_受注一括送信].[送信ステータス] in (" & P_CON_SOUSHIN_STATUS_ALREADY_TRANSMITTED & _
	                                                                 "," & P_CON_SOUSHIN_STATUS_TRANSMIT_ERROR & _
	                                                                 "," & P_CON_SOUSHIN_STATUS_TRANSMIT_SUCCESS & ") "
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_JuchuAllTransmit_SoushinStatus(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	afUpdateWork_JuchuAllTransmit_SoushinStatus = True
	
End Function

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
Dim xMessage
    
    Select Case apintDefault_ErrCd
    Case P_CON_ERROR_CODE_MEISAI_DATA_NONE
        xMessage = MSG_INF007
    Case Else
        xMessage = MSG_ERR001
    End Select
	
    Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	'エラーメッセージ出力
	Call asCreateHtml_ResultMessage(xMessage)

%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintDefault_ErrCd %>" />
<%	
End Sub
%>
