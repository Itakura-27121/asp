<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf040/const.asp"-->
<!--#INCLUDE FILE="../tnf040/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tnf040/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	'■変数宣言
	Dim aplngDataCount				'データ件数
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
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
	aplngHacchumotoShiiresakiCd = apRequestDataMap.GetLng("lngHacchuMotoShiiresaki", 0)
	aplngKigyoCd				= apRequestDataMap.GetLng("lngShiiresakiHacchuKigyo", 0)
	aplngTenpoCd                = apRequestDataMap.GetLng("lngShiiresakiHacchuTenpo", 0)
    apdateShiteiDateFrom	    = apRequestDataMap.GetStr("dateShiteiDateFrom")
    apdateShiteiDateTo          = apRequestDataMap.GetStr("dateShiteiDateTo")
    apintDateRangeKubun         = apRequestDataMap.GetInt("intDateRangeKubun", P_CON_DATE_RANGE_KUBUN_A_DAY)
    apintShiteiDateKubun        = apRequestDataMap.GetInt("intShiteiDateKubun", P_CON_SHITEI_DATE_HACCHU)
    apstrShiiresakiCodeFrom	    = apRequestDataMap.GetStr("strShiiresakiCodeFrom")
    apstrShiiresakiCodeTo	    = apRequestDataMap.GetStr("strShiiresakiCodeTo")
    apstrShiiresakiCode		    = apRequestDataMap.GetStr("strShiiresakiCode")
    apintShiiresakiCodeMethod   = apRequestDataMap.GetInt("intShiiresakiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrShiiresakiName         = apRequestDataMap.GetStr("strShiiresakiName")
    apintChokuKuraKubun         = apRequestDataMap.GetInt("intChokuKuraKubun", P_CON_CHOKU_KURA_KUBUN_ALL)
    apintDownLoadFlg            = apRequestDataMap.GetInt("intDownLoad", P_CON_DOWNLOAD_OFF)
	apstrDenpyoNumberFrom		= apRequestDataMap.GetStr("strDenpyoNumberFrom")
	apstrDenpyoNumberTo		    = apRequestDataMap.GetStr("strDenpyoNumberTo")
	apstrDenpyoNumber			= apRequestDataMap.GetStr("strDenpyoNumber")
	apintDenpyoNumberMethod	    = apRequestDataMap.GetInt("intDenpyoNumberShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
	apintDisplayCount			= apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	apintDisplayOrder           = apRequestDataMap.GetInt("intDisplayOrder", apRequestDataMap.GetInt("hidDispOrder", P_CON_DISPLAY_ORDER_DENPYONUMBER))
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apintCurrentPage			= apRequestDataMap.GetInt("intCurrentPage", 1)
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
	apintDenpyoDivideKubun      = apRequestDataMap.GetInt("hidDivideKubun", 0)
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
		Call asCreateHtml_MeisaiSearch()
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
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	
	
	If apstrSourceId = "" Then
		
		'--------------------------------------------------------
		' ワークテーブル内のデータ事前削除
		'--------------------------------------------------------
		If Not afDeleteWork_MeisaiSearch() Then
			Exit Sub
		End If
		
		
		
		'--------------------------------------------------------
		' 検索結果を全てワークテーブルに登録
		'--------------------------------------------------------
		
		'N_入出荷予定伝票HF/MFのデータの登録
		If Not afInsertWork_MeisaiSearch_DenpyoF() Then
		    Exit Sub
		End If
		
		
		'N_発注Fのデータの登録
		If Not afInsertWork_MeisaiSearch_HacchuF() Then
		    Exit Sub
		End If
		
		'--------------------------------------------------------
	    ' 画面指定に応じてワークテーブルの行番号を更新
	    '--------------------------------------------------------
		If Not afUpdateWork_RowNumber() Then
			Exit Sub
		End If
		
	ElseIf apstrSourceId = "btnReDownLoad" Then
	'【再ダウンロードボタン押下時】
		'--------------------------------------------------------
		' ダウンロード区分を更新
		'--------------------------------------------------------
		If Not afUpdateWork_DownloadKubun() Then
			Exit Sub
		End If
	End If
	

	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If Not afGetWorkDataList() Then
		Exit Sub
	End If
	
	If apstrSourceId = "" And aplngDataCount = 0 Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_MEISAI_DATA_NONE
	End If
	
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [WTN_発注データダウンロード] "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteWork_MeisaiSearch = True
	
End Function


Function afInsertWork_MeisaiSearch_DenpyoF()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_DenpyoF
'*  機能概要    : 検索結果をワークテーブルに登録（N_入出荷予定伝票HF/MFのデータ）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 直倉区分が"倉出のみ"の場合は登録を行わない
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	
	afInsertWork_MeisaiSearch_DenpyoF = False
	
	If apintChokuKuraKubun = P_CON_CHOKU_KURA_KUBUN_KURADASHI Then
	    Call csOutputLogDebug("afInsertWork_MeisaiSearch_DenpyoF(meisai_ajax_search.asp)", "登録対象無し（直倉区分=[" & apintChokuKuraKubun & "]）", apblnConst_DebugMode)
	    afInsertWork_MeisaiSearch_DenpyoF = True
	    Exit Function
	End If
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WTN_発注データダウンロード] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[発注元仕入先CD]"
	xSql = xSql & ",[発注元営業所CD]"
	xSql = xSql & ",[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[伝票作成時納品日]"
	xSql = xSql & ",[発注日]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",[発注元受信伝票番号]"
	xSql = xSql & ",[直倉区分]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[発注先営業所CD]"
	xSql = xSql & ",[発注先表示名称]"
	xSql = xSql & ",[中帳合仕入先CD]"
	xSql = xSql & ",[中帳合営業所CD]"
	xSql = xSql & ",[中帳合表示名称]"
	xSql = xSql & ",[納品先企業CD]"
	xSql = xSql & ",[納品先店舗CD]"
	xSql = xSql & ",[納品先表示名称]"
	xSql = xSql & ",[発注書送信方法区分]"
	xSql = xSql & ",[ダウンロード区分]"
	xSql = xSql & ",[発注データ最終更新日時]"
	xSql = xSql & ",[最終ダウンロード日時]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & ",[N_入出荷予定伝票HF].[発注元仕入先CD]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[発注元営業所CD]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[伝票作成時納品日]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[発注日]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[納品日]"
	If apintDenpyoDivideKubun = P_CON_DENPYO_DIVIDE_KUBUN_DENPYONUMBER Then
	    xSql = xSql & ",IsNull([N_入出荷予定伝票MF].[発注元受信伝票番号],'')"
	Else
	    xSql = xSql & ",'' AS [発注元受信伝票番号]"
	End If
	xSql = xSql & "," & P_CON_CHOKU_KURA_KUBUN_CHOKUSOU & " AS [直倉区分]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[発注先仕入先CD]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[発注先営業所CD]"
	xSql = xSql & ",CASE WHEN IsNull(発注先自社管理情報.[宛先表示名称],'') = ''"
	xSql = xSql & " THEN 発注先仕入先マスタ.[仕入先名称] + ' ' + 発注先営業所マスタ.[営業所名称] "
	xSql = xSql & " ELSE 発注先自社管理情報.[宛先表示名称] END AS 発注先表示名称"
	
	
	'--*伝票分割区分による分岐を行う
	Select Case apintDenpyoDivideKubun
	Case P_CON_DENPYO_DIVIDE_KUBUN_HACCHUSAKI
	    xSql = xSql & ",0 AS [帳合先仕入先CD]"
	    xSql = xSql & ",0 AS [帳合先営業所CD]"
	    xSql = xSql & ",'' AS [中帳合表示名称]"
	    xSql = xSql & ",0 AS [納品先企業CD]"
	    xSql = xSql & ",0 AS [納品先店舗CD]"
	    xSql = xSql & ",'' AS [納品先表示名称]"
	    
	Case P_CON_DENPYO_DIVIDE_KUBUN_NAKACHOAI
	    xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先仕入先CD]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先営業所CD]"
	    xSql = xSql & ",CASE WHEN IsNull(中帳合自社管理情報.[宛先表示名称],'') = ''"
	    xSql = xSql & " THEN 中帳合仕入先マスタ.[仕入先名称] + ' ' + 中帳合営業所マスタ.[営業所名称] "
	    xSql = xSql & " ELSE 中帳合自社管理情報.[宛先表示名称] END AS 中帳合表示名称"
	    xSql = xSql & ",0 AS [納品先企業CD]"
	    xSql = xSql & ",0 AS [納品先店舗CD]"
	    xSql = xSql & ",'' AS [納品先表示名称]"
	    
	Case P_CON_DENPYO_DIVIDE_KUBUN_NOUHINSAKI
	    xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先仕入先CD]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先営業所CD]"
	    xSql = xSql & ",CASE WHEN IsNull(中帳合自社管理情報.[宛先表示名称],'') = ''"
	    xSql = xSql & " THEN 中帳合仕入先マスタ.[仕入先名称] + ' ' + 中帳合営業所マスタ.[営業所名称] "
	    xSql = xSql & " ELSE 中帳合自社管理情報.[宛先表示名称] END AS 中帳合表示名称"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[納品先企業CD]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[納品先店舗CD]"
	    xSql = xSql & ",CASE WHEN IsNull(納品先自社管理情報.[宛先表示名称],'') = ''"
	    xSql = xSql & " THEN 納品先企業マスタ.[企業名称] + ' ' + 納品先店舗マスタ.[店舗名称] "
	    xSql = xSql & " ELSE 納品先自社管理情報.[宛先表示名称] END AS 納品先表示名称"
	    
	Case P_CON_DENPYO_DIVIDE_KUBUN_DENPYONUMBER
	    xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先仕入先CD]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先営業所CD]"
	    xSql = xSql & ",CASE WHEN IsNull(中帳合自社管理情報.[宛先表示名称],'') = ''"
	    xSql = xSql & " THEN 中帳合仕入先マスタ.[仕入先名称] + ' ' + 中帳合営業所マスタ.[営業所名称] "
	    xSql = xSql & " ELSE 中帳合自社管理情報.[宛先表示名称] END AS 中帳合表示名称"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[納品先企業CD]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[納品先店舗CD]"
	    xSql = xSql & ",CASE WHEN IsNull(納品先自社管理情報.[宛先表示名称],'') = ''"
	    xSql = xSql & " THEN 納品先企業マスタ.[企業名称] + ' ' + 納品先店舗マスタ.[店舗名称] "
	    xSql = xSql & " ELSE 納品先自社管理情報.[宛先表示名称] END AS 納品先表示名称"
	End Select
	
	xSql = xSql & ",発注先発注書送信方法.[送信方法区分]"
	xSql = xSql & ",(CASE WHEN [N_入出荷予定伝票HF].[更新日付] <= 発注先ダウンロード履歴.[更新日付] "
	xSql = xSql & " THEN " & P_CON_DLKUBUN_ALREADY_DOWNLOADED
	xSql = xSql & " ELSE " & P_CON_DLKUBUN_CAN_DOWNLOAD
	xSql = xSql & " END) AS [ダウンロード区分]"
	
	xSql = xSql & ",[N_入出荷予定伝票HF].[更新日付] AS [発注データ最終更新日時]"
	xSql = xSql & ",発注先ダウンロード履歴.[更新日付] AS [最終ダウンロード日時]"

	xSql = xSql & " FROM [N_入出荷予定伝票HF] WITH(NOLOCK)"
	'====Join====
	'---N_入出荷予定伝票MF
	xSql = xSql & " LEFT JOIN [N_入出荷予定伝票MF] WITH(NOLOCK)"
	
	xSql = xSql & " ON [N_入出荷予定伝票MF].[発注元仕入先CD] = [N_入出荷予定伝票HF].[発注元仕入先CD] "
	xSql = xSql & " AND [N_入出荷予定伝票MF].[発注元仕入先買掛伝票番号] = [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] "
	xSql = xSql & " AND [N_入出荷予定伝票MF].[伝票作成時納品日] = [N_入出荷予定伝票HF].[伝票作成時納品日] "
	'--*発注先情報*--
	'---M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所【発注先自社管理情報】
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所] AS 発注先自社管理情報 WITH(NOLOCK)"
	xSql = xSql & " ON  発注先自社管理情報.[仕入先CD]     = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	xSql = xSql & " AND 発注先自社管理情報.[取引仕入先CD] = [N_入出荷予定伝票HF].[発注先仕入先CD]"
	xSql = xSql & " AND 発注先自社管理情報.[取引営業所CD] = [N_入出荷予定伝票HF].[発注先営業所CD]"
	'---M_仕入先【発注先仕入先マスタ】
	xSql = xSql & " LEFT JOIN [M_仕入先] AS 発注先仕入先マスタ WITH(NOLOCK)"
	xSql = xSql & " ON 発注先仕入先マスタ.[仕入先CD] = [N_入出荷予定伝票HF].[発注先仕入先CD] "
	'---M_仕入先営業所【発注先営業所マスタ】
	xSql = xSql & " LEFT JOIN [M_仕入先営業所] AS 発注先営業所マスタ WITH(NOLOCK)"
	xSql = xSql & " ON  発注先営業所マスタ.[仕入先CD]       = [N_入出荷予定伝票HF].[発注先仕入先CD]"
	xSql = xSql & " AND 発注先営業所マスタ.[営業所CD]       = [N_入出荷予定伝票HF].[発注先営業所CD]"
	'---M_仕入先発注_発注書送信方法【発注先発注書送信方法】
	xSql = xSql & " LEFT JOIN [M_仕入先発注_発注書送信方法] AS 発注先発注書送信方法 WITH(NOLOCK)"
	xSql = xSql & " ON  発注先発注書送信方法.[発注元仕入先CD]    = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	xSql = xSql & " AND 発注先発注書送信方法.[発注元営業所CD]    = [N_入出荷予定伝票HF].[発注元営業所CD]"
	xSql = xSql & " AND 発注先発注書送信方法.[発注先仕入先CD]    = [N_入出荷予定伝票HF].[発注先仕入先CD]"
	xSql = xSql & " AND 発注先発注書送信方法.[発注先営業所CD]    = [N_入出荷予定伝票HF].[発注先営業所CD]"
	'---N_入出荷予定伝票HF_ダウンロード履歴【発注先ダウンロード履歴】
	xSql = xSql & " LEFT JOIN [N_入出荷予定伝票HF_ダウンロード履歴] AS 発注先ダウンロード履歴 WITH(NOLOCK)"
	xSql = xSql & " ON  発注先ダウンロード履歴.[発注元仕入先CD]           = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	xSql = xSql & " AND 発注先ダウンロード履歴.[発注元仕入先買掛伝票番号] = [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND 発注先ダウンロード履歴.[伝票作成時納品日]         = [N_入出荷予定伝票HF].[伝票作成時納品日]"
	
	If apstrShiiresakiCodeFrom <> "" Or apstrShiiresakiCodeTo <> "" Or apstrShiiresakiCode <> "" Then
	'--*仕入先CDが指定されている場合
	    '---M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所
	    xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] WITH(NOLOCK)"
	    xSql = xSql & " ON  [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[仕入先CD]     = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	    xSql = xSql & " AND [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先CD] = [N_入出荷予定伝票HF].[発注先仕入先CD]"
	End If
	
	
	If apintDenpyoDivideKubun <> P_CON_DENPYO_DIVIDE_KUBUN_HACCHUSAKI Then
	    '--*中帳合情報（伝票分割区分が"発注先単位"以外の場合）*--
	    '---M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所【中帳合自社管理情報】
	    xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所] AS 中帳合自社管理情報 WITH(NOLOCK)"
	    xSql = xSql & " ON  中帳合自社管理情報.[仕入先CD]     = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	    xSql = xSql & " AND 中帳合自社管理情報.[取引仕入先CD] = [N_入出荷予定伝票MF].[帳合先仕入先CD]"
	    xSql = xSql & " AND 中帳合自社管理情報.[取引営業所CD] = [N_入出荷予定伝票MF].[帳合先営業所CD]"
	    '---M_仕入先【中帳合仕入先マスタ】
	    xSql = xSql & " LEFT JOIN [M_仕入先] AS 中帳合仕入先マスタ WITH(NOLOCK)"
	    xSql = xSql & " ON  中帳合仕入先マスタ.[仕入先CD]       = [N_入出荷予定伝票MF].[帳合先仕入先CD]"
	    '---M_仕入先営業所【中帳合営業所マスタ】
	    xSql = xSql & " LEFT JOIN [M_仕入先営業所] AS 中帳合営業所マスタ WITH(NOLOCK)"
	    xSql = xSql & " ON  中帳合営業所マスタ.[仕入先CD]       = [N_入出荷予定伝票MF].[帳合先仕入先CD]"
	    xSql = xSql & " AND 中帳合営業所マスタ.[営業所CD]       = [N_入出荷予定伝票MF].[帳合先営業所CD]"
	End If
	Select Case apintDenpyoDivideKubun
	Case P_CON_DENPYO_DIVIDE_KUBUN_NOUHINSAKI, P_CON_DENPYO_DIVIDE_KUBUN_DENPYONUMBER
	    '--*納品先情報（伝票分割区分が"納品先単位"・"伝票番号"の場合）*--
	    '---M_自社管理情報_仕入先ﾕｰｻﾞ_取引店舗【納品先自社管理情報】
	    xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗] AS 納品先自社管理情報 WITH(NOLOCK)"
	    xSql = xSql & " ON  納品先自社管理情報.[仕入先CD]   = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	    xSql = xSql & " AND 納品先自社管理情報.[企業CD]     = [N_入出荷予定伝票MF].[納品先企業CD]"
	    xSql = xSql & " AND 納品先自社管理情報.[店舗CD]     = [N_入出荷予定伝票MF].[納品先店舗CD]"
	    '---M_企業【納品先企業マスタ】
	    xSql = xSql & " LEFT JOIN [M_企業] AS 納品先企業マスタ WITH(NOLOCK)"
	    xSql = xSql & " ON 納品先企業マスタ.[企業CD] = [N_入出荷予定伝票MF].[納品先企業CD] "
	    '---M_店舗【納品先店舗マスタ】
	    xSql = xSql & " LEFT JOIN [M_店舗] AS 納品先店舗マスタ WITH(NOLOCK)"
	    xSql = xSql & " ON  納品先店舗マスタ.[企業CD]       = [N_入出荷予定伝票MF].[納品先企業CD]"
	    xSql = xSql & " AND 納品先店舗マスタ.[店舗CD]       = [N_入出荷予定伝票MF].[納品先店舗CD]"
	End Select
	
	'====Where====
	xSql = xSql & " WHERE [N_入出荷予定伝票HF].[発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	xSql = xSql & " AND [N_入出荷予定伝票HF].[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		            'ﾛｸﾞｵﾝ営業所CD, numeric(3, 0)
	
	'--**伝票番号が「値指定」Or「複数指定」の場合は伝票番号の条件のみで絞り込み**--
	If apintDenpyoNumberMethod = G_CON_SHITEI_METHOD_VALUE And apstrDenpyoNumberFrom <> "" Then
	    xSql = xSql & " AND [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] = ?"
	    Call xParameterList.AddVarchar(apstrDenpyoNumberFrom, 18)	        '発注元仕入先買掛伝票番号, varchar(18)
	ElseIf apintDenpyoNumberMethod = G_CON_SHITEI_METHOD_MULTIPLE And apstrDenpyoNumber <> "" Then
	    xArray = Split(apstrDenpyoNumber, vbLf)
	        xSql = xSql & " AND [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] IN ("
	        For xIdx = 0 To UBound(xArray)
		        If xIdx > 0 Then
			        xSql = xSql & ", ?"
		        Else
			        xSql = xSql & "?"
		        End If
		        Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 18)	        '発注元仕入先買掛伝票番号, varchar(18)
	        Next
	        xSql = xSql & ")"
	Else
	'--**それ以外の場合はすべての条件を加味して絞り込み**--
	
        If aplngHacchumotoShiiresakiCd <> 0 Then
	    '--*中帳合（発注元仕入先）が選択されている場合 
	        xSql = xSql & " AND [N_入出荷予定伝票MF].[帳合先仕入先CD] = ? "
	        Call xParameterList.AddNumeric(cfIIf(aplngHacchumotoShiiresakiCd=-1,0,aplngHacchumotoShiiresakiCd), 8, 0)		'発注元仕入先CD, numeric(8, 0)
	    End If
	    If aplngKigyoCd <> 0 Then
	    '--*企業が選択されている場合
	        xSql = xSql & " AND [N_入出荷予定伝票MF].[納品先企業CD] = ? "
	        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		                '納品先企業CD, numeric(8, 0)
	    End If
	    If aplngTenpoCd <> 0 Then
	    '--*店舗が選択されている場合
	        xSql = xSql & " AND [N_入出荷予定伝票MF].[納品先店舗CD] = ? "
	        Call xParameterList.AddNumeric(aplngTenpoCd, 8, 0)		                '納品先店舗CD, numeric(8, 0)
	    End If
	    If apintShiteiDateKubun = P_CON_SHITEI_DATE_HACCHU Then
	    '【発注日】選択時
	        If apintDateRangeKubun = P_CON_DATE_RANGE_KUBUN_A_DAY Then
	        '---*単日指定の場合
                xSql = xSql & " AND [N_入出荷予定伝票HF].[発注日] = ? "
	            Call xParameterList.AddVarchar(apdateShiteiDateFrom, 10)		            '発注日, varchar(10)
	        Else
	        '---*範囲指定の場合
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[発注日] >= ? "
	            Call xParameterList.AddVarchar(apdateShiteiDateFrom, 10)		            '発注日, varchar(10)
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[発注日] <= ? "
	            Call xParameterList.AddVarchar(apdateShiteiDateTo, 10)		                '発注日, varchar(10)
	        End If
	    Else
	    '【納品日】選択時
	        If apintDateRangeKubun = P_CON_DATE_RANGE_KUBUN_A_DAY Then
	        '---*単日指定の場合
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[納品日] = ? "
	            Call xParameterList.AddVarchar(apdateShiteiDateFrom, 10)		            '納品日, varchar(10)
	        Else
	        '---*範囲指定の場合
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[納品日] >= ? "
	            Call xParameterList.AddVarchar(apdateShiteiDateFrom, 10)		            '納品日, varchar(10)
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[納品日] <= ? "
	            Call xParameterList.AddVarchar(apdateShiteiDateTo, 10)		                '納品日, varchar(10)
	        End If
    	
	    End If
	    '--*仕入先コードが指定されている場合
	    Select Case apintShiiresakiCodeMethod
	        Case G_CON_SHITEI_METHOD_VALUE
	            If apstrShiiresakiCodeFrom <> "" Then
	                xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_入出荷予定伝票HF].[発注先仕入先CD])) = ?"
	                Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)	'取引仕入先自社管理CD, varchar(20)
	            End If
	        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
	            If apstrShiiresakiCodeFrom <> "" Then
	                xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_入出荷予定伝票HF].[発注先仕入先CD])) LIKE ?"
	                Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom & "%", 21)	'取引仕入先自社管理CD, varchar(20)
	            End If
	        Case G_CON_SHITEI_METHOD_RANGE
	            If apstrShiiresakiCodeFrom <> "" Then
	                xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_入出荷予定伝票HF].[発注先仕入先CD])) >= ?"
	                Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)	'取引仕入先自社管理CD, varchar(20)
	            End If
	            If apstrShiiresakiCodeTo <> "" Then
	                xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_入出荷予定伝票HF].[発注先仕入先CD])) <= ?"
	                Call xParameterList.AddVarchar(apstrShiiresakiCodeTo, 20)	'取引仕入先自社管理CD, varchar(20)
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
		                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)	'取引仕入先自社管理CD, varchar(20)
	                Next
	                xSql = xSql & ")"
	            End If
	    End Select
    	
	    '--*仕入先名が指定されている場合
	    If apstrShiiresakiName <> "" Then
	        xSql = xSql & " AND ( 発注先仕入先マスタ.[仕入先名称] LIKE ? "
	        xSql = xSql & " OR 発注先仕入先マスタ.[仕入先ｶﾅ名称] LIKE ? "
	        xSql = xSql & " OR 発注先仕入先マスタ.[仕入先略称] LIKE ? ) "
	        Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)		'仕入先名称, varchar(52)
	        Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)		'仕入先名称, varchar(52)
	        Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)		'仕入先名称, varchar(52)
	    End If
    	
	    '--*伝票番号が指定されている場合
	    Select Case apintDenpyoNumberMethod
	    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
	        If apstrDenpyoNumberFrom <> "" Then
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] LIKE ?"
	            Call xParameterList.AddVarchar(apstrDenpyoNumberFrom & "%", 19)	    '発注元仕入先買掛伝票番号, varchar(18)
	        End If
	    Case G_CON_SHITEI_METHOD_RANGE
	        If apstrDenpyoNumberFrom <> "" Then
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] >= ?"
	            Call xParameterList.AddVarchar(apstrDenpyoNumberFrom, 18)	        '発注元仕入先買掛伝票番号, varchar(18)
	        End If
	        If apstrDenpyoNumberTo <> "" Then
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] <= ?"
	            Call xParameterList.AddVarchar(apstrDenpyoNumberTo, 18)	            '発注元仕入先買掛伝票番号, varchar(18)
	        End If
	    End Select
    	
	    If apintDownLoadFlg = P_CON_DOWNLOAD_OFF Then
	    '--*「ダウンロード済データを含む」にチェックが無い場合
	        xSql = xSql & " AND (発注先ダウンロード履歴.[更新日付] IS NULL OR [N_入出荷予定伝票HF].[更新日付] > 発注先ダウンロード履歴.[更新日付])"
	    End If
	
	End If
	
	'====Group By====
	xSql = xSql & " GROUP BY"
	xSql = xSql & " [N_入出荷予定伝票HF].[発注元仕入先CD]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[発注元営業所CD]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[発注先仕入先CD]"
	xSql = xSql & ",発注先自社管理情報.[宛先表示名称]"
	xSql = xSql & ",発注先仕入先マスタ.[仕入先名称]"
	xSql = xSql & ",発注先営業所マスタ.[営業所名称]"
	xSql = xSql & ",発注先発注書送信方法.[送信方法区分]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[納品日]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[更新日付]"
	xSql = xSql & ",発注先ダウンロード履歴.[更新日付]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[伝票作成時納品日]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[発注先営業所CD]"
	xSql = xSql & ",[N_入出荷予定伝票HF].[発注日]"
	'--*伝票分割区分による分岐を行う
	Select Case apintDenpyoDivideKubun
	Case P_CON_DENPYO_DIVIDE_KUBUN_HACCHUSAKI
	Case P_CON_DENPYO_DIVIDE_KUBUN_NAKACHOAI
	    xSql = xSql & ",中帳合自社管理情報.[宛先表示名称]"
	    xSql = xSql & ",中帳合仕入先マスタ.[仕入先名称]"
	    xSql = xSql & ",中帳合営業所マスタ.[営業所名称]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先仕入先CD]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先営業所CD]"
	Case P_CON_DENPYO_DIVIDE_KUBUN_NOUHINSAKI
	    xSql = xSql & ",中帳合自社管理情報.[宛先表示名称]"
	    xSql = xSql & ",中帳合仕入先マスタ.[仕入先名称]"
	    xSql = xSql & ",中帳合営業所マスタ.[営業所名称]"
	    xSql = xSql & ",納品先自社管理情報.[宛先表示名称]"
	    xSql = xSql & ",納品先企業マスタ.[企業名称]"
	    xSql = xSql & ",納品先店舗マスタ.[店舗名称]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先仕入先CD]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先営業所CD]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[納品先企業CD]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[納品先店舗CD]"
	Case P_CON_DENPYO_DIVIDE_KUBUN_DENPYONUMBER
	    xSql = xSql & ",中帳合自社管理情報.[宛先表示名称]"
	    xSql = xSql & ",中帳合仕入先マスタ.[仕入先名称]"
	    xSql = xSql & ",中帳合営業所マスタ.[営業所名称]"
	    xSql = xSql & ",納品先自社管理情報.[宛先表示名称]"
	    xSql = xSql & ",納品先企業マスタ.[企業名称]"
	    xSql = xSql & ",納品先店舗マスタ.[店舗名称]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先仕入先CD]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先営業所CD]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[納品先企業CD]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[納品先店舗CD]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[発注元受信伝票番号]"
	End Select
	
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch_DenpyoF(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertWork_MeisaiSearch_DenpyoF = True
	
End Function


Function afInsertWork_MeisaiSearch_HacchuF()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_HacchuF
'*  機能概要    : 検索結果をワークテーブルに登録（N_発注Fのデータ）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 直倉区分が"直送のみ"の場合
'*                発注日指定、伝票番号指定の検索の場合は登録不要
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	
	afInsertWork_MeisaiSearch_HacchuF = False
	
	If apintChokuKuraKubun = P_CON_CHOKU_KURA_KUBUN_CHOKUSOU Then
	    Call csOutputLogDebug("afInsertWork_MeisaiSearch_HacchuF(meisai_ajax_search.asp)", "登録対象なし（直倉区分=[" & apintChokuKuraKubun & "]）", apblnConst_DebugMode)
	    afInsertWork_MeisaiSearch_HacchuF = True
	    Exit Function
	End If
	
	If apintShiteiDateKubun = P_CON_SHITEI_DATE_HACCHU Then
	    Call csOutputLogDebug("afInsertWork_MeisaiSearch_HacchuF(meisai_ajax_search.asp)", "登録対象なし（発注日指定検索）", apblnConst_DebugMode)
	    afInsertWork_MeisaiSearch_HacchuF = True
	    Exit Function
	End If
	
	If apstrDenpyoNumberFrom <> "" Or apstrDenpyoNumberTo <> "" Or apstrDenpyoNumber <> "" Then
	    Call csOutputLogDebug("afInsertWork_MeisaiSearch_HacchuF(meisai_ajax_search.asp)", "登録対象なし（伝票番号指定検索）", apblnConst_DebugMode)
	    afInsertWork_MeisaiSearch_HacchuF = True
	    Exit Function
	End If
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WTN_発注データダウンロード] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[発注元仕入先CD]"
	xSql = xSql & ",[発注元営業所CD]"
	xSql = xSql & ",[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[伝票作成時納品日]"
	xSql = xSql & ",[発注日]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",[発注元受信伝票番号]"
	xSql = xSql & ",[直倉区分]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[発注先営業所CD]"
	xSql = xSql & ",[発注先表示名称]"
	xSql = xSql & ",[中帳合仕入先CD]"
	xSql = xSql & ",[中帳合営業所CD]"
	xSql = xSql & ",[中帳合表示名称]"
	xSql = xSql & ",[納品先企業CD]"
	xSql = xSql & ",[納品先店舗CD]"
	xSql = xSql & ",[納品先表示名称]"
	xSql = xSql & ",[発注書送信方法区分]"
	xSql = xSql & ",[ダウンロード区分]"
	xSql = xSql & ",[発注データ最終更新日時]"
	xSql = xSql & ",[最終ダウンロード日時]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & ",[N_発注F].[発注元仕入先CD]"
	xSql = xSql & ",[N_発注F].[発注元営業所CD]"
	xSql = xSql & ",'' AS [発注元仕入先買掛伝票番号]"
	xSql = xSql & ",'' AS [伝票作成時納品日]"
	xSql = xSql & ",'' AS [発注日]"
	xSql = xSql & ",[N_発注F].[納品日]"
	If apintDenpyoDivideKubun = P_CON_DENPYO_DIVIDE_KUBUN_DENPYONUMBER Then
	    xSql = xSql & ",IsNull([N_発注F].[発注元受信伝票番号],'')"
	Else
	    xSql = xSql & ",'' AS [発注元受信伝票番号]"
	End If
	xSql = xSql & ",[N_発注F].[直倉区分]"
	xSql = xSql & ",[N_発注F].[発注先仕入先CD]"
	xSql = xSql & ",IsNull(店舗別発注先.[発注先営業所CD],基本発注先.[発注先営業所CD]) AS [発注先営業所CD]"
	xSql = xSql & ",CASE WHEN IsNull(発注先自社管理情報.[宛先表示名称],'') = ''"
	xSql = xSql & " THEN 発注先仕入先マスタ.[仕入先名称] + ' ' + 発注先営業所マスタ.[営業所名称] "
	xSql = xSql & " ELSE 発注先自社管理情報.[宛先表示名称] END AS 発注先表示名称"
	
	'--*伝票分割区分による分岐を行う
	Select Case apintDenpyoDivideKubun
	Case P_CON_DENPYO_DIVIDE_KUBUN_HACCHUSAKI
	    xSql = xSql & ",0 AS [帳合先仕入先CD]"
	    xSql = xSql & ",0 AS [帳合先営業所CD]"
	    xSql = xSql & ",'' AS [中帳合表示名称]"
	    xSql = xSql & ",0 AS [納品先企業CD]"
	    xSql = xSql & ",0 AS [納品先店舗CD]"
	    xSql = xSql & ",'' AS [納品先表示名称]"
	    
	Case P_CON_DENPYO_DIVIDE_KUBUN_NAKACHOAI
	    xSql = xSql & ",IsNull(中帳合設定.[発注元仕入先CD],0) AS [中帳合仕入先CD]"
	    xSql = xSql & ",IsNull(中帳合設定.[発注元営業所CD],0) AS [中帳合営業所CD]"
	    xSql = xSql & ",CASE WHEN IsNull(中帳合自社管理情報.[宛先表示名称],'') = ''"
	    xSql = xSql & " THEN 中帳合仕入先マスタ.[仕入先名称] + ' ' + 中帳合営業所マスタ.[営業所名称] "
	    xSql = xSql & " ELSE 中帳合自社管理情報.[宛先表示名称] END AS 中帳合表示名称"
	    xSql = xSql & ",0 AS [納品先企業CD]"
	    xSql = xSql & ",0 AS [納品先店舗CD]"
	    xSql = xSql & ",'' AS [納品先表示名称]"
	    
	Case P_CON_DENPYO_DIVIDE_KUBUN_NOUHINSAKI
	    xSql = xSql & ",IsNull(中帳合設定.[発注元仕入先CD],0) AS [中帳合仕入先CD]"
	    xSql = xSql & ",IsNull(中帳合設定.[発注元営業所CD],0) AS [中帳合営業所CD]"
	    xSql = xSql & ",CASE WHEN IsNull(中帳合自社管理情報.[宛先表示名称],'') = ''"
	    xSql = xSql & " THEN 中帳合仕入先マスタ.[仕入先名称] + ' ' + 中帳合営業所マスタ.[営業所名称] "
	    xSql = xSql & " ELSE 中帳合自社管理情報.[宛先表示名称] END AS 中帳合表示名称"
	    xSql = xSql & ",[N_発注F].[納品先企業CD]"
	    xSql = xSql & ",[N_発注F].[納品先店舗CD]"
	    xSql = xSql & ",CASE WHEN IsNull(納品先自社管理情報.[宛先表示名称],'') = ''"
	    xSql = xSql & " THEN 納品先企業マスタ.[企業名称] + ' ' + 納品先店舗マスタ.[店舗名称] "
	    xSql = xSql & " ELSE 納品先自社管理情報.[宛先表示名称] END AS 納品先表示名称"
	    
	Case P_CON_DENPYO_DIVIDE_KUBUN_DENPYONUMBER
	    xSql = xSql & ",IsNull(中帳合設定.[発注元仕入先CD],0) AS [中帳合仕入先CD]"
	    xSql = xSql & ",IsNull(中帳合設定.[発注元営業所CD],0) AS [中帳合営業所CD]"
	    xSql = xSql & ",CASE WHEN IsNull(中帳合自社管理情報.[宛先表示名称],'') = ''"
	    xSql = xSql & " THEN 中帳合仕入先マスタ.[仕入先名称] + ' ' + 中帳合営業所マスタ.[営業所名称] "
	    xSql = xSql & " ELSE 中帳合自社管理情報.[宛先表示名称] END AS 中帳合表示名称"
	    xSql = xSql & ",[N_発注F].[納品先企業CD]"
	    xSql = xSql & ",[N_発注F].[納品先店舗CD]"
	    xSql = xSql & ",CASE WHEN IsNull(納品先自社管理情報.[宛先表示名称],'') = ''"
	    xSql = xSql & " THEN 納品先企業マスタ.[企業名称] + ' ' + 納品先店舗マスタ.[店舗名称] "
	    xSql = xSql & " ELSE 納品先自社管理情報.[宛先表示名称] END AS 納品先表示名称"
	End Select
	xSql = xSql & ",発注先発注書送信方法.[送信方法区分]"
	xSql = xSql & ",(CASE WHEN Max([N_発注F].[更新日付]) <= Max(発注先ダウンロード履歴.[更新日付]) "
	xSql = xSql & " THEN " & P_CON_DLKUBUN_ALREADY_DOWNLOADED
	xSql = xSql & " ELSE " & P_CON_DLKUBUN_CAN_DOWNLOAD
	xSql = xSql & " END) AS [ダウンロード区分]"
	
	
	xSql = xSql & ",Max([N_発注F].[更新日付]) AS [発注データ最終更新日時]"
	xSql = xSql & ",Max(発注先ダウンロード履歴.[更新日付]) AS [最終ダウンロード日時]"
	
	xSql = xSql & " FROM [N_発注F] WITH(NOLOCK)"
	
	'====Join====
	'--*発注先情報*--
	'---M_仕入先発注_発注先選択【基本発注先】
	xSql = xSql & " LEFT JOIN [M_仕入先発注_発注先選択] AS 基本発注先 WITH(NOLOCK)"
	xSql = xSql & " ON  基本発注先.[発注元仕入先CD] = [N_発注F].[発注元仕入先CD]"
	xSql = xSql & " AND 基本発注先.[発注元営業所CD] = [N_発注F].[発注元営業所CD]"
	xSql = xSql & " AND 基本発注先.[納品先企業CD] = 0"
	xSql = xSql & " AND 基本発注先.[納品先店舗CD] = 0"
	xSql = xSql & " AND 基本発注先.[発注先仕入先CD] = [N_発注F].[発注先仕入先CD]"
	xSql = xSql & " AND 基本発注先.[発注不可フラグ] = 0"
	'---M_仕入先発注_発注先選択【店舗別発注先】
	xSql = xSql & " LEFT JOIN [M_仕入先発注_発注先選択] AS 店舗別発注先 WITH(NOLOCK)"
	xSql = xSql & " ON  店舗別発注先.[発注元仕入先CD] = [N_発注F].[発注元仕入先CD]"
	xSql = xSql & " AND 店舗別発注先.[発注元営業所CD] = [N_発注F].[発注元営業所CD]"
	xSql = xSql & " AND 店舗別発注先.[納品先企業CD]   = [N_発注F].[納品先企業CD]"
	xSql = xSql & " AND 店舗別発注先.[納品先店舗CD]   = [N_発注F].[納品先店舗CD]"
	xSql = xSql & " AND 店舗別発注先.[発注先仕入先CD] = [N_発注F].[発注先仕入先CD]"
	xSql = xSql & " AND 店舗別発注先.[発注不可フラグ] = 0"
	'---M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所【発注先自社管理情報】
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所] AS 発注先自社管理情報 WITH(NOLOCK)"
	xSql = xSql & " ON  発注先自社管理情報.[仕入先CD]     = [N_発注F].[発注元仕入先CD]"
	xSql = xSql & " AND 発注先自社管理情報.[取引仕入先CD] = [N_発注F].[発注先仕入先CD]"
	xSql = xSql & " AND 発注先自社管理情報.[取引営業所CD] = IsNull(店舗別発注先.[発注先営業所CD],基本発注先.[発注先営業所CD]) "
	'---M_仕入先【発注先仕入先マスタ】
	xSql = xSql & " LEFT JOIN [M_仕入先] AS 発注先仕入先マスタ WITH(NOLOCK)"
	xSql = xSql & " ON 発注先仕入先マスタ.[仕入先CD] = [N_発注F].[発注先仕入先CD] "
	'---M_仕入先営業所【発注先営業所マスタ】
	xSql = xSql & " LEFT JOIN [M_仕入先営業所] AS 発注先営業所マスタ WITH(NOLOCK)"
	xSql = xSql & " ON  発注先営業所マスタ.[仕入先CD]       = [N_発注F].[発注先仕入先CD]"
	xSql = xSql & " AND 発注先営業所マスタ.[営業所CD]       = IsNull(店舗別発注先.[発注先営業所CD],基本発注先.[発注先営業所CD]) "
	
	'---M_仕入先発注_発注書送信方法【発注先発注書送信方法】
	xSql = xSql & " LEFT JOIN [M_仕入先発注_発注書送信方法] AS 発注先発注書送信方法 WITH(NOLOCK)"
	xSql = xSql & " ON  発注先発注書送信方法.[発注元仕入先CD]    = [N_発注F].[発注元仕入先CD]"
	xSql = xSql & " AND 発注先発注書送信方法.[発注元営業所CD]    = [N_発注F].[発注元営業所CD]"
	xSql = xSql & " AND 発注先発注書送信方法.[発注先仕入先CD]    = [N_発注F].[発注先仕入先CD]"
	xSql = xSql & " AND 発注先発注書送信方法.[発注先営業所CD]    = IsNull(店舗別発注先.[発注先営業所CD],基本発注先.[発注先営業所CD]) "
	
	If apstrShiiresakiCodeFrom <> "" Or apstrShiiresakiCodeTo <> "" Or apstrShiiresakiCode <> "" Then
	'--*仕入先CDが指定されている場合
	    '---M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所
	    xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] WITH(NOLOCK)"
	    xSql = xSql & " ON  [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[仕入先CD]     = [N_発注F].[発注元仕入先CD]"
	    xSql = xSql & " AND [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先CD] = [N_発注F].[発注先仕入先CD]"
	End If
	
	
	If apintDenpyoDivideKubun <> P_CON_DENPYO_DIVIDE_KUBUN_HACCHUSAKI Then
	    '--*中帳合情報*--
	    '---M_仕入先発注_発注先選択【中帳合設定】
	    xSql = xSql & " LEFT JOIN [M_仕入先発注_発注先選択] AS 中帳合設定 WITH(NOLOCK)"
	    xSql = xSql & " ON  中帳合設定.[発注先仕入先CD] = [N_発注F].[発注元仕入先CD]"
	    xSql = xSql & " AND 中帳合設定.[発注先営業所CD] = [N_発注F].[発注元営業所CD]"
	    xSql = xSql & " AND 中帳合設定.[納品先企業CD]   = [N_発注F].[納品先企業CD]"
	    xSql = xSql & " AND 中帳合設定.[納品先店舗CD]   = [N_発注F].[納品先店舗CD]"
	    xSql = xSql & " AND 中帳合設定.[発注不可フラグ] = 0"
	    '---M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所【中帳合自社管理情報】
	    xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所] AS 中帳合自社管理情報 WITH(NOLOCK)"
	    xSql = xSql & " ON  中帳合自社管理情報.[仕入先CD]     = [N_発注F].[発注元仕入先CD]"
	    xSql = xSql & " AND 中帳合自社管理情報.[取引仕入先CD] = 中帳合設定.[発注元仕入先CD]"
	    xSql = xSql & " AND 中帳合自社管理情報.[取引営業所CD] = 中帳合設定.[発注元営業所CD]"
	    '---M_仕入先【中帳合仕入先マスタ】
	    xSql = xSql & " LEFT JOIN [M_仕入先] AS 中帳合仕入先マスタ WITH(NOLOCK)"
	    xSql = xSql & " ON  中帳合仕入先マスタ.[仕入先CD]       = 中帳合設定.[発注元仕入先CD]"
	    '---M_仕入先営業所【中帳合営業所マスタ】
	    xSql = xSql & " LEFT JOIN [M_仕入先営業所] AS 中帳合営業所マスタ WITH(NOLOCK)"
	    xSql = xSql & " ON  中帳合営業所マスタ.[仕入先CD]       = 中帳合設定.[発注元仕入先CD]"
	    xSql = xSql & " AND 中帳合営業所マスタ.[営業所CD]       = 中帳合設定.[発注元営業所CD]"
	End If
	
	Select Case apintDenpyoDivideKubun
	Case P_CON_DENPYO_DIVIDE_KUBUN_NOUHINSAKI, P_CON_DENPYO_DIVIDE_KUBUN_DENPYONUMBER	
	    '--*納品先情報*--
	    '---M_自社管理情報_仕入先ﾕｰｻﾞ_取引店舗【納品先自社管理情報】
	    xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗] AS 納品先自社管理情報 WITH(NOLOCK)"
	    xSql = xSql & " ON  納品先自社管理情報.[仕入先CD]   = [N_発注F].[発注元仕入先CD]"
	    xSql = xSql & " AND 納品先自社管理情報.[企業CD]     = [N_発注F].[納品先企業CD]"
	    xSql = xSql & " AND 納品先自社管理情報.[店舗CD]     = [N_発注F].[納品先店舗CD]"
	    '---M_企業【納品先企業マスタ】
	    xSql = xSql & " LEFT JOIN [M_企業] AS 納品先企業マスタ WITH(NOLOCK)"
	    xSql = xSql & " ON 納品先企業マスタ.[企業CD] = [N_発注F].[納品先企業CD]"
	    '---M_店舗【納品先店舗マスタ】
	    xSql = xSql & " LEFT JOIN [M_店舗] AS 納品先店舗マスタ WITH(NOLOCK)"
	    xSql = xSql & " ON  納品先店舗マスタ.[企業CD]       = [N_発注F].[納品先企業CD]"
	    xSql = xSql & " AND 納品先店舗マスタ.[店舗CD]       = [N_発注F].[納品先店舗CD]"
	End Select
	
	'---N_発注F_ダウンロード履歴【発注先ダウンロード履歴】
	xSql = xSql & " LEFT JOIN [N_発注F_ダウンロード履歴] AS 発注先ダウンロード履歴 WITH(NOLOCK)"
	xSql = xSql & " ON  発注先ダウンロード履歴.[発注元仕入先CD]       = [N_発注F].[発注元仕入先CD]"
	xSql = xSql & " AND 発注先ダウンロード履歴.[発注元営業所CD]       = [N_発注F].[発注元営業所CD]"
	xSql = xSql & " AND 発注先ダウンロード履歴.[発注先仕入先CD]       = [N_発注F].[発注先仕入先CD]"
	xSql = xSql & " AND 発注先ダウンロード履歴.[納品日]               = [N_発注F].[納品日]"
	If apintDenpyoDivideKubun <> P_CON_DENPYO_DIVIDE_KUBUN_HACCHUSAKI Then
	    xSql = xSql & " AND 発注先ダウンロード履歴.[中帳合仕入先CD]   = IsNull(中帳合設定.[発注元仕入先CD],0)"
	    xSql = xSql & " AND 発注先ダウンロード履歴.[中帳合営業所CD]   = IsNull(中帳合設定.[発注元営業所CD],0)"
	End If
	Select Case apintDenpyoDivideKubun
	Case P_CON_DENPYO_DIVIDE_KUBUN_NOUHINSAKI, P_CON_DENPYO_DIVIDE_KUBUN_DENPYONUMBER
	    xSql = xSql & " AND 発注先ダウンロード履歴.[納品先企業CD]     = [N_発注F].[納品先企業CD]"
	    xSql = xSql & " AND 発注先ダウンロード履歴.[納品先店舗CD]     = [N_発注F].[納品先店舗CD]"
	End Select
	If apintDenpyoDivideKubun = P_CON_DENPYO_DIVIDE_KUBUN_DENPYONUMBER Then
	    xSql = xSql & " AND 発注先ダウンロード履歴.[発注元受信伝票番号]     = [N_発注F].[発注元受信伝票番号]"
	End If
	
	
	'====Where====
	xSql = xSql & " WHERE [N_発注F].[発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	xSql = xSql & " AND [N_発注F].[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		            'ﾛｸﾞｵﾝ営業所CD, numeric(3, 0)
	xSql = xSql & " AND [N_発注F].[直倉区分] = " & P_CON_CHOKU_KURA_KUBUN_KURADASHI
	'発注先営業所設定があるデータのみ抽出
	xSql = xSql & " AND (店舗別発注先.[発注先営業所CD] IS NOT NULL OR 基本発注先.[発注先営業所CD] IS NOT NULL) "
	If aplngHacchumotoShiiresakiCd > 0 Then
	'--*中帳合（発注元仕入先）が選択されている場合
	    xSql = xSql & " AND EXISTS ("
	    xSql = xSql & " SELECT * FROM [M_仕入先発注_発注先選択] WITH(NOLOCK)"
	    xSql = xSql & " WHERE [M_仕入先発注_発注先選択].[発注先仕入先CD] = [N_発注F].[発注元仕入先CD] "
	    xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注先営業所CD] = [N_発注F].[発注元営業所CD] "
	    xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先企業CD] = [N_発注F].[納品先企業CD] "
	    xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先店舗CD] = [N_発注F].[納品先店舗CD]  "
	    xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注元仕入先CD] = ? ) "
	    Call xParameterList.AddNumeric(aplngHacchumotoShiiresakiCd, 8, 0)		'発注元仕入先CD, numeric(8, 0)
	ElseIf aplngHacchumotoShiiresakiCd = -1 Then
	 '--*「中帳合（発注元仕入先）なし」が選択されている場合
	    xSql = xSql & " AND NOT EXISTS ("
	    xSql = xSql & " SELECT * FROM [M_仕入先発注_発注先選択] WITH(NOLOCK)"
	    xSql = xSql & " WHERE [M_仕入先発注_発注先選択].[発注先仕入先CD] = [N_発注F].[発注元仕入先CD] "
	    xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注先営業所CD] = [N_発注F].[発注元営業所CD] "
	    xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先企業CD] = [N_発注F].[納品先企業CD] "
	    xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先店舗CD] = [N_発注F].[納品先店舗CD] ) "
	End If
	If aplngKigyoCd <> 0 Then
	'--*企業が選択されている場合
	    xSql = xSql & " AND [N_発注F].[納品先企業CD] = ? "
	    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		                '納品先企業CD, numeric(8, 0)
	End If
	If aplngTenpoCd <> 0 Then
	'--*店舗が選択されている場合
	    xSql = xSql & " AND [N_発注F].[納品先店舗CD] = ? "
	    Call xParameterList.AddNumeric(aplngTenpoCd, 8, 0)		                '納品先店舗CD, numeric(8, 0)
	End If
	
	If apintShiteiDateKubun = P_CON_SHITEI_DATE_NOUHIN Then
	'--*納品日が選択されている場合
	    If apintDateRangeKubun = P_CON_DATE_RANGE_KUBUN_A_DAY Then
	    '---*単日指定の場合
	        xSql = xSql & " AND [N_発注F].[納品日] = ? "
	        Call xParameterList.AddVarchar(apdateShiteiDateFrom, 10)		            '納品日, varchar(10)
	    Else
	    '---*範囲指定の場合
	        xSql = xSql & " AND [N_発注F].[納品日] >= ? "
	        Call xParameterList.AddVarchar(apdateShiteiDateFrom, 10)		            '納品日, varchar(10)
	        xSql = xSql & " AND [N_発注F].[納品日] <= ? "
	        Call xParameterList.AddVarchar(apdateShiteiDateTo, 10)		                '納品日, varchar(10)
	    End If
	End If

	Select Case apintShiiresakiCodeMethod
	    Case G_CON_SHITEI_METHOD_VALUE
	        If apstrShiiresakiCodeFrom <> "" Then
	            xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_発注F].[発注先仕入先CD])) = ?"
	            Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)	'取引仕入先自社管理CD, varchar(20)
	        End If
	    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
	        If apstrShiiresakiCodeFrom <> "" Then
	            xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_発注F].[発注先仕入先CD])) LIKE ?"
	            Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom & "%", 21)	'取引仕入先自社管理CD, varchar(20)
	        End If
	    Case G_CON_SHITEI_METHOD_RANGE
	        If apstrShiiresakiCodeFrom <> "" Then
	            xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_発注F].[発注先仕入先CD])) >= ?"
	            Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)	'取引仕入先自社管理CD, varchar(20)
	        End If
	        If apstrShiiresakiCodeTo <> "" Then
	            xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_発注F].[発注先仕入先CD])) <= ?"
	            Call xParameterList.AddVarchar(apstrShiiresakiCodeTo, 20)	'取引仕入先自社管理CD, varchar(20)
	        End If
	    Case G_CON_SHITEI_METHOD_MULTIPLE
	        If apstrShiiresakiCode <> "" Then
	            xArray = Split(apstrShiiresakiCode, vbLf)
	            xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_発注F].[発注先仕入先CD])) IN ("
	            For xIdx = 0 To UBound(xArray)
		            If xIdx > 0 Then
			            xSql = xSql & ", ?"
		            Else
			            xSql = xSql & "?"
		            End If
		            Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)	'取引仕入先自社管理CD, varchar(20)
	            Next
	            xSql = xSql & ")"
	        End If
	End Select
	
	'--*仕入先名が指定されている場合
	If apstrShiiresakiName <> "" Then
	    xSql = xSql & " AND ( 発注先仕入先マスタ.[仕入先名称] LIKE ? "
	    xSql = xSql & " OR 発注先仕入先マスタ.[仕入先ｶﾅ名称] LIKE ? "
	    xSql = xSql & " OR 発注先仕入先マスタ.[仕入先略称] LIKE ? ) "
	    Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)		'仕入先名称, varchar(52)
	    Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)		'仕入先名称, varchar(52)
	    Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)		'仕入先名称, varchar(52)
	End If
	
	
	
	'====Group By====
	xSql = xSql & " GROUP BY"
	xSql = xSql & " [N_発注F].[発注元仕入先CD]"
	xSql = xSql & ",[N_発注F].[発注元営業所CD]"
	xSql = xSql & ",[N_発注F].[発注先仕入先CD]"
	xSql = xSql & ",発注先自社管理情報.[宛先表示名称]"
	xSql = xSql & ",発注先仕入先マスタ.[仕入先名称]"
	xSql = xSql & ",発注先営業所マスタ.[営業所名称]"
	xSql = xSql & ",発注先発注書送信方法.[送信方法区分]"
	xSql = xSql & ",[N_発注F].[納品日]"
	xSql = xSql & ",店舗別発注先.[発注先営業所CD]"
	xSql = xSql & ",基本発注先.[発注先営業所CD]"
	xSql = xSql & ",[N_発注F].[直倉区分]"
	'--*伝票分割区分による分岐を行う
	Select Case apintDenpyoDivideKubun
	Case P_CON_DENPYO_DIVIDE_KUBUN_HACCHUSAKI
	
	Case P_CON_DENPYO_DIVIDE_KUBUN_NAKACHOAI
	    xSql = xSql & ",中帳合自社管理情報.[宛先表示名称]"
	    xSql = xSql & ",中帳合仕入先マスタ.[仕入先名称]"
	    xSql = xSql & ",中帳合営業所マスタ.[営業所名称]"
	    xSql = xSql & ",中帳合設定.[発注元仕入先CD]"
	    xSql = xSql & ",中帳合設定.[発注元営業所CD]"
	Case P_CON_DENPYO_DIVIDE_KUBUN_NOUHINSAKI
	    xSql = xSql & ",中帳合自社管理情報.[宛先表示名称]"
	    xSql = xSql & ",中帳合仕入先マスタ.[仕入先名称]"
	    xSql = xSql & ",中帳合営業所マスタ.[営業所名称]"
	    xSql = xSql & ",納品先自社管理情報.[宛先表示名称]"
	    xSql = xSql & ",納品先企業マスタ.[企業名称]"
	    xSql = xSql & ",納品先店舗マスタ.[店舗名称]"
	    xSql = xSql & ",中帳合設定.[発注元仕入先CD]"
	    xSql = xSql & ",中帳合設定.[発注元営業所CD]"
	    xSql = xSql & ",[N_発注F].[納品先企業CD]"
	    xSql = xSql & ",[N_発注F].[納品先店舗CD]"
	Case P_CON_DENPYO_DIVIDE_KUBUN_DENPYONUMBER
	    xSql = xSql & ",中帳合自社管理情報.[宛先表示名称]"
	    xSql = xSql & ",中帳合仕入先マスタ.[仕入先名称]"
	    xSql = xSql & ",中帳合営業所マスタ.[営業所名称]"
	    xSql = xSql & ",納品先自社管理情報.[宛先表示名称]"
	    xSql = xSql & ",納品先企業マスタ.[企業名称]"
	    xSql = xSql & ",納品先店舗マスタ.[店舗名称]"
	    xSql = xSql & ",中帳合設定.[発注元仕入先CD]"
	    xSql = xSql & ",中帳合設定.[発注元営業所CD]"
	    xSql = xSql & ",[N_発注F].[納品先企業CD]"
	    xSql = xSql & ",[N_発注F].[納品先店舗CD]"
	    xSql = xSql & ",[N_発注F].[発注元受信伝票番号]"
	End Select
	
	If apintDownLoadFlg = P_CON_DOWNLOAD_OFF Then
	'--*「ダウンロード済データを含む」にチェックが無い場合
	    xSql = xSql & " HAVING"
	    xSql = xSql & " (Max(発注先ダウンロード履歴.[更新日付]) IS NULL OR Max([N_発注F].[更新日付]) > Max(発注先ダウンロード履歴.[更新日付]))"
	End If
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch_HacchuF(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertWork_MeisaiSearch_HacchuF = True
	
End Function	



Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber
'*  機能概要    : 画面指定に応じて行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_RowNumber = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTN_発注データダウンロード] SET"
	xSql = xSql & " [行番号] = TMP.行番号"
	xSql = xSql & " FROM"
	xSql = xSql & "(SELECT"
	xSql = xSql & " [WTN_発注データダウンロード].[SESSIONID]"
	xSql = xSql & ",[WTN_発注データダウンロード].[作成日時]"
	xSql = xSql & ",[WTN_発注データダウンロード].[発注元仕入先CD]"
	xSql = xSql & ",[WTN_発注データダウンロード].[発注元営業所CD]"
	xSql = xSql & ",[WTN_発注データダウンロード].[発注先仕入先CD]"
	xSql = xSql & ",[WTN_発注データダウンロード].[納品日]"
	xSql = xSql & ",[WTN_発注データダウンロード].[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[WTN_発注データダウンロード].[伝票作成時納品日]"
	xSql = xSql & ",[WTN_発注データダウンロード].[発注先営業所CD]"
	xSql = xSql & ",[WTN_発注データダウンロード].[中帳合仕入先CD]"
	xSql = xSql & ",[WTN_発注データダウンロード].[中帳合営業所CD]"
	xSql = xSql & ",[WTN_発注データダウンロード].[納品先企業CD]"
	xSql = xSql & ",[WTN_発注データダウンロード].[納品先店舗CD]"
	xSql = xSql & ",[WTN_発注データダウンロード].[発注元受信伝票番号]"
	xSql = xSql & ",[WTN_発注データダウンロード].[直倉区分]"
	xSql = xSql & ",ROW_NUMBER() OVER "
	xSql = xSql & "(ORDER BY"
	Select Case apintDisplayOrder
	Case P_CON_DISPLAY_ORDER_DENPYONUMBER
		xSql = xSql & " [WTN_発注データダウンロード].[発注元仕入先買掛伝票番号]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[発注先仕入先CD]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[発注先営業所CD]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[中帳合仕入先CD]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[中帳合営業所CD]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[納品先企業CD]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[納品先店舗CD]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[納品日]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[発注日]"
	Case P_CON_DISPLAY_ORDER_HACCHUSAKI
	    xSql = xSql & " [WTN_発注データダウンロード].[発注先仕入先CD]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[発注先営業所CD]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[発注元仕入先買掛伝票番号]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[中帳合仕入先CD]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[中帳合営業所CD]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[納品先企業CD]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[納品先店舗CD]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[納品日]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[発注日]"
	Case P_CON_DISPLAY_ORDER_NOUHINSAKI
	    xSql = xSql & " [WTN_発注データダウンロード].[納品先企業CD]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[納品先店舗CD]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[発注元仕入先買掛伝票番号]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[発注先仕入先CD]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[発注先営業所CD]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[中帳合仕入先CD]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[中帳合営業所CD]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[納品日]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[発注日]"
	End Select
	xSql = xSql & ") AS 行番号"
	xSql = xSql & " FROM [WTN_発注データダウンロード]"
	xSql = xSql & " WHERE [WTN_発注データダウンロード].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注データダウンロード].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE TMP.[SESSIONID] = [WTN_発注データダウンロード].[SESSIONID]"
	xSql = xSql & " AND TMP.[作成日時] = [WTN_発注データダウンロード].[作成日時]"
	xSql = xSql & " AND TMP.[発注元仕入先CD] = [WTN_発注データダウンロード].[発注元仕入先CD]"
	xSql = xSql & " AND TMP.[発注元営業所CD] = [WTN_発注データダウンロード].[発注元営業所CD]"
	xSql = xSql & " AND TMP.[発注先仕入先CD] = [WTN_発注データダウンロード].[発注先仕入先CD]"
	xSql = xSql & " AND TMP.[納品日] = [WTN_発注データダウンロード].[納品日]"
	xSql = xSql & " AND TMP.[発注元仕入先買掛伝票番号] = [WTN_発注データダウンロード].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND TMP.[伝票作成時納品日] = [WTN_発注データダウンロード].[伝票作成時納品日]"
	xSql = xSql & " AND TMP.[発注先営業所CD] = [WTN_発注データダウンロード].[発注先営業所CD]"
	xSql = xSql & " AND TMP.[中帳合仕入先CD] = [WTN_発注データダウンロード].[中帳合仕入先CD]"
	xSql = xSql & " AND TMP.[中帳合営業所CD] = [WTN_発注データダウンロード].[中帳合営業所CD]"
	xSql = xSql & " AND TMP.[納品先企業CD] = [WTN_発注データダウンロード].[納品先企業CD]"
	xSql = xSql & " AND TMP.[納品先店舗CD] = [WTN_発注データダウンロード].[納品先店舗CD]"
	xSql = xSql & " AND TMP.[発注元受信伝票番号] = [WTN_発注データダウンロード].[発注元受信伝票番号]"
	xSql = xSql & " AND TMP.[直倉区分] = [WTN_発注データダウンロード].[直倉区分]"
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_RowNumber = True
	
End Function

Function afUpdateWork_DownloadKubun()
'************************************************************************
'*  関数名      : Function afUpdateWork_DownloadKubun
'*  機能概要    : ダウンロード区分の更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 「ダウンロード済(=9)」のデータを「再ダウンロード(=2)」に更新
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_DownloadKubun = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	'--発注先送信ステータスの更新
	xSql = xSql & "UPDATE [WTN_発注データダウンロード] SET"
	xSql = xSql & " [ダウンロード区分] = " & P_CON_DLKUBUN_RE_DOWNLOAD
	xSql = xSql & " WHERE [WTN_発注データダウンロード].[SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [WTN_発注データダウンロード].[作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [WTN_発注データダウンロード].[ダウンロード区分] = " & P_CON_DLKUBUN_ALREADY_DOWNLOADED
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_DownloadKubun(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	afUpdateWork_DownloadKubun = True

End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Dim xlngRecordFrom				'検索行番号開始
	Dim xlngRecordTo				'検索行番号開始
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afGetWorkDataList = False
	
	xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
	xlngRecordTo   = apintDisplayCount * apintCurrentPage
	
	Set xParameterList = New ParameterList
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " COUNT(*) AS 件数"
	xSql = xSql & " FROM [WTN_発注データダウンロード] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] > 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		aplngDataCount = CLng(xTemp)
	End Select
	xParameterList.Clear()
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [行番号]"					'0
	xSql = xSql & ",[発注元仕入先買掛伝票番号]"	'1
	xSql = xSql & ",[発注元受信伝票番号]"		'2
	xSql = xSql & ",[納品先表示名称]"			'3
	xSql = xSql & ",[中帳合表示名称]"			'4
	xSql = xSql & ",[発注先表示名称]"			'5
	xSql = xSql & ",[直倉区分]"	                '6
	xSql = xSql & ",[発注書送信方法区分]"		'7
	xSql = xSql & ",[ダウンロード区分]"	'8
	xSql = xSql & ",[発注日]"					'9
	xSql = xSql & ",[納品日]"					'10
	Select Case apintDisplayOrder
	Case P_CON_DISPLAY_ORDER_HACCHUSAKI
	    xSql = xSql & " ,RIGHT('00000000' + CONVERT(VARCHAR,[発注先仕入先CD]), 8)"
        xSql = xSql & "+ RIGHT('000' + CONVERT(VARCHAR,[発注先営業所CD]), 3) AS ヘッダー項目CD" '11
	Case P_CON_DISPLAY_ORDER_NOUHINSAKI
	    xSql = xSql & " ,RIGHT('00000000' + CONVERT(VARCHAR,[納品先企業CD]), 8)"
        xSql = xSql & "+ RIGHT('0000' + CONVERT(VARCHAR,[納品先店舗CD]), 4) AS ヘッダー項目CD"  '11
	Case Else
	    xSql = xSql & ",0 AS ヘッダー項目CD"                    '11
	End Select
	xSql = xSql & " FROM [WTN_発注データダウンロード] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
	xSql = xSql & " ORDER BY [行番号]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)	'行番号, numeric(4, 0)
	Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)		'行番号, numeric(4, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetWorkDataList = True
	
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	Dim xMaxPage			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx
	Dim xTempHedderCd       'ヘッダー項目CD
	
	' 総ページ数
	xMaxPage = (aplngDataCount + apintDisplayCount - 1) \ apintDisplayCount
	xVisibleBtnPrev = "hidden"
	xVisibleBtnNext = "hidden"
	If apintCurrentPage > 1 Then
		xVisibleBtnPrev = "visible"
	End If
	If aplngRecordCnt > 0 And apintCurrentPage < xMaxPage Then
		xVisibleBtnNext = "visible"
	End If
	
	'ヘッダーCDの初期化
	xTempHedderCd = "0"
	
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<div id="divPageButtons">
	<table>
	<tr>
		<td width="150px" class="cell_center">
			<img src="<% = P_CON_IMG_BTN_SHOW_REDOWNLOAD %>" id="btnReDownLoad"
			 alt="再ダウンロード表示" title="再ダウンロード表示" class="img_button"
			 onclick="asReDisplay_MeisaiSearch(this.id);" />
		</td>	
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;"
			 alt="先頭ページに戻る" title="先頭ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this.id);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;"
			 alt="前ページに戻る" title="前ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this.id);" />
		</td>
		<td width="200px" class="cell_right" nowrap>
		    <table>
		    <tr>
		        <td>
			        <select id="intCurrentPage" class="selNum4" onchange="asReDisplay_MeisaiSearch(this.id);">
			        <% If aplngRecordCnt > 0 Then %>
			        <%	For xIdx = 1 To xMaxPage %>
				        <option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, apintCurrentPage) %>><% = xIdx %></option>
			        <%	Next %>
			        <% Else %>
				        <option value="0" selected>0</option>
			        <% End If %>
			        </select>
			    </td>
			    <td>
			        /<% = xMaxPage %>ページ
			    </td>
			    <td width="60px" class="cell_left">
			        （<% = aplngDataCount %>件）
		        </td>
			</tr>
			</table>
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;"
			 alt="次ページに進む" title="次ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this.id);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;"
			 alt="最終ページに進む" title="最終ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this.id);" />
		</td>	
		<td width="140px" class="cell_right" style="padding-right: 10px">
			<table>
			<tr>
			    <td>
			        表示件数
			    </td>
			    <td>
			        <select id="intMeisaiDisplayCount" class="selNum3" onchange="asReDisplay_MeisaiSearch(this.id);">
			        <% For xIdx = 0 To UBound(aparrMaxCount) %>
				        <option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			        <% Next %>
			        </select>
			    </td>
			    <td>
			        件
			    </td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
</div>
<div id="divResult_MeisaiSearch">
	<table class="tbl_radius tbl_shadow tbl_border">
	<%
	Call asCreateHtml_MeisaiSearch_TableHeader()
	If aplngRecordCnt > 0 Then
		For xIdx = 0 To aplngRecordCnt - 1
		    If xTempHedderCd <> CStr(aparrRecordTbl(P_CON_IDX_HEADER_CODE, xIdx)) Then
		        '--ヘッダー行の出力
		        Select Case apintDisplayOrder
		        Case P_CON_DISPLAY_ORDER_HACCHUSAKI
		        %>
		            <tr>
		                <td colspan="10" class="cell_header cell_header_yellow">発注先：<%=aparrRecordTbl(P_CON_IDX_HACCHUSAKI_NAME, xIdx) %></td>
		            </tr>
		        <%
		        Case P_CON_DISPLAY_ORDER_NOUHINSAKI
		        %>
		            <tr>
		                <td colspan="10" class="cell_header cell_header_yellow">納品先：<%=aparrRecordTbl(P_CON_IDX_NOUHINSAKI_NAME, xIdx) %></td>
		            </tr>
		        <%
		        End Select
		        xTempHedderCd = CStr(aparrRecordTbl(P_CON_IDX_HEADER_CODE, xIdx))
		    End If
		    '--明細行の出力
			Call asCreateHtml_MeisaiSearch_TableField(xIdx)
		Next
	End If
	%>
	</table>
</div>
<input type="hidden" id="hidMeisaiSearchResult"	value="0" />
<input type="hidden" id="strWorkCreateDate"		value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="lngRecordCnt"			value="<% = aplngRecordCnt %>" />
<input type="hidden" id="hidCurrentPage"		value="<% = apintCurrentPage %>" />
<input type="hidden" id="hidMaxPage"			value="<% = xMaxPage %>" />
<input type="hidden" id="hidDispOrder"			value="<% = apintDisplayOrder %>" />
<input type="hidden" id="strSourceId" />

<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>

<tr>
    <td class="cell_header_tnf040_Meisai cell_header cell_center" nowrap>伝票番号</td>
    <td class="cell_header_tnf040_Meisai cell_header cell_center" nowrap>発注元<br />伝票番号</td>
    <td class="cell_header_tnf040_Meisai cell_header cell_center" nowrap>納品先名</td>
    <td class="cell_header_tnf040_Meisai cell_header cell_center" nowrap>中帳合名</td>
    <td class="cell_header_tnf040_Meisai cell_header cell_center" nowrap>発注先名</td>
    <td class="cell_header_tnf040_Meisai cell_header cell_center" nowrap>直倉区分</td>
    <td class="cell_header_tnf040_Meisai cell_header cell_center" nowrap>発注書<br />送信方法</td>
    <td class="cell_header_tnf040_Meisai cell_header cell_center" nowrap>ﾀﾞｳﾝﾛｰﾄﾞ</td>
    <td class="cell_header_tnf040_Meisai cell_header cell_center" nowrap>発注日</td>
    <td class="cell_header_tnf040_Meisai cell_header cell_center" nowrap>納品日</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	
	
	Dim xActiveFlg
	Dim xButtonPass          'ボタン画像パス
	Dim xBtnType             'ボタンタイプ
	Dim xTempDivideKubun     '伝票分割区分(入出荷予定伝票のデータの場合:9)
	
	Select Case CInt(aparrRecordTbl(P_CON_IDX_DOWNLOAD_KUBUN, vIdx))
	Case P_CON_DLKUBUN_CAN_DOWNLOAD
	    xActiveFlg = True
        xButtonPass = P_CON_IMG_BTN_DOWNLOAD_OFF
        xBtnType = P_CON_BUTTON_TYPE_DOWNLOAD_MEISAI
	Case P_CON_DLKUBUN_RE_DOWNLOAD
	    xActiveFlg = True
        xButtonPass = P_CON_IMG_BTN_RE_DOWNLOAD_OFF
        xBtnType = P_CON_BUTTON_TYPE_REDOWNLOAD_MEISAI
	Case P_CON_DLKUBUN_ALREADY_DOWNLOADED
	    xActiveFlg = False
        xButtonPass = ""
	End Select
	
	If CfTryCStr(aparrRecordTbl(P_CON_IDX_DENPYO_NUMBER, vIdx)) <> "" Then
	    xTempDivideKubun = P_CON_DENPYO_DIVIDE_KUBUN_DENPYO_DIVIDED
	Else
	    xTempDivideKubun = apintDenpyoDivideKubun
	End If
%>
<tr>
    <%'伝票番号 %>
    <td class="cell_field cell_left" nowrap>
		<%=aparrRecordTbl(P_CON_IDX_DENPYO_NUMBER, vIdx) %>
	</td>
	<%'発注元伝票番号 %>
    <td class="cell_field cell_left" nowrap>
		<%=aparrRecordTbl(P_CON_IDX_RECEIVED_DENPYO_NUMBER, vIdx) %>
	</td>
	<%'納品先名 %>
	<td class="cell_field cell_left" nowrap>
		<%=aparrRecordTbl(P_CON_IDX_NOUHINSAKI_NAME, vIdx) %>
	</td>
	<%'中帳合名 %>
	<td class="cell_field cell_left" nowrap>
		<%=aparrRecordTbl(P_CON_IDX_MOTOSHIIRE_NAME, vIdx) %>
	</td>
	<%'発注先名%>
	<td class="cell_field cell_left" nowrap>
		<%=aparrRecordTbl(P_CON_IDX_HACCHUSAKI_NAME, vIdx) %>
	</td>
	<%'直倉区分 %>
	<td class="cell_field cell_center" nowrap>
		<%=afGetChokuKuraKubun(aparrRecordTbl(P_CON_IDX_CHOKU_KURA_KUBUN, vIdx)) %>
	</td>
	<%'発注書送信方法 %>
	<td class="cell_field cell_center" nowrap>
		<%=afGetSoushinMethodLbl(aparrRecordTbl(P_CON_IDX_TRANSMIT_METHOD_KUBUN, vIdx)) %>
	</td>
	<%'ﾀﾞｳﾝﾛｰﾄﾞ %>
	<td class="cell_field cell_center" nowrap>
	    <%If xActiveFlg Then %>   
	        <img src="<% = xButtonPass %>" name="imgDownLoad" id="idDownLoad_<%=vIdx %>" 
		     class="img_button right"
		     onMouseOver="afOnMouseOverButtonImage('<%=xBtnType%>', <%=vIdx %>)"
		     onMouseOut="afOnMouseOutButtonImage('<%=xBtnType%>', <%=vIdx %>)"
		     onclick="asExecute_DownLoad('<%=aparrRecordTbl(P_CON_IDX_RECORD_NUMBER, vIdx) %>', '<%=xTempDivideKubun %>');"
		     alt="ダウンロード" title="ダウンロード" />
		<%Else %>
	        ﾀﾞｳﾝﾛｰﾄﾞ済
	    <%End If %>    
	</td>
	<%'発注日 %>
	<td class="cell_field cell_center" nowrap>
		<%=afFormatDate_MMDD(aparrRecordTbl(P_CON_IDX_HACCHU_DATE, vIdx)) %>
	</td>
	<%'納品日 %>
	<td class="cell_field cell_center" nowrap>
		<%=afFormatDate_MMDD(aparrRecordTbl(P_CON_IDX_NOUHIN_DATE, vIdx)) %>
	</td>
	
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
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
