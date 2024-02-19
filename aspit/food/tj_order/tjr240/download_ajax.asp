<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tjr240/const.asp"-->
<!--#INCLUDE FILE="../tjr240/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : download_ajax.asp
'*  機能概要    : ダウンロード時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'*              : Rev 17.10.10 No.17_030  ソフトメリット連携時の固有データのcsvダウンロード機能追加（s-707）by 藤本
'*              : Rev 18.10.31 全営業所の受注予定照会DL機能(s-895) by 石川	
'*              : Rev 23.4.28 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*              : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'************************************************************************
	'■定数宣言
	
	Dim xintOutputTanni         '出力単位
	
	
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
	apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apintEigyoshoSelectCd       = apRequestDataMap.GetInt("idSelect_Common_EigyoshoSelectCd", 0)
	apstrNouhinbiLbl            = apRequestDataMap.GetStr("hidNouhinbiLbl")
	
	apExistTohoOrderingGroupUseFlg = apRequestDataMap.GetBool("blnExistTohoOrderingGroupUseFlg")
	apintOutputTanni		    = apRequestDataMap.GetInt("intOutputTanni", P_CON_OUTPUT_TANNI_KIGYO) 
	apEigyoshoResultFlg         = apRequestDataMap.GetBool("blnEigyoshoResultFlg")
	apintSelectEigyoshoCd		= apRequestDataMap.GetStr("idEigyoshoSelector")
	apstrKigyoCd				= apRequestDataMap.GetStr("strKigyoCd")
	apstrHaisouPatternCd		= apRequestDataMap.GetStr("strHaisouPatternCd")
	apintKaiPageHaisouPattern   = apRequestDataMap.GetInt("intKaiPageHaisouPattern", 0) 
	apdateNouhinbiFrom		    = apRequestDataMap.GetStr("dateNouhinbiFrom")
	apdateNouhinbiTo			= apRequestDataMap.GetStr("dateNouhinbiTo")
	apstrShiwakeGroupCd         = apRequestDataMap.GetStr("strShiwakeGroupCd")
	apstrShokuzaiCodeFrom		= apRequestDataMap.GetStr("strShokuzaiCodeFrom")
	apstrShokuzaiCodeTo		    = apRequestDataMap.GetStr("strShokuzaiCodeTo")
	apstrShokuzaiCode			= apRequestDataMap.GetStr("strShokuzaiCode")
	apintShokuzaiCodeMethod	    = apRequestDataMap.GetInt("intShokuzaiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
	apstrShokuzaiName			= apRequestDataMap.GetStr("strShokuzaiName")
	apintJuchuKakuteiKubun      = apRequestDataMap.GetInt("intJuchuKakuteiKubun", P_CON_JUCHU_KAKUTEI_KUBUN_ONLY_MIKAKUTEI)
	apintShukeiTanni            = apRequestDataMap.GetInt("intShukeiTanni", P_CON_SHUKEI_TANNI_KIKAN)
	apintOutputMethod           = apRequestDataMap.GetInt("intOutputMethod", P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO)
	apintOutputOrder            = apRequestDataMap.GetInt("intOutputOrder", P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO)
	apintDisplayTanni           = apRequestDataMap.GetInt("intDisplayTanni", P_CON_DISPLAY_TANNI_HACCHU)
	
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
    apblnDownloadFlg            = True
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL  
	
	xintOutputTanni = apintOutputTanni
	Select Case apstrSourceId
	Case "imgCmdOrdersByStore"
	    xintOutputTanni = P_CON_OUTPUT_TANNI_TENPO
	Case "imgCmdOrdersContents"
	    xintOutputTanni = P_CON_OUTPUT_TANNI_MEISAI
	End Select
	
	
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
	If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
		Call asCreateHtml_Download()
	Else
		Response.Clear()
		Call asCreateHtml_Download_Error()
	End If
	
	Set apRequestDataMap = Nothing
	
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************

	
	If apstrSourceId = "" Then
	    '--------------------------------------------------------
		' 食材特殊フォーマット使用ﾌﾗｸﾞ等の取得
		'--------------------------------------------------------
		If Not afGetHacchuKihonData(apintSpecialFormatFlg, apintNouhinsakiFlg) Then
		    Exit Sub
		End If
	    
		'--------------------------------------------------------
		' ワークテーブル内のデータ事前削除
		'--------------------------------------------------------
		If Not afDeleteWork_MeisaiSearch() Then
			Exit Sub
		End If
		
		'--------------------------------------------------------
		' 検索結果を全てワークテーブルに登録
		'--------------------------------------------------------
		If Not afInsertWork_MeisaiSearch() Then
			Exit Sub
		End If
		
	Else
		'--------------------------------------------------------
		' 画面の内容をワークテーブルに反映
		'--------------------------------------------------------
		If Not afUpdateWork_Input() Then
			Exit Sub
		End If
	End If
	
	'--------------------------------------------------------
	'ダウンロード対象データの存在確認
	'--------------------------------------------------------
	If Not afIsExist_DownloadData() Then
	    Exit Sub
	End If
	
	
	If apstrSourceId = "" And aplngDataCount = 0 Then
	    apintResultCode = G_CON_RESULT_CODE_NO_DATA
	End If
	
End Sub

Function afIsExist_DownloadData()
'************************************************************************
'*  関数名      : Function afIsExist_DownloadData
'*  機能概要    : ダウンロード用データの存在チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afIsExist_DownloadData = false
	
	Set xParameterList = New ParameterList
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [SVJ_受注予定照会2014] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [納品日] <> ''"
	xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afIsExist_DownloadData(download_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	    apintResultCode = G_CON_RESULT_CODE_NO_DATA
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		aplngDataCount = CLng(xTemp)
	End Select

End Function


Sub asCreateHtml_Download()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Download()
'*  機能概要    : ダウンロード用HTMLを出力する
'*  引数        : ByVal vstrNouhinbi : 納品日
'*              : ByVal vIdx         : インデックス
'*  備考        : 出力単位が"受注明細"の場合に使用
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
%>
<input type="hidden" id="hidDownloadResult"	value="0" />
<form id="frmDownload" name="frmDownload" action="../tjr240/download_meisai.asp" method="POST" target="_self" onsubmit="return false">
	<input type="hidden" name="strLogName"			value="<% = apstrLogName %>" />
	<input type="hidden" name="strWorkCreateDate"	value="<% = apstrWorkCreateDate %>" />
	<input type="hidden" name="hidNouhinbiLbl"	value="<% = apstrNouhinbiLbl %>" />
	<input type="hidden" name="intKaiPageHaisouPattern"	value="<% = apintKaiPageHaisouPattern %>" />
	<input type="hidden" name="intShukeiTanni"	value="<% = apintShukeiTanni %>" />
	<input type="hidden" name="intOutputMethod"	value="<% = apintOutputMethod %>" />
	<input type="hidden" name="intOutputOrder"	value="<% = apintOutputOrder %>" />
	<input type="hidden" name="intDisplayTanni"	value="<% = apintDisplayTanni %>" />
	<input type="hidden" name="intNouhinsakiFlg"	value="<% = apintNouhinsakiFlg %>" />
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
</form>
<%
End Sub

Sub asCreateHtml_Download_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Download_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidDownloadResult" value="<% = apintResultCode %>" />
<%	
End Sub
%>

