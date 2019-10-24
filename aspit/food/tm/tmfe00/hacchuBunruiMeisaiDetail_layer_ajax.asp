<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/include.asp"-->
<!--#INCLUDE FILE="../tmfe00/const.asp"-->
<!--#INCLUDE FILE="../tmfe00/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmfe00/default_html.asp"-->
<!--#INCLUDE FILE="../tmfe00/search_vbs.asp"-->
<!--#INCLUDE FILE="../tmfe00/hacchuBunruiMeisaiDetail_layer_vbs.asp"-->
<!--#INCLUDE FILE="../tmfe00/hacchuBunruiMeisaiDetail_layer_html.asp"-->
<%
'************************************************************************
'*  ファイル名	: hacchuBunruiMeisaiDetail_layer_ajax.asp
'*  機能概要	: オーダーブック反映詳細レイヤのajax処理
'*  備考		: 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	Dim objBASP
	Dim apintHacchuBunruiMeisaiDetailLayer_ShoriId		'処理ID
	Dim apstrHacchuBunruiMeisaiDetailLayer_Idx			'行INDEX
	Dim apintHacchuBunruiMeisaiDetailLayer_GyotaiCd		'業態CD
	Dim apintHacchuBunruiMeisaiDetailLayer_TenpoCd		'店舗CD
	Dim apintHacchuBunruiMeisaiDetailLayer_GyotaiTenpoCd	'業態店舗CD
	Dim apintHacchuBunruiMeisaiDetailLayer_GyotaiTenpo	'業態店舗
	Dim apintHacchuBunruiMeisaiDetailLayer_HacchuBunruiCd	'発注分類CD
	Dim apintHacchuBunruiMeisaiDetailLayer_HacchuBunrui	'発注分類
	Dim apstrHacchuBunruiMeisaiDetailLayer_CreateDate		'作成日時
	Dim apintHacchuBunruiMeisaiDetailLayer_PageHoukou		'初回(=0),次ページ処理(=1),前ページ処理(=2),保存ボタン押下処理(=9)
	Dim apintHacchuBunruiMeisaiDetailLayer_MaxCount		'データ表示件数
	Dim aplngHacchuBunruiMeisaiDetailLayer_RcdNumber		'データレコード位置
	Dim apintHacchuBunruiMeisaiDetailLayer_RcdCount		'データリスト配列件数
	Dim aparrHacchuBunruiMeisaiDetailLayer_ListTbl()		'データリスト配列
	Dim apintHacchuBunruiMeisaiDetailLayer_DataResult		'データリスト取得結果
	Dim xstrCheckDataList
	Dim xlngAddCount
	Dim xlngDelCount
	Dim xstrResultMessage
	
	'共用変数初期化
	apstrComType		= Trim(Session("ComType"))
	apintFcMode			= G_CON_FC_MODE_NORMAL
	aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)
	apstrLogonUserId	= Trim(Session("LogonId"))
	apintTenpoKbn		= G_CON_TENPO_KBN_ALL
	
	'POSTされた値を取得
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName								= cfRequestToCStr("strLogName")
	apintSearch_HacchuBunruiTani				= cfRequestToCInt("intHacchuBunruiTani", P_CON_HACCHU_BUNRUI_TANI_GYOTAI)
	apintHacchuBunruiMeisaiDetailLayer_ShoriId			= cfRequestToCStr("strShoriId")
	apstrHacchuBunruiMeisaiDetailLayer_Idx				= cfRequestToCInt("intIdx", 0)
	apintHacchuBunruiMeisaiDetailLayer_GyotaiCd			= cfRequestToCInt("intGyotaiCd", 0)
	apintHacchuBunruiMeisaiDetailLayer_TenpoCd			= cfRequestToCInt("intTenpoCd", 0)
	apintHacchuBunruiMeisaiDetailLayer_GyotaiTenpoCd	= cfRequestToCInt("intGyotaiTenpoCd", 0)
	apintHacchuBunruiMeisaiDetailLayer_HacchuBunruiCd	= cfRequestToCInt("intHacchuBunruiCd", 0)
	apstrHacchuBunruiMeisaiDetailLayer_CreateDate		= cfRequestToCStr("strCreateDate")
	apintHacchuBunruiMeisaiDetailLayer_PageHoukou		= cfRequestToCInt("intPageHoukou", 0)
	apintHacchuBunruiMeisaiDetailLayer_MaxCount			= cfRequestToCInt("intMaxCount", 0)
	aplngHacchuBunruiMeisaiDetailLayer_RcdNumber		= cfRequestToCLng("lngRcdNumber", 0)
	apintHacchuBunruiMeisaiDetailLayer_GyotaiTenpo		= cfRequestToCStrWithBASP("strGyotaiTenpo", objBASP)
	apintHacchuBunruiMeisaiDetailLayer_HacchuBunrui		= cfRequestToCStrWithBASP("strHacchuBunrui", objBASP)
	xstrCheckDataList									= cfRequestToCStr("strCheckDataList")
	If apintHacchuBunruiMeisaiDetailLayer_GyotaiTenpoCd = 0 Then
		If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			apintHacchuBunruiMeisaiDetailLayer_GyotaiTenpoCd = apintHacchuBunruiMeisaiDetailLayer_GyotaiCd
		Else
			apintHacchuBunruiMeisaiDetailLayer_GyotaiTenpoCd = apintHacchuBunruiMeisaiDetailLayer_TenpoCd
		End If
	End if
	Set objBASP = Nothing
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asHacchuBunruiMeisaiDetail_layer_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	If apintHacchuBunruiMeisaiDetailLayer_PageHoukou = 9 Then
		If apintHacchuBunruiMeisaiDetailLayer_DataResult = SQL_NG Then
			xstrResultMessage = apintHacchuBunruiMeisaiDetailLayer_GyotaiTenpo & " " & apintHacchuBunruiMeisaiDetailLayer_HacchuBunrui & "　一時保存処理に失敗しました。"
		Else
			xstrResultMessage = apintHacchuBunruiMeisaiDetailLayer_GyotaiTenpo & " " & apintHacchuBunruiMeisaiDetailLayer_HacchuBunrui & "　一時保存処理が終了しました。"
		End If
%>
<input type="hidden" id="hidHacchuBunruiMeisaiDetail_layer_ajax_save_Message"	value="<% = xstrResultMessage %>" />
<input type="hidden" id="hidHacchuBunruiMeisaiDetail_layer_ajax_save_Result"	value="<% = apintHacchuBunruiMeisaiDetailLayer_DataResult %>" />
<input type="hidden" id="hidHacchuBunruiMeisaiDetail_layer_ajax_save_Idx"		value="<% = apstrHacchuBunruiMeisaiDetailLayer_Idx %>" />
<input type="hidden" id="hidHacchuBunruiMeisaiDetail_layer_ajax_save_AddCount"	value="<% = xlngAddCount %>" />
<input type="hidden" id="hidHacchuBunruiMeisaiDetail_layer_ajax_save_DelCount"	value="<% = xlngDelCount %>" />
<%
	Else
		Select Case apintHacchuBunruiMeisaiDetailLayer_DataResult
		Case SQL_NG
			'エラー発生
			If apintHacchuBunruiMeisaiDetailLayer_PageHoukou = 0 Then
				Response.Write("err")
			Else
				Call asCreateHtml_CreateMessageHtml("ページ移動処理でエラーが発生しました。")
			End If
		Case SQL_DATA_NONE
			'検索結果無し
			If apintHacchuBunruiMeisaiDetailLayer_PageHoukou = 0 Then
				Response.Write("data_none")
			Else
				'検索データはありませんでした。
				Call asCreateHtml_CreateMessageHtml(MSG_INF007)
			End If
		Case SQL_DATA_DEL
			'ユーザによりデータが削除されています。<br>検索をやり直してください。
			Call asCreateHtml_CreateMessageHtml(MSG_ERR002)
		Case Else
			'検索成功
			Call asCreateHtml_HacchuBunruiMeisaiDetail_layer()
		End Select
	End If
	
Sub asHacchuBunruiMeisaiDetail_layer_ajaxMain()
	Dim xGyotaiTenpoCd
	If apintHacchuBunruiMeisaiDetailLayer_PageHoukou = 0 Then
		'食材情報をWTM_OB作成支援_反映詳細に登録
		apstrHacchuBunruiMeisaiDetailLayer_CreateDate = cfSetDatetime()
		If Not afCreateWork_ObPatternDetail(apintHacchuBunruiMeisaiDetailLayer_ShoriId, _
											apintHacchuBunruiMeisaiDetailLayer_GyotaiCd, _
											apintHacchuBunruiMeisaiDetailLayer_TenpoCd, _
											apintHacchuBunruiMeisaiDetailLayer_HacchuBunruiCd, _
											apstrHacchuBunruiMeisaiDetailLayer_CreateDate) Then
			apintHacchuBunruiMeisaiDetailLayer_DataResult = SQL_NG
			Exit Sub
		End If
	End If
	
	If xstrCheckDataList <> "" Then
		'選択フラグの更新
		If Not(afUpdateSelectFlg_HacchuBunruiMeisaiDetail(apstrHacchuBunruiMeisaiDetailLayer_CreateDate, _
														  apintHacchuBunruiMeisaiDetailLayer_GyotaiCd, _
														  apintHacchuBunruiMeisaiDetailLayer_TenpoCd, _
														  apintHacchuBunruiMeisaiDetailLayer_HacchuBunruiCd, _
														  xstrCheckDataList)) Then
			apintHacchuBunruiMeisaiDetailLayer_DataResult = SQL_NG
			Exit Sub
		End If
	End If
	If apintHacchuBunruiMeisaiDetailLayer_PageHoukou = 9 Then
		'保存処理
		objConn.BeginTrans
		If Not afSelectCountShokuzai_HacchuBunruiMeisaiDetail(apstrHacchuBunruiMeisaiDetailLayer_CreateDate, _
															  apintHacchuBunruiMeisaiDetailLayer_GyotaiCd, _
															  apintHacchuBunruiMeisaiDetailLayer_TenpoCd, _
															  apintHacchuBunruiMeisaiDetailLayer_HacchuBunruiCd, _
															  xlngAddCount, _
															  xlngDelCount) Then
			apintHacchuBunruiMeisaiDetailLayer_DataResult = SQL_NG
			objConn.RollbackTrans
			Exit Sub
		End If
		If Not afUpdateHaneiShokuzai_HacchuBunruiMeisaiDetail(apintHacchuBunruiMeisaiDetailLayer_ShoriId, _
															  apstrHacchuBunruiMeisaiDetailLayer_CreateDate, _
															  apintHacchuBunruiMeisaiDetailLayer_GyotaiCd, _
															  apintHacchuBunruiMeisaiDetailLayer_TenpoCd, _
															  apintHacchuBunruiMeisaiDetailLayer_HacchuBunruiCd) Then
			apintHacchuBunruiMeisaiDetailLayer_DataResult = SQL_NG
			objConn.RollbackTrans
			Exit Sub
		End If
		If Not afUpdateHacchuBunrui_HacchuBunruiMeisaiDetail(apintHacchuBunruiMeisaiDetailLayer_ShoriId, _
															 apintHacchuBunruiMeisaiDetailLayer_GyotaiCd, _
															 apintHacchuBunruiMeisaiDetailLayer_TenpoCd, _
															 apintHacchuBunruiMeisaiDetailLayer_HacchuBunruiCd, _
															 xlngAddCount, _
															 xlngDelCount) Then
			apintHacchuBunruiMeisaiDetailLayer_DataResult = SQL_NG
			objConn.RollbackTrans
			Exit Sub
		End If
		apintHacchuBunruiMeisaiDetailLayer_DataResult = SQL_SUCCESS
		objConn.CommitTrans
		Exit Sub
	End If
	'表示用データを取得
	apintHacchuBunruiMeisaiDetailLayer_DataResult = afSelectList_HacchuBunruiMeisaiDetail(apstrHacchuBunruiMeisaiDetailLayer_CreateDate, _
																						  apintHacchuBunruiMeisaiDetailLayer_PageHoukou, _
																						  apintHacchuBunruiMeisaiDetailLayer_MaxCount, _
																						  aplngHacchuBunruiMeisaiDetailLayer_RcdNumber, _
																						  apintHacchuBunruiMeisaiDetailLayer_RcdCount, _
																						  aparrHacchuBunruiMeisaiDetailLayer_ListTbl)
End Sub
%>
