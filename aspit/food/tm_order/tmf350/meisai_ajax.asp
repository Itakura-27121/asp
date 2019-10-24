<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->
<!--#INCLUDE FILE="../tmf350/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax.asp
'*  機能概要    : 検索・更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'*              : Rev 14.11.10 設定基準が店舗の場合、優先順位順にならない不具合を修正 by 田坂
'************************************************************************
	'■変数宣言	
	Dim objBASP
	Dim apintResult			'SQL実行結果
	Dim apWkSystemTime		'ワーク作成日時
	Dim apintSetteiKijun	'0:店舗を選択し、紐付ける仕入先を選択,1:仕入先を選択し、紐付ける店舗を選択
	Dim apstrKijunName		'初期画面で選択した店舗名or仕入先名
	Dim aplngKijunCd		'初期画面で選択した店舗Cdor仕入先CD
	Dim apintEigyousyo		'0:全て,1:営業所設定のあるもののみ表示する
	Dim apintPageHoukou		'初回(=0),次ページ処理(=1),前ページ処理(=2)
	Dim apintMaxCount		'1ページ最大表示件数
	Dim aplngRcdNumber		'検索開始レコード位置
	Dim apintRcdCount		'検索結果レコード数
	Dim apListTbl()			'結果が格納される配列
	Dim apTenpoListTbl()	'店舗CDが格納される配列
	Dim apKoushinListTbl()	'削除、更新、登録処理が格納される配列
	Dim apDeleteList 		'削除処理後メッセージ用変数
	Dim apUpdateList		'更新処理後メッセージ用変数
	Dim apInsertList		'登録処理後メッセージ用変数
	Dim apintModeFlug		'0:検索実行ボタン押下,1:ページ遷移ボタン押下,2:更新ボタン押下
	Dim apintDetaListCnt	'ワークテーブル更新件数
	Dim apstrSentakuList	'選択
	Dim apstrJidouKenpinList'自動検品
	Dim apstrYuusenJuniList	'優先順位
	Dim apstrTorihikiEnd	'取引終了日
	Dim apstrKijunCdList	'店舗CD or 仕入先CD
	Dim apstrKitenDay		'基点日
	Dim apIdx
	Dim apstrMessage		'追加・更新・削除メッセージ
	Dim apstrCdName			'メッセージ用("店舗コード"or"仕入先コード")
	Dim apintYouso

	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP 		= Server.CreateObject("BASP21")
	apstrLogName     	= cfRequestToCStr("strLogName")
	apintDetaListCnt   	= cfRequestToCInt("intDetaListCnt", 0) 	'ワーク更新件数
	apintModeFlug       = cfRequestToCInt("intModeFlug", 0)		'0:検索実行ボタン押下,1:ページ遷移ボタン押下,2:更新ボタン押下
	apintPageHoukou     = cfRequestToCInt("intPageHoukou", 0)	'初回(=0)、次ページ処理(=1)、前ページ処理(=2)
	apintMaxCount 		= cfRequestToCInt("intPageKensu",0)		'1ページ最大表示件数
	aplngRcdNumber		= cfRequestToCInt("lngRcdNumber", 0)	'レコード位置
	apWkSystemTime 		= cfRequestToCStr("strSystemTime")		'ワークテーブル作成日時
	apintSetteiKijun 	= cfRequestToCInt("intSetteiKijun",0)	'0:店舗を選択し、紐付ける仕入先を選択,1:仕入先を選択し、紐付ける店舗を選択
	aplngKijunCd 		= cfRequestToClng("lngKijunCd",0)		'初期画面で選択した店舗Cdor仕入先CD
	apstrKijunName		= cfRequestToCStrWithBASP("strKijunName", objBASP)
	apintEigyousyo 		= cfRequestToCInt("intEigyousyo", 0)	'0:全て,1:営業所設定のあるもののみ表示する
	apstrSentakuList    = cfRequestToCStr("strSentakuList")		'選択
	apstrJidouKenpinList= cfRequestToCStr("strJidouKenpinList")	'自動検品
	apstrYuusenJuniList = cfRequestToCStr("strYuusenJuniList")	'優先順位
	apstrTorihikiEnd   	= cfRequestToCStr("strTorihikiEnd")		'取引終了日
	apstrKijunCdList 	= cfRequestToCStr("strKijunCdList")		'店舗CDor仕入先CD
	apstrKitenDay		= cfRequestToCStr("strKitenDay")		'基点日
	apstrKijunName	= cfRequestToCStrWithBASP("strKijunName", objBASP) 
	Set objBASP = Nothing
On Error GoTo 0
	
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
	
	'----------------------------------------------
	'検索・更新(追加・更新・削除)
	'----------------------------------------------	

	If Not(afHyouji_Tenpo()) Then  	'店舗CD取得
		Call asSetErrResult()	
	End If
		
	Select Case apintModeFlug
	Case 0 '◆検索新ボタン押下時◆◆
		If Not(afWM_Touroku()) Then      'WM_店舗仕入先選択データ作成
	    	Call asSetErrResult()
		End If
		
		If Not(afMeisai_Hyouji()) Then    '明細表示データ作成
	    	Call asSetErrResult()	
		End If

	Case 1 '◆◆ページ遷移ボタン押下時◆◆

		'WK更新対象データを配列に変換
		apstrKijunCdList 	 = split(apstrKijunCdList,",")		        
	   	apstrSentakuList 	 = split(apstrSentakuList,",")
	   	apstrJidouKenpinList = split(apstrJidouKenpinList,",")		        
	   	apstrYuusenJuniList  = split(apstrYuusenJuniList,",")
	   	apstrTorihikiEnd 	 = split(apstrTorihikiEnd,",")		        
	   	
		If Not(afWM_Update()) Then      	'ワークテーブル更新
	    	Call asSetErrResult()	
		End If
		
		If Not(afMeisai_Hyouji()) Then      '明細表示データ作成
	    	Call asSetErrResult()	
		End If

	Case 2	'◆◆更新ボタン押下時◆◆
		
		'WK更新対象データを配列に変換
		apstrKijunCdList 	 = split(apstrKijunCdList,",")
	   	apstrSentakuList 	 = split(apstrSentakuList,",")
	   	apstrJidouKenpinList = split(apstrJidouKenpinList,",")
	   	apstrYuusenJuniList  = split(apstrYuusenJuniList,",")
	   	apstrTorihikiEnd 	 = split(apstrTorihikiEnd,",")

	   	apDeleteList = 0
		apUpdateList = 0
		apInsertList = 0

	   	If apintSetteiKijun = 0 Then
	   		apintYouso = 2
	   	Else
	   	 	apintYouso = 1
	   	End If

		If Not(afWM_Update()) Then      		'ワークテーブル更新
			Call asSetErrResult()	
		End If
		
		If Not(afDeleteTbl_Select()) Then      	'削除対象一覧を取得
	    	Call asSetErrResult()	
		End If
		
		If apintResult <> SQL_DATA_NONE Then
			'▼▼▼トランザクション開始▼▼▼
			objConn.BeginTrans
			If Not(afDeleteTb()) Then      		'削除処理
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
	    		Call asSetErrResult()			'失敗
	    	End If
	    	'***** ｺﾐｯﾄ *****
			objConn.CommitTrans
			'▲▲▲トランザクション終了▲▲▲
	    	 								
	    	For apIdx = 0 To ubound(apKoushinListTbl, 2)				'成功
			   	If (apIdx = 0) Then
			       	apDeleteList = apKoushinListTbl(apintYouso,apIdx)
			   	Else
			       	apDeleteList = apDeleteList & " , " & apKoushinListTbl(apintYouso,apIdx)
			   	End If
			Next	
		End If
	
		If Not(afUpdateTbl_Select()) Then      	'更新対象一覧を取得
	    	Call asSetErrResult()
		End If
		
	
		If apintResult <> SQL_DATA_NONE Then
		 	'▼▼▼トランザクション開始▼▼▼
			objConn.BeginTrans
			If Not(afUpdateTb()) Then      		'更新処理
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
	    		Call asSetErrResult()			'失敗
	    	End If 
	    	'***** ｺﾐｯﾄ *****
			objConn.CommitTrans
			'▲▲▲トランザクション終了▲▲▲
			
	    	For apIdx = 0 To ubound(apKoushinListTbl, 2)		'成功
			   	If (apIdx = 0) Then
			       	apUpdateList = apKoushinListTbl(apintYouso,apIdx)
			   	Else
			       	apUpdateList = apUpdateList & " , " & apKoushinListTbl(apintYouso,apIdx)
			   	End If
			Next
		End If
		
		If Not(afInsertTbl_Select()) Then      	'登録対象一覧を取得
	    	Call asSetErrResult()	
		End If
		
		If apintResult <> SQL_DATA_NONE Then
			 '▼▼▼トランザクション開始▼▼▼
			objConn.BeginTrans
			If Not(afInsertTb()) Then      		'登録処理
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
	    		Call asSetErrResult()			'失敗
	    	End If
	    	'***** ｺﾐｯﾄ *****
			objConn.CommitTrans
			'▲▲▲トランザクション終了▲▲▲
	    	For apIdx = 0 To ubound(apKoushinListTbl, 2)			'成功
			   	If (apIdx = 0) Then
			       	apInsertList = apKoushinListTbl(apintYouso,apIdx)
			   	Else
			       	apInsertList = apInsertList & " , " & apKoushinListTbl(apintYouso,apIdx)
			   	End If
			Next
		End If		
	End Select
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Select Case apintModeFlug
	Case 0 '◆検索新ボタン押下時◆◆
			Call asCreateHtml_Meisai_Search()

	Case 1 '◆◆ページ遷移ボタン押下時◆◆
		Call asCreateHtml_Meisai_Search()

	Case 2	'◆◆更新ボタン押下時◆◆
		If cstr(apDeleteList) = "0" And cstr(apUpdateList) = "0" And cstr(apInsertList) = "0" Then
	    	Response.Clear()
			Response.Write("koushin_data_none")
			Response.End	
		End If
		
		If apintSetteiKijun = 0 Then
			apstrCdName = "仕入先コード "
		Else
			apstrCdName = "店舗コード "
		End If
	
		apstrMessage = "<table class=forMessage align=center>"
		If cstr(apInsertList) <> "0" Then
			apstrMessage = apstrMessage & "<tr><td>" & apstrCdName & cstr(apInsertList) & " を追加しました。</td></tr>"
		End If
		If cstr(apUpdateList) <> "0" Then
			apstrMessage = apstrMessage & "<tr><td>" & apstrCdName & cstr(apUpdateList) & " を更新しました。</td></tr>"
		End If
		If cstr(apDeleteList)<> "0" Then
			apstrMessage = apstrMessage & "<tr><td>" & apstrCdName & cstr(apDeleteList) & " を削除しました。</td></tr>"
		End If
		apstrMessage = apstrMessage &  "</table>"
		%>
		<input type="hidden" id="hidstrMessage"      value="<% = apstrMessage %>" />
	<%
	End Select

Sub asSetErrResult()
'************************************************************************
'*  関数名　　: Sub asSetErrResult()
'*  機能概要　: エラー時の画面表示セット
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 13.9.26 新規作成 by 安田
'************************************************************************

	Select Case apintResult
	Case SQL_NG 'エラー発生
		Response.Clear()
		Response.Write("err")
		Response.End
	Case SQL_DATA_NONE,SQL_DATA_DEL  '検索結果無し
		Response.Clear()
		Response.Write("data_none")
		Response.End
	End Select

End Sub

function afHyouji_Tenpo()
'************************************************************************
'*  関数名      : function afHyouji_Tenpo()
'*  機能概要    : 店舗CD取得
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************	

	afHyouji_Tenpo = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = "SELECT"
	xSql = xSql & " WK_店舗.店舗CD"
	xSql = xSql & ",[M_店舗].[店舗名称]"
	xSql = xSql & " FROM [M_店舗]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "("
	If apintSetteiKijun = 0 Then		'設定基準が『店舗を選択し、紐付ける仕入先を選択』の場合	
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, aplngKijunCd, xParameterList)
	Else
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, "0", xParameterList)
	End If
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & "  ON WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"

	'SQL実行
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apTenpoListTbl, "afHyouji_Tenpo(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	If apintResult = SQL_NG or apintResult = SQL_DATA_NONE Then
		Set xParameterList = Nothing
		Exit function
	End If
	Set xParameterList = Nothing
	afHyouji_Tenpo = true

End function

function afWM_Touroku()
'************************************************************************
'*  関数名      : function afWM_Touroku()
'*  機能概要    : ワークテーブルに登録
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************	

	afWM_Touroku = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xstrSysDate
	Dim xIdx
	Dim xPara

	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    xstrSysDate = cfSetDatetime()
	Set xParameterList = New ParameterList
	
	xSql = ""
    xSql = xSql & "insert into WM_店舗仕入先選択("
    xSql = xSql & "				 SESSIONID"
    xSql = xSql & "				,作成日時"
    xSql = xSql & "				,企業CD"
    xSql = xSql & "				,店舗CD"
    xSql = xSql & "				,店舗名称"
    xSql = xSql & "				,仕入先CD"
    xSql = xSql & "				,仕入先名称"
    xSql = xSql & "				,営業所名称"
    xSql = xSql & "				,選択"
    xSql = xSql & "				,優先順位"
    xSql = xSql & "				,自動検品区分"
    xSql = xSql & "				,取引終了日) "

	Select Case  apintSetteiKijun
	Case 0 			'店舗を選択し、紐付ける仕入先を選択

		xSql = xSql & "SELECT "
		xSql = xSql & "		 ? "
		Call xParameterList.AddVarchar(Session.sessionid,20)
		xSql = xSql & "		,? "
			Call xParameterList.AddVarchar(xstrSysDate,19)
		xSql = xSql & "		,? "
			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
		xSql = xSql & "		,IsNull(M_店舗仕入先選択.店舗CD,0) "
		xSql = xSql & "		,'' "
		xSql = xSql & "		,M_企業仕入先.仕入先CD "
		xSql = xSql & "		,M_企業仕入先.仕入先略称 "
		xSql = xSql & "		,M_仕入先営業所設定.営業所略称 "
		xSql = xSql & "		, CASE  WHEN M_店舗仕入先選択.店舗CD Is Null THEN 0 ELSE 1  END "
		xSql = xSql & "		,IsNull(M_店舗仕入先選択.優先順位,99) "
		xSql = xSql & "		,IsNull(M_店舗仕入先選択.自動検品区分,0) "
		xSql = xSql & "		,Isnull(M_店舗仕入先選択.取引終了日,'9999/99/99') "
		xSql = xSql & "FROM "
		xSql = xSql & "		(SELECT * "
		xSql = xSql & "		 FROM M_企業仕入先 "
		xSql = xSql & "		 WHERE 企業CD = ? "
			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
		xSql = xSql & "											) M_企業仕入先 "
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & "		(SELECT * "
		xSql = xSql & "		   FROM M_店舗仕入先選択 "
		xSql = xSql & "		  WHERE 企業CD = ? "
			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
		xSql = xSql & "		   AND 店舗CD = ? "
			Call xParameterList.AddNumeric(apTenpoListTbl( P_CON_SELECT_TENPO_CD,P_CON_FIRST_DATE), 4, 0)
		xSql = xSql & "											) M_店舗仕入先選択 "
		xSql = xSql & "ON "
		xSql = xSql & "		M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD "
		xSql = xSql & "AND	M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD "
		
		xSql = xSql & "LEFT JOIN "
		xSql = xSql & "		   (SELECT   M_仕入先営業所設定.企業CD "
		xSql = xSql & "					,M_仕入先営業所設定.仕入先CD "
		xSql = xSql & "					,M_仕入先営業所設定.店舗CD "
		xSql = xSql & "					,M_仕入先営業所.営業所略称 "	
		xSql = xSql & "			FROM	 M_仕入先営業所設定 "
		xSql = xSql & " 		LEFT JOIN	M_仕入先営業所 "
		xSql = xSql & "			ON			M_仕入先営業所設定.仕入先CD = M_仕入先営業所.仕入先CD "
		xSql = xSql & "			AND			M_仕入先営業所設定.営業所CD = M_仕入先営業所.営業所CD "
		xSql = xSql & "			WHERE		M_仕入先営業所設定.企業CD = ? "
			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
		xSql = xSql & "																			) M_仕入先営業所設定 "
		xSql = xSql & "ON "
		xSql = xSql & "		M_企業仕入先.企業CD = M_仕入先営業所設定.企業CD "
		xSql = xSql & "AND "
		xSql = xSql & "		M_企業仕入先.仕入先CD = M_仕入先営業所設定.仕入先CD "
		xSql = xSql & "AND "
		xSql = xSql & "	 	M_仕入先営業所設定.店舗CD = ? "
			Call xParameterList.AddNumeric(apTenpoListTbl( P_CON_SELECT_TENPO_CD,P_CON_FIRST_DATE), 4, 0)
		
		'◆検索条件で「営業所表示設定 = 営業所設定のあるもののみ表示する」が選択されている場合
		If apintEigyousyo = 1 Then
			xSql = xSql & "WHERE "
			xSql = xSql & "		M_仕入先営業所設定.営業所略称 IS NOT NULL "
		End If

	Case 1			'仕入先を選択し、紐付ける店舗を選択
		xSql = xSql & "SELECT "
		xSql = xSql & "		  ? "
			Call xParameterList.AddVarchar(Session.sessionid,20)
		xSql = xSql & "		,? "
			Call xParameterList.AddVarchar(xstrSysDate,19)
		xSql = xSql & "		,? "
			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
		xSql = xSql & "		,M_店舗.店舗CD "
		xSql = xSql & "		,M_店舗.店舗名称 "
		xSql = xSql & "		,IsNull(M_店舗仕入先選択.仕入先CD,0) "
		xSql = xSql & "		,''"
		xSql = xSql & "		, M_仕入先営業所.営業所略称 "
		xSql = xSql & "		,  CASE  WHEN M_店舗仕入先選択.仕入先CD Is Null THEN 0 ELSE 1  END  "
		xSql = xSql & "		,IsNull(M_店舗仕入先選択.優先順位,99) "
		xSql = xSql & "		,IsNull(M_店舗仕入先選択.自動検品区分,0) "
		xSql = xSql & "		,Isnull(M_店舗仕入先選択.取引終了日,'9999/99/99') "
		xSql = xSql & "FROM "
		xSql = xSql & "		(SELECT * FROM M_店舗 WHERE 企業CD = ? "
			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
		For xIdx = 0 To ubound(apTenpoListTbl, 2)
		    If (xIdx = 0) Then
		        xPara = "?"
		    Else
		       xPara = xPara & ",?"
		    End If
		    Call xParameterList.AddNumeric(apTenpoListTbl(P_CON_SELECT_TENPO_CD,xIdx), 4, 0)
		Next
		xSql = xSql & " AND 店舗CD In (" & xPara & ")"
		xSql = xSql & "												) M_店舗 "
		xSql = xSql & "LEFT JOIN "
	 	xSql = xSql & "			(SELECT	 M_店舗仕入先選択.企業CD "
	 	xSql = xSql & "					,M_店舗仕入先選択.仕入先CD "
	 	xSql = xSql & "					,M_店舗仕入先選択.優先順位 "
	 	xSql = xSql & "					,M_店舗仕入先選択.自動検品区分 "
	 	xSql = xSql & "					,M_店舗仕入先選択.取引終了日 "
	 	xSql = xSql & "					,M_店舗仕入先選択.店舗CD "
	 '	xSql = xSql & "					,M_仕入先営業所.営業所略称 "
		xSql = xSql & "			FROM 	M_店舗仕入先選択 "
		xSql = xSql & "			 WHERE	M_店舗仕入先選択.企業CD = ? "
			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
		xSql = xSql & "			 AND	M_店舗仕入先選択.仕入先CD = ? "
			Call xParameterList.AddNumeric(aplngKijunCd, 8, 0)
		xSql = xSql & "																		) M_店舗仕入先選択 "
		xSql = xSql & "ON "
		xSql = xSql & "		M_店舗.企業CD = M_店舗仕入先選択.企業CD "
		xSql = xSql & "AND	M_店舗.店舗CD = M_店舗仕入先選択.店舗CD "
		xSql = xSql & "			LEFT JOIN "
		xSql = xSql & "					(SELECT	 M_仕入先営業所設定.企業CD "
		xSql = xSql & "							,M_仕入先営業所設定.店舗CD "
		xSql = xSql & "							,M_仕入先営業所.営業所略称 "
		xSql = xSql & "					 FROM	M_仕入先営業所設定 "
		xSql = xSql & "					 LEFT JOIN	 M_仕入先営業所 "
		xSql = xSql & "					 		ON	 M_仕入先営業所設定.仕入先CD = M_仕入先営業所.仕入先CD	"
		xSql = xSql & "					 		AND  M_仕入先営業所設定.営業所CD = M_仕入先営業所.営業所CD "
		xSql = xSql & "					 WHERE	M_仕入先営業所設定.企業CD = ? "
			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
		xSql = xSql & "					 AND	M_仕入先営業所設定.仕入先CD = ? "
			Call xParameterList.AddNumeric(aplngKijunCd, 8, 0)
		xSql = xSql & "																		) M_仕入先営業所 "
		xSql = xSql & "			 ON		M_店舗.企業CD = M_仕入先営業所.企業CD "
		xSql = xSql & "			 AND	M_店舗.店舗CD = M_仕入先営業所.店舗CD "
		
		'◆検索条件で「営業所表示設定 = 営業所設定のあるもののみ表示する」が選択されている場合
		If apintEigyousyo = 1 Then
			xSql = xSql & "WHERE "
			xSql = xSql & "		M_仕入先営業所.営業所略称 IS NOT NULL "
		End If			

	End Select
	
	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afWM_Touroku(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		Exit function
	End If

	apWkSystemTime = xstrSysDate
	Set xParameterList = Nothing   
	afWM_Touroku = true

End function

function afMeisai_Hyouji()
'************************************************************************
'*  関数名      : function afMeisai_Hyouji()
'*  機能概要    : 明細表示
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'*              : Rev 14.11.10 設定基準が店舗の場合、優先順位順にならない不具合を修正 by 田坂
'************************************************************************	

	afMeisai_Hyouji = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    If apintSetteiKijun = 0 Then		'設定基準が『店舗を選択し、紐付ける仕入先を選択』の場合	
    xSql = xSql & "		   WM_店舗仕入先選択.仕入先CD"
    xSql = xSql & "		  ,WM_店舗仕入先選択.仕入先名称"
    Else								'設定基準が『仕入先を選択し、紐付ける店舗を選択』の場合	
    xSql = xSql & "		   WM_店舗仕入先選択.店舗CD"
    xSql = xSql & "		  ,WM_店舗仕入先選択.店舗名称"
    End If
    xSql = xSql & "		  ,WM_店舗仕入先選択.営業所名称"
    xSql = xSql & "		  ,WM_店舗仕入先選択.優先順位 "
    xSql = xSql & "		  ,WM_店舗仕入先選択.自動検品区分"
    xSql = xSql & "		  ,WM_店舗仕入先選択.取引終了日"
    xSql = xSql & "		  ,WM_店舗仕入先選択.選択"
    xSql = xSql & "		  ,削除否対象.企業CD "
        
	xSql = xSql & "FROM WM_店舗仕入先選択 "
	xSql = xSql & "LEFT JOIN "
	xSql = xSql & "			(SELECT "
    xSql = xSql & "					 企業CD "
    xSql = xSql & "					,店舗CD "
    xSql = xSql & "					,仕入先CD "
    xSql = xSql & "			 FROM	S_仕入伝票HF "
    xSql = xSql & "			 WHERE	企業CD = ? "
  		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
  	If apintSetteiKijun <> 0 Then		'設定基準が『仕入先を選択し、紐付ける店舗を選択』の場合	
  		xSql = xSql & "		 AND	仕入先CD = ? "
  		Call xParameterList.AddNumeric(aplngKijunCd, 8, 0)
  	End If
  	xSql = xSql & " GROUP BY  企業CD "
  	xSql = xSql & "			, 店舗CD "
  	xSql = xSql & "			, 仕入先CD "
	xSql = xSql & "		UNION "
    xSql = xSql & "			 SELECT "
    xSql = xSql & "					 企業CD "
    xSql = xSql & "					,店舗CD "
    xSql = xSql & "					,仕入先CD "
    xSql = xSql & "			 FROM	H_発注F "
    xSql = xSql & "			 WHERE	企業CD = ? "
    	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
    If apintSetteiKijun <> 0 Then		'設定基準が『仕入先を選択し、紐付ける店舗を選択』の場合	
  		xSql = xSql & "		 AND	仕入先CD = ? "
  		Call xParameterList.AddNumeric(aplngKijunCd, 8, 0)
  	End If
    xSql = xSql & " GROUP BY  企業CD "
  	xSql = xSql & "			, 店舗CD "
  	xSql = xSql & "			, 仕入先CD "
    xSql = xSql & "												) 削除否対象 "
    xSql = xSql & "ON "
    xSql = xSql & "		WM_店舗仕入先選択.企業CD = 削除否対象.企業CD "
    xSql = xSql & "AND	WM_店舗仕入先選択.店舗CD = 削除否対象.店舗CD "
    If apintSetteiKijun = 0 Then		'設定基準が『店舗を選択し、紐付ける仕入先を選択』の場合	
    	xSql = xSql & "AND	WM_店舗仕入先選択.仕入先CD = 削除否対象.仕入先CD "
  	End If
    xSql = xSql & "WHERE "
    xSql = xSql & "		WM_店舗仕入先選択.SESSIONID = ? "
    	Call xParameterList.AddVarchar(Session.sessionid,20)
    xSql = xSql & "AND	WM_店舗仕入先選択.作成日時 = ? "
    	Call xParameterList.AddVarchar(apWkSystemTime,19)
    xSql = xSql & "AND	WM_店舗仕入先選択.企業CD = ? "
    	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
    	
    If apintSetteiKijun = 0 Then		'店舗を選択し、紐付ける仕入先を選択』
  		xSql = xSql & "ORDER BY  WM_店舗仕入先選択.店舗CD DESC "
    	xSql = xSql & "			,WM_店舗仕入先選択.優先順位 "
    	xSql = xSql & "			,WM_店舗仕入先選択.仕入先CD "
    Else								'『仕入先を選択し、紐付ける店舗を選択』	
    	xSql = xSql & "ORDER BY  WM_店舗仕入先選択.仕入先CD DESC "
   	 	xSql = xSql & "			,WM_店舗仕入先選択.店舗CD "
	End If

	apintResult = cfMkSearchTbl_Param(xSql,xParameterList,apintPageHoukou, apintMaxCount,aplngRcdNumber, xListCnt, apListTbl,"afMeisai_Hyouji(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	If apintResult = SQL_NG Or apintResult = SQL_DATA_NONE Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	apintRcdCount = xListCnt 
	Set xParameterList = Nothing    
	afMeisai_Hyouji = true

End function

function afDeleteTbl_Select()
'************************************************************************
'*  関数名      : function afDeleteTbl_Select 
'*  機能概要    : 削除対象一覧を取得
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************	

	afDeleteTbl_Select = false

	Dim xParameterList
	Dim xListCnt
	Dim xSql
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " select "
	xSql = xSql & "			企業CD"
	xSql = xSql & "		   ,店舗CD"
	xSql = xSql & "		   ,仕入先CD"
	xSql = xSql & "   from WM_店舗仕入先選択 WM"
	xSql = xSql & "  where exists(select 'X' from M_店舗仕入先選択 M"
	xSql = xSql & " 			   where WM.企業CD = M.企業CD"
	xSql = xSql & " 				 and WM.店舗CD = M.店舗CD"
	xSql = xSql & " 				 and WM.仕入先CD = M.仕入先CD"
	xSql = xSql & " 				 and WM.作成日時 > M.更新日付"
	xSql = xSql & " 				 and WM.SESSIONID = ? "
		Call xParameterList.AddVarchar(Session.sessionid, 20)
	xSql = xSql & " 				 and WM.作成日時 = ? "
		Call xParameterList.AddVarchar(apWkSystemTime, 19)
	xSql = xSql & " 				 and WM.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	If apintSetteiKijun = 0 Then		'『店舗を選択し、紐付ける仕入先を選択』	
	xSql = xSql & " 				 and WM.店舗CD = ? "
		Call xParameterList.AddNumeric(apTenpoListTbl(P_CON_SELECT_TENPO_CD,P_CON_FIRST_DATE), 4, 0)
	Else								'『仕入先を選択し、紐付ける店舗を選択』	
	xSql = xSql & " 				 and WM.仕入先CD = ? "
		Call xParameterList.AddNumeric(aplngKijunCd,8,0)
	End If
	xSql = xSql & " 				 and WM.選択 = 0 )"
	
	'SQL実行
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apKoushinListTbl, "afDeleteTbl_Select(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case apintResult
	Case SQL_NG 'エラー発生
		Set xParameterList = Nothing
		Exit Function
	End Select
	
	Set xParameterList = Nothing   
	afDeleteTbl_Select = true
End function

function afDeleteTb()
'************************************************************************
'*  関数名      : function afDeleteTb
'*  機能概要    : 削除処理
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************	
	
	afDeleteTb = false
	
	Dim xParameterList
	Dim xIdx
	Dim xListCnt
	Dim xSql

	Set xParameterList = New ParameterList

	for xIdx = 0 to ubound(apKoushinListTbl, 2)
		xParameterList.Clear()
	
		xSql = ""
		xSql = xSql & " DELETE FROM M_店舗仕入先選択 "
		xSql = xSql & " WHERE 企業CD = ? "
		Call xParameterList.AddNumeric(apKoushinListTbl(P_CON_KIGYOU_CD,xIdx), 8, 0)
		xSql = xSql & " AND 店舗CD = ? "
		Call xParameterList.AddNumeric(apKoushinListTbl(P_CON_TENPO_CD,xIdx), 4, 0)
		xSql = xSql & " AND 仕入先CD = ? "
		Call xParameterList.AddNumeric(apKoushinListTbl(P_CON_SIIRESAKI_CD,xIdx), 8, 0)

		If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDeleteTb(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)) Then
			'DBアクセスエラー
			call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
			Set xParameterList = Nothing   
			apintResult = SQL_NG
			exit function
		Else
			call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xListCnt)
		End If		
	Next
	Set xParameterList = Nothing   
	afDeleteTb = true
End function

function afUpdateTbl_Select()
'************************************************************************
'*  関数名      : function afUpdateTbl_Select 
'*  機能概要    : 更新対象一覧を取得
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************	

	afUpdateTbl_Select = false

	Dim xParameterList
	Dim xListCnt
	Dim xSql
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " select "
	xSql = xSql & "			企業CD"
	xSql = xSql & "		   ,店舗CD"
	xSql = xSql & "		   ,仕入先CD"
	xSql = xSql & "		   ,優先順位"
	xSql = xSql & "		   ,自動検品区分"
	xSql = xSql & "		   ,取引終了日"
	xSql = xSql & "   from WM_店舗仕入先選択 WM"
	xSql = xSql & "  where exists(select 'X' from M_店舗仕入先選択 M "
	xSql = xSql & " 			   where WM.企業CD = M.企業CD "
	xSql = xSql & " 				 and WM.店舗CD = M.店舗CD "
	xSql = xSql & " 				 and WM.仕入先Cd = M.仕入先CD "
	xSql = xSql & "					 and ( 	WM.優先順位 <> M.優先順位 "
    xSql = xSql & "						or	WM.自動検品区分	<> M.自動検品区分 "
    xSql = xSql & "						or	WM.取引終了日 <> M.取引終了日) "
	xSql = xSql & " 				 and WM.作成日時 > M.更新日付"
	xSql = xSql & " 				 and WM.SESSIONID = ? "
		Call xParameterList.AddVarchar(Session.sessionid, 20)
	xSql = xSql & " 				 and WM.作成日時 = ? "
		Call xParameterList.AddVarchar(apWkSystemTime, 19)
	xSql = xSql & " 				 and WM.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	If apintSetteiKijun = 0 Then		'設定基準が『店舗を選択し、紐付ける仕入先を選択』の場合	
	xSql = xSql & " 				 and WM.店舗CD = ? "
		Call xParameterList.AddNumeric(apTenpoListTbl( P_CON_SELECT_TENPO_CD,P_CON_FIRST_DATE), 4, 0)
	Else								'設定基準が『仕入先を選択し、紐付ける店舗を選択』の場合	
	xSql = xSql & " 				 and WM.仕入先CD = ? "
		Call xParameterList.AddNumeric(aplngKijunCd,8,0)
	End If
	xSql = xSql & " 				 and WM.選択 = 1 )"
	
	'SQL実行
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apKoushinListTbl, "afUpdateTbl_Select(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case apintResult
	Case SQL_NG 'エラー発生
		Set xParameterList = Nothing
		Exit Function
	End Select
	
	Set xParameterList = Nothing   
	afUpdateTbl_Select = true

End function

function afUpdateTb()
'************************************************************************
'*  関数名      : function afUpdateTb
'*  機能概要    : 更新処理
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************	
	
	afUpdateTb = false
	
	Dim xParameterList
	Dim xIdx
	Dim xListCnt
	Dim xSql
	Dim xstrSysDate

	Set xParameterList = New ParameterList
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    xstrSysDate = cfSetDatetime()
    
	for xIdx = 0 to ubound(apKoushinListTbl, 2)
		xParameterList.Clear()
	
		xSql = ""
		xSql = xSql & " update M_店舗仕入先選択 "
		xSql = xSql & "	set "
    	xSql = xSql & "				優先順位 = ? "
    		Call xParameterList.AddNumeric(apKoushinListTbl(P_CON_YUUSEN_JUNI,xIdx), 4, 0)
    	xSql = xSql & "				,自動検品区分 = ? "
    		Call xParameterList.AddNumeric(apKoushinListTbl(P_CON_JIDOU_KENPIN_KUBUN,xIdx), 1, 0)
    	xSql = xSql & "				,取引終了日 = ? "
    		Call xParameterList.AddVarchar(apKoushinListTbl(P_CON_TORIHIKI_SYUURYOUBI,xIdx), 10)
    	xSql = xSql & "				,ユーザID = ? "
    		Call xParameterList.AddVarchar(apstrLogonUserId, 8)
    	xSql = xSql & "				,更新日付 = ? "
    			Call xParameterList.AddVarchar(xstrSysDate, 19)
		xSql = xSql & " WHERE 企業CD = ? "
			Call xParameterList.AddNumeric(apKoushinListTbl(P_CON_KIGYOU_CD,xIdx), 8, 0)
		xSql = xSql & " AND 店舗CD = ? "
			Call xParameterList.AddNumeric(apKoushinListTbl(P_CON_TENPO_CD,xIdx), 4, 0)
		xSql = xSql & " AND 仕入先CD = ? "
			Call xParameterList.AddNumeric(apKoushinListTbl(P_CON_SIIRESAKI_CD,xIdx), 8, 0)

		If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afUpdateTb(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)) Then
			'DBアクセスエラー
			call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
			Set xParameterList = Nothing   
			apintResult = SQL_NG
			exit function
		Else
			call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xListCnt)
		End If		
	Next
	Set xParameterList = Nothing   
	afUpdateTb = true
End function

function afInsertTbl_Select()
'************************************************************************
'*  関数名      : function afInsertTbl_Select 
'*  機能概要    : 登録対象一覧を取得
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************	

	afInsertTbl_Select = false

	Dim xParameterList
	Dim xListCnt
	Dim xSql
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " select "
	xSql = xSql & "			企業CD"
	xSql = xSql & "		   ,店舗CD"
	xSql = xSql & "		   ,仕入先CD"
	xSql = xSql & "		   ,優先順位"
	xSql = xSql & "		   ,自動検品区分"
	xSql = xSql & "		   ,取引終了日"
	xSql = xSql & "   from WM_店舗仕入先選択 WM"
	xSql = xSql & "   where "
	xSql = xSql & " 				 WM.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & " 				 and WM.SESSIONID = ? "
		Call xParameterList.AddVarchar(Session.sessionid, 20)
	xSql = xSql & " 				 and WM.作成日時 = ? "
		Call xParameterList.AddVarchar(apWkSystemTime, 19)
	If apintSetteiKijun = 0 Then		'設定基準が『店舗を選択し、紐付ける仕入先を選択』の場合	
	xSql = xSql & " 				 and WM.店舗CD = 0 "
	Else								'設定基準が『仕入先を選択し、紐付ける店舗を選択』の場合	
	xSql = xSql & " 				 and WM.仕入先CD = 0 "
	End If
	xSql = xSql & " 				 and WM.選択 = 1 "
	
	'SQL実行
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apKoushinListTbl, "afInsertTbl_Select(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case apintResult
	Case SQL_NG 'エラー発生
		Set xParameterList = Nothing
		Exit Function
	End Select
	
	Set xParameterList = Nothing   
	afInsertTbl_Select = true
End function

function afInsertTb()
'************************************************************************
'*  関数名      : function afInsertTb
'*  機能概要    : 登録処理
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************	
	
	afInsertTb = false
	
	Dim xParameterList
	Dim xIdx
	Dim xListCnt
	Dim xSql
	Dim xstrSysDate
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    xstrSysDate = cfSetDatetime()
	
	Set xParameterList = New ParameterList
	for xIdx = 0 to ubound(apKoushinListTbl, 2)
		xParameterList.Clear()
	
		xSql = ""
		xSql = xSql & " Insert into  M_店舗仕入先選択( "
		xSql = xSql & "									企業CD "
		xSql = xSql & "									,店舗CD "
		xSql = xSql & "									,仕入先CD "
		xSql = xSql & "									,優先順位 "
		xSql = xSql & "									,自動検品区分 "
		xSql = xSql & "									,取引終了日 "
		xSql = xSql & "									,ユーザID "
		xSql = xSql & "									,更新日付) "

		xSql = xSql & "	values ( "
		xSql = xSql & "				? "
			Call xParameterList.AddNumeric(apKoushinListTbl(P_CON_KIGYOU_CD,xIdx), 8, 0)
		If apintSetteiKijun = 0 Then		'設定基準が『店舗を選択し、紐付ける仕入先を選択』の場合	
		xSql = xSql & "				, ? "
			Call xParameterList.AddNumeric(apTenpoListTbl( P_CON_SELECT_TENPO_CD,P_CON_FIRST_DATE), 4, 0)
		xSql = xSql & "     		, ? "
			Call xParameterList.AddNumeric(apKoushinListTbl(P_CON_SIIRESAKI_CD,xIdx), 8, 0)
		Else								'設定基準が『仕入先を選択し、紐付ける店舗を選択』の場合	
		xSql = xSql & "				, ? "
			Call xParameterList.AddNumeric(apKoushinListTbl(P_CON_TENPO_CD,xIdx), 4, 0)
		xSql = xSql & "     		, ? "
			Call xParameterList.AddNumeric(aplngKijunCd, 8, 0)
		
		End If
		
		xSql = xSql & "				, ? "
		    Call xParameterList.AddNumeric(apKoushinListTbl(P_CON_YUUSEN_JUNI,xIdx), 4, 0)
		xSql = xSql & "        		, ? "
		    Call xParameterList.AddNumeric(apKoushinListTbl(P_CON_JIDOU_KENPIN_KUBUN,xIdx), 1, 0)
		xSql = xSql & "				, ? "
		    Call xParameterList.AddVarchar(apKoushinListTbl(P_CON_TORIHIKI_SYUURYOUBI,xIdx), 10)
		xSql = xSql & "				, ? "
			Call xParameterList.AddVarchar(apstrLogonUserId, 8)
		xSql = xSql & "				, ?  )"
			Call xParameterList.AddVarchar(xstrSysDate, 19)

		If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afInsertTb(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)) Then
			'DBアクセスエラー
			call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
			Set xParameterList = Nothing   
			apintResult = SQL_NG
			exit function
		Else
			call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xListCnt)
		End If		
	Next
	Set xParameterList = Nothing   
	afInsertTb = true
End function

function afWM_Update()
'************************************************************************
'*  関数名      : function afWM_Update
'*  機能概要    : ワークテーブルの更新
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************	

	afWM_Update = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xIdx
	
	Set xParameterList = New ParameterList
	
	for xIdx = 0 to apintDetaListCnt
	xParameterList.Clear()
		xSql = ""
    	xSql = xSql & " update WM_店舗仕入先選択 "
    	xSql = xSql & "			set	 選択 = ? "
    		Call xParameterList.AddNumeric(apstrSentakuList(xIdx), 1, 0)
    	xSql = xSql & "				,優先順位 = ? "
    		Call xParameterList.AddNumeric(apstrYuusenJuniList(xIdx), 4, 0)
    	xSql = xSql & "				,自動検品区分 = ? "
    		Call xParameterList.AddNumeric(apstrJidouKenpinList(xIdx), 1, 0)
    	xSql = xSql & "				,取引終了日 = ? "
    		Call xParameterList.AddVarchar(apstrTorihikiEnd(xIdx), 10)
    		
    	xSql = xSql & "	where SESSIONID = ? "
    		Call xParameterList.AddVarchar(Session.sessionid, 20)
    	xSql = xSql & "	  and 作成日時 = ? "
    		Call xParameterList.AddVarchar(apWkSystemTime, 19)
    	xSql = xSql & "	  and 企業CD = ? "
    		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
    	If apintSetteiKijun = 0 Then		'設定基準が『店舗を選択し、紐付ける仕入先を選択』の場合	
    		xSql = xSql & "	  and 仕入先CD = ? "
    		Call xParameterList.AddNumeric(apstrKijunCdList(xIdx), 8, 0)
    	Else								'設定基準が『仕入先を選択し、紐付ける店舗を選択』の場合	
    		xSql = xSql & "	  and 店舗CD = ? "
    		Call xParameterList.AddNumeric(apstrKijunCdList(xIdx), 4, 0)
    	End If
    	
    	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afWM_Update(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing   
			apintResult = SQL_NG
			Exit function
		End If    	
	Next
	
	Set xParameterList = Nothing   
	afWM_Update = true

End function

Sub asCreateHtml_Meisai_Search()
	Dim xlngIdx

	'検索処理結果HTMLを作成
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	Dim xMaxCount			'データ表示件数
	Dim xRcdNumber			'データレコード位置（指定ページNo）
	Dim xRcdCount			'データ数
	Dim xSearchResult		'データ検索結果
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx
	Dim xintCount
	
	xMaxCount = apintMaxCount
	xRcdNumber = aplngRcdNumber
	xRcdCount = apintRcdCount
	xSearchResult = apintResult
	
	' 現在ページ
	xPage = xRcdNumber/xMaxCount + 1
	' 総ページ数
	xPageMax = (xRcdCount + xMaxCount - 1) \ xMaxCount
	
	' ボタン表示制御
	If xSearchResult = BUTTON_BACK Or xSearchResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If xSearchResult = BUTTON_NEXT Or xSearchResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>

<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
<table width="100%">
	<colgroup>
		<col width="150px">
		<col width="20px">
		<col width="*">
	</colgroup>
	<tr>
		<td>
			表示件数
		</td>
		<td>
			：
		</td>
		<td>
			<% = apintMaxCount %>	件
		</td>
	</tr>
	<tr>
		<td>
			設定基準
		</td>
		<td>
			：
		</td>
		<td>
		<%If apintSetteiKijun = 0 Then%>
			店舗を選択し、紐付ける仕入先を選択
		<%Else%>
			仕入先を選択し、紐付ける店舗を選択
		<%End If%>
		</td>
	</tr>
	<tr>
		<td>
		<%If apintSetteiKijun = 0 Then%>
			店舗名
		<%Else%>
			仕入先名
		<%End If%>
		</td>
		<td>
			：
		</td>
		<td>
			<% =apstrKijunName %>
		</td>
	</tr>
	<tr>
		<td>
			営業所表示設定
		</td>
		<td>
			：
		</td>
		<td>
		<%If apintEigyousyo = 0 Then%>
			全て
		<%Else%>
			営業所設定のあるもののみ表示する
		<%End If%>
		</td>
	</tr>
</table>
</div>

<div id="divMeisaiMain" class="divMeisaiMain">
<form name="frmMeisai" id="idFrmMeisai">
<div id="divPageButtons">
<table style="width:700px;">
	<tr>
		<td width="90px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgCopy_SelectAll" class="img_button" alt="全選択"
		 	onclick="$('#divMeisaiMain').find('input.chkSentaku_Flg:not(:disabled)').attr('checked','checked');" />
		</td>
		<td width="90px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgCopy_SelectAllCancel" class="img_button" alt="全選択解除"
		 	onclick="$('#divMeisaiMain').find('input.chkSentaku_Flg:not(:disabled)').removeAttr('checked');" />
		</td>
		<td width="40px" class="cell_right">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
		 	onclick="asPageMove(this);" />
		</td>
		<td width="40px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			 onclick="asPageMove(this);" />
		</td>
		<td width="130px" class="cell_right">
			<select id="selPage" class="selNum4" onchange="asPageMove(this);" style="vertical-align:middle;">
			<%	For xIdx = 1 To xPageMax %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
			<%	Next %>
			</select> /<% = xPageMax %>ページ
		</td>
		<td width="50px" class="cell_left">
			（<% = xRcdCount %>件）
		</td>
		<td width="40px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			 onclick="asPageMove(this);" />
		</td>
		<td width="40px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			 onclick="asPageMove(this);" />
		</td>
		<td width="140px" class="cell_right">
			表示件数
			<select id="selMeisai_MaxCount" class="selNum3" onchange="onChange_MaxCount(this.value);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select> 件
		</td>
	</tr>
</table>
<input type="hidden" id="hidMaxCount"      value="<% = apintMaxCount %>" />
<input type="hidden" id="hidRcdNumber"     value="<% = aplngRcdNumber %>" />
<input type="hidden" id="hidPageMax"       value="<% = xPageMax %>" />
<input type="hidden" id="hidWkSystemTime"       value="<% = apWkSystemTime %>" />
<input type="hidden" id="hidSetteiKijun"       value="<% = apintSetteiKijun %>" />
<input type="hidden" id="hidKijunCd"       value="<% = aplngKijunCd %>" />
<input type="hidden" id="hidKijunName"       value="<% = apstrKijunName %>" />
</div>

<table class="tbl_radius tbl_shadow tbl_border" style="width:1250px;">
	<col width="75px">
	<col width="200px">
	<col width="210x">
	<col width="30px">
	<col width="55px">
	<col width="430px">
	<col width="220px">
	<tr>
		<td class="cell_header cell_center">
		<%If apintSetteiKijun = 0 Then%>
			仕入先コード
		<%Else%>
			店舗コード
		<%End If%>
		</td>
		<td class="cell_header cell_center">
		<%If apintSetteiKijun = 0 Then%>
			仕入先名
		<%Else%>
			店舗名
		<%End If%>
		</td>
		<td class="cell_header cell_center">
			営業所
		</td>
		<td class="cell_header cell_center">
			選択
		</td>
		<td class="cell_header cell_center">
			優先順位
		</td>
		<td class="cell_header cell_center">
			自動検品区分
		</td>
		<td class="cell_header cell_center">
			取引終了日
		</td>
	</tr>
	<%
	for xIdx = 0 to ubound(apListTbl, 2)%>
	<tr>
		<td class="cell_field cell_right">
			<%= apListTbl(P_CON_SETTEI_KIJUN_CD,xIdx)%>
			<input type="hidden" id="hidKijunCode_<% = xIdx %>" value="<%= apListTbl(P_CON_SETTEI_KIJUN_CD,xIdx)%>" />
		</td>
		<td class="cell_field cell_left">
			<%= apListTbl(P_CON_SETTEI_KIJUN_NM,xIdx)%>
		</td>
		<td class="cell_field cell_left">
			<%= apListTbl(P_CON_EIGYOUSYO_NM,xIdx)%>
		</td>
		<td class="cell_field cell_center">
			<%If IsNull(apListTbl( P_CON_SAKUJO_HITAISYOU,xIdx)) Then %>
				<input type="checkbox" id="chkSentaku_<% = xIdx %>" class="chkSentaku_Flg"
				<% = cfCompareToChecked(apListTbl( P_CON_SENTAKU,xIdx), 1) %> value="1"/>
			<%Else%>
				<input type="checkbox" id="chkSentaku_<% = xIdx %>" class="chkSentaku_Flg"
				<% = cfCompareToChecked(apListTbl( P_CON_SENTAKU,xIdx), 1) %>  disabled="disabled" value="1"/>
			<%End If%>
		</td>
		<td class="cell_field cell_center">
			<%If Left(apListTbl(P_CON_YUUEN_JUNI,xIdx),2) = "99" then%>
			<input type="text" id="txtYuusenJuni_<% = xIdx %>" name="txtYuusenJuni" maxlength="2" class="txtNum4"/>
			<%Else%>
			<input type="text" id="txtYuusenJuni_<% = xIdx %>" name="txtYuusenJuni" maxlength="2" class="txtNum4"
			value = "<%= apListTbl(P_CON_YUUEN_JUNI,xIdx)%>"/>
			<%End If%>
		</td>
		<td class="cell_field cell_left">
			<input type="radio" value="0" name="rdoJidoKenpin_<% = xIdx %>" id="rdoJidoKenpin0_<% = xIdx %>"
			<% = cfCompareToChecked(apListTbl( P_CON_JIDOU_KENPIN,xIdx), 0) %>>
			<label for="rdoJidoKenpin0_<% = xIdx %>">しない</label>
			<input type="radio" value="1" name="rdoJidoKenpin_<% = xIdx %>" id="rdoJidoKenpin1_<% = xIdx %>"
			<% = cfCompareToChecked(apListTbl( P_CON_JIDOU_KENPIN,xIdx), 1) %>>
			<label for="rdoJidoKenpin1_<% = xIdx %>">委任</label>
			<input type="radio" value="2" name="rdoJidoKenpin_<% = xIdx %>" id="rdoJidoKenpin2_<% = xIdx %>"
			<% = cfCompareToChecked(apListTbl( P_CON_JIDOU_KENPIN,xIdx), 2) %>>
			<label for="rdoJidoKenpin2_<% = xIdx %>">初回のみ</label>
			<input type="radio" value="3" name="rdoJidoKenpin_<% = xIdx %>" id="rdoJidoKenpin3_<% = xIdx %>"
			<% = cfCompareToChecked(apListTbl( P_CON_JIDOU_KENPIN,xIdx), 3) %>>
			<label for="rdoJidoKenpin3_<% = xIdx %>">発注分のみ</label>
			<input type="radio" value="4" name="rdoJidoKenpin_<% = xIdx %>" id="rdoJidoKenpin4_<% = xIdx %>"
			<% = cfCompareToChecked(apListTbl( P_CON_JIDOU_KENPIN,xIdx), 4) %>>
			<label for="rdoJidoKenpin4_<% = xIdx %>">変更無分のみ</label>
		</td>
		<td class="cell_field cell_left">
			<!--年-->
			<%If apListTbl(P_CON_TORIHKI_END,xIdx) = "9999/99/99" Then%>
				<input type="text" id="idYear_<% = xIdx %>" name="selYear" class="txtNum4" value="" maxlength="4" style="vertical-align: middle;">
			<%Else%>
				<input type="text" id="idYear_<% = xIdx %>" name="selYear" class="txtNum4" value="<%= Left(apListTbl(P_CON_TORIHKI_END,xIdx),4) %>"
				 maxlength="4" style="vertical-align: middle;">
			<%End If%>	年	
			
			<!--月-->
			<select size="1" id="idMonth_<% = xIdx %>" name="selMonth" class="selNum3">
				<option value="99" selected></option>
				<%
				for xlngIdx = 1 to 12
				If apListTbl(P_CON_TORIHKI_END,xIdx) <> "9999/99/99" then
					If xlngIdx = CINT(Mid(apListTbl(P_CON_TORIHKI_END,xIdx),6,2)) Then%>
						<option value="<%=right("00" & xlngIdx,2)%>" selected><%=xlngIdx%></option>
					<%Else%>
						<option value="<%=right("00" & xlngIdx,2)%>"><%=xlngIdx%></option>
					<%End If%>
				<%Else%>
					<option value="<%=right("00" & xlngIdx,2)%>"><%=xlngIdx%></option>
				<%End If%>
				<%Next%>
			</select>	月
				
			<!--日-->
			<select size="1" id="idDay_<% = xIdx %>" name="selDay" class="selNum3">
				<option value="99" selected></option>
				<%
				for xlngIdx = 1 to 31
				If apListTbl(P_CON_TORIHKI_END,xIdx) <> "9999/99/99" then
					If xlngIdx = CINT(Right(apListTbl(P_CON_TORIHKI_END,xIdx),2)) Then%>
					<option value="<%=right("00" & xlngIdx,2)%>" selected><%=xlngIdx%></option>
					<%Else%>
					<option value="<%=right("00" & xlngIdx,2)%>"><%=xlngIdx%></option>
					<%End If%>
				<%Else%>
					<option value="<%=right("00" & xlngIdx,2)%>"><%=xlngIdx%></option>
				<%End If%>
			<%next%>
			</select>	日
		</td>
	</tr>
	<%Next%>
 	<input type="hidden" name="hidDetaListCnt" id="hidDetaListCnt"      value="<% = ubound(apListTbl, 2) %>" />
</table>
</form>
</div>
<%
End Sub
%>
