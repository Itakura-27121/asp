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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf910/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'*              : Rev 16.6.28  No.16_023 発注締不正防止対応分 by 末永
'************************************************************************
	'■変数宣言
	Dim objBASP
	Dim apintResult
	
	Dim apintGyousyaName		'業者名チェックボックス
	Dim apintGyousyaSyokuzaiCd	'業者食材コードチェックボックス
	Dim apintGyousyaSyokuzaiName'業者食材名チェックボックス
	Dim apintHacchuTanka		'発注単価チェックボックス
	DIm apintHacchuTani			'発注単位チェックボックス
	Dim apstrChikuSelect		'地区セレクトボックス
	Dim apstrTenpoSelect		'店舗セレクトボックス
	Dim apintDispTani			'表示単位ラジオボタン
	Dim apstrChikuSelectList	'地区CDを格納する配列
	Dim apstrTenpoSelectList()	'店舗CDを格納する配列
	Dim apSyokuzaiId			'選択された食材ID(初期)
	Dim apKigyoSyokuzaiCd		'選択された企業食材CD
	Dim apSyokuzaiNo			'Noの連想配列/選択されたNo
	
	Dim apstrSysDate			'更新日付
	Dim apGyousyaInfomation()	'業者情報格納配列
	Dim aparrKigyoInfo()		'企業データ格納配列
	Dim aparrChikuTenpoInfo()	'地区・店舗データ格納配列
	Dim aplngSyookuzaiID_Yotei	'ラジオボタンで選択された食材ID
	Dim aplngSyokuzaiIDEda_Yotei'ラジオボタンで選択された食材ID枝番
	DIm aplngChiku				'ボタンが押下された地区Cd
	Dim aplngTenpo				'ボタンが押下された店舗CD
	Dim apintPageHoukou			'初回(=0),次ページ処理(=1),前ページ処理(=2)
	Dim apintMaxCount			'1ページ最大表示件数
	Dim aplngRcdNumber			'検索開始レコード位置
	Dim apintRcdCount			'検索結果レコード数
	Dim apintModeFlag			'0:検索実行、1:ページ遷移
	Dim apstrKitenDay			'基点日
	Dim apintOldNewFlag			'0:旧反映ボタン、1:新反映ボタン
	Dim apstrStartDay			'新仕入先開始日
	Dim apSearchFlag			'0:検索前、1:検索後、2:反映・解除押下時
	
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP 				= Server.CreateObject("BASP21")
	apstrLogName     			= cfRequestToCStr("strLogName")
	apintGyousyaName   			= cfRequestToCInt("intGyousyaName",0)			'業者名チェックボックス
	apintGyousyaSyokuzaiCd   	= cfRequestToCInt("intGyousyaSyokuzaiCd",0)		'業者食材コードチェックボックス
	apintGyousyaSyokuzaiName   	= cfRequestToCInt("intGyousyaSyokuzaiName",0)	'業者食材名チェックボックス
	apintHacchuTanka   			= cfRequestToCInt("intHacchuTanka",0)			'発注単価チェックボックス
	apintHacchuTani   			= cfRequestToCInt("intHacchuTani",0)			'発注単位チェックボックス
	apstrChikuSelect 			= cfRequestToCStr("strChikuSelect")				'地区ｾﾚｸﾄﾎﾞｯｸｽ
	apstrTenpoSelect   			= cfRequestToCStr("strTenpoSelect")				'店舗ｾﾚｸﾄﾎﾞｯｸｽ
	apintDispTani   			= cfRequestToCInt("intDispTani",0)			'表示単位ラジオボタン
	apKigyoSyokuzaiCd   		= cfRequestToCStr("strKigyoSyokuzaiCd")		'選択された企業食材CD
	apSyokuzaiId   				= cfRequestToCStr("strSyokuzaiId")				'選択された食材ID
	aplngSyookuzaiID_Yotei   	= cfRequestToCLng("lngSyookuzaiID_Yotei",0)		'ラジオボタンで選択された食材ID
	aplngSyokuzaiIDEda_Yotei   	= cfRequestToCLng("lngSyokuzaiIDEda_Yotei",0)	'ラジオボタンで選択された食材ID枝番
	aplngChiku   				= cfRequestToCStr("lngChiku")					'ボタン押下された地区CD
	aplngTenpo   				= cfRequestToCStr("lngTenpo")					'ボタン押下された店舗CD
	apintPageHoukou     		= cfRequestToCInt("intPageHoukou", 0)			'初回(=0)、次ページ処理(=1)、前ページ処理(=2)
	apintMaxCount 				= cfRequestToCInt("intPageKensu",0)				'1ページ最大表示件数
	aplngRcdNumber				= cfRequestToCInt("lngRcdNumber", 0)			'レコード位置
	apintModeFlag   			= cfRequestToCInt("intModeFlag",0)				'0:検索実行、1:ページ遷移
	apstrSysDate   				= cfRequestToCStr("strSysDate")					'作成日付
	apintOldNewFlag				= cfRequestToCInt("intOldNewFlag",0)			'0:旧反映ボタン、1:新反映ボタン
	apSyokuzaiNo				= cfRequestToCInt("intNo",0)					'反映ボタン押下時のNo
	apintFcMode     			= cfRequestToCInt("intFcMode", 0)
	apstrKitenDay     			= cfRequestToCStr("strKitenDay")
	apstrStartDay     			= cfRequestToCStr("strStartDay")				'新仕入先開始日
	apSearchFlag				= cfRequestToCInt("intSearchFlag", 0)			'0:検索前、1:検索後、2:反映・解除押下時
	Set objBASP 				= Nothing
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
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Select Case apintModeFlag
	'▼検索実行
	Case 0

		apstrChikuSelectList 	= split(apstrChikuSelect,",")		        
		
		'店舗CDの取得
		If Not(afHyouji_Tenpo()) Then
		   	Call asSetErrResult()	
		End If
		
		'No、食材ID-食材ID枝番の取得
		If Not(afSyokuzai_No()) Then 
		   	Call asSetErrResult()	
		End If
		
		'業者情報の取得
		If Not(afGyousya_Infomation()) Then
		   	Call asSetErrResult()	
		End If
		
		'企業設定情報の登録
		If Not(afKigyoSet_Touroku()) Then 
		   	Call asSetErrResult()	
		End If
		
		'地区設定情報の登録
		If Not(afChikuSet_Touroku()) Then
		   	Call asSetErrResult()	
		End If
		
		If apintDispTani = 1 Then	'表示単位：地区・店舗選択
			'店舗設定情報の登録
			If Not(afTenpoSet_Touroku()) Then
			   	Call asSetErrResult()	
			End If
		End If
		
		'Noの更新
		If Not(afNo_Update()) Then
		   	Call asSetErrResult()	
		End If
		
		'新Noの更新
		If Not(afNewNo_Update()) Then
		   	Call asSetErrResult()	
		End If

	'▼ページ遷移ボタン押下
	Case 1
	
	'▼反映ボタン押下
	Case 2
		If apintOldNewFlag = 1 Then
			'新仕入先開始日の処理
			If Not(afNewShiiresakiStart_Update()) Then
	   			Call asSetErrResult()	
			End If
		End If
		
		'食材情報の更新
		If Not(afSyokuzaiInfomation_Update()) Then
	   		Call asSetErrResult()	
		End If
		
		'企業・地区配下食材情報の初期化
		If aplngChiku = 0 Or aplngTenpo = 0 Then
			If Not(afSyokika_Update()) Then
		   		Call asSetErrResult()	
			End If
		End If

	'▼解除ボタン押下
	Case 3
		'食材情報の更新
		If Not(afSyokuzaiInfomation_Kaijo_Update()) Then
	   		Call asSetErrResult()	
		End If

		'企業・地区配下食材情報の初期化
		If Not(afSyokika_Update()) Then
	   		Call asSetErrResult()	
		End If

	'▼更新ボタン押下時
	Case 4
        '発注未締チェック
        If Not(afChkHacchuMishimeData) Then
            Call asSetErrResult()
        End If

		'▼▼▼トランザクション開始▼▼▼
			objConn.BeginTrans

		'企業情報の更新
		If Not(afKigyoInfomation_Update()) Then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
		   	Call asSetErrResult()
		End If

		'地区情報の削除
		If Not(afChikuInfomation_Delete()) Then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
		   	Call asSetErrResult()	
		End If
		
		If apintDispTani = 1 Then	'表示単位：地区・店舗選択
			'店舗情報の削除
			If Not(afTenpoInfomation_Delete()) Then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
			   	Call asSetErrResult()	
			End If
		End If
		
		'地区情報の登録
		If Not(afChikuInfomation_Insert()) Then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
		   	Call asSetErrResult()	
		End If
		
		If apintDispTani = 1 Then	'表示単位：地区・店舗選択
			'店舗情報の登録
			If Not(afTenpoInfomation_Insert()) Then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
			   	Call asSetErrResult()	
			End If
		End If
		
		'***** ｺﾐｯﾄ *****
		objConn.CommitTrans
		'▲▲▲トランザクション終了▲▲▲
		
		If apSearchFlag = 1 Then
			Response.Clear()
			Response.Write("search")
			Call cfCloseDatabase
		End If
		Response.End
		
	End Select
	
	'地区設定情報より店舗設定情報を更新
	If Not(afTenpoSet_Update()) Then
	   	Call asSetErrResult()	
	End If
	
	'企業設定情報より地区・店舗設定情報を更新
	If Not(afChikuSet_Update()) Then
		Call asSetErrResult()	
	End If

	'企業データを取得するSQLを作成する
	If Not(afKigyo_Infomation()) Then
	   	Call asSetErrResult()	
	End If

	'店舗データを取得するSQLを作成する
	If Not(afChikuTenpo_Infomation()) Then
	   	Call asSetErrResult()	
	End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

	'--------------------------------------------------
	' 明細表示
	'--------------------------------------------------
	Call asCreateHtml_Meisai_Search()


Sub asSetErrResult()
'************************************************************************
'*  関数名      : Sub asSetErrResult()
'*  機能概要    : エラー時の画面表示セット
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************

	Select Case apintResult
	Case SQL_NG 'エラー発生
		Response.Clear()
		Response.Write("err")
		Call cfCloseDatabase
		Response.End
	Case SQL_DATA_NONE,SQL_DATA_DEL  '検索結果無し
		Response.Clear()
		Response.Write("data_none")
		Call cfCloseDatabase
		Response.End
	End Select
End Sub

'▼▼▼▼▼▼▼▼▼▼▼▼▼▼検索ボタン押下時処理▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼

function afHyouji_Tenpo()
'************************************************************************
'*  関数名      : function afHyouji_Tenpo()
'*  機能概要    : 店舗コード取得
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afHyouji_Tenpo = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql

	Set xParameterList = New ParameterList
	
    xSql = ""
    xSql = xSql & "SELECT"
	xSql = xSql & " 	 WK_店舗.店舗CD"
	xSql = xSql & "		,[M_店舗].[店舗名称]"
	xSql = xSql & " FROM [M_店舗]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apstrTenpoSelect, xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " ON  WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"

	'SQL実行
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apstrTenpoSelectList, "afHyouji_Tenpo(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	If apintResult = SQL_NG or apintResult = SQL_DATA_NONE Then	
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	afHyouji_Tenpo = true
End function


function afSyokuzai_No()
'************************************************************************
'*  関数名      : function afSyokuzai_No()
'*  機能概要    : No. 食材ID-食材ID枝番の取得
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afSyokuzai_No = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xSqlG_Syoku2
	Dim xNoData()
	Dim xIdx

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & "	SELECT  ROW_NUMBER() OVER (ORDER BY 食材ID, 食材ID枝番) NO "
	xSql = xSql & " 		,CONVERT(varchar,G_SYOKU2.食材ID) + '_' + CONVERT(varchar,G_SYOKU2.食材ID枝番) "
	xSql = xSql & " FROM "
	
	Call csP_MakeSqlG_SYOKU(2, xSqlG_Syoku2 , xParameterList)
	xSql = xSql & xSqlG_Syoku2
	xSql = xSql & " G_SYOKU2 "
	
	xSql = xSql & " WHERE 	G_SYOKU2.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & " AND 	G_SYOKU2.企業食材CD = ? "
	Call xParameterList.AddVarchar(apKigyoSyokuzaiCd,13)
	xSql = xSql & " ORDER BY G_SYOKU2.食材ID, G_SYOKU2.食材ID枝番 "

	'SQL実行
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xNoData, "afSyokuzai_No(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	If apintResult = SQL_NG or apintResult = SQL_DATA_NONE Then
		Set xParameterList = Nothing
		Exit Function
	End If

	Set xParameterList = Nothing
	
	Set apSyokuzaiNo = createobject("scripting.dictionary")
	For xIdx = 0 To UBound(xNoData,2)
		apSyokuzaiNo(xNoData(1,xIdx))	= xNoData(0,xIdx)
	Next	
	afSyokuzai_No = true

End function


function afGyousya_Infomation()
'************************************************************************
'*  関数名      : function afGyousya_Infomation()
'*  機能概要    : 業者情報の取得
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afGyousya_Infomation = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	
	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & "	SELECT  業者CD "
	xSql = xSql & " FROM	M_業者企業食材 "
	xSql = xSql & "	WHERE	食材ID = ? "
	Call xParameterList.AddNumeric(aplngSyookuzaiID_Yotei, 13, 0)

	'SQL実行
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apGyousyaInfomation, "afGyousya_Infomation(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	If apintResult = SQL_NG or apintResult = SQL_DATA_NONE Then
		Set xParameterList = Nothing
		Exit Function
	End If

	Set xParameterList = Nothing
	afGyousya_Infomation = true

End function


function afKigyoSet_Touroku()
'************************************************************************
'*  関数名      : function afKigyoSet_Touroku()
'*  機能概要    : 企業設定情報の登録
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afKigyoSet_Touroku = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xSqlG_Syoku1
	
	'ｼｽﾃﾑ日付取得
    apstrSysDate = cfSetDatetime()

	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & " INSERT INTO	WM_食材仕入先設定 "
	xSql = xSql & " SELECT	?  SESSIONID "
	Call xParameterList.AddVarchar(Session.sessionid,20)
	xSql = xSql & "			,? 作成日時 "
	Call xParameterList.AddVarchar(apstrSysDate,19)
	xSql = xSql & "			,0 レコード区分 "
	xSql = xSql & "			,K_MASTER.企業CD 企業CD "
	xSql = xSql & "			,K_MASTER.企業略称 企業名称 "
	xSql = xSql & "			,0 地区CD "
	xSql = xSql & "			,'' 地区名称 "
	xSql = xSql & "			,0 店舗CD "
	xSql = xSql & "			,'' 店舗名称 "
	xSql = xSql & "			,K_TABLE.新仕入先開始日 新仕入先開始日 "
	xSql = xSql & "			,ISNULL(K_TABLE.旧食材ID, 0) 食材ID "
	xSql = xSql & "			,Case When ISNULL(K_TABLE.旧食材ID, 0)  = 0 Then 0 Else 1 End 食材ID枝番 "
	xSql = xSql & "			,G_SYOKU1_OLD.業者名 業者名 "
	xSql = xSql & "			,G_SYOKU1_OLD.食材CD 食材CD "
	xSql = xSql & "			,G_SYOKU1_OLD.食材名 食材名 "
	xSql = xSql & "			,G_SYOKU1_OLD.発注単価 発注単価 "
	xSql = xSql & "			,G_SYOKU1_OLD.発注単位名 発注単位名 "
	xSql = xSql & "			,0  No "
	xSql = xSql & "			,0 企業地区_食材ID "
	xSql = xSql & "			,0 企業地区_食材ID枝番 "
	xSql = xSql & "			,ISNULL(K_TABLE.新食材ID, 0) 新食材ID "
	xSql = xSql & "			,Case When ISNULL(K_TABLE.新食材ID, 0) = 0 Then 0 Else 1 End  新食材ID枝番 "
	xSql = xSql & "			,G_SYOKU1_NEW.業者名 新業者名 "
	xSql = xSql & "			,G_SYOKU1_NEW.食材CD 新食材CD "
	xSql = xSql & "			,G_SYOKU1_NEW.食材名 新食材名 "
	xSql = xSql & "			,G_SYOKU1_NEW.発注単価 新発注単価 "
	xSql = xSql & "			,G_SYOKU1_NEW.発注単位名 新発注単位名 "
	xSql = xSql & "			,0 新No "
	xSql = xSql & "			,0 新企業地区_食材ID "
	xSql = xSql & "			,0 新企業地区_食材ID枝番 "
	xSql = xSql & "			,1 取引有無 "
	xSql = xSql & "			,0 更新区分 "
	xSql = xSql & " FROM	M_企業 K_MASTER "
	xSql = xSql & " LEFT JOIN	M_企業食材 K_TABLE "
	xSql = xSql & "	ON		K_MASTER.企業CD = K_TABLE.企業CD "
	xSql = xSql & "	AND		K_TABLE.企業食材CD = ? "
	Call xParameterList.AddVarchar(apKigyoSyokuzaiCd,13)
	
	'▼旧食材情報
	xSql = xSql & " LEFT JOIN "
	Call csP_MakeSqlG_SYOKU(1, xSqlG_Syoku1 , xParameterList)
	xSql = xSql & xSqlG_Syoku1
	xSql = xSql & "	G_SYOKU1_OLD "
	xSql = xSql & "	ON		K_TABLE.旧食材ID = G_SYOKU1_OLD.食材ID "
	
	'▼新食材情報
	xSql = xSql & "LEFT JOIN "
	Call csP_MakeSqlG_SYOKU(1, xSqlG_Syoku1 , xParameterList)
	xSql = xSql & xSqlG_Syoku1
	xSql = xSql & " G_SYOKU1_NEW  "
	xSql = xSql & "	ON		K_TABLE.新食材ID = G_SYOKU1_NEW.食材ID "
	
	xSql = xSql & " WHERE	K_MASTER.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afKigyoSet_Touroku(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		Exit function
	End If
	
	Set xParameterList = Nothing   
	afKigyoSet_Touroku = true

End function


function afChikuSet_Touroku()
'************************************************************************
'*  関数名      : function afChikuSet_Touroku()
'*  機能概要    : 地区設定情報の登録
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afChikuSet_Touroku = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xSqlG_Syoku1
	Dim xSqlG_Syoku2
	Dim xIdx
	Dim xPara
    
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & " INSERT INTO WM_食材仕入先設定 "
	xSql = xSql & " SELECT ? SESSIONID "
	Call xParameterList.AddVarchar(Session.sessionid,20)
	xSql = xSql & "			, ? 作成日時 "
	Call xParameterList.AddVarchar(apstrSysDate,19)
	xSql = xSql & "			,1 レコード区分 "
	xSql = xSql & "			,K_MASTER.企業CD  企業CD "
	xSql = xSql & "			,'' 企業名称 "
	xSql = xSql & "			,K_MASTER.地区CD 地区CD "
	xSql = xSql & "			,K_MASTER.地区名称 地区名称 "
	xSql = xSql & "			,0 店舗CD "
	xSql = xSql & "			,'' 店舗名称 "
	xSql = xSql & "			,K_TABLE.新仕入先開始日 新仕入先開始日 "
	xSql = xSql & "			,ISNULL(K_TABLE.旧食材ID, 0) 食材ID "
	xSql = xSql & "			,Case When ISNULL(K_TABLE.旧食材ID, 0)      = 0 Then 0 "
	xSql = xSql & "			      When ISNULL(K_TABLE.旧食材ID枝番, 0)  = 0 Then 1 "
	xSql = xSql & "				  Else K_TABLE.旧食材ID枝番 End 食材ID枝番 "
	xSql = xSql & "			,G_SYOKU2_OLD.業者名 業者名 "
	xSql = xSql & "			,G_SYOKU2_OLD.食材CD 食材CD "
	xSql = xSql & "			,G_SYOKU2_OLD.食材名 食材名 "
	xSql = xSql & "			,G_SYOKU2_OLD.発注単価 発注単価 "
	xSql = xSql & "			,G_SYOKU2_OLD.発注単位名 発注単位名 "
	xSql = xSql & "			,0 No "
	xSql = xSql & "			,0 企業地区_食材ID "
	xSql = xSql & "			,0 企業地区_食材ID枝番 "
	xSql = xSql & "			,ISNULL(K_TABLE.新食材ID, 0) 新食材ID "
	xSql = xSql & "			,Case When ISNULL(K_TABLE.新食材ID, 0)     = 0 Then 0 "
	xSql = xSql & "			 	  When ISNULL(K_TABLE.新食材ID枝番, 0) = 0 Then 1 "
	xSql = xSql & "				  Else K_TABLE.新食材ID枝番 End  新食材ID枝番 "
	xSql = xSql & "			,G_SYOKU2_NEW.業者名 業者名 "
	xSql = xSql & "			,G_SYOKU2_NEW.食材CD 食材CD "
	xSql = xSql & "			,G_SYOKU2_NEW.食材名 食材名 "
	xSql = xSql & "			,G_SYOKU2_NEW.発注単価 発注単価 "
	xSql = xSql & "			,G_SYOKU2_NEW.発注単位名 発注単位名 "
	xSql = xSql & "			,0 新No "
	xSql = xSql & "			,0 新企業地区_食材ID "
	xSql = xSql & "			,0 新企業地区_食材ID枝番 "
	xSql = xSql & "			,1 取引有無 "
	xSql = xSql & "			,0 更新区分 "
	xSql = xSql & " FROM	M_地区 K_MASTER "
	xSql = xSql & " LEFT JOIN 	M_食材地区単価 K_TABLE "
	xSql = xSql & "	ON			K_MASTER.企業CD = K_TABLE.企業CD "
	xSql = xSql & "	AND			K_MASTER.地区CD = K_TABLE.地区CD "
	xSql = xSql & "	AND			K_TABLE.企業食材CD = ? "
	Call xParameterList.AddVarchar(apKigyoSyokuzaiCd,13)

	'▼旧食材情報
	xSql = xSql & "	LEFT JOIN "
	Call csP_MakeSqlG_SYOKU(2, xSqlG_Syoku2 , xParameterList)
	xSql = xSql & xSqlG_Syoku2
	xSql = xSql & " G_SYOKU2_OLD "
	xSql = xSql & "	ON			K_TABLE.旧食材ID = G_SYOKU2_OLD.食材ID "
	xSql = xSql & "	AND			K_TABLE.旧食材ID枝番 = G_SYOKU2_OLD.食材ID枝番 "

	'▼新食材情報
	xSql = xSql & "	LEFT JOIN "
	Call csP_MakeSqlG_SYOKU(2, xSqlG_Syoku2 , xParameterList)
	xSql = xSql & xSqlG_Syoku2
	xSql = xSql & "	G_SYOKU2_NEW "
	xSql = xSql & "	ON			K_TABLE.新食材ID = G_SYOKU2_NEW.食材ID "
	xSql = xSql & "	AND			K_TABLE.新食材ID枝番 = G_SYOKU2_NEW.食材ID枝番 "
	
	xSql = xSql & "	WHERE		K_MASTER.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

	'▼地区選択済の場合
	If apstrChikuSelectList(0) <> 0 Then
		xPara = ""
		For xIdx = 0 To ubound(apstrChikuSelectList)
		    If (xIdx = 0) Then
		        xPara = "?"
		    Else
		        xPara = xPara & ",?"
		    End If
		    Call xParameterList.AddNumeric(apstrChikuSelectList(xIdx), 4, 0)
		Next
		xSql = xSql & "	AND			K_MASTER.地区CD IN (" & xPara & ") "
	End If

	'▼店舗選択済の場合
	If Left(apstrTenpoSelect,1) <> 0 Then
		If apstrChikuSelectList(0) <> 0 Then
			'地区セレクトボックス：選択あり
			xSql = xSql & "	OR			EXISTS ( "
		Else
			'地区セレクトボックス；選択なし
			xSql = xSql & "	AND			EXISTS ( "
		End If
		xSql = xSql & "					SELECT 	* "
		xSql = xSql & "					FROM   	M_店舗 "
		xSql = xSql & "					WHERE	企業CD = K_MASTER.企業CD "
		xSql = xSql & "					AND		地区CD = K_MASTER.地区CD "
		xPara = ""

		For xIdx = 0 To ubound(apstrTenpoSelectList,2)
		    If (xIdx = 0) Then
		        xPara = "?"
		    Else
		        xPara = xPara & ",?"
		    End If
		    Call xParameterList.AddNumeric(apstrTenpoSelectList(0,xIdx), 4, 0)
		Next
		xSql = xSql & "					AND		店舗CD IN (" & xPara & ") "
		xSql = xSql & "			) "
	End If

	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afChikuSet_Touroku(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		Exit function
	End If
	
	Set xParameterList = Nothing   
	afChikuSet_Touroku = true

End function


function afTenpoSet_Touroku()
'************************************************************************
'*  関数名      : function afTenpoSet_Touroku()
'*  機能概要    : 店舗設定情報の登録
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afTenpoSet_Touroku = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xSqlG_Syoku1
	Dim xSqlG_Syoku2
	Dim xIdx
	Dim xPara
    
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " INSERT INTO WM_食材仕入先設定 "
	xSql = xSql & " SELECT 	? SESSIONID "
	Call xParameterList.AddVarchar(Session.sessionid,20)
	xSql = xSql & "		  	, ? 作成日時 "
	Call xParameterList.AddVarchar(apstrSysDate,19)
	xSql = xSql & "			,2 レコード区分 "
	xSql = xSql & "			,K_MASTER.企業CD 企業CD "
	xSql = xSql & "			,'' 企業名称 "
	xSql = xSql & "			,K_MASTER.地区CD 地区CD "
	xSql = xSql & "			,'' 地区名称 "
	xSql = xSql & "			,K_MASTER.店舗CD 店舗CD "
	xSql = xSql & "			,K_MASTER.店舗名称 店舗名称 "
	xSql = xSql & "			,K_TABLE.新仕入先開始日 新仕入先開始日 "
	xSql = xSql & "			,ISNULL(K_TABLE.旧食材ID, 0) 食材ID "
	xSql = xSql & "			,Case When ISNULL(K_TABLE.旧食材ID, 0)      = 0 Then 0 "
	xSql = xSql & "			 	  When ISNULL(K_TABLE.旧食材ID枝番, 0)  = 0 Then 1 "
	xSql = xSql & "				  Else K_TABLE.旧食材ID枝番 End 食材ID枝番 "
	xSql = xSql & "			,G_SYOKU2_OLD.業者名 業者名 "
	xSql = xSql & "			,G_SYOKU2_OLD.食材CD 食材CD "
	xSql = xSql & "			,G_SYOKU2_OLD.食材名 食材名 "
	xSql = xSql & "			,G_SYOKU2_OLD.発注単価 発注単価 "
	xSql = xSql & "			,G_SYOKU2_OLD.発注単位名 発注単位名 "
	xSql = xSql & "			,0 No "
	xSql = xSql & "			,0 企業地区_食材ID "
	xSql = xSql & "			,0 企業地区_食材ID枝番 "
	xSql = xSql & "			,ISNULL(K_TABLE.新食材ID, 0) 新食材ID "
	xSql = xSql & "			,Case When ISNULL(K_TABLE.新食材ID, 0)     = 0 Then 0 "
	xSql = xSql & "				  When ISNULL(K_TABLE.新食材ID枝番, 0) = 0 Then 1 "
	xSql = xSql & "				  Else K_TABLE.新食材ID枝番 End  新食材ID枝番 "
	xSql = xSql & "			,G_SYOKU2_NEW.業者名 業者名 "
	xSql = xSql & "			,G_SYOKU2_NEW.食材CD 食材CD "
	xSql = xSql & "			,G_SYOKU2_NEW.食材名 食材名 "
	xSql = xSql & "			,G_SYOKU2_NEW.発注単価 発注単価 "
	xSql = xSql & "			,G_SYOKU2_NEW.発注単位名 発注単位名 "
	xSql = xSql & "			,0 新No "
	xSql = xSql & "			,0 新企業地区_食材ID "
	xSql = xSql & "			,0 新企業地区_食材ID枝番 "
	xSql = xSql & "			,(	CASE WHEN ISNULL(M_TENPO_SHIIRE.仕入先CD,0) <> 0 "
	xSql = xSql & "				THEN 1 "
	xSql = xSql & "				ELSE 0 "
	xSql = xSql & "				END "
	xSql = xSql & "				) 取引区分 "
	xSql = xSql & "			,0 更新区分 "
	xSql = xSql & "	FROM	M_店舗 K_MASTER "
	xSql = xSql & "	LEFT JOIN  	M_食材店舗単価 K_TABLE "
	xSql = xSql & "		ON		K_MASTER.企業CD = K_TABLE.企業CD "
	xSql = xSql & "		AND		K_MASTER.店舗CD = K_TABLE.店舗CD "
	xSql = xSql & "		AND		K_TABLE.企業食材CD = ? "
	Call xParameterList.AddVarchar(apKigyoSyokuzaiCd,13)
	
	'▼旧食材情報
	xSql = xSql & "	LEFT JOIN "
	Call csP_MakeSqlG_SYOKU(2, xSqlG_Syoku2 , xParameterList)
	xSql = xSql & xSqlG_Syoku2
	xSql = xSql & " G_SYOKU2_OLD "
	xSql = xSql & "	ON			K_TABLE.旧食材ID = G_SYOKU2_OLD.食材ID "
	xSql = xSql & "	AND			K_TABLE.旧食材ID枝番 = G_SYOKU2_OLD.食材ID枝番 "

	'▼新食材情報
	xSql = xSql & "	LEFT JOIN "
	Call csP_MakeSqlG_SYOKU(2, xSqlG_Syoku2 , xParameterList)
	xSql = xSql & xSqlG_Syoku2
	xSql = xSql & "	G_SYOKU2_NEW "
	xSql = xSql & "	ON			K_TABLE.新食材ID = G_SYOKU2_NEW.食材ID "
	xSql = xSql & "	AND			K_TABLE.新食材ID枝番 = G_SYOKU2_NEW.食材ID枝番 "
	
	'▼取引有無情報
	xSql = xSql & "	LEFT JOIN	M_店舗仕入先選択 M_TENPO_SHIIRE "
	xSql = xSql & "		ON		K_MASTER.企業CD = M_TENPO_SHIIRE.企業CD "
	xSql = xSql & "		AND		K_MASTER.店舗CD = M_TENPO_SHIIRE.店舗CD "
	xSql = xSql & "		AND		M_TENPO_SHIIRE.仕入先CD = ?"
	Call xParameterList.AddNumeric(apGyousyaInfomation(0,0),8,0)
	xSql = xSql & "	WHERE		K_MASTER.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	
	'▼地区選択済の場合
	If apstrChikuSelectList(0) <> 0 Then
	'初期画面地区セレクトボックス：選択なし以外
		xPara = ""
		For xIdx = 0 To ubound(apstrChikuSelectList)
		    If (xIdx = 0) Then
		        xPara = "?"
		    Else
		        xPara = xPara & ",?"
		    End If
		    Call xParameterList.AddNumeric(apstrChikuSelectList(xIdx), 4, 0)
		Next
	xSql = xSql & "	AND			K_MASTER.地区CD IN (" & xPara & ") "
	End If
	
	'▼店舗選択済の場合
	xPara = ""
	For xIdx = 0 To ubound(apstrTenpoSelectList,2)
	    If (xIdx = 0) Then
	        xPara = "?"
	    Else
	        xPara = xPara & ",?"
	    End If
		   Call xParameterList.AddNumeric(apstrTenpoSelectList(0,xIdx), 4, 0)
	Next
	If apstrChikuSelectList(0) > 0 And Left(apstrTenpoSelect,1) <> 0 Then
		xSql = xSql & "	OR			K_MASTER.店舗CD IN (" & xPara & ") "
	Else
		xSql = xSql & "	AND			K_MASTER.店舗CD IN (" & xPara & ") "
	End If



	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afTenpoSet_Touroku(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		Exit function
	End If
	
	Set xParameterList = Nothing   
	afTenpoSet_Touroku = true

End function


function afNo_Update()
'************************************************************************
'*  関数名      : function afNo_Update()
'*  機能概要    : No.の更新
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afNo_Update = false
	
	Dim xParameterList
	Dim xarrNoList()
	Dim xListCnt
	Dim xSql
	Dim xIdx
	
	'▼更新項目取得
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "	SELECT 	 食材ID "
	xSql = xSql & "			,食材ID枝番 "
	xSql = xSql & "	FROM   WM_食材仕入先設定 "
	xSql = xSql & " WHERE  SESSIONID = ? "
	Call xParameterList.AddVarchar(Session.sessionid,20)
	xSql = xSql & "	AND	   作成日時 = ? "
	Call xParameterList.AddVarchar(apstrSysDate,19)
	xSql = xSql & "	AND	   企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "	AND	   食材ID <> 0 "

	'SQL実行
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xarrNoList, "afNo_Update(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case apintResult
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case  SQL_DATA_NONE
		Set xParameterList = Nothing
		afNo_Update = true
		Exit Function
	End Select
	
	'▼取得したデータ分以下の処理を繰り返す
	
	For xIdx = 0 To UBound(xarrNoList,2)
		xParameterList.clear()
	
		xSql = ""
		xSql = xSql & " UPDATE	WM_食材仕入先設定 "
		xSql = xSql & "	SET		No	=	? "
		Call xParameterList.AddNumeric(apSyokuzaiNo(Cstr(xarrNoList(0,xIdx)) + "_" + Cstr(xarrNoList(1,xIdx))), 4, 0)
		xSql = xSql & " WHERE  SESSIONID = ? "
		Call xParameterList.AddVarchar(Session.sessionid,20)
		xSql = xSql & "	AND	   作成日時 = ? "
		Call xParameterList.AddVarchar(apstrSysDate,19)
		xSql = xSql & "	AND	   企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
		xSql = xSql & "	AND	   食材ID = ? "
		Call xParameterList.AddNumeric(xarrNoList(0,xIdx), 12, 0)
		xSql = xSql & "	AND	   食材ID枝番 = ? "
		Call xParameterList.AddNumeric(xarrNoList(1,xIdx), 1, 0)

		'SQL実行
		If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afNo_Update(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing   
			apintResult = SQL_NG
			Exit function
		End If
	Next

	Set xParameterList = Nothing
	afNo_Update = true

End function


function afNewNo_Update()
'************************************************************************
'*  関数名      : function afNewNo_Update()
'*  機能概要    : 新No.の更新
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afNewNo_Update = false
	
	Dim xParameterList
	Dim xarrNoList()
	Dim xListCnt
	Dim xSql
	Dim xIdx
	
	'▼更新項目取得
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "	SELECT 	 新食材ID "
	xSql = xSql & "			,新食材ID枝番 "
	xSql = xSql & "	FROM   WM_食材仕入先設定 "
	xSql = xSql & " WHERE  SESSIONID = ? "
	Call xParameterList.AddVarchar(Session.sessionid,20)
	xSql = xSql & "	AND	   作成日時 = ? "
	Call xParameterList.AddVarchar(apstrSysDate,19)
	xSql = xSql & "	AND	   企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "	AND	   新食材ID <> 0 "

	'SQL実行
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xarrNoList, "afNewNo_Update(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case apintResult
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case  SQL_DATA_NONE
		Set xParameterList = Nothing
		afNewNo_Update = true
		Exit Function
	End Select
	
	'▼取得したデータ分以下の処理を繰り返す
	
	For xIdx = 0 To UBound(xarrNoList,2)
		xParameterList.clear()
		xSql = ""
		xSql = xSql & " UPDATE	WM_食材仕入先設定 "
		xSql = xSql & "	SET		新No	=	? "
		Call xParameterList.AddNumeric(apSyokuzaiNo(Cstr(xarrNoList(0,xIdx)) + "_" + Cstr(xarrNoList(1,xIdx))), 4, 0)
		xSql = xSql & " WHERE  SESSIONID = ? "
		Call xParameterList.AddVarchar(Session.sessionid,20)
		xSql = xSql & "	AND	   作成日時 = ? "
		Call xParameterList.AddVarchar(apstrSysDate,19)
		xSql = xSql & "	AND	   企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
		xSql = xSql & "	AND	   新食材ID = ? "
		Call xParameterList.AddNumeric(xarrNoList(0,xIdx), 12, 0)
		xSql = xSql & "	AND	   新食材ID枝番 = ? "
		Call xParameterList.AddNumeric(xarrNoList(1,xIdx), 1, 0)

		'SQL実行
		If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afNewNo_Update(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing   
			apintResult = SQL_NG
			Exit function
		End If
	Next

	Set xParameterList = Nothing
	afNewNo_Update = true

End function


function afTenpoSet_Update()
'************************************************************************
'*  関数名      : function afTenpoSet_Update()
'*  機能概要    : 地区設定情報より店舗設定情報を更新
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afTenpoSet_Update = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
    
	 Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " UPDATE  W_UPDATE "
	xSql = xSql & " SET	"
	xSql = xSql & "			新仕入先開始日 			= W_FROM.新仕入先開始日 "
	xSql = xSql & "			,業者名称 				= W_FROM.業者名称 "
	xSql = xSql & "			,食材CD  				= W_FROM.食材CD "
	xSql = xSql & "			,食材名称 				= W_FROM.食材名称 "
	xSql = xSql & "			,発注単価 				= W_FROM.発注単価 "
	xSql = xSql & "			,発注単位名 			= W_FROM.発注単位名 "
	xSql = xSql & "		  	,No						= W_FROM.No "
	xSql = xSql & "			,企業地区_食材ID 		= W_FROM.食材ID "
	xSql = xSql & "			,企業地区_食材ID枝番	= W_FROM.食材ID枝番 "
	xSql = xSql & "			,新業者名称 			= W_FROM.新業者名称 "
	xSql = xSql & "			,新食材CD 				= W_FROM.新食材CD "
	xSql = xSql & "			,新食材名称 			= W_FROM.新食材名称 "
	xSql = xSql & "			,新発注単価 			= W_FROM.新発注単価 "
	xSql = xSql & "			,新発注単位名 			= W_FROM.新発注単位名 "
	xSql = xSql & "		    ,新No					= W_FROM.新No "
	xSql = xSql & "			,新企業地区_食材ID 		= W_FROM.新食材ID "
	xSql = xSql & "			,新企業地区_食材ID枝番 	= W_FROM.新食材ID枝番 "
	xSql = xSql & " FROM	 WM_食材仕入先設定 W_UPDATE "
	xSql = xSql & " INNER JOIN	WM_食材仕入先設定 W_FROM "		
	xSql = xSql & "		  ON	W_UPDATE.SESSIONID 	= W_FROM.SESSIONID "
	xSql = xSql & "		  AND	W_UPDATE.作成日時  	= W_FROM.作成日時 "
	xSql = xSql & "		  AND	W_UPDATE.企業CD    	= W_FROM.企業CD "
	xSql = xSql & "		  AND   W_UPDATE.地区CD 	= W_FROM.地区CD "
	xSql = xSql & "		  AND   W_FROM.食材ID	   <> 0 "
	xSql = xSql & "		  AND	W_FROM.レコード区分 = 1 "
	
	xSql = xSql & " WHERE	W_UPDATE.SESSIONID 			= ? "
	Call xParameterList.AddVarchar(Session.sessionid,20)
	xSql = xSql & "	AND		W_UPDATE.作成日時 			= ? "
	Call xParameterList.AddVarchar(apstrSysDate,19)
	xSql = xSql & "	AND		W_UPDATE.企業CD 			= ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "	AND		W_UPDATE.レコード区分 		= 2 "
	xSql = xSql & "	AND		W_UPDATE.食材ID 			= 0 "
	xSql = xSql & "	AND 	W_UPDATE.企業地区_食材ID 	= 0 "

	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afTenpoSet_Update(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		Exit function
	End If
	
	Set xParameterList = Nothing   
	afTenpoSet_Update = true

End function


function afChikuSet_Update()
'************************************************************************
'*  関数名      : function afChikuSet_Update()
'*  機能概要    : 企業設定情報より地区・店舗設定情報を更新
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afChikuSet_Update = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
    
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " UPDATE	W_UPDATE "
	xSql = xSql & " SET "
	xSql = xSql & "			新仕入先開始日			= W_FROM.新仕入先開始日 "
	xSql = xSql & "		  , 業者名称 				= W_FROM.業者名称 "
	xSql = xSql & "		  , 食材CD 	 				= W_FROM.食材CD "
	xSql = xSql & "		  , 食材名称 				= W_FROM.食材名称 "
	xSql = xSql & "		  , 発注単価 				= W_FROM.発注単価 "
	xSql = xSql & "		  , 発注単位名 				= W_FROM.発注単位名 "
	xSql = xSql & "		  , No						= W_FROM.No "
	xSql = xSql & "		  , 企業地区_食材ID 		= W_FROM.食材ID "
	xSql = xSql & "		  , 企業地区_食材ID枝番 	= W_FROM.食材ID枝番 "
	xSql = xSql & "		  , 新業者名称 				= W_FROM.新業者名称 "
	xSql = xSql & "		  , 新食材CD 				= W_FROM.新食材CD "
	xSql = xSql & "		  , 新食材名称 				= W_FROM.新食材名称 "
	xSql = xSql & "		  , 新発注単価 				= W_FROM.新発注単価 "
	xSql = xSql & "		  , 新発注単位名	 		= W_FROM.新発注単位名 "
	xSql = xSql & "		  , 新No					= W_FROM.新No "
	xSql = xSql & "		  , 新企業地区_食材ID 		= W_FROM.新食材ID "
	xSql = xSql & "		  , 新企業地区_食材ID枝番 	= W_FROM.新食材ID枝番 "
	xSql = xSql & "	FROM	WM_食材仕入先設定 W_UPDATE "
	
	xSql = xSql & "	INNER JOIN	WM_食材仕入先設定 W_FROM "
	xSql = xSql & "			ON	W_UPDATE.SESSIONID 	= W_FROM.SESSIONID "
	xSql = xSql & "			AND	W_UPDATE.作成日時 	= W_FROM.作成日時 "
	xSql = xSql & "			AND	W_UPDATE.企業CD 	= W_FROM.企業CD "
	xSql = xSql & "			AND	W_FROM.レコード区分 = 0 "
	
	xSql = xSql & "	WHERE	W_UPDATE.SESSIONID 		= ? "
	Call xParameterList.AddVarchar(Session.sessionid,20)
	xSql = xSql & "	AND		W_UPDATE.作成日時 		= ? "
	Call xParameterList.AddVarchar(apstrSysDate,19)
	xSql = xSql & "	AND		W_UPDATE.企業CD 		= ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "	AND	   (W_UPDATE.レコード区分 	= 1 "
	xSql = xSql & "		OR  W_UPDATE.レコード区分 	= 2 )"
	xSql = xSql & "	AND		W_UPDATE.食材ID 		= 0  "
	xSql = xSql & " AND		W_UPDATE.企業地区_食材ID = 0 "

	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afChikuSet_Update(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		Exit function
	End If
	
	Set xParameterList = Nothing   
	afChikuSet_Update = true

End function


function afKigyo_Infomation()
'************************************************************************
'*  関数名      : function afKigyo_Infomation()
'*  機能概要    : 企業データの取得
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afKigyo_Infomation = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	
	Set xParameterList = New ParameterList

	xSql = xSql & "	SELECT * "
	xSql = xSql & "	FROM   WM_食材仕入先設定 "
	xSql = xSql & " WHERE  SESSIONID = ? "
	Call xParameterList.AddVarchar(Session.sessionid,20)
	xSql = xSql & "	AND	   作成日時 = ? "
	Call xParameterList.AddVarchar(apstrSysDate,19)
	xSql = xSql & "	AND	   企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "	AND	   レコード区分 = 0 "

	'SQL実行
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, aparrKigyoInfo, "afKigyo_Infomation(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case apintResult
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			Set xParameterList = Nothing
			Exit Function
	End Select

	Set xParameterList = Nothing
	afKigyo_Infomation = true

End function


function afChikuTenpo_Infomation()
'************************************************************************
'*  関数名      : function afChikuTenpo_Infomation()
'*  機能概要    : 地区・店舗データの取得
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afChikuTenpo_Infomation = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	
	Set xParameterList = New ParameterList

	xSql = xSql & " SELECT * "
	xSql = xSql & " FROM   WM_食材仕入先設定 "
	xSql = xSql & " WHERE  SESSIONID = ? "
	Call xParameterList.AddVarchar(Session.sessionid,20)
	xSql = xSql & "	AND	   作成日時 = ? "
	Call xParameterList.AddVarchar(apstrSysDate,19)
	xSql = xSql & "	AND	   企業CD	= ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "	AND		(	レコード区分 = 1 "
	xSql = xSql & "			OR	レコード区分 = 2 "
	xSql = xSql & "			) "
	xSql = xSql & " ORDER BY  地区CD "
	xSql = xSql & "			 ,店舗CD "

	'SQL実行
	apintResult = cfMkSearchTbl_Param(xSql,xParameterList,apintPageHoukou, apintMaxCount,aplngRcdNumber, xListCnt, aparrChikuTenpoInfo,"afChikuTenpo_Infomation(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case apintResult
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case  SQL_DATA_NONE
			Set xParameterList = Nothing
			Exit Function
	End Select
	
	apintRcdCount = xListCnt 
	Set xParameterList = Nothing
	afChikuTenpo_Infomation = true

End function

'▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲検索ボタン押下時処理▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲

'▼▼▼▼▼▼▼▼▼▼▼▼▼▼反映ボタン押下時処理▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼

function afNewShiiresakiStart_Update()
'************************************************************************
'*  関数名      : function afTenpoSet_Update()
'*  機能概要    : 新仕入先開始日の更新
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afNewShiiresakiStart_Update = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xSqlG_Syoku
    
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " UPDATE  W_UPDATE "
	'新食材
		xSql = xSql & " SET		新仕入先開始日				= ? "
		Call xParameterList.AddVarchar(apstrStartDay,10)
	xSql = xSql & " FROM	 WM_食材仕入先設定 W_UPDATE "
	xSql = xSql & " INNER JOIN	"
	
	'▼企業の反映ボタン
	If aplngChiku = 0 And aplngTenpo = 0 Then
		Call csP_MakeSqlG_SYOKU(1, xSqlG_Syoku , xParameterList)
		xSql = xSql & xSqlG_Syoku
	'▼地区または店舗の反映ボタン
	Else
		Call csP_MakeSqlG_SYOKU(2, xSqlG_Syoku , xParameterList)
		xSql = xSql & xSqlG_Syoku
	End If
	
	xSql = xSql & " G_SYOKU "
	xSql = xSql & "	ON	 G_SYOKU.食材ID = ? "
	Call xParameterList.AddNumeric(aplngSyookuzaiID_Yotei, 12, 0)
	xSql = xSql & " AND  G_SYOKU.食材ID枝番 = ? "
	Call xParameterList.AddNumeric(aplngSyokuzaiIDEda_Yotei,1 , 0)
	
	xSql = xSql & " WHERE	W_UPDATE.SESSIONID 			= ? "
	Call xParameterList.AddVarchar(Session.sessionid,20)
	xSql = xSql & "	AND		W_UPDATE.作成日時 			= ? "
	Call xParameterList.AddVarchar(apstrSysDate,19)
	xSql = xSql & "	AND		W_UPDATE.企業CD 			= ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	
	'▼企業の反映ボタン
	If aplngChiku = 0 And aplngTenpo = 0 Then
		xSql = xSql & "	AND		W_UPDATE.レコード区分 		= 0 "
	'▼地区の反映ボタン
	ElseIf aplngChiku > 0 And aplngTenpo = 0 Then
		xSql = xSql & "	AND		W_UPDATE.レコード区分 		= 1 "
		xSql = xSql & "	AND  	W_UPDATE.地区CD 			= ? "
		Call xParameterList.AddNumeric(aplngChiku,4 , 0)
	'▼店舗の反映ボタン
	Else
		xSql = xSql & "	AND		W_UPDATE.レコード区分 		= 2 "
		xSql = xSql & "	AND 	W_UPDATE.店舗CD 		= ? "
		Call xParameterList.AddNumeric(aplngTenpo,4 , 0)
	End If

	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afNewShiiresakiStart_Update(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		Exit function
	End If
	
	Set xParameterList = Nothing   
	afNewShiiresakiStart_Update = true

End function


function afSyokuzaiInfomation_Update()
'************************************************************************
'*  関数名      : function afTenpoSet_Update()
'*  機能概要    : 食材情報の更新
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afSyokuzaiInfomation_Update = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xSqlG_Syoku
    
	 Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " UPDATE  W_UPDATE "
	If apintOldNewFlag = 0 Then
	'旧食材
		xSql = xSql & " SET		食材ID					= G_SYOKU.食材ID "
		xSql = xSql & "			,食材ID枝番				= G_SYOKU.食材ID枝番 "
		xSql = xSql & "			,業者名称 				= G_SYOKU.業者名 "
		xSql = xSql & "			,食材CD  				= G_SYOKU.食材CD "
		xSql = xSql & "			,食材名称 				= G_SYOKU.食材名 "
		xSql = xSql & "			,発注単価 				= G_SYOKU.発注単価 "
		xSql = xSql & "			,発注単位名 			= G_SYOKU.発注単位名 "
		xSql = xSql & "		  	,No						= ? "
		Call xParameterList.AddNumeric(apSyokuzaiNo, 4, 0)
		xSql = xSql & "			,企業地区_食材ID 		= 0 "
		xSql = xSql & "			,企業地区_食材ID枝番	= 0 "
		'新食材と同じものになるのを防ぐため、新食材情報を初期化
		xSql = xSql & " 		,新仕入先開始日			= '9999/99/99' "
		xSql = xSql & " 		,新食材ID				= 0 "
		xSql = xSql & "			,新食材ID枝番				= 0 "
		xSql = xSql & "			,新業者名称 			= '' "
		xSql = xSql & "			,新食材CD 				= '' "
		xSql = xSql & "			,新食材名称 			= '' "
		xSql = xSql & "			,新発注単価 			= null "
		xSql = xSql & "			,新発注単位名 			= '' "
		xSql = xSql & "		    ,新No					= 0  "
		xSql = xSql & "			,新企業地区_食材ID 		= 0 "
		xSql = xSql & "			,新企業地区_食材ID枝番 	= 0 "
	Else
	'新食材
		xSql = xSql & " SET		新食材ID				= G_SYOKU.食材ID "
		xSql = xSql & "			,新食材ID枝番				= G_SYOKU.食材ID枝番 "
		xSql = xSql & "			,新業者名称 			= G_SYOKU.業者名 "
		xSql = xSql & "			,新食材CD 				= G_SYOKU.食材CD "
		xSql = xSql & "			,新食材名称 			= G_SYOKU.食材名 "
		xSql = xSql & "			,新発注単価 			= G_SYOKU.発注単価 "
		xSql = xSql & "			,新発注単位名 			= G_SYOKU.発注単位名 "
		xSql = xSql & "		    ,新No					= ?  "
		Call xParameterList.AddNumeric(apSyokuzaiNo, 4, 0)
		xSql = xSql & "			,新企業地区_食材ID 		= 0 "
		xSql = xSql & "			,新企業地区_食材ID枝番 	= 0 "
		'旧食材情報が設定されていない場合は、食材IDに企業地区_食材IDの内容を設定する(旧食材情報が個別に設定されていれば、そのまま)
		xSql = xSql & " 		,食材ID					= Case When W_UPDATE.食材ID = 0 Then W_UPDATE.企業地区_食材ID Else W_UPDATE.食材ID End "
		xSql = xSql & "			,食材ID枝番				= Case When W_UPDATE.食材ID = 0 Then W_UPDATE.企業地区_食材ID枝番 Else  W_UPDATE.食材ID枝番 End "
		xSql = xSql & "			,企業地区_食材ID 		= 0 "
		xSql = xSql & "			,企業地区_食材ID枝番	= 0 "
	End If
	xSql = xSql & "				,更新区分	= 1 "
	xSql = xSql & " FROM	 WM_食材仕入先設定 W_UPDATE "
	xSql = xSql & " INNER JOIN	"
	
	'▼企業の反映ボタン
	If aplngChiku = 0 And aplngTenpo = 0 Then
		Call csP_MakeSqlG_SYOKU(1, xSqlG_Syoku , xParameterList)
		xSql = xSql & xSqlG_Syoku
	'▼地区または店舗の反映ボタン
	Else
		Call csP_MakeSqlG_SYOKU(2, xSqlG_Syoku , xParameterList)
		xSql = xSql & xSqlG_Syoku
	End If
	
	xSql = xSql & " G_SYOKU "
	xSql = xSql & "	ON	 G_SYOKU.食材ID = ? "
	Call xParameterList.AddNumeric(aplngSyookuzaiID_Yotei, 12, 0)
	xSql = xSql & " AND  G_SYOKU.食材ID枝番 = ? "
	Call xParameterList.AddNumeric(aplngSyokuzaiIDEda_Yotei,1 , 0)
	
	xSql = xSql & " WHERE	W_UPDATE.SESSIONID 			= ? "
	Call xParameterList.AddVarchar(Session.sessionid,20)
	xSql = xSql & "	AND		W_UPDATE.作成日時 			= ? "
	Call xParameterList.AddVarchar(apstrSysDate,19)
	xSql = xSql & "	AND		W_UPDATE.企業CD 			= ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	
	'▼企業の反映ボタン
	If aplngChiku = 0 And aplngTenpo = 0 Then
		xSql = xSql & "	AND		W_UPDATE.レコード区分 		= 0 "
	'▼地区の反映ボタン
	ElseIf aplngChiku > 0 And aplngTenpo = 0 Then
		xSql = xSql & "	AND		W_UPDATE.レコード区分 		= 1 "
		xSql = xSql & "	AND  	W_UPDATE.地区CD 			= ? "
		Call xParameterList.AddNumeric(aplngChiku,4 , 0)
	'▼店舗の反映ボタン
	Else
		xSql = xSql & "	AND		W_UPDATE.レコード区分 		= 2 "
		xSql = xSql & "	AND 	W_UPDATE.店舗CD 		= ? "
		Call xParameterList.AddNumeric(aplngTenpo,4 , 0)
	End If

	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afSyokuzaiInfomation_Update(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		Exit function
	End If
	
	Set xParameterList = Nothing   
	afSyokuzaiInfomation_Update = true

End function

function afSyokika_Update()
'************************************************************************
'*  関数名      : function afSyokika_Update()
'*  機能概要    : 企業・地区配下食材情報の初期化
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afSyokika_Update = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xSqlG_Syoku
    
	 Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " UPDATE  WM_食材仕入先設定 "
	'旧食材
		xSql = xSql & " SET		 業者名称 				= '' "
		xSql = xSql & "			,食材CD  				= '' "
		xSql = xSql & "			,食材名称 				= '' "
		xSql = xSql & "			,発注単価 				= null "
		xSql = xSql & "			,発注単位名 			= '' "
		xSql = xSql & "		  	,No						= 0 "
		xSql = xSql & "			,企業地区_食材ID 		= 0 "
		xSql = xSql & "			,企業地区_食材ID枝番	= 0 "
	'新食材
		xSql = xSql & "			,新業者名称 			= '' "
		xSql = xSql & "			,新食材CD 				= '' "
		xSql = xSql & "			,新食材名称 			= '' "
		xSql = xSql & "			,新発注単価 			= null "
		xSql = xSql & "			,新発注単位名 			= '' "
		xSql = xSql & "		    ,新No					= 0 "
		xSql = xSql & "			,新企業地区_食材ID 		= 0 "
		xSql = xSql & "			,新企業地区_食材ID枝番 	= 0 "

	xSql = xSql & " WHERE	SESSIONID 			= ? "
	Call xParameterList.AddVarchar(Session.sessionid,20)
	xSql = xSql & "	AND		作成日時 			= ? "
	Call xParameterList.AddVarchar(apstrSysDate,19)
	xSql = xSql & "	AND		企業CD 			= ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

	'▼企業の反映ボタン
	If aplngChiku = 0 And aplngTenpo = 0 Then
		xSql = xSql & "	AND	(	レコード区分 		= 1 "
		xSql = xSql & " OR		レコード区分		= 2 ) "

	'▼地区の反映ボタン
	ElseIf aplngChiku > 0 And aplngTenpo = 0 Then
		xSql = xSql & "	AND		レコード区分 		= 2 "
		xSql = xSql & "	AND  	地区CD 			= ? "
		Call xParameterList.AddNumeric(aplngChiku,4 , 0)
	End If
	
	xSql = xSql & " AND 	食材ID 			= 0 "

	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afSyokika_Update(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		Exit function
	End If
	
	Set xParameterList = Nothing   
	afSyokika_Update = true

End function

'▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲反映ボタン押下時処理▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲

'▼▼▼▼▼▼▼▼▼▼▼▼▼▼解除ボタン押下時処理▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼

function afSyokuzaiInfomation_Kaijo_Update()
'************************************************************************
'*  関数名      : function afSyokuzaiInfomation_Kaijo_Update()
'*  機能概要    : 食材情報の更新
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afSyokuzaiInfomation_Kaijo_Update = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xSqlG_Syoku
    
	 Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " UPDATE  WM_食材仕入先設定 "
	xSql = xSql & " SET "
	If apintOldNewFlag = 0 Then
	'旧食材
		xSql = xSql & "			 食材ID					= 0 "
		xSql = xSql & "			,食材ID枝番				= 0 "
		xSql = xSql & "			,業者名称 				= '' "
		xSql = xSql & "			,食材CD  				= '' "
		xSql = xSql & "			,食材名称 				= '' "
		xSql = xSql & "			,発注単価 				= null "
		xSql = xSql & "			,発注単位名 			= '' "
		xSql = xSql & "		  	,No						= 0 "
		xSql = xSql & "			,企業地区_食材ID 		= 0 "
		xSql = xSql & "			,企業地区_食材ID枝番	= 0 "
		xSql = xSql & "			, "
	End If
	'新食材
	xSql = xSql & " 		新食材ID				= 0 "
	xSql = xSql & "			,新食材ID枝番			= 0 "
	xSql = xSql & "			,新業者名称 			= '' "
	xSql = xSql & "			,新食材CD 				= '' "
	xSql = xSql & "			,新食材名称 			= '' "
	xSql = xSql & "			,新発注単価 			= null "
	xSql = xSql & "			,新発注単位名 			= '' "
	xSql = xSql & "		    ,新No					= 0 "
	xSql = xSql & "			,新企業地区_食材ID 		= 0 "
	xSql = xSql & "			,新企業地区_食材ID枝番 	= 0 "
	xSql = xSql & "			,新仕入先開始日			= '9999/99/99' "
	xSql = xSql & "			,更新区分 	= 1 "
	xSql = xSql & " WHERE	SESSIONID 			= ? "
	Call xParameterList.AddVarchar(Session.sessionid,20)
	xSql = xSql & "	AND		作成日時 			= ? "
	Call xParameterList.AddVarchar(apstrSysDate,19)
	xSql = xSql & "	AND		企業CD 			= ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

	'▼企業の反映ボタン
	If aplngChiku = 0 And aplngTenpo = 0 Then
		xSql = xSql & "	AND		レコード区分 		= 0 "
	'▼地区の反映ボタン
	ElseIf aplngChiku > 0 And aplngTenpo = 0 Then
		xSql = xSql & "	AND		レコード区分 		= 1 "
		xSql = xSql & "	AND  	地区CD 			= ? "
		Call xParameterList.AddNumeric(aplngChiku,4 , 0)
	'▼店舗の反映ボタン
	Else
		xSql = xSql & "	AND		レコード区分 		= 2 "
		xSql = xSql & "	AND 	店舗CD 		= ? "
		Call xParameterList.AddNumeric(aplngTenpo,4 , 0)
	End If

	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afSyokuzaiInfomation_Kaijo_Update(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		Exit function
	End If
	
	Set xParameterList = Nothing   
	afSyokuzaiInfomation_Kaijo_Update = true

End function
'▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲解除ボタン押下時処理▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲

Sub csP_MakeSqlG_SYOKU(ByVal vInfomationKbn,  ByRef rSqlG_Syoku, ByRef rParameterList)
'************************************************************************
'*  関数名　　: Function csP_MakeSqlG_SYOKU1() 
'*  版数　　　: 001
'*  機能概要　: 自動生産FとのWHERE句を作成する
'*  引数　　　: vInfomationKbn     	： 実行区分
'*            : rSqlG_Syoku       	： 自動生産SQL
'*            : rParameterList   	： パラメータリスト
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 13.11.27 新規作成 by 安田
'*            : Rev 16.6.28  No.16_023 発注締不正防止対応分 by 末永
'************************************************************************
    Dim xSql
	Dim xstrSysDate
		
	xstrSysDate = Left(cfSetDatetime(),10)
    xSql = ""
    
	Select Case vInfomationKbn
	'▼G_SYOKU1
	Case 1
	    xSql = xSql & "	(SELECT  G_1KAME.食材ID 食材ID "
		xSql = xSql & " 		,1 食材ID枝番 "
		xSql = xSql & "			,G_SHIIRE.仕入先略称 業者名 "
		xSql = xSql & "			,G_1KAME.業者食材CD 食材CD "
		xSql = xSql & "			,G_1KAME.業者食材名称 食材名 "
		xSql = xSql & "			,G_1KAME.規格 規格 "
		xSql = xSql & "			,G_1KAME.発注入数 発注入数 "
		xSql = xSql & "			,(CASE WHEN ISNULL(G_1KAME.新単価開始日, '9999/99/99') > ? "
		Call rParameterList.AddVarchar(xstrSysDate,10)
	    xSql = xSql & " 		THEN CASE WHEN G_1KAME.店舗旧単価適用区分 = 0 THEN (G_1KAME.店舗旧売価 + 100)/100 * G_1KAME.本部旧売価"
        xSql = xSql & "            WHEN G_1KAME.店舗旧単価適用区分 = 1 THEN G_1KAME.店舗旧売価 + G_1KAME.本部旧売価 "
        xSql = xSql & "            WHEN G_1KAME.店舗旧単価適用区分 = 2 THEN G_1KAME.店舗旧売価 END"
	    xSql = xSql & " 		ELSE CASE WHEN G_1KAME.店舗新単価適用区分 = 0 THEN (G_1KAME.店舗新売価 + 100)/100 * G_1KAME.本部新売価"
        xSql = xSql & "            WHEN G_1KAME.店舗新単価適用区分 = 1 THEN G_1KAME.店舗新売価 + G_1KAME.本部新売価 "
        xSql = xSql & "            WHEN G_1KAME.店舗新単価適用区分 = 2 THEN G_1KAME.店舗新売価 END"
		xSql = xSql & " 		  END ) 発注単価 "
		xSql = xSql & " 		,H_TANNI.単位名称 発注単位名 "
		xSql = xSql & " FROM	M_業者企業食材 G_1KAME "
		xSql = xSql & " LEFT JOIN M_企業仕入先 G_SHIIRE  "
		xSql = xSql & " 	   ON G_1KAME.業者CD = G_SHIIRE.仕入先CD "
		xSql = xSql & "		  AND G_1KAME.企業CD = G_SHIIRE.企業CD "
		xSql = xSql & " LEFT JOIN M_単位 H_TANNI "
		xSql = xSql & " 	   ON G_1KAME.発注単位 = H_TANNI.単位CD "
		xSql = xSql & " WHERE  G_1KAME.企業CD = ? )  "
		Call rParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

	'▼G_SYOKU2
	Case 2
		xSql = xSql & " (SELECT  G_1KAME.食材ID 食材ID "
		xSql = xSql & "  		,1 食材ID枝番 "
		xSql = xSql & " 		,G_SHIIRE.仕入先略称 業者名 "
		xSql = xSql & " 		,G_1KAME.業者食材CD 食材CD "
		xSql = xSql & " 		,G_1KAME.業者食材名称 食材名 "
		xSql = xSql & " 		,G_1KAME.規格 規格 "
		xSql = xSql & " 		,G_1KAME.発注入数 発注入数 "
		xSql = xSql & " 		,(CASE WHEN ISNULL(G_1KAME.新単価開始日, '9999/99/99') > ? "
		Call rParameterList.AddVarchar(xstrSysDate,10)
	    xSql = xSql & " 		THEN CASE WHEN G_1KAME.店舗旧単価適用区分 = 0 THEN (G_1KAME.店舗旧売価 + 100)/100 * G_1KAME.本部旧売価"
        xSql = xSql & "            WHEN G_1KAME.店舗旧単価適用区分 = 1 THEN G_1KAME.店舗旧売価 + G_1KAME.本部旧売価 "
        xSql = xSql & "            WHEN G_1KAME.店舗旧単価適用区分 = 2 THEN G_1KAME.店舗旧売価 END"
	    xSql = xSql & " 		ELSE CASE WHEN G_1KAME.店舗新単価適用区分 = 0 THEN (G_1KAME.店舗新売価 + 100)/100 * G_1KAME.本部新売価"
        xSql = xSql & "            WHEN G_1KAME.店舗新単価適用区分 = 1 THEN G_1KAME.店舗新売価 + G_1KAME.本部新売価 "
        xSql = xSql & "            WHEN G_1KAME.店舗新単価適用区分 = 2 THEN G_1KAME.店舗新売価 END"
		xSql = xSql & " 			  END ) 発注単価 "
		xSql = xSql & " 		,H_TANNI.単位名称 発注単位名 "
		xSql = xSql & " 		,T_TANNI.単位名称 単価単位名 "
		xSql = xSql & "			,G_1KAME.企業CD 企業CD "
		xSql = xSql & "			,G_1KAME.企業食材CD  企業食材CD "
		xSql = xSql & " FROM	M_業者企業食材 G_1KAME "
		xSql = xSql & " LEFT JOIN M_企業仕入先 G_SHIIRE  "
		xSql = xSql & " 	   ON G_1KAME.業者CD = G_SHIIRE.仕入先CD "
		xSql = xSql & " 	  AND G_1KAME.企業CD = G_SHIIRE.企業CD "
		xSql = xSql & " LEFT JOIN M_単位 H_TANNI "
		xSql = xSql & " 	   ON G_1KAME.発注単位 = H_TANNI.単位CD "
		xSql = xSql & " LEFT JOIN M_単位 T_TANNI "
		xSql = xSql & " 	   ON G_1KAME.単価単位 = T_TANNI.単位CD	 "
		xSql = xSql & " WHERE  G_1KAME.企業CD = ? "
		Call rParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
		xSql = xSql & " UNION "
		xSql = xSql & " SELECT   G_2KAME.食材ID 食材ID "
		xSql = xSql & " 	 	,G_2KAME.食材ID枝番 食材ID枝番 "
		xSql = xSql & " 		,G_SHIIRE.仕入先略称 業者名 "
		xSql = xSql & " 		,G_1KAME.業者食材CD 食材CD "
		xSql = xSql & " 		,G_1KAME.業者食材名称 食材名 "
		xSql = xSql & " 		,G_1KAME.規格 規格 "
		xSql = xSql & " 		,G_2KAME.発注入数 発注入数 "
		xSql = xSql & " 		,(CASE WHEN ISNULL(G_2KAME.新単価開始日, '9999/99/99') > ? "
		Call rParameterList.AddVarchar(xstrSysDate,10)
	    xSql = xSql & " 		THEN CASE WHEN G_2KAME.店舗旧単価適用区分 = 0 THEN (G_2KAME.店舗旧売価 + 100)/100 * G_2KAME.本部旧売価"
        xSql = xSql & "            WHEN G_2KAME.店舗旧単価適用区分 = 1 THEN G_2KAME.店舗旧売価 + G_2KAME.本部旧売価 "
        xSql = xSql & "            WHEN G_2KAME.店舗旧単価適用区分 = 2 THEN G_2KAME.店舗旧売価 END"
	    xSql = xSql & " 		ELSE CASE WHEN G_2KAME.店舗新単価適用区分 = 0 THEN (G_2KAME.店舗新売価 + 100)/100 * G_2KAME.本部新売価"
        xSql = xSql & "            WHEN G_2KAME.店舗新単価適用区分 = 1 THEN G_2KAME.店舗新売価 + G_2KAME.本部新売価 "
        xSql = xSql & "            WHEN G_2KAME.店舗新単価適用区分 = 2 THEN G_2KAME.店舗新売価 END"
		xSql = xSql & " 			  END	) 発注単価 "
		xSql = xSql & " 		,H_TANNI.単位名称 発注単位名 "
		xSql = xSql & " 		,T_TANNI.単位名称 単価単位名 "
		xSql = xSql & "			,G_1KAME.企業CD 企業CD "
		xSql = xSql & "			,G_1KAME.企業食材CD  企業食材CD "
		xSql = xSql & " FROM  	M_業者企業食材_単価 G_2KAME "
		xSql = xSql & " LEFT JOIN M_業者企業食材 G_1KAME "
		xSql = xSql & " 	 ON	  G_2KAME.食材ID = G_1KAME.食材ID "
		xSql = xSql & " LEFT JOIN M_企業仕入先 G_SHIIRE "
		xSql = xSql & " 	 ON	  G_1KAME.業者CD = G_SHIIRE.仕入先CD "
		xSql = xSql & " 	 AND  G_1KAME.企業CD = G_SHIIRE.企業CD "
		xSql = xSql & " LEFT JOIN M_単位 H_TANNI  "
		xSql = xSql & " 	 ON	  G_2KAME.発注単位 = H_TANNI.単位CD "
		xSql = xSql & " LEFT JOIN M_単位 T_TANNI "
		xSql = xSql & " 	 ON	  G_1KAME.単価単位 = T_TANNI.単位CD "
		xSql = xSql & " WHERE 	  G_1KAME.企業CD = ? "
		Call rParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
		xSql = xSql & " ) "
	
	End Select
	
	rSqlG_Syoku = xSql
End Sub

'▼▼▼▼▼▼▼▼▼▼▼▼▼▼更新ボタン押下時処理▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼

function afKigyoInfomation_Update()
'************************************************************************
'*  関数名      : function afKigyoInfomation_Update()
'*  機能概要    : 企業情報の更新
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    :Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afKigyoInfomation_Update = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xstrSysDate
	
	'ｼｽﾃﾑ日付取得
	xstrSysDate = cfSetDatetime()
	
	Set xParameterList = New ParameterList
	
	xSql = xSql & ""
	xSql = xSql & " UPDATE     M_UPDATE "
	xSql = xSql & " SET "
	xSql = xSql & "			   M_UPDATE.新仕入先開始日 = W_FROM.新仕入先開始日 "	
	xSql = xSql & "	 		  ,M_UPDATE.旧食材ID = W_FROM.食材ID "
	xSql = xSql & "			  ,M_UPDATE.新食材ID = W_FROM.新食材ID "
	xSql = xSql & "			  ,M_UPDATE.ﾕｰｻﾞID   = ? "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	xSql = xSql & "			  ,M_UPDATE.更新日付 = ? "
	Call xParameterList.AddVarchar(xstrSysDate,19)
	xSql = xSql & " FROM 	   M_企業食材 M_UPDATE "
	xSql = xSql & " INNER JOIN WM_食材仕入先設定 W_FROM "
	xSql = xSql & "		  ON   W_FROM.SESSIONID = ? "
	Call xParameterList.AddVarchar(Session.sessionid,20)
	xSql = xSql & "		  AND  W_FROM.作成日時 = ? "
	Call xParameterList.AddVarchar(apstrSysDate,19)
	xSql = xSql & "		  AND  W_FROM.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "		  AND  W_FROM.レコード区分 = 0  "
	xSql = xSql & " WHERE 	   M_UPDATE.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "	AND 	   M_UPDATE.企業食材CD = ? "
	Call xParameterList.AddVarchar(apKigyoSyokuzaiCd,13)

	'SQL実行
	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afNewNo_Update(meisai_ajax_uodate.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		Exit function
	End If

	Set xParameterList = Nothing
	afKigyoInfomation_Update = true

End function

function afChikuInfomation_Delete()
'************************************************************************
'*  関数名      : function afChikuInfomation_Delete()
'*  機能概要    : 地区情報の削除
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afChikuInfomation_Delete = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	
	Set xParameterList = New ParameterList
	
	xSql = xSql & ""
	xSql = xSql & " DELETE FROM M_食材地区単価 "
	xSql = xSql & " WHERE 		企業CD 	= ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & " AND 		企業食材CD = ? "
	Call xParameterList.AddVarchar(apKigyoSyokuzaiCd,13)

	'SQL実行
	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afChikuInfomation_Delete(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		Exit function
	End If

	Set xParameterList = Nothing
	afChikuInfomation_Delete = true

End function

function afTenpoInfomation_Delete()
'************************************************************************
'*  関数名      : function afTenpoInfomation_Delete()
'*  機能概要    : 店舗情報の削除
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afTenpoInfomation_Delete = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql

	Set xParameterList = New ParameterList

	xSql = xSql & ""
	xSql = xSql & " DELETE FROM M_食材店舗単価 "
	xSql = xSql & " WHERE 		企業CD 	= ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "	AND 		企業食材CD = ? "
	Call xParameterList.AddVarchar(apKigyoSyokuzaiCd,13)
	xSql = xSql & "	AND EXISTS( "
	xSql = xSql & "				SELECT * "
	xSql = xSql & "				FROM WM_食材仕入先設定 "
	xSql = xSql & "				WHERE SESSIONID  = ? "
	Call xParameterList.AddVarchar(Session.sessionid,20)
	xSql = xSql & "				AND 作成日時 	 = ? "
	Call xParameterList.AddVarchar(apstrSysDate,19)
	xSql = xSql & "				AND 企業CD 		 = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "				AND レコード区分 = 2  "
	xSql = xSql & "				AND 店舗CD 		 = M_食材店舗単価.店舗CD "
	xSql = xSql & "				AND 取引有無 	 = 1 "
	xSql = xSql & "				) "

	'SQL実行
	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afTenpoInfomation_Delete(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		Exit function
	End If

	Set xParameterList = Nothing
	afTenpoInfomation_Delete = true

End function

function afChikuInfomation_Insert()
'************************************************************************
'*  関数名      : function afChikuInfomation_Insert()
'*  機能概要    : 地区情報の登録
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afChikuInfomation_Insert = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xstrSysDate

	'ｼｽﾃﾑ日付取得
	xstrSysDate = cfSetDatetime()

	Set xParameterList = New ParameterList

	xSql = xSql & ""
	xSql = xSql & " INSERT INTO   M_食材地区単価 ( "
	xSql = xSql & "									企業CD "
	xSql = xSql & "									,企業食材CD "
	xSql = xSql & "									,地区CD "
	xSql = xSql & "									,新仕入先開始日 "
	xSql = xSql & "									,旧食材ID "
	xSql = xSql & "									,新食材ID "
	xSql = xSql & "									,旧食材ID枝番 "
	xSql = xSql & "									,新食材ID枝番 "
	xSql = xSql & "									,ﾕｰｻﾞID "
	xSql = xSql & "									,更新日付 "
	xSql = xSql & "						) "
	xSql = xSql & "	SELECT 	  企業CD 企業CD  "
	xSql = xSql & "	 		 ,? 企業食材CD "
	Call xParameterList.AddVarchar(apKigyoSyokuzaiCd,13)
	xSql = xSql & "			 ,W_FROM.地区CD 地区CD "
	xSql = xSql & "			 ,W_FROM.新仕入先開始日 新仕入先開始日 "
	xSql = xSql & "			 ,W_FROM.食材ID 旧食材ID "
	xSql = xSql & "			 ,W_FROM.新食材ID 新食材ID "
	xSql = xSql & "			 ,W_FROM.食材ID枝番 旧食材ID枝番 "
	xSql = xSql & "			 ,W_FROM.新食材ID枝番 新食材ID枝番 "
	xSql = xSql & "			 ,? 	ﾕｰｻﾞID "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	xSql = xSql & "			 ,? 更新日付 "
	Call xParameterList.AddVarchar(xstrSysDate,19)
	xSql = xSql & " FROM 	 WM_食材仕入先設定 	W_FROM "
	xSql = xSql & "	WHERE 	 W_FROM.SESSIONID = ? "
	Call xParameterList.AddVarchar(Session.sessionid,20)
	xSql = xSql & "	AND 	 W_FROM.作成日時 = ? "
	Call xParameterList.AddVarchar(apstrSysDate,19)
	xSql = xSql & "	AND 	 W_FROM.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "	AND 	 W_FROM.レコード区分 = 1 "
	xSql = xSql & "	AND	 (	 W_FROM.食材ID <> 0 "
	xSql = xSql & "			OR "
	xSql = xSql & "			 W_FROM.新食材ID <> 0 "
	xSql = xSql & "		  ) "
							
	'SQL実行
	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afChikuInfomation_Insert(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		Exit function
	End If

	Set xParameterList = Nothing
	afChikuInfomation_Insert = true

End function

function afTenpoInfomation_Insert()
'************************************************************************
'*  関数名      : function afTenpoInfomation_Insert()
'*  機能概要    : 店舗情報の登録
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************	

	afTenpoInfomation_Insert = false

	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xstrSysDate

	'ｼｽﾃﾑ日付取得
	xstrSysDate = cfSetDatetime()

	Set xParameterList = New ParameterList

	xSql = xSql & ""
	xSql = xSql & " INSERT INTO M_食材店舗単価	( "
	xSql = xSql & "									企業CD "
	xSql = xSql & "									,企業食材CD "
	xSql = xSql & "									,店舗CD "
	xSql = xSql & "									,新仕入先開始日 "
	xSql = xSql & "									,旧食材ID "
	xSql = xSql & "									,新食材ID "
	xSql = xSql & "									,旧食材ID枝番 "
	xSql = xSql & "									,新食材ID枝番 "
	xSql = xSql & "									,ﾕｰｻﾞID "
	xSql = xSql & "									,更新日付 "
	xSql = xSql & "						) "
	xSql = xSql & " SELECT   W_FROM.企業CD 企業CD "
	xSql = xSql & "			,? 企業食材CD "
	Call xParameterList.AddVarchar(apKigyoSyokuzaiCd,13)
	xSql = xSql & "			,W_FROM.店舗CD 店舗CD  "
	xSql = xSql & "			,W_FROM.新仕入先開始日 新仕入先開始日 "
	xSql = xSql & "			,W_FROM.食材ID 	旧食材ID "
	xSql = xSql & "			,W_FROM.新食材ID 新食材ID "
	xSql = xSql & "			,W_FROM.食材ID枝番 旧食材ID枝番 "
	xSql = xSql & "			,W_FROM.新食材ID枝番 新食材ID枝番 "
	xSql = xSql & "			,? 	ﾕｰｻﾞID "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	xSql = xSql & "			,? 更新日付 "
	Call xParameterList.AddVarchar(xstrSysDate,19)
	xSql = xSql & " FROM	WM_食材仕入先設定 W_FROM "
	xSql = xSql & " WHERE	W_FROM.SESSIONID = ?  "
	Call xParameterList.AddVarchar(Session.sessionid,20)
	xSql = xSql & "	AND		W_FROM.作成日時 = ? "
	Call xParameterList.AddVarchar(apstrSysDate,19)
	xSql = xSql & "	AND		W_FROM.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) 
	xSql = xSql & "	AND		W_FROM.レコード区分 = 2 "
	xSql = xSql & "	AND	(	W_FROM.食材ID <> 0  "
	xSql = xSql & "			OR  "
	xSql = xSql & "			W_FROM.新食材ID <> 0  "
	xSql = xSql & "		) "
	xSql = xSql & "	AND		W_FROM.取引有無 = 1 "

	'SQL実行
	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afTenpoInfomation_Insert(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		Exit function
	End If

	Set xParameterList = Nothing
	afTenpoInfomation_Insert = true

End function

Function afChkHacchuMishimeData()
'************************************************************************
'*  関数名      : function afChkHacchuMishimeData()
'*  機能概要    : 発注未締データ存在チェック
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*              : Rev 16.6.28  No.16_023 発注締不正防止対応分 by 末永
'************************************************************************	
	Dim xParameterList
	Dim xListCnt
    Dim xTempTbl()
	Dim xSql
	Dim xstrSysDate


    afChkHacchuMishimeData = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " H_発注F.企業CD"
    xSql = xSql & " FROM H_発注F WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN M_店舗 WITH(NOLOCK)"
    xSql = xSql & " ON H_発注F.企業CD = M_店舗.企業CD"
    xSql = xSql & " AND H_発注F.店舗CD = M_店舗.店舗CD"
    xSql = xSql & " LEFT JOIN WM_食材仕入先設定 WITH(NOLOCK)"
    xSql = xSql & " ON H_発注F.企業CD = WM_食材仕入先設定.企業CD"
    xSql = xSql & " AND"
    xSql = xSql & "     CASE WM_食材仕入先設定.レコード区分"
    xSql = xSql & "         WHEN 0 THEN 0"
    xSql = xSql & "         WHEN 1 THEN M_店舗.地区CD"
    xSql = xSql & "         WHEN 2 THEN H_発注F.店舗CD"
    xSql = xSql & "     END ="
    xSql = xSql & "     CASE WM_食材仕入先設定.レコード区分"
    xSql = xSql & "         WHEN 0 THEN 0"
    xSql = xSql & "         WHEN 1 THEN WM_食材仕入先設定.地区CD"
    xSql = xSql & "         WHEN 2 THEN WM_食材仕入先設定.店舗CD"
    xSql = xSql & "     END"
    xSql = xSql & " WHERE WM_食材仕入先設定.SESSIONID = ?"
    xSql = xSql & " AND WM_食材仕入先設定.作成日時 = ?"
    Call xParameterList.AddVarchar(Session.sessionid,20)
    Call xParameterList.AddVarchar(apstrSysDate,19)
    xSql = xSql & " AND WM_食材仕入先設定.更新区分 = 1"
    xSql = xSql & " AND H_発注F.企業食材CD = ?"
    Call xParameterList.AddVarchar(apKigyoSyokuzaiCd,13)
    xSql = xSql & " AND H_発注F.発注締ﾌﾗｸﾞ = 0"
    xSql = xSql & " AND H_発注F.発注数量 > 0"


	'SQL実行
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xTempTbl, "afChkHacchuMishimeData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case apintResult
        Case SQL_SUCCESS
            Set xParameterList = Nothing
		    Response.Clear()
		    Response.Write("hacchu_mishime")
		    Call cfCloseDatabase
		    Response.End
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
	End Select    
    
    Set xParameterList = Nothing

    afChkHacchuMishimeData = True


End Function
'▲▲▲▲▲▲▲▲▲▲▲▲▲▲更新ボタン押下時処理▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲

'▼▼▼▼▼▼▼▼▼▼▼▼検索処理結果HTMLを作成▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼

Sub asCreateHtml_Meisai_Search()

Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"

	Dim xIdx

	Dim xMaxCount			'データ表示件数
	Dim xRcdNumber			'データレコード位置（指定ページNo）
	Dim xRcdCount			'データ数
	Dim xSearchResult		'データ検索結果
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xCellColor
	Dim xstrSysDate			'システム日付
	Dim apintYear			'年
	Dim apintMonth			'月
	Dim apintDate			'日
	
	'ｼｽﾃﾑ日付取得
    xstrSysDate = Left(cfSetDatetime(),10)
	apintYear = cint(left(xstrSysDate,4))
	apintMonth = cint(mid(xstrSysDate,6,2))
	apintDate = cint(right(xstrSysDate,2))
	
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


<div id="divMeisaiMain" >
<form name="frmMeisai" id="idFrmMeisai">
<br>
<table width="950px">
<tr><td>
	<table>
	<tr>
		<td class="sub_cell_header" style="width:120px">
			新仕入先開始日
		</td>
		<td class="cell_field" style="width:230px">
		<!-- 年 -->
			<input type="text" id="idFromYear" name="selFromYear" class="txtNum4" maxlength="4" style="vertical-align: middle;">
				年
				
			<!--月-->
			<select size="1" id="idFromMonth" name="selFromMonth" class="selNum2" style="vertical-align: middle;">
				<option value="0"></option>
				<%
				for xIdx = 1 to 12%>
						<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
				<%next%>
			</select>	月
				
			<!--日-->
			<select size="1" id="idFromDay" name="selFromDay" class="selNum2" style="vertical-align: middle;">
				<option value="0"></option>
				<%
				for xIdx = 1 to 31%>
						<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
				<%next%>
			</select>	日
						
			<!-- カレンダー -->
			<img id="idCalenderFrom" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
				onclick="csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', '新仕入先開始日', '', null , '1900', '2999', 200, 100);">
			<img id="idCalenderFrom_F" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
		</td>
	</tr>
	</table>
</td>
<td>&emsp; 
</td>
<td class="cell_right" width="470px">
	<div class="divDescriptionFrame">
	<table>
		<tr>
			<td class = "cell_koushin_header" style="width:30px;height:20px">
			&emsp; 
			</td>
			<td class = "cell_chiku_koushin_header" style="width:30px;height:20px">
			&emsp; 
			</td>
			<td>
				：更新中(未確定)
			</td>
			<td  style="width:20px">
			</td>
			<td class = "cell_torihikinashi_header"  style="width:30px;height:20px">
			&emsp; 
			</td>
			<td>
				：設定食材業者と取引のない店舗
			</td>
		<tr>
	</table>
	</div>
</td></tr>
</table>

<div id="divPageButtons">
<%
Dim xBreadth
Dim xLinNum
	xBreadth = 710
	xLinNum = 7
If apintGyousyaName = 1 Then
	xBreadth = xBreadth + 420
	xLinNum = xLinNum + 2
End If
If apintGyousyaSyokuzaiCd = 1 Then
	xBreadth = xBreadth + 240
	xLinNum = xLinNum + 2
End If
If apintGyousyaSyokuzaiName = 1 Then
	xBreadth = xBreadth + 360
	xLinNum = xLinNum + 2
End If
If apintHacchuTanka = 1 Then
	xBreadth = xBreadth + 200
	xLinNum = xLinNum + 2
End If
If apintHacchuTani = 1 Then
	xBreadth = xBreadth + 170
	xLinNum = xLinNum + 2
End If%>
<input type="hidden" id="hidWidth"      value="<% = xBreadth %>" />

<table width="<%=xBreadth%>px">
	<colgroup>
		<col width="170px">
		<col width="200px">
		<%If apintGyousyaName = 1 Then%>
		<col width="210px">
		<%End If%>
		<%If apintGyousyaSyokuzaiCd = 1 Then%>
		<col width="120px">
		<%End If%>
		<%If apintGyousyaSyokuzaiName = 1 Then%>
		<col width="180px">
		<%End If%>
		<%If apintHacchuTanka = 1 Then%>
		<col width="100px">
		<%End If%>
		<%If apintHacchuTani = 1 Then%>
		<col width="80px">
		<%End If%>
		<col width="30px">
		<col width="70px">
		<col width="110px">
		<%If apintGyousyaName = 1 Then%>
		<col width="210px">
		<%End If%>
		<%If apintGyousyaSyokuzaiCd = 1 Then%>
		<col width="120px">
		<%End If%>
		<%If apintGyousyaSyokuzaiName = 1 Then%>
		<col width="180px">
		<%End If%>
		<%If apintHacchuTanka = 1 Then%>
		<col width="100px">
		<%End If%>
		<%If apintHacchuTani = 1 Then%>
		<col width="90px">
		<%End If%>
		<col width="30px">
		<col width="70px">
	</colgroup>
	<tr>
		<td colspan = "<%= xLinNum%>">
			<table style="width:500px;" align="center">
				<tr>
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
			<input type="hidden" id="hidMaxCount"      			value="<% = apintMaxCount %>" />
			<input type="hidden" id="hidRcdNumber"     			value="<% = aplngRcdNumber %>" />
			<input type="hidden" id="hidPageMax"       			value="<% = xPageMax %>" />
			<input type="hidden" id="hidRcdCount"       		value="<% = apintRcdCount %>" />
			<input type="hidden" id="hidstrSysDate"       		value="<% = apstrSysDate %>" />				<!--作成日時-->
			</div>
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header cell_center" colspan="2">
			企業
		</td>
		<%If apintGyousyaName = 1 Then%>
		<td class="sub_cell_header cell_center">
			業者名
		</td>
		<%End If%>
		<%If apintGyousyaSyokuzaiCd = 1 Then%>
		<td class="sub_cell_header cell_center">
			食材コード
		</td>
		<%End If%>
		<%If apintGyousyaSyokuzaiName = 1 Then%>
		<td class="sub_cell_header cell_center">
			食材名
		</td>
		<%End If%>
		<%If apintHacchuTanka = 1 Then%>
		<td class="sub_cell_header cell_center">
			発注単価
		</td>
		<%End If%>
		<%If apintHacchuTani = 1 Then%>
		<td class="sub_cell_header cell_center">
			発注単位
		</td>
		<%End If%>
		<td class="sub_cell_header cell_center">
			No.
		</td>
		<td class="sub_cell_header cell_center">
			設定
		</td>
		<td class="cell_header_blue cell_center">
			新仕入先開始日
		</td>
		<%If apintGyousyaName = 1 Then%>
		<td class="cell_header_blue cell_center">
			新業者名
		</td>
		<%End If%>
		<%If apintGyousyaSyokuzaiCd = 1 Then%>
		<td class="cell_header_blue cell_center">
			新食材コード
		</td>
		<%End If%>
		<%If apintGyousyaSyokuzaiName = 1 Then%>
		<td class="cell_header_blue cell_center">
			新食材名
		</td>
		<%End If%>
		<%If apintHacchuTanka = 1 Then%>
		<td class="cell_header_blue cell_center">
			新発注単価
		</td>
		<%End If%>
		<%If apintHacchuTani = 1 Then%>
		<td class="cell_header_blue cell_center">
			新発注単位
		</td>
		<%End If%>
		<td class="cell_header_blue cell_center">
			No.
		</td>
		<td class="cell_header_blue cell_center">
			設定
		</td>
	</tr>
	<%If Cint(aparrKigyoInfo(P_CON_KOUSHIN_KUBUN,0)) = 1 Then xCellColor = "cell_koushin_header" _ 
	Else xCellColor = "cell_field" End If%>
	<tr>
		<td class="<%=xCellColor%> cell_left" colspan="2">
			<%=aparrKigyoInfo(P_CON_KIGYOU_NAME,0)%>
		</td>
		<%If apintGyousyaName = 1 Then%>
		<td class="<%=xCellColor%> cell_left">
			<%=aparrKigyoInfo(P_CON_GYOUSYA_NAME,0)%>
		</td>
		<%End If%>
		<%If apintGyousyaSyokuzaiCd = 1 Then%>
		<td class="<%=xCellColor%> cell_left">
			<%=aparrKigyoInfo(P_CON_SYOKUZAI_CD,0)%>
		</td>
		<%End If%>
		<%If apintGyousyaSyokuzaiName = 1 Then%>
		<td class="<%=xCellColor%> cell_left">
			<%=aparrKigyoInfo(P_CON_SYOKUZAI_NAME,0)%>
		</td>
		<%End If%>
		<%If apintHacchuTanka = 1 Then%>
		<td class="<%=xCellColor%> cell_right">
			<%If Not IsNull(aparrKigyoInfo(P_CON_HACCHU_TANKA,0)) Then%>
			<%=FormatNumber(aparrKigyoInfo(P_CON_HACCHU_TANKA,0),2,-1,0,-1)%>
			<%End If%>
		</td>
		<%End If%>
		<%If apintHacchuTani = 1 Then%>
		<td class="<%=xCellColor%> cell_center">
			<%=aparrKigyoInfo(P_CON_HACCHU_TANI,0)%>
		</td>
		<%End If%>
		<td class="<%=xCellColor%> cell_center">
			<%If Cint(aparrKigyoInfo(P_CON_NO,0)) <> 0 Then%>
				<%=aparrKigyoInfo(P_CON_NO,0)%>
			<%Else%>
				&nbsp;
			<%End If%>
		</td>
		<td class="<%=xCellColor%> cell_center">
			<img src="<% = G_CON_IMG_BTN_SUB_MEISAI_HANEI %>" id="imgOldHanei_Kigyo" alt="反映" value="-1"  name="imgOldHanei" class="img_center img_button" style="display:none" />
		</td>
		<td class="<%=xCellColor%> cell_center">
			<%If aparrKigyoInfo(P_CON_NEW_SHIIRE_START_DAY,0) <> "9999/99/99" Then%>
				<%=aparrKigyoInfo(P_CON_NEW_SHIIRE_START_DAY,0)%>
			<%Else%>
				&nbsp;
			<%End If%>
		</td>
		<%If apintGyousyaName = 1 Then%>
		<td class="<%=xCellColor%> cell_left">
			<%=aparrKigyoInfo(P_CON_NEW_GYOUSYA_NAME,0)%>
		</td>
		<%End If%>
		<%If apintGyousyaSyokuzaiCd = 1 Then%>
		<td class="<%=xCellColor%> cell_left">
			<%=aparrKigyoInfo(P_CON_NEW_SYOKUZAI_CD,0)%>
		</td>
		<%End If%>
		<%If apintGyousyaSyokuzaiName = 1 Then%>
		<td class="<%=xCellColor%> cell_left">
			<%=aparrKigyoInfo(P_CON_NEW_SYOKUZAI_NAME,0)%>
		</td>
		<%End If%>
		<%If apintHacchuTanka = 1 Then%>
		<td class="<%=xCellColor%> cell_right">
			<%If Not IsNull(aparrKigyoInfo(P_CON_NEW_HACCHU_TANKA,0)) Then%>
			<%=FormatNumber(aparrKigyoInfo(P_CON_NEW_HACCHU_TANKA,0),2,-1,0,-1)%>
			<%End If%>
		</td>
		<%End If%>
		<%If apintHacchuTani = 1 Then%>
		<td class="<%=xCellColor%> cell_center">
			<%=aparrKigyoInfo(P_CON_NEW_HACCHU_TANI,0)%>
		</td>
		<%End If%>
		<td class="<%=xCellColor%> cell_center">
			<%If Cint(aparrKigyoInfo(P_CON_NEW_NO,0)) <> 0 Then%>
				<%=aparrKigyoInfo(P_CON_NEW_NO,0)%>
			<%Else%>
				&nbsp;
			<%End If%>
		</td>
		<td class="<%=xCellColor%> cell_center">
			<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" 		id="imgNewRemove_Kigyo" alt="解除" value="-1" name="imgNewRemove" class="img_center img_button" style="display:none"/>
			<img src="<% = G_CON_IMG_BTN_SUB_MEISAI_HANEI %>" 	id="imgNewHanei_Kigyo" 	alt="反映" value="-1" name="imgNewHanei"  class="img_center img_button" style="display:none" />
		</td>
	</tr>
	<tr><td style="height:30px" colspan = "16"></td></tr>

	<tr>
		<td class="sub_cell_header cell_center">
			地区
		</td>
		<td class="sub_cell_header cell_center">
			店舗
		</td>
		<%If apintGyousyaName = 1 Then%>
		<td class="sub_cell_header cell_center">
			業者名
		</td>
		<%End If%>
		<%If apintGyousyaSyokuzaiCd = 1 Then%>
		<td class="sub_cell_header cell_center">
			食材コード
		</td>
		<%End If%>
		<%If apintGyousyaSyokuzaiName = 1 Then%>
		<td class="sub_cell_header cell_center">
			食材名
		</td>
		<%End If%>
		<%If apintHacchuTanka = 1 Then%>
		<td class="sub_cell_header cell_center">
			発注単価
		</td>
		<%End If%>
		<%If apintHacchuTani = 1 Then%>
		<td class="sub_cell_header cell_center">
			発注単位
		</td>
		<%End If%>
		<td class="sub_cell_header cell_center">
			No.
		</td>
		<td class="sub_cell_header cell_center">
			設定
		</td>
		<td class="cell_header_blue cell_center">
			新仕入先開始日
		</td>
		<%If apintGyousyaName = 1 Then%>
		<td class="cell_header_blue cell_center">
			新業者名
		</td>
		<%End If%>
		<%If apintGyousyaSyokuzaiCd = 1 Then%>
		<td class="cell_header_blue cell_center">
			新食材コード
		</td>
		<%End If%>
		<%If apintGyousyaSyokuzaiName = 1 Then%>
		<td class="cell_header_blue cell_center">
			新食材名
		</td>
		<%End If%>
		<%If apintHacchuTanka = 1 Then%>
		<td class="cell_header_blue cell_center">
			新発注単価
		</td>
		<%End If%>
		<%If apintHacchuTani = 1 Then%>
		<td class="cell_header_blue cell_center">
			新発注単位
		</td>
		<%End If%>
		<td class="cell_header_blue cell_center">
			No.
		</td>
		<td class="cell_header_blue cell_center">
			設定
		</td>
	</tr>
	<%for xIdx=0 to UBound(aparrChikuTenpoInfo,2)%>
		<%If Cint(aparrChikuTenpoInfo(P_CON_TENPO_CD,xIdx)) = 0 And Cint(aparrChikuTenpoInfo(P_CON_KOUSHIN_KUBUN,xIdx)) = 1 Then xCellColor = "cell_chiku_koushin_header" _ 
		Else If Cint(aparrChikuTenpoInfo(P_CON_TENPO_CD,xIdx)) = 0 Then xCellColor = "cell_chiku_header" _ 
		Else If Cint(aparrChikuTenpoInfo(P_CON_TORIHIKI_UMU,xIdx)) = 0 Then xCellColor = "cell_torihikinashi_header" _ 
		Else If Cint(aparrChikuTenpoInfo(P_CON_KOUSHIN_KUBUN,xIdx)) = 1 Then xCellColor = "cell_koushin_header" _ 
		Else xCellColor = "cell_field" End If%>
		<tr>
			<td class = "<%=xCellColor%>  cell_left">
				<%=aparrChikuTenpoInfo(P_CON_CHIKU_NAME,xIdx)%>
			</td>
			<td class = "<%=xCellColor%>  cell_left">
				<%=aparrChikuTenpoInfo(P_CON_TENPO_NAME,xIdx)%>
			</td>
			<%If apintGyousyaName = 1 Then%>
			<td class = "<%=xCellColor%> cell_left">
				<%=aparrChikuTenpoInfo(P_CON_GYOUSYA_NAME,xIdx)%>
			</td>
			<%End If%>
			<%If apintGyousyaSyokuzaiCd = 1 Then%>
			<td class = "<%=xCellColor%> cell_left">
				<%=aparrChikuTenpoInfo(P_CON_SYOKUZAI_CD,xIdx)%>
			</td>
			<%End If%>
			<%If apintGyousyaSyokuzaiName = 1 Then%>
			<td class = "<%=xCellColor%> cell_left">
				<%=aparrChikuTenpoInfo(P_CON_SYOKUZAI_NAME,xIdx)%>
			</td>
			<%End If%>
			<%If apintHacchuTanka = 1 Then%>
			<td class = "<%=xCellColor%> cell_right">
				<%If Not IsNull(aparrChikuTenpoInfo(P_CON_HACCHU_TANKA,xIdx)) Then%>
				<%=FormatNumber(aparrChikuTenpoInfo(P_CON_HACCHU_TANKA,xIdx),2,-1,0,-1)%>
				<%End If%>
			</td>
			<%End If%>
			<%If apintHacchuTani = 1 Then%>
			<td class = "<%=xCellColor%> cell_center">
				<%=aparrChikuTenpoInfo(P_CON_HACCHU_TANI,xIdx)%>
			</td>
			<%End If%>
			<td class = "<%=xCellColor%> cell_center">
				<%If Cint(aparrChikuTenpoInfo(P_CON_NO,xIdx)) <> 0 Then%>
					<%=aparrChikuTenpoInfo(P_CON_NO,xIdx)%>
				<%Else%>
					&nbsp;
				<%End If%>
			</td>
			<td class = "<%=xCellColor%> cell_center">
				<%If  Cint(aparrChikuTenpoInfo(P_CON_TORIHIKI_UMU,xIdx)) <> 0 Then%>
				<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" 		id="imgOldRemove_<%=xIdx%>" name="imgOldRemove" value="<%=xIdx%>"  alt="解除" class="img_center img_button" style="display:none"/>
				<img src="<% = G_CON_IMG_BTN_SUB_MEISAI_HANEI %>" 	id="imgOldHanei_<%=xIdx%>" 	name="imgOldHanei"  value="<%=xIdx%>"  alt="反映" class="img_center img_button" style="display:none" />
				<%End If%>
			</td>
			<td class = "<%=xCellColor%> cell_center" >
				<%If aparrChikuTenpoInfo(P_CON_NEW_SHIIRE_START_DAY,xIdx) <> "9999/99/99" Then%>
					<%=aparrChikuTenpoInfo(P_CON_NEW_SHIIRE_START_DAY,xIdx)%>
				<%Else%>
					&nbsp;
			<%End If%>
			</td>
			<%If apintGyousyaName = 1 Then%>
			<td class = "<%=xCellColor%> cell_left">
				<%=aparrChikuTenpoInfo(P_CON_NEW_GYOUSYA_NAME,xIdx)%>
			</td>
			<%End If%>
			<%If apintGyousyaSyokuzaiCd = 1 Then%>
			<td class = "<%=xCellColor%> cell_left">
				<%=aparrChikuTenpoInfo(P_CON_NEW_SYOKUZAI_CD,xIdx)%>
			</td>
			<%End If%>
			<%If apintGyousyaSyokuzaiName = 1 Then%>
			<td class = "<%=xCellColor%> cell_left">
				<%=aparrChikuTenpoInfo(P_CON_NEW_SYOKUZAI_NAME,xIdx)%>
			</td>
			<%End If%>
			<%If apintHacchuTanka = 1 Then%>
			<td class = "<%=xCellColor%> cell_right">
				<%If Not IsNull(aparrChikuTenpoInfo(P_CON_NEW_HACCHU_TANKA,xIdx)) Then%>
				<%=FormatNumber(aparrChikuTenpoInfo(P_CON_NEW_HACCHU_TANKA,xIdx),2,-1,0,-1)%>
				<%End If%>
			</td>
			<%End If%>
			<%If apintHacchuTani = 1 Then%>
			<td class = "<%=xCellColor%> cell_center">
				<%=aparrChikuTenpoInfo(P_CON_NEW_HACCHU_TANI,xIdx)%>
			</td>
			<%End If%>
			<td class = "<%=xCellColor%> cell_center">
				<%If Cint(aparrChikuTenpoInfo(P_CON_NEW_NO,xIdx)) <> 0 Then%>
					<%=aparrChikuTenpoInfo(P_CON_NEW_NO,xIdx)%>
				<%Else%>
					&nbsp;
				<%End If%>
			</td>
			<td class = "<%=xCellColor%> cell_center">
				<%If  Cint(aparrChikuTenpoInfo(P_CON_TORIHIKI_UMU,xIdx)) <> 0 Then%>
				<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" 		id="imgNewRemove_<%=xIdx%>" alt="解除"  value="<%=xIdx%>" name="imgNewRemove" class="img_center img_button" style="display:none"/>
				<img src="<% = G_CON_IMG_BTN_SUB_MEISAI_HANEI %>"  	id="imgNewHanei_<%=xIdx%>"  alt="反映"  value="<%=xIdx%>" name="imgNewHanei"  class="img_center img_button" style="display:none" />
				<%End If%>
			</td>
		</tr>
		<input type="hidden" id="hidOldSyokuzaiId_<%=xIdx%>"       			value="<% = aparrChikuTenpoInfo(P_CON_SYOKUZAI_ID,xIdx) %>" />					<!--旧食材ID(地区・店舗)-->
		<input type="hidden" id="hidNewSyokuzaiId_<%=xIdx%>"       			value="<% = aparrChikuTenpoInfo(P_CON_NEW_SYOKUZAI_ID,xIdx) %>" />				<!--新食材ID(地区・店舗)-->
		<input type="hidden" id="hidOldSyokuzaiIdEda_<%=xIdx%>"       		value="<% = aparrChikuTenpoInfo(P_CON_SYOKUZAI_ID_NUM,xIdx) %>" />				<!--旧食材ID枝番(地区・店舗)-->
		<input type="hidden" id="hidOldKigyouChiku_SyokuzaiId_<%=xIdx%>"    value="<% = aparrChikuTenpoInfo(P_CON_KIGYOUCHIKU_SYOKUZAI_ID,xIdx) %>" />		<!--旧企業地区_食材ID(地区・店舗)-->
		<input type="hidden" id="hidOldKigyouChiku_SyokuzaiIdEda_<%=xIdx%>" value="<% = aparrChikuTenpoInfo(P_CON_KIGYOUCHIKU_SYOKUZAI_ID_NUM,xIdx) %>" />	<!--旧企業地区_食材ID枝番(地区・店舗)-->
		<input type="hidden" id="hidChiku_<%=xIdx%>" 						value="<% = aparrChikuTenpoInfo(P_CON_CHIKU_CD,xIdx) %>" />						<!--地区CD(地区・店舗)-->
		<input type="hidden" id="hidTenpo_<%=xIdx%>" 						value="<% = aparrChikuTenpoInfo(P_CON_TENPO_CD,xIdx) %>" />						<!--店舗CD(地区・店舗)-->
	<%Next%>
</table>
<input type="hidden" id="hidOldSyokuzaiId_Kigyo"       	value="<% = aparrKigyoInfo(P_CON_SYOKUZAI_ID,0) %>" />		<!--旧食材ID(企業)-->
<input type="hidden" id="hidNewSyokuzaiId_Kigyo"       	value="<% = aparrKigyoInfo(P_CON_NEW_SYOKUZAI_ID,0) %>" />	<!--新食材ID(企業)-->
<input type="hidden" id="hidOldSyokuzaiIdEda_Kigyo"     value="<% = aparrKigyoInfo(P_CON_SYOKUZAI_ID_NUM,0) %>" />	<!--旧食材ID枝番(企業)-->
</form>
</div>
<%
End Sub
%>
