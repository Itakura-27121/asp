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
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_hacchu/HacchuBunruiHacchu.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_hacchu/HacchuBunruiHacchu_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../thf010/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_update.asp
'*  機能概要    : 更新・登録処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	'■変数宣言	
	Dim objBASP
	Dim aplngTenpo
	Dim apstrTenpoName
	Dim aplngBumon
	Dim apintAllBumonFlag
	Dim apstrOrderBunrui
	Dim aplngKamoku
	Dim apintHyojijun
	Dim aplngKitenYoubi
	Dim aplngKirikaeYoubi
	Dim apintMeisaiAutomatic
	Dim apintZensyuJissi
	Dim apintSearch_OrderBunrui
	Dim apintSearch_Shiiresaki
	Dim apintSearch_HaisouPattern
	Dim apintSearch_SyokuzaiDai
	Dim apintSearch_SyokuzaiTyu
	Dim apintSearch_SyokuzaiCd
	Dim apintSearch_SyokuzaiName
	Dim apintResult
	Dim apstrKitenDay_Tenpo
	Dim apintFcMode_Tenpo
	Dim apstrMessage			'登録終了メッセージ用
	Dim apInsertUpdateFlag

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP 				= Server.CreateObject("BASP21")
	apstrLogName    			= cfRequestToCStr("strLogName")
	aplngTenpo					= cfRequestToCLng("lngTenpo", 0)
	apstrTenpoName				= cfRequestToCStrWithBASP("strTenpoName", objBASP)
	aplngBumon					= cfRequestToCLng("lngBumon", 0)
	apintAllBumonFlag			= cfRequestToCLng("intAllBumonFlag", 0)
	apstrOrderBunrui			= cfRequestToCStr("strOrderBunrui")
	aplngKamoku					= cfRequestToCLng("lngKamoku", 0)
	apintHyojijun				= cfRequestToCLng("intHyojijun", 0)
	aplngKitenYoubi				= cfRequestToCLng("lngKitenYoubi", 0)
	aplngKirikaeYoubi			= cfRequestToCLng("lngKirikaeYoubi", 0)
	apintMeisaiAutomatic		= cfRequestToCLng("intMeisaiAutomatic", 0)
	apintZensyuJissi			= cfRequestToCLng("intZensyuJissi", 0)
	apintSearch_OrderBunrui		= cfRequestToCLng("intSearch_OrderBunrui", 0)
	apintSearch_Shiiresaki		= cfRequestToCLng("intSearch_Shiiresaki", 0)
	apintSearch_HaisouPattern	= cfRequestToCLng("intSearch_HaisouPattern", 0)
	apintSearch_SyokuzaiDai		= cfRequestToCLng("intSearch_SyokuzaiDai", 0)
	apintSearch_SyokuzaiTyu		= cfRequestToCLng("intSearch_SyokuzaiTyu", 0)
	apintSearch_SyokuzaiCd		= cfRequestToCLng("intSearch_SyokuzaiCd", 0)
	apintSearch_SyokuzaiName	= cfRequestToCLng("intSearch_SyokuzaiName", 0)
	apstrKitenDay_Tenpo    		= cfRequestToCStr("strKitenDay")
	apintFcMode_Tenpo			= cfRequestToCLng("intFcMode", 0)
	Set objBASP = Nothing
On Error GoTo 0
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
    Call csCollectOperationLog("登録実行")
	'--------------------------------------------------
	' 登録・更新
	'--------------------------------------------------
	If apstrwkComType <> CON_TENPO Then  
		'店舗ログイン以外
		aplngTenpo = cfGetTenpoCd_Param(apintFcMode_Tenpo, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay_Tenpo, aplngLogonKigyoCd, aplngTenpo, apblnConst_DebugMode)
	End If
	
	'更新(登録)先テーブルチェック
	If Not(afHyojiCheck()) Then
	    Call asSetErrResult()
	End If
	
	'▼▼▼トランザクション開始▼▼▼
	objConn.BeginTrans
	If apInsertUpdateFlag = 1 Then		'更新(ボタン表示)
		If Not(afUpdateTb()) Then	'更新
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
	    	Call asSetErrResult()
		End If
	Else	'登録(ボタン非表示)
		If Not(afInsertTb()) Then   '登録
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
	    	Call asSetErrResult()
		End If
	End If
	'***** ｺﾐｯﾄ *****
	objConn.CommitTrans
	'▲▲▲トランザクション終了▲▲▲
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

	'--------------------------------------------------
	' 登録完了メッセージ作成
	'--------------------------------------------------
	If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
		apstrMessage = "<br>通常発注方法として登録しました"
	Else
		apstrMessage = "　　通常発注方法として登録しました"
	End If
	apstrMessage = "店舗：" &  apstrTenpoName & apstrMessage
	%>
		<input type="hidden" id="hidstrMessage"      value="<% = apstrMessage %>" />
	<%

Sub asSetErrResult()
'************************************************************************
'*  関数名　　: Sub asSetErrResult()
'*  機能概要　: エラー時の画面表示セット
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴  : Rev 13.11.13 新規作成 by安田
'*            : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************

	Select Case apintResult
	Case G_CON_RESULT_CODE_NG 'エラー発生
		Response.Clear()
		Response.Write("err")
		Response.End
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE 'タイムアウト
		Response.Clear()
		Response.Write("timeout")
		Response.End
	Case SQL_DATA_NONE,SQL_DATA_DEL  '検索結果無し
		Response.Clear()
		Response.Write("data_none")
		Response.End
	End Select

End Sub

'-------------------------------------------SQL処理--------------------------------------------------
function afHyojiCheck()
'************************************************************************
'*  関数名      : Function afHyojiCheck()
'*  機能概要    : 更新(登録)先テーブルチェック
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************

	afHyojiCheck = false
	
	Dim xSql
	Dim xParameterList
	Dim xarrList()
	Dim xarrListCnt
	Dim xResultCode

	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " 		 企業CD "
	xSql = xSql & " FROM "
	xSql = xSql & " 		H_発注方法管理F "
	xSql = xSql & " WHERE "
	xSql = xSql & " 		企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & " AND		設定ﾕｰｻﾞID = ? "
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	xSql = xSql & " AND 	店舗CD = ? "
		Call xParameterList.AddNumeric(aplngTenpo, 4, 0)

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xarrListCnt, xarrList, "afHyojiCheck(meisai_ajax_Update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		apInsertUpdateFlag = 1
    	afHyojiCheck = true
    Case SQL_DATA_NONE
        apInsertUpdateFlag = 0
        afHyojiCheck = true
    Case Else
        'SQL_NG
        apInsertUpdateFlag = 0
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End function



function afInsertTb()
'************************************************************************
'*  関数名      : function afInsertTb
'*  機能概要    : 登録処理
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************	
	
	afInsertTb = false
	
	Dim xParameterList
	Dim xIdx
	Dim xListCnt
	Dim xSql
	Dim xstrSysDate
	Dim xResultCode

	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    xstrSysDate = cfSetDatetime()
	
	Set xParameterList = New ParameterList
	
	xSql = "" 
	xSql = xSql & " INSERT INTO "
	xSql = xSql & " 		 H_発注方法管理F( "
	xSql = xSql & " 		 企業CD "
	xSql = xSql & " 		,店舗CD "
	xSql = xSql & " 		,規定部門CD "
	xSql = xSql & "    		,既定発注分類種別 "
	xSql = xSql & " 		,規定発注分類 "
	xSql = xSql & " 		,規定発注区分 "
	xSql = xSql & "			,規定納品日RT "
	xSql = xSql & " 		,初期表示 "
	xSql = xSql & " 		,基点曜日 "
	xSql = xSql & " 		,切替曜日 "
	xSql = xSql & " 		,ﾒﾆｭｰ表示 "
	xSql = xSql & " 		,設定ﾕｰｻﾞID "
	xSql = xSql & " 		,部門別入力区分 "
	xSql = xSql & " 		,既定表示順 "
	xSql = xSql & " 		,表示検索項目_発注分類 "
	xSql = xSql & " 		,表示検索項目_仕入先 "
	xSql = xSql & " 		,表示検索項目_配送ﾊﾟﾀｰﾝ "
	xSql = xSql & " 		,表示検索項目_食材大分類 "
	xSql = xSql & " 		,表示検索項目_食材中分類 "
	xSql = xSql & " 		,表示検索項目_食材ｺｰﾄﾞ "
	xSql = xSql & " 		,表示検索項目_食材名称 "
	xSql = xSql & " 		,ﾕｰｻﾞID "
	xSql = xSql & " 		,更新日付) "

	xSql = xSql & " VALUES( " 
	xSql = xSql & " 		 ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & " 		,? "
	Call xParameterList.AddNumeric(aplngTenpo, 4, 0)
	xSql = xSql & " 		,? "
	Call xParameterList.AddNumeric(aplngBumon, 4, 0)
	xSql = xSql & "    		,? "
	Call xParameterList.AddNumeric(CLng(left(apstrOrderBunrui,1)), 1, 0)
	xSql = xSql & " 		,? "
	Call xParameterList.AddNumeric(right(apstrOrderBunrui,5), 5, 0)
	xSql = xSql & " 		,? "
	Call xParameterList.AddNumeric(apintZensyuJissi, 4, 0)
	xSql = xSql & "			,0 "
	xSql = xSql & " 		,? "
	Call xParameterList.AddNumeric(apintMeisaiAutomatic, 1, 0)
	xSql = xSql & " 		,? "
	Call xParameterList.AddNumeric(aplngKitenYoubi, 4, 0)
	xSql = xSql & " 		,? "
	Call xParameterList.AddNumeric(aplngKirikaeYoubi, 4, 0)
	xSql = xSql & " 		,0 "
	xSql = xSql & " 		,? "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	xSql = xSql & " 		,? "
	Call xParameterList.AddNumeric(apintAllBumonFlag, 1, 0)
	xSql = xSql & " 		,? "
	Call xParameterList.AddNumeric(apintHyojijun, 2, 0)
	xSql = xSql & " 		,? "
	Call xParameterList.AddNumeric(apintSearch_OrderBunrui, 1, 0)
	xSql = xSql & " 		,? "
	Call xParameterList.AddNumeric(apintSearch_Shiiresaki, 1, 0)
	xSql = xSql & " 		,? "
	Call xParameterList.AddNumeric(apintSearch_HaisouPattern, 1, 0)
	xSql = xSql & " 		,? "
	Call xParameterList.AddNumeric(apintSearch_SyokuzaiDai, 1, 0)
	xSql = xSql & " 		,? "
	Call xParameterList.AddNumeric(apintSearch_SyokuzaiTyu, 1, 0)
	xSql = xSql & " 		,? "
	Call xParameterList.AddNumeric(apintSearch_SyokuzaiCd, 1, 0)
	xSql = xSql & " 		,? "
	Call xParameterList.AddNumeric(apintSearch_SyokuzaiName, 1, 0)
	xSql = xSql & " 		,? "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	xSql = xSql & " 		,?) "
	Call xParameterList.AddVarchar(xstrSysDate,19)

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xListCnt, "afInsertTb(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		'DBアクセスエラー
		Set xParameterList = Nothing   
		apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		exit function
    End If

	Set xParameterList = Nothing   
	afInsertTb = true
End function


function afUpdateTb()
'************************************************************************
'*  関数名      : function afUpdateTb
'*  機能概要    : 更新処理
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************	
	
	afUpdateTb = false
	
	Dim xParameterList
	Dim xIdx
	Dim xListCnt
	Dim xSql
	Dim xstrSysDate
    Dim xResultCode
	Set xParameterList = New ParameterList
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    xstrSysDate = cfSetDatetime()
	
	xSql = "" 
	xSql = xSql & " UPDATE "
	xSql = xSql & " 		H_発注方法管理F "
	xSql = xSql & " SET "
	xSql = xSql & " 		 規定部門CD = ? "
	Call xParameterList.AddNumeric(aplngBumon, 4, 0)
	xSql = xSql & "    		,既定発注分類種別 = ? "	
	Call xParameterList.AddNumeric(CLng(left(apstrOrderBunrui,1)), 1, 0)
	xSql = xSql & " 		,規定発注分類 = ? "
	Call xParameterList.AddNumeric(right(apstrOrderBunrui,5), 5, 0)
	xSql = xSql & " 		,規定発注区分  = ? "
	Call xParameterList.AddNumeric(apintZensyuJissi, 4, 0)
	xSql = xSql & "			,規定納品日RT = 0 "
	xSql = xSql & " 		,初期表示 = ? "
	Call xParameterList.AddNumeric(apintMeisaiAutomatic, 1, 0)
	xSql = xSql & " 		,基点曜日 = ? "
	Call xParameterList.AddNumeric(aplngKitenYoubi, 4, 0)
	xSql = xSql & " 		,切替曜日 = ? "
	Call xParameterList.AddNumeric(aplngKirikaeYoubi, 4, 0)
	xSql = xSql & " 		,ﾒﾆｭｰ表示 = 0 "
	xSql = xSql & " 		,部門別入力区分 = ? "
	Call xParameterList.AddNumeric(apintAllBumonFlag, 1, 0)
	xSql = xSql & " 		,既定表示順 = ? "
	Call xParameterList.AddNumeric(apintHyojijun, 2, 0)
	xSql = xSql & " 		,表示検索項目_発注分類 = ? "
	Call xParameterList.AddNumeric(apintSearch_OrderBunrui, 1, 0)
	xSql = xSql & " 		,表示検索項目_仕入先 = ? "
	Call xParameterList.AddNumeric(apintSearch_Shiiresaki, 1, 0)
	xSql = xSql & " 		,表示検索項目_配送ﾊﾟﾀｰﾝ = ? "
	Call xParameterList.AddNumeric(apintSearch_HaisouPattern, 1, 0)
	xSql = xSql & " 		,表示検索項目_食材大分類 = ? "
	Call xParameterList.AddNumeric(apintSearch_SyokuzaiDai, 1, 0)
	xSql = xSql & " 		,表示検索項目_食材中分類 = ? "
	Call xParameterList.AddNumeric(apintSearch_SyokuzaiTyu, 1, 0)
	xSql = xSql & " 		,表示検索項目_食材ｺｰﾄﾞ = ? "
	Call xParameterList.AddNumeric(apintSearch_SyokuzaiCd, 1, 0)
	xSql = xSql & " 		,表示検索項目_食材名称 = ? "
	Call xParameterList.AddNumeric(apintSearch_SyokuzaiName, 1, 0)
	xSql = xSql & " 		,ﾕｰｻﾞID = ? "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	xSql = xSql & " 		,更新日付 = ? "
	Call xParameterList.AddVarchar(xstrSysDate,19)
	xSql = xSql & " WHERE	企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)
	xSql = xSql & " AND		設定ﾕｰｻﾞID = ? "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	xSql = xSql & " AND		店舗CD = ? "
	Call xParameterList.AddNumeric(aplngTenpo, 4, 0)


    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xListCnt, "afUpdateTb(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		'DBアクセスエラー
		Set xParameterList = Nothing   
		apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		exit function
    End If

	Set xParameterList = Nothing   
	afUpdateTb = true
End function

%>
