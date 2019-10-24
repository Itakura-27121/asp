<!-- config_timeinputctrl_set.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->		<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->		<% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../common/javascript.asp"-->				<% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../../common/javacheck.asp"-->				<% 'javascript標準関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common/format.asp"-->					<% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->				<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../common_t/vbs_sql.asp"-->				<% '共通SQL定義ファイル %>

<!--#INCLUDE FILE="0common_vbscript.asp"-->
<!--#INCLUDE FILE="config_timeinputctrl_set_js.asp"-->
<% 
Response.Buffer = TRUE
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名		: config_timeinputctrl_set.asp
'*	機能概要		: ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定画面の処理
'*	備考			: 
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*					: Rev 12.7.27 ﾀｲﾑﾚｺｰﾀﾞｰのﾎﾞﾀﾝの改善 by 高木
'*  				: Rev 14.10.17 静紋ﾊﾟｽﾜｰﾄﾞ項目の追加 by 藤本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
'/************************
' ■定数宣言	
'************************/
Const P_CON_SUBTITLE_TIME  = "ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定"

Const CON_TENPOCD			= 0		' 店舗CD
Const CON_NAME				= 1		' 企業/店舗名称
Const CON_STAFF				= 2		' 従業員表示区分
Const CON_STAFFNINSYO		= 3		' 個人認証方式ﾌﾗｸﾞ
Const CON_IN_SHOP_BTN_NM	= 4		' 入店ﾎﾞﾀﾝ名称
Const CON_OUT_SHOP_BTN_NM	= 5		' 退店ﾎﾞﾀﾝ名称
Const CON_IN_SHOP_BTN_KBN	= 6		' 入店ﾎﾞﾀﾝ表示区分
Const CON_OUT_SHOP_BTN_KBN	= 7		' 退店ﾎﾞﾀﾝ表示区分
Const CON_COUNT1_VIEW_KBN	= 8		' ｶｳﾝﾄ1表示区分
Const CON_COUNT2_VIEW_KBN	= 9		' ｶｳﾝﾄ2表示区分
Const CON_COUNT3_VIEW_KBN	= 10	' ｶｳﾝﾄ3表示区分
Const CON_WEBSCREENSIZE_KBN	= 11	' WEB画面ｻｲｽﾞ区分
Const CON_JYOMON_PASS		= 12	' 静紋ﾊﾟｽﾜｰﾄﾞ


'/************************
' ■変数宣言	
'************************/
Dim apintDataFlg		'--- ﾃﾞｰﾀの有無ﾌﾗｸﾞ
Dim apintRowIndex		'--- 選択行のindex
Dim apstrFCOwnerKigyoCD	'--- FCｵｰﾅｰ企業CD（設定がなければﾛｸﾞｲﾝ企業CD）

'-- ﾃﾞｰﾀ取得用
Dim apstrMstDataTime()	'--- 登録ﾏｽﾀﾃﾞｰﾀ
Dim apintMstDataCntTime	'--- ﾏｽﾀﾃﾞｰﾀ件数

'-- 勤怠基本ﾏｽﾀﾃﾞｰﾀ取得用
Dim apstrBaseMst()		'-- ﾏｽﾀﾃﾞｰﾀ
Dim apintBaseMstCnt		'--	ﾃﾞｰﾀ件数


'■個別JavaScript関数呼出
call asCreateJavascriptForTimeInputCtrl_Set()

	'セッションチェック
	If Not(cfValidateSessionConnection) Then
		Response.End()
	End If

	'DB接続
	If Not(cfConnectDatabase) Then
		Response.End()
	End If
	
	'/----------
	'　ﾒｲﾝ処理
	'-----------/
	call asMain

	'DB接続解除
	Call cfCloseDatabase
		
	'--- メイン用のASPファイルをインクルード%>
	<!--#INCLUDE FILE="config_timeinputctrl_set_main.asp"-->

<%
Sub asMain()
'************************************************************************
'*  関数名　　		: Sub asMain() 
'*  機能概要　		: ﾒｲﾝ処理
'*  引数　　　		: 無し
'*  備考　　　		:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*					: Rev 12.7.27 ﾀｲﾑﾚｺｰﾀﾞｰのﾎﾞﾀﾝの改善 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************

    Call csCollectOperationLog("初期表示")

	'----------------------------------------------
	'　引継ぎ項目値の取得、初期値設定など
	'----------------------------------------------
	agstrKigyoCd	= Request("hidKigyoCd")
	agstrTenpoCd	= Request("hidTenpoCd")
	apintRowIndex	= Request("hidRowIndex")
	apstrFCOwnerKigyoCD	= Request("hidFCOwnerKigyoCD")
	
	'--- 引き継ぎ情報からﾃﾞｰﾀ取得
	If Not asGetMstData_Time() then
		Call asMake_Html_Message_Block(agstrMessage, agstrDetail)
		Exit Sub
	End If

	'--- 引き継ぎ情報から勤怠基本ﾏｽﾀﾃﾞｰﾀ取得
	If Not afGetBaseMst() then
		Call asMake_Html_Message_Block(agstrMessage, agstrDetail)
		Exit Sub
	End If

End Sub
%>

<%
Function asGetMstData_Time()
'************************************************************************
'*  関数名　　		: function asGetMstData_Time() 
'*  機能概要　		: 登録対象のﾏｽﾀﾃﾞｰﾀを取得
'*  引数　　　		: 無し
'*  戻り値　　		: 成功時:true / 失敗時:false
'*  備考　　　		:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*					: Rev 12.7.27 ﾀｲﾑﾚｺｰﾀﾞｰのﾎﾞﾀﾝの改善 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xResultCode

	asGetMstData_Time = False
	
	'■登録用ﾏｽﾀﾃﾞｰﾀ取得SQL文作成
	xStr = ""
	xStr = xStr & " SELECT"
	xStr = xStr & "      M_店舗.店舗CD"
	xStr = xStr & "     ,ISNULL(M_店舗.店舗名称, '企業基本設定')"
	xStr = xStr & "     ,WK_ﾀｲﾑﾚｺｰﾀﾞｰ.従業員表示区分"
	xStr = xStr & "     ,WK_ﾀｲﾑﾚｺｰﾀﾞｰ.個人認証方式ﾌﾗｸﾞ"
	xStr = xStr & "     ,WK_ﾀｲﾑﾚｺｰﾀﾞｰ.入店ﾎﾞﾀﾝ名称"
	xStr = xStr & "     ,WK_ﾀｲﾑﾚｺｰﾀﾞｰ.退店ﾎﾞﾀﾝ名称"
	xStr = xStr & "     ,WK_ﾀｲﾑﾚｺｰﾀﾞｰ.入店ﾎﾞﾀﾝ表示区分"
	xStr = xStr & "     ,WK_ﾀｲﾑﾚｺｰﾀﾞｰ.退店ﾎﾞﾀﾝ表示区分"
	xStr = xStr & "     ,WK_ﾀｲﾑﾚｺｰﾀﾞｰ.ｶｳﾝﾄ1表示区分"
	xStr = xStr & "     ,WK_ﾀｲﾑﾚｺｰﾀﾞｰ.ｶｳﾝﾄ2表示区分"
	xStr = xStr & "     ,WK_ﾀｲﾑﾚｺｰﾀﾞｰ.ｶｳﾝﾄ3表示区分"
	xStr = xStr & "     ,WK_ﾀｲﾑﾚｺｰﾀﾞｰ.WEB画面ｻｲｽﾞ区分"
	xStr = xStr & "     , M_静紋ﾊﾟｽﾜｰﾄﾞ.ﾊﾟｽﾜｰﾄﾞ "
	xStr = xStr & " FROM"
	xStr = xStr & "     M_企業"
	'--- JOIN
	xStr = xStr & "     LEFT JOIN"
	xStr = xStr & "     (SELECT * FROM M_ﾀｲﾑﾚｺｰﾀﾞｰ WHERE 店舗CD = " & agstrTenpoCd & ") AS WK_ﾀｲﾑﾚｺｰﾀﾞｰ"
	xStr = xStr & "     ON"
	xStr = xStr & "			M_企業.企業CD = WK_ﾀｲﾑﾚｺｰﾀﾞｰ.企業CD"
	xStr = xStr & "     LEFT JOIN"
	xStr = xStr & "     M_店舗"
	xStr = xStr & "     ON"
	xStr = xStr & "			M_店舗.企業CD = M_企業.企業CD"
	xStr = xStr & "     AND"
	xStr = xStr & "			M_店舗.店舗CD = " & agstrTenpoCd
	xStr = xStr & "     LEFT JOIN M_静紋ﾊﾟｽﾜｰﾄﾞ "
	xStr = xStr & "     ON M_店舗.企業CD = M_静紋ﾊﾟｽﾜｰﾄﾞ.企業CD "
	xStr = xStr & "   	AND M_店舗.店舗CD = M_静紋ﾊﾟｽﾜｰﾄﾞ.店舗CD "
	'--- WHERE
	xStr = xStr & " WHERE"
	xStr = xStr & "		M_企業.企業CD = " & agstrKigyoCd
	Call asOutputDebugModeSqlLogTxt("asGetMstData_Time(config_timeinputctrl_set.asp)")

	'検索データの取得
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, apintMstDataCntTime, apstrMstDataTime, "asGetMstData_Time(config_timeinputctrl_set.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
	    	agstrMessage = MSG_ERR057
        End If
		Exit Function	
    End Select

	asGetMstData_Time = True

End Function
%>

<%
Function afGetBaseMst()
'************************************************************************
'*  関数名　　		: function afGetBaseMst() 
'*  機能概要　		: 勤怠基本ﾏｽﾀﾃﾞｰﾀを取得
'*  引数　　　		: 無し
'*  戻り値　　		: 成功時:true / 失敗時:false
'*  備考　　　		:
'*	更新履歴		: Rev 12.7.27 新規作成 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xResultCode

	afGetBaseMst = False
	
	'■登録用ﾏｽﾀﾃﾞｰﾀ取得SQL文作成
	xStr = ""
	xStr = xStr & " SELECT"
	xStr = xStr & "     CASE WHEN (ｶｳﾝﾄ1名称 = '' or ｶｳﾝﾄ1名称 IS NULL) THEN '(カウント１)' ELSE ｶｳﾝﾄ1名称 END"
	xStr = xStr & "     ,CASE WHEN (ｶｳﾝﾄ2名称 = '' or ｶｳﾝﾄ2名称 IS NULL) THEN '(カウント２)' ELSE ｶｳﾝﾄ2名称 END"
	xStr = xStr & "     ,CASE WHEN (ｶｳﾝﾄ3名称 = '' or ｶｳﾝﾄ3名称 IS NULL) THEN '(カウント３)' ELSE ｶｳﾝﾄ3名称 END"
	xStr = xStr & " FROM"
	xStr = xStr & "     M_勤怠基本"
	'--- WHERE
	xStr = xStr & " WHERE"
	xStr = xStr & "		M_勤怠基本.企業CD = " & apstrFCOwnerKigyoCD
	Call asOutputDebugModeSqlLogTxt("asGetMstData_Time(config_timeinputctrl_set.asp)")

	'検索データの取得
	'検索データの取得
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, apintBaseMstCnt, apstrBaseMst, "afGetBaseMst(config_timeinputctrl_set.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		apintBaseMstCnt = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
	    	agstrMessage = MSG_ERR057
        End If
		Exit Function	
    End Select

	afGetBaseMst = True

End Function
%>
