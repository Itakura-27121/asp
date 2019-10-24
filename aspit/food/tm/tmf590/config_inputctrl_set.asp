<!-- config_inputctrl_set.asp -->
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
<!--#INCLUDE FILE="config_inputctrl_set_js.asp"-->
<% 
Response.Buffer = TRUE
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名		: config_inputctrl_set.asp
'*	機能概要		: 勤怠入力制御設定画面の処理
'*	備考			: 
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
'/************************
' ■定数宣言	
'************************/
Const P_CON_SUBTITLE	  = "勤怠入力制御設定"

Const CON_TENPOCD = 0		' 店舗CD
Const CON_NAME = 1			' 企業/店舗名称
Const CON_SHIME = 2			' 締日
Const CON_SHIME_PA = 3		' PA締日
Const CON_GETUDOFLG = 4		' 月度
Const CON_GETUDOFLG_PA = 5	' PA月度
Const CON_KBN = 6			' 社員区分(店舗単位)
Const CON_DAY = 7			' 社員日数(店舗単位)
Const CON_DATE = 8			' 社員日付(店舗単位)
Const CON_KBN_PA = 9		' PA区分(店舗単位)
Const CON_DAY_PA = 10		' PA日数(店舗単位)
Const CON_DATE_PA = 11		' PA日付(店舗単位)
Const CON_SHIMEDAY = 12		' 締年月度(企業単位)
Const CON_SHIMEDAY_PA = 13	' PA締年月度(企業単位)
Const CON_K_KBN = 14		' 社員区分(企業単位)
Const CON_K_DAY = 15		' 社員日数(企業単位)
Const CON_K_DATE = 16		' 社員日付(企業単位)
Const CON_K_KBN_PA = 17		' PA区分(企業単位)
Const CON_K_DAY_PA = 18		' PA日数(企業単位)
Const CON_K_DATE_PA = 19	' PA日付(企業単位)


'/************************
' ■変数宣言	
'************************/
Dim apintDataFlg		'--- ﾃﾞｰﾀの有無ﾌﾗｸﾞ
Dim apintRowIndex		'--- 選択行のindex

Dim apintPage			'--- ページ数
Dim apintHyojiKensu		'--- 表示件数


'--- ﾏｽﾀﾃﾞｰﾀ取得用
Dim apstrMstData()		'--- 登録ﾏｽﾀﾃﾞｰﾀ
Dim apintMstDataCnt		'--- ﾏｽﾀﾃﾞｰﾀ件数


'■個別JavaScript関数呼出
call asCreateJavascriptForInputCtrl_Set()


	'セッションチェック
	If Not(cfValidateSessionConnection) Then
		Response.End()
	End If

	'DB接続
	If Not(cfConnectDatabase) Then
		Response.End()
	End If
	
	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	call asMain

	'DB接続解除
	Call cfCloseDatabase
			
	'--- メイン用のASPファイルをインクルード %>	
	<!--#INCLUDE FILE="config_inputctrl_set_main.asp"-->


<%	
Sub asMain()
'************************************************************************
'*  関数名　　		: Sub asMain() 
'*  機能概要　		: ﾒｲﾝ処理
'*  引数　　　		: 無し
'*  備考　　　		:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim objBASP
Dim xIdx
Dim xArray
Dim xArray2

    Call csCollectOperationLog("初期表示")

	'----------------------------------------------
	'　引継ぎ項目値の取得、初期値設定など
	'----------------------------------------------
	agstrKigyoCd	= Request("hidKigyoCd")
	agstrTenpoCd	= Request("hidTenpoCd")
	apintRowIndex	= Request("hidRowIndex")

	apstrKitenbi	= Request("hidKitenbi")

	apintPage			= Request("hidPage")
	apintHyojiKensu		= Request("hidHyojiKensu")

	'--- 引き継ぎ情報からﾏｽﾀﾃﾞｰﾀ取得
	If Not asGetMstData() then
		Call asMake_Html_Message_Block(agstrMessage, agstrDetail)
		Response.End()
	End If

End Sub
%>

<%
Function asGetMstData()
'************************************************************************
'*  関数名　　		: function asGetMstData() 
'*  機能概要　		: 登録対象のﾏｽﾀﾃﾞｰﾀを取得
'*  引数　　　		: 無し
'*  戻り値　　		: 成功時:true / 失敗時:false
'*  備考　　　		:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xResultCode

	asGetMstData = False
	
	'■登録用ﾏｽﾀﾃﾞｰﾀ取得SQL文作成
	xStr = ""	
	xStr = xStr & " SELECT"
	xStr = xStr & " M_店舗.店舗CD, "
	xStr = xStr & " ISNULL(M_店舗.店舗名称, '企業基本設定'), "
	xStr = xStr & " M_勤怠基本.締日, M_勤怠基本.締日PA, "
	xStr = xStr & " M_勤怠基本.月度ﾌﾗｸﾞ, M_勤怠基本.月度ﾌﾗｸﾞPA, "
	xStr = xStr & " WM_社員勤怠ｺﾝﾄﾛｰﾙ.区分, WM_社員勤怠ｺﾝﾄﾛｰﾙ.日数, WM_社員勤怠ｺﾝﾄﾛｰﾙ.日付, "
	xStr = xStr & " WM_PA勤怠ｺﾝﾄﾛｰﾙ.区分, WM_PA勤怠ｺﾝﾄﾛｰﾙ.日数, WM_PA勤怠ｺﾝﾄﾛｰﾙ.日付, "
	xStr = xStr & " B_勤怠締F.締年月度, B_勤怠締F.締年月度PA"
	if agstrTenpoCd <> 0 then
		xStr = xStr & " ,WK_社員勤怠ｺﾝﾄﾛｰﾙ.区分, WK_社員勤怠ｺﾝﾄﾛｰﾙ.日数, WK_社員勤怠ｺﾝﾄﾛｰﾙ.日付"
		xStr = xStr & " ,WK_PA勤怠ｺﾝﾄﾛｰﾙ.区分, WK_PA勤怠ｺﾝﾄﾛｰﾙ.日数, WK_PA勤怠ｺﾝﾄﾛｰﾙ.日付  "
	end if
	xStr = xStr & " FROM M_勤怠基本 "
	'--- JOIN
	xStr = xStr & " LEFT JOIN M_店舗 ON M_勤怠基本.企業CD = M_店舗.企業CD AND 店舗CD = " & agstrTenpoCd
	xStr = xStr & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE 店舗CD=" & agstrTenpoCd & " AND PA識別ﾌﾗｸﾞ = 0) AS WM_社員勤怠ｺﾝﾄﾛｰﾙ ON "
	xStr = xStr & " WM_社員勤怠ｺﾝﾄﾛｰﾙ.企業CD = M_勤怠基本.企業CD "
	xStr = xStr & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE 店舗CD=" & agstrTenpoCd & " AND PA識別ﾌﾗｸﾞ = 1) AS WM_PA勤怠ｺﾝﾄﾛｰﾙ ON "
	xStr = xStr & " WM_PA勤怠ｺﾝﾄﾛｰﾙ.企業CD = M_勤怠基本.企業CD "
	if agstrTenpoCd <> 0 then
		xStr = xStr & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE 店舗CD = 0 AND PA識別ﾌﾗｸﾞ = 0) AS WK_社員勤怠ｺﾝﾄﾛｰﾙ ON "
		xStr = xStr & " M_勤怠基本.企業CD = WK_社員勤怠ｺﾝﾄﾛｰﾙ.企業CD "
		xStr = xStr & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE 店舗CD = 0 AND PA識別ﾌﾗｸﾞ = 1) AS WK_PA勤怠ｺﾝﾄﾛｰﾙ ON "
		xStr = xStr & " M_勤怠基本.企業CD = WK_PA勤怠ｺﾝﾄﾛｰﾙ.企業CD "
	end if
	xStr = xStr & " LEFT JOIN B_勤怠締F ON M_勤怠基本.企業CD = B_勤怠締F.企業CD "
	xStr = xStr & " AND B_勤怠締F.店舗CD = 0 "
	'--- WHERE
	xStr = xStr & " WHERE"
	xStr = xStr & "         M_勤怠基本.企業CD = " & agstrKigyoCd
	Call asOutputDebugModeSqlLogTxt("asGetMstData(config_inputctrl_set.asp)")

	'検索データの取得
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, apintMstDataCnt, apstrMstData, "asGetMstData(config_inputctrl_set.asp)", P_CON_LOG_NAME, agblnDegugMode)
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

	asGetMstData = True

End Function
%>

